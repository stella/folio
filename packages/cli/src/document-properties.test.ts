import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import {
  afterEach,
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import { readFile } from "node:fs/promises";

import { ZipArchive } from "@stll/docx-core/zip";
import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo, dataOf, envelopeOf } from "./__tests__/io";
import {
  buildPackage,
  type PackageFixture,
  packageTexts,
  W_STRICT,
  writePackage,
} from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";
import { fileVersionOf } from "./document";
import {
  type DocumentPropertiesReport,
  setDocumentProperties,
} from "./document-properties";
import { createFolioMcpServer } from "./mcp";
import { openOoxmlPackage } from "./ooxml-package";
import { runPackageRewrite } from "./package-rewrite";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

const BODY = "<w:p><w:r><w:t>The Seller delivers the goods.</w:t></w:r></w:p>";

const WITH_PARTS: PackageFixture = {
  body: BODY,
  core:
    "<dc:title>Draft</dc:title><dc:creator>Seller</dc:creator><cp:lastModifiedBy>Buyer</cp:lastModifiedBy>" +
    '<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/">2026-01-01T00:00:00Z</dcterms:created>' +
    '<dcterms:modified xmlns:dcterms="http://purl.org/dc/terms/">2026-02-01T00:00:00Z</dcterms:modified>' +
    "<cp:revision>3</cp:revision>",
  app: "<Application>Editor</Application><Company>Seller Ltd</Company><Pages>1</Pages>",
};

const EMPTY_PROPERTIES = {
  creator: null,
  lastModifiedBy: null,
  title: null,
  subject: null,
  keywords: null,
  description: null,
  company: null,
  manager: null,
};

const rewrite = async (bytes: Uint8Array, args: Record<string, unknown>) => {
  const pkg = (await openOoxmlPackage(bytes)).unwrap();
  const report = setDocumentProperties(pkg, args).unwrap();
  const parts = pkg.changedParts();
  return {
    report,
    parts,
    rewritten: parts.length === 0 ? null : await pkg.toBytes(),
  };
};

const reread = async (
  bytes: Uint8Array | null,
): Promise<DocumentPropertiesReport> => {
  if (bytes === null) throw new Error("expected a rewritten package");
  return (await rewrite(bytes, {})).report;
};

const texts = async (
  bytes: Uint8Array | null,
): Promise<ReadonlyMap<string, string>> => {
  if (bytes === null) throw new Error("expected a rewritten package");
  return await packageTexts(bytes);
};

/** The fixture package with `docProps/core.xml` replaced by `xml`. */
const withCore = async (xml: string): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(
    await buildPackage({ body: BODY, core: "" }),
  );
  zip.set("docProps/core.xml", xml);
  return await zip.generate();
};

/** The fixture package with `docProps/app.xml` replaced by `xml`. */
const withApp = async (xml: string): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(
    await buildPackage({ body: BODY, app: "" }),
  );
  zip.set("docProps/app.xml", xml);
  return await zip.generate();
};

/** A package whose `entries` are in the archive but not related or typed. */
const withUnrelated = async (
  entries: Readonly<Record<string, string>>,
): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(await buildPackage({ body: BODY }));
  for (const [name, xml] of Object.entries(entries)) zip.set(name, xml);
  return await zip.generate();
};

const CORE_NS =
  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DC_NS = "http://purl.org/dc/elements/1.1/";

describe("document properties rewrite", () => {
  test("reports every property and the dates without writing", async () => {
    const { report, parts } = await rewrite(await buildPackage(WITH_PARTS), {});
    expect(report).toEqual({
      properties: {
        ...EMPTY_PROPERTIES,
        creator: "Seller",
        lastModifiedBy: "Buyer",
        title: "Draft",
        company: "Seller Ltd",
      },
      created: "2026-01-01T00:00:00Z",
      modified: "2026-02-01T00:00:00Z",
    });
    expect(parts).toEqual([]);
  });

  test("sets core and extended properties in place, keeping every other element", async () => {
    const value = 'Sale of <goods> & "parts"';
    const { report, parts, rewritten } = await rewrite(
      await buildPackage(WITH_PARTS),
      {
        set: {
          title: value,
          subject: "Sale",
          keywords: "goods, sale",
          description: "Clause list",
          lastModifiedBy: "Buyer",
          company: "Buyer GmbH",
          manager: "Seller",
        },
      },
    );
    expect(parts).toEqual(["docProps/app.xml", "docProps/core.xml"]);
    // lastModifiedBy already holds the value, so it is no change.
    expect(report.changes).toEqual([
      {
        property: "title",
        part: "docProps/core.xml",
        from: "Draft",
        to: value,
      },
      {
        property: "subject",
        part: "docProps/core.xml",
        from: null,
        to: "Sale",
      },
      {
        property: "keywords",
        part: "docProps/core.xml",
        from: null,
        to: "goods, sale",
      },
      {
        property: "description",
        part: "docProps/core.xml",
        from: null,
        to: "Clause list",
      },
      {
        property: "company",
        part: "docProps/app.xml",
        from: "Seller Ltd",
        to: "Buyer GmbH",
      },
      {
        property: "manager",
        part: "docProps/app.xml",
        from: null,
        to: "Seller",
      },
    ]);
    const after = await reread(rewritten);
    expect(after.properties).toEqual({
      creator: "Seller",
      lastModifiedBy: "Buyer",
      title: value,
      subject: "Sale",
      keywords: "goods, sale",
      description: "Clause list",
      company: "Buyer GmbH",
      manager: "Seller",
    });
    expect(after.modified).toBe("2026-02-01T00:00:00Z");
    const written = await texts(rewritten);
    const core = written.get("docProps/core.xml") ?? "";
    expect(core).toContain(
      "<dc:title>Sale of &lt;goods&gt; &amp; &quot;parts&quot;</dc:title>",
    );
    expect(core).toContain("<cp:keywords>goods, sale</cp:keywords>");
    expect(core).toContain("<cp:revision>3</cp:revision>");
    const app = written.get("docProps/app.xml") ?? "";
    expect(app).toContain("<Company>Buyer GmbH</Company>");
    expect(app).toContain("<Manager>Seller</Manager>");
    expect(app).toContain("<Pages>1</Pages>");
  });

  test("creates both parts with their content types and package relationships", async () => {
    for (const namespace of [undefined, W_STRICT]) {
      const { report, parts, rewritten } = await rewrite(
        await buildPackage({ body: BODY, ...(namespace && { namespace }) }),
        { set: { creator: "Seller", company: "Seller Ltd", title: null } },
      );
      expect(report.properties).toEqual(EMPTY_PROPERTIES);
      expect(report.changes?.map(({ property }) => property)).toEqual([
        "creator",
        "company",
      ]);
      expect(parts).toEqual([
        "[Content_Types].xml",
        "_rels/.rels",
        "docProps/app.xml",
        "docProps/core.xml",
      ]);
      const written = await texts(rewritten);
      const types = written.get("[Content_Types].xml") ?? "";
      expect(types).toContain(
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
      );
      expect(types).toContain(
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
      );
      const rels = written.get("_rels/.rels") ?? "";
      expect(rels).toContain(
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"',
      );
      expect(rels).toMatch(/extended-properties" Target="docProps\/app.xml"/u);
      expect(written.get("docProps/app.xml")).toContain(
        namespace === W_STRICT
          ? "http://purl.oclc.org/ooxml/officeDocument/extendedProperties"
          : "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
      );
      expect((await reread(rewritten)).properties).toEqual({
        ...EMPTY_PROPERTIES,
        creator: "Seller",
        company: "Seller Ltd",
      });
    }
    // The result opens as a document.
    const { rewritten } = await rewrite(await buildPackage({ body: BODY }), {
      set: { title: "Sale" },
    });
    if (rewritten === null) throw new Error("expected a rewrite");
    const reviewer = await FolioDocxReviewer.fromBuffer(
      rewritten.slice().buffer,
      { author: "Test" },
    );
    expect(reviewer.getContentAsText()).toContain("The Seller delivers");
  });

  test("resolves core properties by namespace, keeping the part's prefixes and unknown elements", async () => {
    const bytes = await withCore(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<props:coreProperties xmlns:props="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:elements="http://purl.org/dc/elements/1.1/" xmlns:dc="urn:example:other" xmlns:x="urn:example:extra">' +
        "<elements:creator>Seller</elements:creator><dc:title>Not a property</dc:title>" +
        "<x:note>Kept</x:note><props:keywords>old</props:keywords></props:coreProperties>",
    );
    const { report, rewritten } = await rewrite(bytes, {
      set: {
        creator: null,
        keywords: "new",
        title: "Sale",
        lastModifiedBy: "Buyer",
      },
    });
    expect(report.properties).toMatchObject({
      creator: "Seller",
      keywords: "old",
      title: null,
    });
    const core = (await texts(rewritten)).get("docProps/core.xml") ?? "";
    expect(core).not.toContain("Seller");
    expect(core).toContain("<props:keywords>new</props:keywords>");
    expect(core).toContain("<elements:title>Sale</elements:title>");
    expect(core).toContain(
      "<props:lastModifiedBy>Buyer</props:lastModifiedBy>",
    );
    expect(core).toContain("<dc:title>Not a property</dc:title>");
    expect(core).toContain("<x:note>Kept</x:note>");
    expect(core).not.toContain("xmlns:dc1");
  });

  test("declares a namespace the part does not bind under a free prefix", async () => {
    const bytes = await withCore(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="urn:example:other"><cp:keywords>goods</cp:keywords></cp:coreProperties>',
    );
    const { rewritten } = await rewrite(bytes, { set: { title: "Sale" } });
    const core = (await texts(rewritten)).get("docProps/core.xml") ?? "";
    expect(core).toContain('xmlns:dc1="http://purl.org/dc/elements/1.1/"');
    expect(core).toContain("<dc1:title>Sale</dc1:title>");
    expect((await reread(rewritten)).properties.title).toBe("Sale");
  });

  test("null removes a property, and every duplicate of it", async () => {
    const bytes = await buildPackage({
      ...WITH_PARTS,
      app: "<Company>Seller Ltd</Company><Manager>Seller</Manager><Company>Other</Company>",
    });
    const { report, rewritten } = await rewrite(bytes, {
      set: { creator: null, company: null, subject: null },
    });
    expect(report.changes).toEqual([
      {
        property: "creator",
        part: "docProps/core.xml",
        from: "Seller",
        to: null,
      },
      {
        property: "company",
        part: "docProps/app.xml",
        from: "Seller Ltd",
        to: null,
      },
    ]);
    const written = await texts(rewritten);
    expect(written.get("docProps/core.xml")).not.toContain("creator");
    expect(written.get("docProps/app.xml")).not.toContain("Company");
    expect(written.get("docProps/app.xml")).toContain(
      "<Manager>Seller</Manager>",
    );
    expect((await reread(rewritten)).properties.company).toBeNull();
  });

  test("refuses a properties part whose root is in another namespace or none", async () => {
    const parts = [
      withApp("<Properties><Company>Seller Ltd</Company></Properties>"),
      withApp(
        '<Properties xmlns="urn:example:wrong"><Company>Seller Ltd</Company></Properties>',
      ),
      withCore(
        `<cp:coreProperties xmlns:cp="urn:example:wrong" xmlns:dc="${DC_NS}"><dc:title>Draft</dc:title></cp:coreProperties>`,
      ),
    ];
    for (const bytes of await Promise.all(parts)) {
      for (const args of [{}, { set: { company: "Buyer", title: "Sale" } }]) {
        const outcome = await runPackageRewrite(
          "documentProperties",
          bytes,
          args,
        );
        expect(outcome.isErr() && outcome.error.code).toBe("invalid_document");
      }
    }
  });

  test("refuses to write over a properties entry the package does not relate", async () => {
    for (const name of ["docProps/core.xml", "DocProps/Core.xml"]) {
      const bytes = await withUnrelated({
        [name]: `<cp:coreProperties xmlns:cp="${CORE_NS}" xmlns:dc="${DC_NS}"><dc:title>Old</dc:title></cp:coreProperties>`,
      });
      // Without a relationship the package states no core properties.
      const read = await rewrite(bytes, {});
      expect(read.report.properties.title).toBeNull();
      const outcome = await runPackageRewrite("documentProperties", bytes, {
        set: { title: "Sale" },
      });
      expect(outcome.isErr() && outcome.error.code).toBe("invalid_document");
      expect(outcome.isErr() && outcome.error.message).toContain(name);
    }
    // An unrelated extended entry blocks only an extended write.
    const app = await withUnrelated({
      "docProps/app.xml": "<Properties/>",
    });
    const core = await runPackageRewrite("documentProperties", app, {
      set: { title: "Sale" },
    });
    expect(core.isOk()).toBe(true);
    const extended = await runPackageRewrite("documentProperties", app, {
      set: { company: "Buyer" },
    });
    expect(extended.isErr() && extended.error.code).toBe("invalid_document");
  });

  test("refuses an unknown property, a value XML cannot hold, and an empty set", async () => {
    const bytes = await buildPackage(WITH_PARTS);
    for (const set of [
      { author: "Seller" },
      { title: 3 },
      { title: "Sale\u0001" },
      {},
      "Sale",
    ]) {
      const outcome = await runPackageRewrite("documentProperties", bytes, {
        set,
      });
      expect(outcome.isErr() && outcome.error.code).toBe("invalid_input");
    }
  });
});

describe("folio properties", () => {
  let dir = "";
  let cleanup: () => Promise<void> = () => Promise.resolve();

  beforeEach(async () => {
    ({ dir, cleanup } = await makeTempDir());
  });

  afterEach(async () => {
    await cleanup();
  });

  test("reads, refuses a stale version, writes in place, then has nothing to change", async () => {
    const file = await writePackage(dir, "sale.docx", WITH_PARTS);
    const before = await readFile(file);
    const set = JSON.stringify({ title: "Sale", company: null });

    const read = captureIo();
    expect(await runFolioCli(["properties", file], read.io)).toBe(0);
    const reported = dataOf(read.stdout());
    expect(reported["result"]).toMatchObject({
      report: { properties: { title: "Draft", company: "Seller Ltd" } },
    });

    const stale = captureIo();
    expect(
      await runFolioCli(
        [
          "properties",
          file,
          "--set",
          set,
          "--in-place",
          "--expect-version",
          "0".repeat(64),
        ],
        stale.io,
      ),
    ).toBe(10);
    expect(envelopeOf(stale.stdout())["error"]).toMatchObject({
      code: "stale_version",
    });
    expect(await readFile(file)).toEqual(before);

    const write = captureIo();
    expect(
      await runFolioCli(
        [
          "properties",
          file,
          "--set",
          set,
          "--in-place",
          "--expect-version",
          String(reported["fileVersion"]),
        ],
        write.io,
      ),
    ).toBe(0);
    const receipt = dataOf(write.stdout());
    expect(receipt["saveStrategy"]).toBe("part-rewrite");
    expect(receipt["changedParts"]).toEqual([
      { part: "docProps/app.xml", change: "modified" },
      { part: "docProps/core.xml", change: "modified" },
    ]);

    const again = captureIo();
    expect(
      await runFolioCli(
        [
          "properties",
          file,
          "--set",
          set,
          "--in-place",
          "--expect-version",
          String(receipt["fileVersion"]),
        ],
        again.io,
      ),
    ).toBe(2);
    expect(envelopeOf(again.stdout())["error"]).toMatchObject({
      code: "operation_rejected",
    });
  });

  test("the MCP tool takes null in set and writes to a destination", async () => {
    const root = dir;
    const file = await writePackage(root, "sale.docx", WITH_PARTS);
    const server = createFolioMcpServer({ roots: [root], author: "Reviewer" });
    const [clientTransport, serverTransport] =
      InMemoryTransport.createLinkedPair();
    const client = new Client({ name: "folio-properties", version: "0.0.0" });
    await Promise.all([
      server.connect(serverTransport),
      client.connect(clientTransport),
    ]);
    try {
      const described = await client.callTool({
        name: "describe_capability",
        arguments: { capability: "document_properties", detail: "full" },
      });
      expect(JSON.stringify(described.content)).toContain("lastModifiedBy");

      const destination = `${root}/sale-out.docx`;
      const result = await client.callTool({
        name: "document_properties",
        arguments: {
          path: file,
          fileVersion: fileVersionOf(new Uint8Array(await readFile(file))),
          destination,
          set: { creator: null, manager: "Buyer" },
        },
      });
      expect(result.isError).not.toBe(true);
      const after = await reread(new Uint8Array(await readFile(destination)));
      expect(after.properties).toMatchObject({
        creator: null,
        manager: "Buyer",
        title: "Draft",
      });
    } finally {
      await client.close();
    }
  });
});
