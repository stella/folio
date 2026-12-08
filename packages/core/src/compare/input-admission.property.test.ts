/**
 * A comparison admits its inputs through the bounded package reader the parse
 * uses, so a package past one of its bounds is refused the way the parse
 * refuses it: fast, as a typed {@link CompareDocxParseError} that names the
 * bound, on either side and under either `onUnverified` setting.
 *
 * Every package here is a few kilobytes: a size lie is declared, not inflated,
 * and each bound is passed by the smallest margin that passes it.
 */

import { describe, expect, spyOn, test } from "bun:test";
import fc from "fast-check";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { withDeclaredSize } from "../docx/__tests__/archiveInflationFixtures";
import { compoundFileWithoutPackage } from "../docx/encryption/__tests__/compoundFiles";
import { parseDocx } from "../docx/parser";
import { DocxArchiveError } from "../docx/server/boundedArchive";
import { compareDocx } from "./compare";
import {
  type CompareDocxInputRefusal,
  CompareDocxParseError,
  compareDocxParseError,
} from "./types";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** Parts of the package the mutations aim at, each read on a different path. */
const PARTS = {
  document: "word/document.xml",
  styles: "word/styles.xml",
  footnotes: "word/footnotes.xml",
  documentRelationships: "word/_rels/document.xml.rels",
} as const;

type PartName = (typeof PARTS)[keyof typeof PARTS];

const SIDES = ["base", "target"] as const;
type Side = (typeof SIDES)[number];

const UNVERIFIED_MODES = ["refuse", "emit"] as const;

/** The parse's own bounds, passed by the smallest margin. */
const MAX_XML_DEPTH = 100;
const MAX_ENTRIES = 4096;
/** Below this many inflated bytes an entry is exempt from the ratio bound. */
const RATIO_GRACE_BYTES = 4 * 1024 * 1024;

/**
 * Wall clock a refusal or a completion of these few-kilobyte packages may
 * take. Generous for a loaded runner; an inflated bomb or an expanded entity
 * would take far longer.
 */
const TIME_BUDGET_MS = 15_000;

const paragraph = (text: string): string =>
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

type PackageParts = Record<string, string>;

const SENTINEL = "The parties agree to the terms below.";

const documentParts = (text: string): PackageParts => ({
  "[Content_Types].xml":
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="${MAIN_TYPE}.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${MAIN_TYPE}.styles+xml"/>` +
    `<Override PartName="/word/footnotes.xml" ContentType="${MAIN_TYPE}.footnotes+xml"/>` +
    `</Types>`,
  "_rels/.rels":
    `${XML_DECL}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
    `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`,
  [PARTS.document]:
    `${XML_DECL}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
    `<w:p><w:r><w:t>${text}</w:t></w:r>` +
    `<w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
    `</w:body></w:document>`,
  [PARTS.documentRelationships]:
    `${XML_DECL}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
    `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/>` +
    `</Relationships>`,
  [PARTS.styles]:
    `${XML_DECL}<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
    `<w:name w:val="Normal"/></w:style></w:styles>`,
  [PARTS.footnotes]:
    `${XML_DECL}<w:footnotes xmlns:w="${W}">` +
    `<w:footnote w:id="1">${paragraph("A note.")}</w:footnote></w:footnotes>`,
});

const packageOf = async (
  parts: PackageParts,
  compression: "deflate" | "store" = "deflate",
): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  for (const [path, xml] of Object.entries(parts)) zip.set(path, xml);
  return await zip.generate({ compression });
};

/** `xml` with `inner` placed just inside its root element. */
const insideRoot = (xml: string, inner: string): string => {
  const rootStart = /<[A-Za-z]/u.exec(xml)?.index ?? 0;
  const rootEnd = xml.indexOf(">", rootStart);
  return xml.slice(0, rootEnd + 1) + inner + xml.slice(rootEnd + 1);
};

/** `xml` with a document type declaration between its declaration and root. */
const withDoctype = (xml: string, doctype: string): string =>
  xml.replace(XML_DECL, `${XML_DECL}${doctype}`);

const DOCTYPE_FORMS = ["bare", "internal-entity", "external-entity"] as const;
type DoctypeForm = (typeof DOCTYPE_FORMS)[number];

const DOCTYPES = {
  bare: "<!DOCTYPE w:document>",
  "internal-entity":
    '<!DOCTYPE w:document [<!ENTITY a "aaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;">]>',
  "external-entity":
    '<!DOCTYPE w:document [<!ENTITY x SYSTEM "http://127.0.0.1:9/entity">]>',
} as const satisfies Record<DoctypeForm, string>;

const EXTERNAL_TARGETS = [
  "http://127.0.0.1:9/template.dotx",
  String.raw`\\127.0.0.1\share\sub.docx`,
  "file:///etc/hosts",
] as const;

type Mutation =
  | { type: "none" }
  | { type: "declared-size"; part: PartName; paddingBytes: number }
  | { type: "doctype"; part: PartName; form: DoctypeForm }
  | { type: "depth"; part: PartName; depth: number }
  | { type: "entries"; extra: number }
  | { type: "ratio"; part: PartName }
  | { type: "legacy-container" }
  | { type: "external-reference"; target: (typeof EXTERNAL_TARGETS)[number] }
  | { type: "repeated-note-relationships"; count: number; noteBytes: number }
  | { type: "unsafe-entry-path" }
  | { type: "large-unread-entry" }
  | { type: "truncated-end-record"; removedBytes: number };

/** Bytes in an end-of-central-directory record with no comment. */
const END_RECORD_BYTES = 22;

/** An entry name the unsafe one is patched over, byte for byte. */
const SAFE_ENTRY_NAME = "zzz/zz/a.xml";
const UNSAFE_ENTRY_NAME = "zzz/../a.xml";

/**
 * Past the per-entry read bound, within the package total. Declared, never
 * written: the entry holds a few bytes.
 */
const LARGE_UNREAD_ENTRY_BYTES = 130 * 1024 * 1024;

/**
 * Incompressible bytes that keep the package-wide compression ratio of a large
 * declared entry under its bound.
 */
const incompressibleBytes = (length: number): Uint8Array => {
  const bytes = new Uint8Array(length);
  let state = 0x9e_37_79_b9;
  for (let index = 0; index < length; index += 1) {
    state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;
    bytes[index] = state >>> 24;
  }
  return bytes;
};

/** One word of `length` letters that DEFLATE barely shrinks. */
const noteText = (length: number): string =>
  Array.from(incompressibleBytes(length), (byte) =>
    String.fromCharCode(97 + (byte % 26)),
  ).join("");

/** `source` with every occurrence of the ASCII name `from` spelled `to`. */
const withEntryRenamed = (
  source: Uint8Array,
  from: string,
  to: string,
): Uint8Array => {
  const bytes = source.slice();
  const fromBytes = new TextEncoder().encode(from);
  const toBytes = new TextEncoder().encode(to);
  for (let offset = 0; offset + fromBytes.length <= bytes.length; offset += 1) {
    if (fromBytes.every((byte, index) => bytes[offset + index] === byte)) {
      bytes.set(toBytes, offset);
    }
  }
  return bytes;
};

/** The bytes of a package carrying `mutation`, and nothing else unusual. */
const mutatedPackage = async (mutation: Mutation): Promise<ArrayBuffer> => {
  const parts = documentParts(SENTINEL);
  const bytes = await mutatedBytes(parts, mutation);
  return bytes.slice().buffer;
};

const mutatedBytes = async (
  parts: PackageParts,
  mutation: Mutation,
): Promise<Uint8Array> => {
  switch (mutation.type) {
    case "none":
      return await packageOf(parts);
    case "declared-size": {
      const xml = `${parts[mutation.part] ?? ""}${" ".repeat(mutation.paddingBytes)}`;
      return withDeclaredSize(
        await packageOf({ ...parts, [mutation.part]: xml }),
        mutation.part,
        64,
      );
    }
    case "doctype":
      return await packageOf({
        ...parts,
        [mutation.part]: withDoctype(
          parts[mutation.part] ?? "",
          DOCTYPES[mutation.form],
        ),
      });
    case "depth":
      return await packageOf({
        ...parts,
        [mutation.part]: insideRoot(
          parts[mutation.part] ?? "",
          "<w:x>".repeat(mutation.depth) + "</w:x>".repeat(mutation.depth),
        ),
      });
    case "entries": {
      const flooded = { ...parts };
      for (let index = 0; index < MAX_ENTRIES + mutation.extra; index += 1) {
        flooded[`customXml/item${String(index)}.xml`] = "<a/>";
      }
      return await packageOf(flooded, "store");
    }
    case "ratio":
      return await packageOf({
        ...parts,
        [mutation.part]: `${parts[mutation.part] ?? ""}${" ".repeat(RATIO_GRACE_BYTES + 1024)}`,
      });
    case "legacy-container":
      // A compound file that holds no encrypted package: a legacy .doc shape.
      return compoundFileWithoutPackage();
    case "external-reference":
      return await packageOf({
        ...parts,
        [PARTS.documentRelationships]: (
          parts[PARTS.documentRelationships] ?? ""
        ).replace(
          "</Relationships>",
          `<Relationship Id="rId9" Type="${R}/attachedTemplate" Target="${mutation.target}" TargetMode="External"/>` +
            `<Relationship Id="rId10" Type="${R}/hyperlink" Target="${mutation.target}" TargetMode="External"/>` +
            `<Relationship Id="rId11" Type="${R}/subDocument" Target="${mutation.target}" TargetMode="External"/>` +
            `</Relationships>`,
        ),
        [PARTS.document]: (parts[PARTS.document] ?? "").replace(
          "</w:body>",
          `<w:p><w:hyperlink r:id="rId10"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>` +
            `<w:subDoc r:id="rId11"/></w:body>`,
        ),
      });
    case "repeated-note-relationships":
      return await packageOf({
        ...parts,
        [PARTS.footnotes]: (parts[PARTS.footnotes] ?? "").replace(
          "</w:footnotes>",
          `<w:footnote w:id="2">${paragraph(noteText(mutation.noteBytes))}</w:footnote></w:footnotes>`,
        ),
        [PARTS.documentRelationships]: (
          parts[PARTS.documentRelationships] ?? ""
        ).replace(
          "</Relationships>",
          Array.from(
            { length: mutation.count },
            (_unused, index) =>
              `<Relationship Id="rIdNote${String(index)}" Type="${R}/footnotes" Target="footnotes.xml"/>`,
          ).join("") + "</Relationships>",
        ),
      });
    case "unsafe-entry-path":
      return withEntryRenamed(
        await packageOf({ ...parts, [SAFE_ENTRY_NAME]: "<a/>" }),
        SAFE_ENTRY_NAME,
        UNSAFE_ENTRY_NAME,
      );
    case "large-unread-entry": {
      const zip = new ZipArchive();
      for (const [path, xml] of Object.entries(parts)) zip.set(path, xml);
      zip.set("word/embeddings/object1.bin", new Uint8Array(64));
      zip.set("word/embeddings/object2.bin", incompressibleBytes(1024 * 1024));
      return withDeclaredSize(
        await zip.generate(),
        "word/embeddings/object1.bin",
        LARGE_UNREAD_ENTRY_BYTES,
      );
    }
    case "truncated-end-record": {
      const bytes = await packageOf(parts);
      return bytes.slice(0, bytes.byteLength - mutation.removedBytes);
    }
  }
};

const partArbitrary = fc.constantFrom(...Object.values(PARTS));

const mutationArbitrary: fc.Arbitrary<Mutation> = fc.oneof(
  fc.constant({ type: "none" } as const),
  fc.record({
    type: fc.constant("declared-size" as const),
    part: partArbitrary,
    paddingBytes: fc.integer({ min: 1024, max: 64 * 1024 }),
  }),
  fc.record({
    type: fc.constant("doctype" as const),
    part: partArbitrary,
    form: fc.constantFrom(...DOCTYPE_FORMS),
  }),
  fc.record({
    type: fc.constant("depth" as const),
    part: partArbitrary,
    depth: fc.integer({ min: MAX_XML_DEPTH + 1, max: 4 * MAX_XML_DEPTH }),
  }),
  fc.record({
    type: fc.constant("entries" as const),
    extra: fc.integer({ min: 1, max: 64 }),
  }),
  fc.record({ type: fc.constant("ratio" as const), part: partArbitrary }),
  fc.constant({ type: "legacy-container" } as const),
  fc.record({
    type: fc.constant("external-reference" as const),
    target: fc.constantFrom(...EXTERNAL_TARGETS),
  }),
  fc.record({
    type: fc.constant("repeated-note-relationships" as const),
    count: fc.integer({ min: 2, max: 64 }),
    noteBytes: fc.integer({ min: 1, max: 1024 }),
  }),
  fc.constant({ type: "unsafe-entry-path" } as const),
  fc.constant({ type: "large-unread-entry" } as const),
  fc.record({
    type: fc.constant("truncated-end-record" as const),
    removedBytes: fc.integer({ min: 1, max: END_RECORD_BYTES }),
  }),
);

const COMPARE_OPTIONS = {
  author: "Reviewer",
  timestamp: "2026-01-01T00:00:00.000Z",
} as const;

type CompareInputs = {
  hostile: ArrayBuffer;
  side: Side;
  onUnverified: (typeof UNVERIFIED_MODES)[number];
};

const compareWithControl = async ({
  hostile,
  side,
  onUnverified,
}: CompareInputs) => {
  const control = (await packageOf(documentParts("The parties agree."))).slice()
    .buffer;
  const [base, target] =
    side === "base" ? [hostile, control] : [control, hostile];
  return await compareDocx(base.slice(0), target.slice(0), {
    ...COMPARE_OPTIONS,
    onUnverified,
  });
};

/** How the parse treats a package: accepted, or refused with this refusal. */
const parseRefusal = async (
  bytes: ArrayBuffer,
): Promise<CompareDocxInputRefusal["type"] | "accepted"> => {
  const parsed = await parseDocx(bytes.slice(0)).then(
    () => undefined,
    (error: unknown) => error,
  );
  return parsed === undefined
    ? "accepted"
    : compareDocxParseError("base", parsed).refusal.type;
};

describe("comparison input admission", () => {
  const LIMIT_CASES = [
    {
      name: "a part that inflates past its declared size",
      mutation: {
        type: "declared-size",
        part: PARTS.document,
        paddingBytes: 16 * 1024,
      },
      limit: DocxArchiveError,
    },
    {
      name: "a part past the compression ratio",
      mutation: { type: "ratio", part: PARTS.footnotes },
      limit: DocxArchiveError,
    },
    {
      name: "more entries than a package may hold",
      mutation: { type: "entries", extra: 1 },
      limit: DocxArchiveError,
    },
    {
      name: "a document type declaration",
      mutation: { type: "doctype", part: PARTS.footnotes, form: "bare" },
      limit: XmlResourceLimitError,
    },
    {
      name: "entities that expand",
      mutation: {
        type: "doctype",
        part: PARTS.document,
        form: "internal-entity",
      },
      limit: XmlResourceLimitError,
    },
    {
      name: "nesting past the depth bound",
      mutation: {
        type: "depth",
        part: PARTS.document,
        depth: MAX_XML_DEPTH + 1,
      },
      limit: XmlResourceLimitError,
    },
  ] as const satisfies readonly {
    name: string;
    mutation: Mutation;
    limit: typeof DocxArchiveError | typeof XmlResourceLimitError;
  }[];

  for (const { name, mutation, limit } of LIMIT_CASES) {
    test(`refuses ${name}, naming the bound, on either side and in either mode`, async () => {
      const hostile = await mutatedPackage(mutation);
      for (const side of SIDES) {
        for (const onUnverified of UNVERIFIED_MODES) {
          // oxlint-disable-next-line no-await-in-loop -- one comparison at a time keeps the memory bound per case
          const compared = await compareWithControl({
            hostile,
            side,
            onUnverified,
          });
          expect(compared.isErr()).toBe(true);
          if (!compared.isErr()) continue;
          const { error } = compared;
          expect(error).toBeInstanceOf(CompareDocxParseError);
          if (!(error instanceof CompareDocxParseError)) continue;
          expect(error.side).toBe(side);
          expect(error.refusal.type).toBe("limit");
          if (error.refusal.type !== "limit") continue;
          expect(error.refusal.error).toBeInstanceOf(limit);
          expect(error.message).toBe(
            `The ${side} document could not be parsed: ${error.refusal.error.message}`,
          );
        }
      }
    });
  }

  test("refuses a compound file container as unreadable, naming why", async () => {
    const compared = await compareWithControl({
      hostile: await mutatedPackage({ type: "legacy-container" }),
      side: "target",
      onUnverified: "refuse",
    });
    expect(compared.isErr()).toBe(true);
    if (!compared.isErr()) return;
    expect(compared.error).toBeInstanceOf(CompareDocxParseError);
    expect(compared.error).toMatchObject({
      side: "target",
      refusal: { type: "unreadable" },
    });
    expect(compared.error.message).toMatch(
      /^The target document could not be parsed: .*legacy binary \.doc/u,
    );
  });

  test("reads an end record cut off after its entry counts, as the parse does", async () => {
    // Ten bytes keep the counts; the reader rebuilds the rest.
    const truncated = await mutatedPackage({
      type: "truncated-end-record",
      removedBytes: 10,
    });
    expect(await parseRefusal(truncated)).toBe("accepted");
    const compared = await compareWithControl({
      hostile: truncated,
      side: "base",
      onUnverified: "refuse",
    });
    if (compared.isErr()) {
      expect(compared.error).not.toBeInstanceOf(CompareDocxParseError);
    }
  });

  test("refuses a relationships part that inflates past its declared size as a bound, as the parse does", async () => {
    // The parse reads the main document's relationships before any other
    // part, to move parts to their standard paths.
    const hostile = await mutatedPackage({
      type: "declared-size",
      part: PARTS.documentRelationships,
      paddingBytes: 1024,
    });
    expect(await parseRefusal(hostile)).toBe("limit");
    const compared = await compareWithControl({
      hostile,
      side: "base",
      onUnverified: "refuse",
    });
    expect(compared.isErr()).toBe(true);
    if (!compared.isErr()) return;
    expect(compared.error).toMatchObject({
      side: "base",
      refusal: { type: "limit" },
    });
  });

  test("refuses an entry path outside the package as unreadable, as the parse does", async () => {
    const hostile = await mutatedPackage({ type: "unsafe-entry-path" });
    expect(await parseRefusal(hostile)).toBe("unreadable");
    const compared = await compareWithControl({
      hostile,
      side: "base",
      onUnverified: "refuse",
    });
    expect(compared.isErr()).toBe(true);
    if (!compared.isErr()) return;
    expect(compared.error).toMatchObject({
      side: "base",
      refusal: { type: "unreadable" },
    });
  });

  /** A megabyte note parsed and compared on a loaded runner. */
  const ADMITTED_CASE_TIMEOUT_MS = 60_000;

  const ADMITTED_CASES = [
    {
      // Charged once per relationship, the note would pass the package total
      // many times over; the part itself is well within it.
      name: "many relationships naming one large notes part",
      mutation: {
        type: "repeated-note-relationships",
        count: 256,
        noteBytes: 1024 * 1024 + 64 * 1024,
      },
    },
    {
      name: "an unread entry past the per-read bound and within the total",
      mutation: { type: "large-unread-entry" },
    },
  ] as const satisfies readonly { name: string; mutation: Mutation }[];

  for (const { name, mutation } of ADMITTED_CASES) {
    test(
      `admits ${name}, as the parse does`,
      async () => {
        const admitted = await mutatedPackage(mutation);
        expect(await parseRefusal(admitted)).toBe("accepted");
        const compared = await compareWithControl({
          hostile: admitted,
          side: "target",
          onUnverified: "emit",
        });
        if (compared.isErr()) {
          expect(compared.error).not.toBeInstanceOf(CompareDocxParseError);
        }
      },
      ADMITTED_CASE_TIMEOUT_MS,
    );
  }

  test(
    "refuses what the parse refuses, admits what it admits, within a budget and without the network",
    async () => {
      const fetchSpy = spyOn(globalThis, "fetch").mockRejectedValue(
        new Error("A comparison input reached the network."),
      );
      try {
        await assertAdmissionAgreement(fetchSpy);
      } finally {
        fetchSpy.mockRestore();
      }
    },
    propertyTestTimeout(240_000),
  );
});

const assertAdmissionAgreement = async (
  fetchSpy: ReturnType<typeof spyOn>,
): Promise<void> => {
  await assertProperty(
    fc.asyncProperty(
      mutationArbitrary,
      fc.constantFrom(...SIDES),
      fc.constantFrom(...UNVERIFIED_MODES),
      async (mutation, side, onUnverified) => {
        const hostile = await mutatedPackage(mutation);
        const started = performance.now();
        const compared = await compareWithControl({
          hostile,
          side,
          onUnverified,
        });
        expect(performance.now() - started).toBeLessThan(TIME_BUDGET_MS);
        expect(fetchSpy).not.toHaveBeenCalled();

        const parsed = await parseRefusal(hostile);
        if (parsed === "accepted") {
          // Admitted: whatever the comparison concludes, it is not a
          // refusal of the package, and a redline it returns reads back.
          if (compared.isErr()) {
            expect(compared.error).not.toBeInstanceOf(CompareDocxParseError);
            return;
          }
          await expect(
            parseDocx(compared.value.buffer.slice(0)),
          ).resolves.toBeDefined();
          return;
        }
        expect(compared.isErr()).toBe(true);
        if (!compared.isErr()) return;
        expect(compared.error).toBeInstanceOf(CompareDocxParseError);
        expect(compared.error).toMatchObject({
          side,
          refusal: { type: parsed },
        });
      },
    ),
    {
      numRuns: 40,
      id: "refuses what the parse refuses, admits what it admits, within a budget and without the network",
    },
  );
};
