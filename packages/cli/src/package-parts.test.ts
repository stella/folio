import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";
import { encodeUtf16LE } from "@stll/utf8-boundaries";

import { buildDocx, CONTRACT_PARAGRAPHS } from "./__tests__/fixtures";
import { FOLIO_CLI_ERROR_CODES } from "./errors";
import { checkWordprocessingPackage } from "./main-document-part";
import { openOoxmlPackage } from "./ooxml-package";
import {
  checkPackageIntegrity,
  diffPackages,
  nextRevisionIdSeed,
} from "./package-parts";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const rewrite = async (
  bytes: Uint8Array,
  edit: (zip: ZipArchive) => void,
): Promise<Uint8Array<ArrayBuffer>> => {
  const zip = await ZipArchive.read(bytes);
  edit(zip);
  return await zip.generate({ compression: "store" });
};

const documentXml = (body: string, prefix = "w"): string =>
  `<?xml version="1.0" encoding="UTF-8"?><${prefix}:document xmlns:${prefix}="${W_NS}" ` +
  `xmlns:rel="${R_NS}"><${prefix}:body>${body}</${prefix}:body></${prefix}:document>`;

describe("diffPackages", () => {
  test("reports added, modified, and removed parts by content", async () => {
    const before = await buildDocx(CONTRACT_PARAGRAPHS);
    const after = await rewrite(before, (zip) => {
      zip.set("word/document.xml", documentXml("<w:p/>"));
      zip.set("word/comments.xml", "<comments/>");
      zip.delete("word/styles.xml");
    });
    const recompressed = await rewrite(before, () => undefined);

    expect((await diffPackages(before, after)).unwrap()).toEqual([
      { part: "word/comments.xml", change: "added" },
      { part: "word/document.xml", change: "modified" },
      { part: "word/styles.xml", change: "removed" },
    ]);
    expect((await diffPackages(before, recompressed)).unwrap()).toEqual([]);
  });

  test("returns an integrity failure for a part that does not inflate", async () => {
    const payload = "folio-corrupt-part-payload";
    const before = await rewrite(await buildDocx([]), (zip) => {
      zip.set("word/media/image1.bin", payload);
    });
    // A stored part whose bytes no longer match its checksum.
    const corrupt = before.slice();
    const at = Buffer.from(corrupt).indexOf(payload);
    expect(at).toBeGreaterThan(0);
    corrupt[at] = (corrupt[at] ?? 0) ^ 0xff;

    const diffed = await diffPackages(before, corrupt);
    expect(diffed.isErr()).toBe(true);
    if (!diffed.isErr()) return;
    expect(diffed.error.code).toBe(FOLIO_CLI_ERROR_CODES.integrityFailed);
    expect(diffed.error.message).toContain("word/media/image1.bin");
  });
});

describe("nextRevisionIdSeed", () => {
  test("sits above every WordprocessingML id, whatever the prefix", async () => {
    const bytes = await rewrite(await buildDocx([]), (zip) => {
      zip.set(
        "word/document.xml",
        documentXml(
          '<x:p><x:ins x:id="41"/><x:bookmarkStart x:id="7"/></x:p>',
          "x",
        ),
      );
      zip.set(
        "word/other.xml",
        '<root xmlns:w="urn:not-wordprocessingml"><w:ins w:id="900"/></root>',
      );
    });

    expect((await nextRevisionIdSeed(bytes)).unwrap()).toBe(42);
  });
});

describe("checkPackageIntegrity", () => {
  const changed = [{ part: "word/document.xml", change: "modified" } as const];

  test("accepts a well-formed package", async () => {
    const bytes = await buildDocx(CONTRACT_PARAGRAPHS);

    expect((await checkPackageIntegrity(bytes, changed)).isOk()).toBe(true);
  });

  test.each(["<x:p/>", '<w:p x:id="1"/>'])(
    "reports an integrity failure for unbound namespace prefixes in %s",
    async (body) => {
      const base = await buildDocx(CONTRACT_PARAGRAPHS);
      const bytes = await rewrite(base, (zip) => {
        zip.set("word/document.xml", documentXml(body));
      });
      const result = await checkPackageIntegrity(bytes, changed);
      expect(result.isErr() && result.error).toMatchObject({
        code: "integrity_failed",
        message:
          "The saved package failed validation: word/document.xml is not well-formed XML.",
      });
    },
  );

  test("refuses malformed XML, dangling references, and missing targets", async () => {
    const base = await buildDocx(CONTRACT_PARAGRAPHS);
    const malformed = await rewrite(base, (zip) => {
      zip.set("word/document.xml", "<w:document><w:body>");
    });
    const dangling = await rewrite(base, (zip) => {
      zip.set(
        "word/document.xml",
        documentXml('<w:p><w:hyperlink rel:id="rId99"/></w:p>'),
      );
    });
    const missingTarget = await rewrite(base, (zip) => {
      zip.delete("word/styles.xml");
    });

    for (const [bytes, parts] of [
      [malformed, changed],
      [dangling, changed],
      [
        missingTarget,
        [{ part: "word/_rels/document.xml.rels", change: "modified" } as const],
      ],
    ] as const) {
      const result = await checkPackageIntegrity(bytes, parts);
      expect(result.isErr() && result.error.code).toBe("integrity_failed");
    }
  });
});

test("a package whose XML parts are in UTF-16 passes every check", async () => {
  const source = await buildDocx(CONTRACT_PARAGRAPHS);
  const zip = await ZipArchive.read(source);
  for (const entry of zip.entries())
    if (/\.(?:xml|rels)$/u.test(entry.path))
      // oxlint-disable-next-line no-await-in-loop -- the archive is edited in place
      zip.set(entry.path, encodeUtf16LE(`\uFEFF${await entry.text()}`));
  const encoded = await zip.generate();
  const changed = (await diffPackages(source, encoded)).unwrap();
  expect(changed.map(({ part }) => part)).toContain("word/document.xml");

  expect((await checkWordprocessingPackage("a.docx", encoded)).isOk()).toBe(
    true,
  );
  expect((await checkPackageIntegrity(encoded, changed)).isOk()).toBe(true);
  expect((await openOoxmlPackage(encoded)).isOk()).toBe(true);
});
