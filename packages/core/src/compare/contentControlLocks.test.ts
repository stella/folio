/**
 * A comparison reports how two documents differ, inside a locked content
 * control too: its session admits every change as a comparison, which the
 * locks do not hold. Every other session still edits under them.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { compareDocx } from "./compare";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const OPTIONS = {
  author: "Lock reviewer",
  timestamp: "2026-12-07T12:00:00.000Z",
} as const;

const createDocx = async (bodyXml: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document xmlns:w="${W}"><w:body>${bodyXml}` +
      `<w:p><w:r><w:t>After</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const LOCKS = ["sdtLocked", "contentLocked", "sdtContentLocked"] as const;

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const properties = (lock: (typeof LOCKS)[number]) =>
  `<w:sdtPr><w:alias w:val="Guarded"/><w:id w:val="7"/>` +
  `<w:lock w:val="${lock}"/></w:sdtPr>`;

const control = (lock: (typeof LOCKS)[number], text: string) =>
  `<w:sdt>${properties(lock)}<w:sdtContent>${paragraph(text)}` +
  `</w:sdtContent></w:sdt>`;

const inlineControl = (lock: (typeof LOCKS)[number], text: string) =>
  `<w:p><w:r><w:t xml:space="preserve">Lead </w:t></w:r><w:sdt>${properties(lock)}` +
  `<w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

describe.each(LOCKS)("a control locked %s", (lock) => {
  test.each([
    {
      change: "edited",
      base: control(lock, "Locked text"),
      target: control(lock, "Opened text"),
    },
    {
      change: "removed",
      base: inlineControl(lock, "Locked text"),
      target: paragraph("Lead Opened text"),
    },
  ])("is compared when $change", async ({ base: baseXml, target }) => {
    const base = await createDocx(baseXml);
    const result = await compareDocx(base, await createDocx(target), OPTIONS);
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
    expect(result.value.changes.length).toBeGreaterThan(0);

    // A reviewer opening the redline edits under the locks again: accepting
    // holds the content changes a content lock forbids.
    const opened = await FolioDocxReviewer.fromBuffer(result.value.buffer);
    opened.acceptAll();
    expect(opened.getChanges().length > 0).toBe(lock !== "sdtLocked");
  });
});
