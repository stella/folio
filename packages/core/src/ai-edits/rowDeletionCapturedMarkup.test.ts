/**
 * A suggested row deletion saves every word of the row as deleted text,
 * whatever markup folio keeps as it was read stands beside them. The saved
 * document opens again; accepting and rejecting what was saved give the
 * document without the row and the document as it was.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { createDocx } from "../docx/rezip";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const START = '<w:proofErr w:type="spellStart"/>';
const END = '<w:proofErr w:type="spellEnd"/>';

const STRUCK = {
  "a marked word": `${START}${run("Cell")}${END}`,
  "a word marked amid others": `${run("One ")}${START}${run("two")}${END}${run(" three")}`,
  "editing bounds": `<w:permStart w:id="1" w:edGrp="everyone"/>${run("Cell")}<w:permEnd w:id="1"/>`,
  "a page break mark": `<w:r><w:lastRenderedPageBreak/><w:t>Cell</w:t></w:r>`,
  "a marked bookmark": `<w:bookmarkStart w:id="2" w:name="here"/>${START}${run("Cell")}${END}<w:bookmarkEnd w:id="2"/>`,
  "a transparent wrapper": `<w:smartTag w:uri="urn:example" w:element="place">${START}${run("Cell")}${END}</w:smartTag>`,
  "a content control": `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${START}${run("Cell")}${END}</w:sdtContent></w:sdt>`,
  "a link": `<w:hyperlink w:anchor="here">${START}${run("Cell")}${END}</w:hyperlink>`,
  "a phonetic guide": `<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>guide</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby></w:r>`,
  "a bookmarked field": `<w:fldSimple w:instr=" AUTHOR "><w:bookmarkStart w:id="3" w:name="field"/>${run("Cell")}<w:bookmarkEnd w:id="3"/></w:fldSimple>`,
  "a marked word before a field": `${START}${run("Cell")}${END}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
  "a field holding data": `<w:fldSimple w:instr=" AUTHOR "><w:fldData>AA==</w:fldData>${run("Cell")}</w:fldSimple>`,
} as const;
/** A record cannot take these fields apart, so the deletion is refused and nothing changes. */
const REFUSED = {
  "a wrapper in a field": `<w:fldSimple w:instr=" AUTHOR "><w:sdt><w:sdtContent>${run("Cell")}</w:sdtContent></w:sdt></w:fldSimple>`,
  "a field in a field": `<w:fldSimple w:instr=" AUTHOR "><w:fldSimple w:instr=" TITLE ">${run("Cell")}</w:fldSimple></w:fldSimple>`,
} as const;

const TABLE_CELL = '<w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>';
const cell = (paraId: string, content: string) =>
  `<w:tc>${TABLE_CELL}<w:p w14:paraId="${paraId}">${content}</w:p></w:tc>`;
const open = async (content: string) => {
  const body = `<w:p w14:paraId="10000009">${run("Before")}</w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("10000001", content)}${cell("10000002", run("Plain"))}</w:tr><w:tr>${cell("10000003", run("Next"))}${cell("10000004", run("Row"))}</w:tr></w:tbl><w:p w14:paraId="1000000A">${run("After")}</w:p>`;
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${body}</w:body></w:document>`,
  );
  return (await zip.generate()).slice().buffer;
};
const review = (bytes: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(bytes, { session: "canonical" });
const texts = (reviewer: FolioDocxReviewer) =>
  reviewer.getContent().map(({ text }) => text);
type Mode = "direct" | "tracked-changes";
const deletion = (reviewer: FolioDocxReviewer, mode: Mode) =>
  reviewer.applyDocumentOperations(
    {
      version: 1,
      mode,
      operations: [{ id: "row", type: "deleteTableRow", blockId: "10000001" }],
    },
    { undefinedReferences: "refuse" },
  );
const deleteRow = (reviewer: FolioDocxReviewer, mode: Mode) => {
  expect(deletion(reviewer, mode).applied).toHaveLength(1);
};
const bodyXml = async (bytes: ArrayBuffer): Promise<string> => {
  const entry = (await ZipArchive.read(bytes)).entry("word/document.xml");
  if (!entry) throw new Error("The document has a body.");
  return entry.text();
};
const firstRow = (xml: string): string =>
  /<w:tr[ >].*?<\/w:tr>/su.exec(xml)?.at(0) ?? "";
/** What accepting or rejecting everything saves. */
const settled = async (bytes: ArrayBuffer, decision: "accept" | "reject") => {
  const reviewer = await review(bytes);
  if (decision === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  expect(reviewer.getChanges()).toEqual([]);
  return reviewer.toBuffer();
};
const check = async (content: string) => {
  const source = await open(content);
  const untouched = await review(source);
  const direct = await review(source);
  deleteRow(direct, "direct");
  const reviewer = await review(source);
  deleteRow(reviewer, "tracked-changes");
  const saved = await reviewer.toBuffer();
  const rejected = await settled(saved, "reject");
  expect(texts(await review(rejected))).toEqual(texts(untouched));
  // Nothing of the deletion stays in the file.
  expect(await bodyXml(rejected)).not.toMatch(/<w:del(?:Text|InstrText)?[ >]/u);
  expect(texts(await review(await settled(saved, "accept")))).toEqual(
    texts(direct),
  );
  return firstRow(await bodyXml(saved));
};

describe("a saved suggested row deletion", () => {
  test.each(Object.entries(STRUCK))(
    "strikes every word beside %s",
    async (_name, content) => {
      const row = await check(content);
      expect(row).toContain("<w:delText");
      expect(row).not.toMatch(/<w:t[ >]/u);
      expect(row).not.toMatch(/<w:instrText[ >]/u);
    },
  );

  test.each(Object.entries(REFUSED))(
    "is refused for %s, and the document still saves",
    async (_name, content) => {
      const source = await open(content);
      const reviewer = await review(source);
      const before = texts(reviewer);
      const result = deletion(reviewer, "tracked-changes");
      expect(result.applied).toEqual([]);
      expect(result.skipped.map(({ id }) => id)).toEqual(["row"]);
      expect(texts(await review(await reviewer.toBuffer()))).toEqual(before);
    },
  );
});
