import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  SECTION,
  WORD_STYLES,
} from "./__tests__/documentShapes";
import { FolioDocxReviewer } from "./ai-edits/headless";
import { docxBlockPages, docxBlockPagesVersion } from "./docx-block-pages";
import { DEFAULT_FIELD_CLOCK } from "./fields/fieldClock";
import { getMeasureProvider } from "./layout-engine/measure/measureProvider";

const options = { fonts: { read: () => null }, clock: DEFAULT_FIELD_CLOCK };
const paragraph = (id: string, text: string, properties = "") =>
  `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="${id}"><w:pPr>${properties}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

test("physical pages include table cells and both ends of a long paragraph", async () => {
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      paragraph("10000001", "Introduction") +
      paragraph("10000002", "Terms", "<w:pageBreakBefore/>") +
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000003", "Inside a cell") +
      "</w:tc></w:tr></w:tbl>" +
      paragraph(
        "10000004",
        "A paragraph that crosses several pages. ".repeat(600),
      ) +
      SECTION('<w:pgNumType w:start="9"/>'),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.engineVersion).toBe(docxBlockPagesVersion);
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000001": { first: 1, last: 1 },
    "10000002": { first: 2, last: 2 },
    "10000003": { first: 2, last: 2 },
    "10000004": { first: 2, last: result.pageCount },
  });
  expect(result.substitutions.length).toBeGreaterThan(0);
});

test("overlapping calls restore the caller's provider, including a rejected package", async () => {
  const prior = getMeasureProvider();
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body: paragraph("10000005", "Body") + SECTION(),
  });
  const [bad, good] = await Promise.all([
    docxBlockPages(new Uint8Array(), options),
    docxBlockPages(input, options),
  ]);
  expect(bad.isErr()).toBe(true);
  expect(good.unwrap().pageByBlockId["10000005"]).toEqual({
    first: 1,
    last: 1,
  });
  expect(getMeasureProvider()).toBe(prior);
});

test("paragraphs without IDs match reviewer citations across blank lines", async () => {
  const fixture = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      "<w:p><w:r><w:t>Opening</w:t></w:r></w:p><w:p/>" +
      "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>" +
      SECTION(),
  });
  const archive = await ZipArchive.read(fixture);
  const part = "word/document.xml";
  const xml = await archive.entry(part)?.text();
  if (!xml) throw new Error("Missing document");
  const original = xml.replace(/\s+\w+:paraId="[^"]*"/gu, "");
  expect(original).not.toContain("paraId=");
  archive.set(part, original);
  const input = await archive.generate();
  const result = (await docxBlockPages(input, options)).unwrap();
  const reviewer = await FolioDocxReviewer.fromBuffer(input.slice().buffer, {
    author: "Reader",
  });
  const blocks = reviewer.getContent().filter((block) => block.text);
  expect(
    blocks.map((block) => [block.text, result.pageByBlockId[block.id]]),
  ).toEqual([
    ["Opening", { first: 1, last: 1 }],
    ["Closing", { first: 2, last: 2 }],
  ]);
});

test("a split table cell reports only the pages that show each paragraph", async () => {
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>';
  const input = await buildRawPackage({
    parts: [
      {
        path: "word/numbering.xml",
        relationshipId: "rIdList",
        relationshipType: "numbering",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        body: '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="5"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num></w:numbering>',
      },
    ],
    styles: WORD_STYLES,
    body:
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000006", "First line", numbered) +
      paragraph("10000007", "Middle of a long cell. ".repeat(1200)) +
      paragraph("10000008", "Last line", numbered) +
      "</w:tc></w:tr></w:tbl>" +
      SECTION(),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000006": { first: 1, last: 1 },
    "10000007": { first: 1, last: result.pageCount },
    "10000008": { first: result.pageCount, last: result.pageCount },
  });
});
