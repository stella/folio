import { expect, test } from "bun:test";

import { parseStreamingXmlWithSourceRanges } from "@stll/docx-core/xml";

import {
  cellsVisiblyEndInParagraphs,
  storyParagraphSlots,
} from "./ensureParaIds";
import { getChildElements } from "./xmlParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** Ways a cell's content can end, as a source may spell them. */
const CELL_ENDINGS = [
  "<w:p><w:r><w:t>Clause</w:t></w:r></w:p>",
  "<w:p/>",
  "<w:p></w:p>\n  ",
  '<w:p></w:p><w:bookmarkEnd w:id="1"/>',
  "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
  "<w:p/><w:tbl><w:tr><w:tc><w:p></w:p></w:tc></w:tr></w:tbl>",
  "<w:sdt><w:sdtContent><w:p></w:p></w:sdtContent></w:sdt>",
  "<w:customXml><w:p></w:p></w:customXml>",
  '<w:tcPr><w:tcW w:w="10"/></w:tcPr>',
  "<w:p></w:p><!-- </w:p> -->",
  '<w:p xmlns:w="urn:other"></w:p>',
  '<x:p xmlns:x="urn:other"></x:p>',
  '<w:p></w:p><w:tbl><w:tr><w:tc w:a="/>"/></w:tr></w:tbl>',
  '<w:p w:rsidR="00000001" w:rsidRPr="a>b"/>  ',
  '<w:p xmlns:w="urn:other"/>',
  "<w:pPr/>",
  '<w:tbl w:data="&lt;w:p />"/>',
  '<w:tbl w:data="<w:p />"/>',
  "<!-- <w:p /> -->",
  "<![CDATA[<w:p />]]>",
  "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>",
];

const CELLS = [
  ...CELL_ENDINGS.map((content) => `<w:tc>${content}</w:tc>`),
  "<w:tc/>",
  '<w:tc w:x="a>b"/>',
];

const part = (cells: readonly string[]) =>
  `<w:document xmlns:w="${W}"><w:body><w:tbl><w:tr>${cells.join("")}</w:tr></w:tbl></w:body></w:document>`;

const impliesCellParagraph = (xml: string): boolean => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") throw new Error("fixture must parse");
  const root = getChildElements(parsed.value).at(0);
  if (root === undefined) throw new Error("fixture must have a root");
  return storyParagraphSlots(root).some(
    ({ type }) => type === "impliedCellParagraph",
  );
};

test("a cell under a non-ASCII prefix is checked like any other", () => {
  for (const cell of [
    "<é:tc/>",
    "<é:tc><é:tbl><é:tr><é:tc><é:p/></é:tc></é:tr></é:tbl></é:tc>",
  ]) {
    const xml = `<w:document xmlns:w="${W}" xmlns:é="${W}"><w:body><w:tbl><w:tr><w:tc><w:p/></w:tc>${cell}</w:tr></w:tbl></w:body></w:document>`;
    expect(impliesCellParagraph(xml), xml).toBe(true);
    expect(cellsVisiblyEndInParagraphs(xml), xml).toBe(false);
  }
});

test("a part the check passes implies no cell paragraph", () => {
  let passed = 0;
  for (const first of CELLS)
    for (const second of CELLS) {
      const xml = part([first, second]);
      if (!cellsVisiblyEndInParagraphs(xml)) continue;
      passed += 1;
      expect(impliesCellParagraph(xml), xml).toBe(false);
    }
  expect(passed).toBeGreaterThan(0);
});

test("cells ending in their paragraphs skip the parse", () => {
  const plain = CELLS.filter((_, index) => index === 0 || index === 2);
  expect(cellsVisiblyEndInParagraphs(part(plain))).toBe(true);
});

test("self-closing paragraphs under the cell prefix need no tree", () => {
  for (const uri of [W, "http://purl.oclc.org/ooxml/wordprocessingml/main"]) {
    for (const prefix of ["w:", "é:", ""]) {
      const xml = part([
        "<w:tc><w:p/></w:tc>",
        '<w:tc><w:p w:rsidR="00112233" />  </w:tc>',
      ])
        .replace("xmlns:w", prefix ? "xmlns:" + prefix.slice(0, -1) : "xmlns")
        .replaceAll("w:", prefix)
        .replace(W, uri);
      expect(impliesCellParagraph(xml), xml).toBe(false);
      expect(cellsVisiblyEndInParagraphs(xml), xml).toBe(true);
    }
  }
});
