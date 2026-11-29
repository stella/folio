import { beforeAll, describe, expect, test } from "bun:test";

import { buildTemplate, readPart } from "./fixtures";
import { applyFor, buildSourceWith, issuesOf, unwrap } from "./planning";

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;

/** A two-row table in a style of the source, or in none. */
const table = (styleId: string | null): string =>
  `<w:p><w:r><w:t>Before.</w:t></w:r></w:p><w:tbl><w:tblPr>${styleId === null ? "" : `<w:tblStyle w:val="${styleId}"/>`}<w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Item")}${cell("State")}</w:tr><w:tr>${cell("Delivery")}${cell("Open")}</w:tr></w:tbl><w:p><w:r><w:t>After.</w:t></w:r></w:p>`;

/** A grid style based on one that sets the cell margins, with a header
 *  row; and one that shows nothing. Fonts and sizes are the source's. */
const SOURCE_STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="table" w:default="1" w:styleId="PlainTable"><w:name w:val="Plain table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
  '<w:style w:type="table" w:styleId="SourceGrid"><w:name w:val="Source grid"/><w:basedOn w:val="PlainTable"/><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="16"/></w:rPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:themeColor="text1" w:color="000000"/></w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9" w:themeFill="background1"/></w:tcPr></w:tblStylePr></w:style>' +
  '<w:style w:type="table" w:styleId="ShowsNothing"><w:name w:val="Shows nothing"/><w:basedOn w:val="PlainTable"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>' +
  '<w:style w:type="table" w:styleId="Mriezka"><w:name w:val="House Table"/><w:tblPr><w:tblBorders><w:top w:val="double" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>';

let template: Uint8Array;
let templateStyles: string;

beforeAll(async () => {
  template = await buildTemplate();
  templateStyles = (await readPart(template, "word/styles.xml")) ?? "";
});

const applied = async (styleId: string | null) => {
  const result = await applyFor({
    source: await buildSourceWith({
      body: table(styleId),
      styles: SOURCE_STYLES,
    }),
    template,
  });
  expect(issuesOf(result)).toEqual([]);
  const { docx } = unwrap(result);
  return {
    styles: (await readPart(docx, "word/styles.xml")) ?? "",
    document: (await readPart(docx, "word/document.xml")) ?? "",
  };
};

describe("a source table the plan gives no table style", () => {
  test("keeps the look its own style gives it, without its fonts", async () => {
    const { styles, document } = await applied("SourceGrid");
    expect(document).toContain('<w:tblStyle w:val="SourceGrid"/>');
    expect(styles).toContain(
      '<w:style w:type="table" w:styleId="SourceGrid"><w:name w:val="Source grid"/><w:uiPriority w:val="59"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/></w:tcPr></w:tblStylePr></w:style>',
    );
    expect(styles).not.toContain("Courier New");
    expect(styles).not.toContain('w:styleId="PlainTable"');
  });

  test("takes the template's style of the same name", async () => {
    const { styles, document } = await applied("Mriezka");
    expect(document).toContain('<w:tblStyle w:val="HouseTable"/>');
    expect(styles).toBe(templateStyles);
  });

  test("is written without a style where its own shows nothing", async () => {
    for (const styleId of ["ShowsNothing", null]) {
      const { styles, document } = await applied(styleId);
      expect(document).not.toContain("<w:tblStyle");
      expect(styles).toBe(templateStyles);
    }
  });
});
