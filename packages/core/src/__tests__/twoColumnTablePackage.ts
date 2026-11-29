/**
 * Hand-written WordprocessingML packages for tests about tables: a body of
 * raw `w:body` children, a footnote part, and readers that report a saved
 * package's tables as text grids.
 */

import { ZipArchive } from "@stll/docx-core/zip";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml";
const PKG_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

export const run = (text: string, bold = false): string =>
  `<w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;

export const cellXml = (inner: string, width = 4000): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

export const FOOTNOTE_REFERENCE =
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';

/** A two-column table of the given rows, each row the XML of its cells. */
export const twoColumnTable = (rows: readonly string[]): string =>
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  rows.join("") +
  "</w:tbl>";

/** A package whose body holds `body` (raw `w:body` children) and one footnote. */
export const buildTablePackage = async (body: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>` +
      `<Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/>` +
      "</Types>",
  );
  zip.set(
    "_rels/.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>` +
      "</Relationships>",
  );
  zip.set(
    "word/_rels/document.xml.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
      "</Relationships>",
  );
  zip.set(
    "word/styles.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:styles xmlns:w="${W_NS}">` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style>' +
      "</w:styles>",
  );
  zip.set(
    "word/footnotes.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:footnotes xmlns:w="${W_NS}">` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(" A note.")}</w:p></w:footnote>` +
      "</w:footnotes>",
  );
  zip.set(
    "word/document.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:w14="${W14_NS}"><w:body>` +
      body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>',
  );
  const bytes = await zip.generate({ compression: "store" });
  return bytes.slice().buffer;
};

export const documentXmlOf = async (buffer: ArrayBuffer): Promise<string> => {
  const entry = (await ZipArchive.read(buffer)).entry("word/document.xml");
  if (!entry) throw new Error("expected word/document.xml");
  return entry.text();
};

// `<w:tbl>` may carry namespace declarations, so the tag is matched with
// attributes allowed.
const TABLE = /<w:tbl[ >][\s\S]*?<\/w:tbl>/g;
const ROW = /<w:tr[ >][\s\S]*?<\/w:tr>/g;
const CELL = /<w:tc[ >][\s\S]*?<\/w:tc>/g;
const PARAGRAPH = /<w:p(?: [^>]*)?\/>|<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/g;
const TEXT = /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g;

const paragraphText = (paragraph: string): string =>
  [...paragraph.matchAll(TEXT)].map(([, text]) => text).join("");

/**
 * Every top-level table of a package without nested tables, as rows of
 * cells, each cell its paragraphs' text joined by a line break.
 */
export const tableGrids = (xml: string): string[][][] =>
  (xml.match(TABLE) ?? []).map((table) =>
    (table.match(ROW) ?? []).map((row) =>
      (row.match(CELL) ?? []).map((cell) =>
        (cell.match(PARAGRAPH) ?? []).map(paragraphText).join("\n"),
      ),
    ),
  );

/** The text of every body paragraph outside a table, in order. */
export const bodyParagraphTexts = (xml: string): string[] =>
  (xml.replace(TABLE, "").match(PARAGRAPH) ?? []).map(paragraphText);
