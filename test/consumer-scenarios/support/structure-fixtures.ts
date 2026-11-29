/**
 * Hand-written WordprocessingML packages shaped the way desktop editors write them,
 * for the structure oracle: the story XML is stated verbatim, so a test
 * controls every element a transform must keep.
 */

import { ZipArchive } from "@stll/docx-core/zip";

export const W_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ROOT_NS = `xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;

const STYLES_XML =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${ROOT_NS}>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>' +
  '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
  "</w:styles>";

export const escapeXml = (value: string): string =>
  value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");

export type WordPackage = {
  /** The children of `w:body`, without the final `w:sectPr`. */
  body: string;
  /** The `w:footnote` elements past the two separators. */
  footnotes?: string;
};

const footnotesXml = (notes: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${ROOT_NS}>` +
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  `${notes}</w:footnotes>`;

export const documentXml = (body: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ROOT_NS}><w:body>${body}` +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>';

export const wordPackage = async ({
  body,
  footnotes,
}: WordPackage): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  const notes = footnotes !== undefined;
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      (notes
        ? '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        : "") +
      "</Types>",
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
      (notes
        ? `<Relationship Id="rId2" Type="${REL}/footnotes" Target="footnotes.xml"/>`
        : "") +
      "</Relationships>",
  );
  zip.set("word/styles.xml", STYLES_XML);
  zip.set("word/document.xml", documentXml(body));
  if (notes) zip.set("word/footnotes.xml", footnotesXml(footnotes));
  return await zip.generate({ compression: "store" });
};

// -------------------------------------------------------- editor shapes ----

const REVISION = 'w:author="Reviewer" w:date="2026-01-05T10:00:00Z"';
let nextId = 100;
/** A fresh revision or bookmark id; ids are unique per package. */
export const freshId = (): number => {
  nextId += 1;
  return nextId;
};

export const run = (text: string, properties = ""): string =>
  `<w:r>${properties === "" ? "" : `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
export const deletedRun = (text: string, properties = ""): string =>
  `<w:del w:id="${freshId()}" ${REVISION}><w:r>${properties === "" ? "" : `<w:rPr>${properties}</w:rPr>`}<w:delText xml:space="preserve">${escapeXml(text)}</w:delText></w:r></w:del>`;
export const insertedRun = (text: string, properties = ""): string =>
  `<w:ins w:id="${freshId()}" ${REVISION}>${run(text, properties)}</w:ins>`;
/** A run whose bold an editor recorded as a formatting change. */
export const reformattedRun = (text: string): string =>
  `<w:r><w:rPr><w:b/><w:rPrChange w:id="${freshId()}" ${REVISION}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;

export type ParagraphShape = {
  content: string;
  /** Paragraph properties an editor recorded as changed (`w:pPrChange`). */
  reformatted?: boolean;
  /** The paragraph mark itself is tracked. */
  mark?: "inserted" | "deleted";
  style?: string;
};

export const paragraph = ({
  content,
  reformatted,
  mark,
  style,
}: ParagraphShape): string => {
  const markXml =
    mark === undefined
      ? ""
      : `<w:rPr><w:${mark === "inserted" ? "ins" : "del"} w:id="${freshId()}" ${REVISION}/></w:rPr>`;
  const styleXml = style === undefined ? "" : `<w:pStyle w:val="${style}"/>`;
  const changeXml =
    reformatted === true
      ? `<w:jc w:val="both"/><w:pPrChange w:id="${freshId()}" ${REVISION}><w:pPr>${styleXml}</w:pPr></w:pPrChange>`
      : "";
  const pPr = styleXml + changeXml + markXml;
  return `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${content}</w:p>`;
};

export type CellShape = {
  paragraphs: string[];
  span?: number;
  merge?: "restart" | "continue";
};

const MERGE_XML = {
  restart: '<w:vMerge w:val="restart"/>',
  continue: "<w:vMerge/>",
} as const;

export const cell = ({ paragraphs, span, merge }: CellShape): string => {
  const properties =
    `<w:tcW w:w="${2400 * (span ?? 1)}" w:type="dxa"/>` +
    (span !== undefined && span > 1 ? `<w:gridSpan w:val="${span}"/>` : "") +
    (merge === undefined ? "" : MERGE_XML[merge]);
  return `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraphs.join("")}</w:tc>`;
};

export type RowShape = {
  cells: string[];
  tracked?: "inserted" | "deleted";
  /** Row-level markup between the cells, as an editor may write a bookmark end. */
  between?: string;
};

export const row = ({ cells, tracked, between }: RowShape): string => {
  const mark =
    tracked === undefined
      ? ""
      : `<w:${tracked === "inserted" ? "ins" : "del"} w:id="${freshId()}" ${REVISION}/>`;
  return `<w:tr><w:trPr><w:cantSplit/>${mark}</w:trPr>${cells.join(between ?? "")}</w:tr>`;
};

export const table = (rows: string[], columns = 2): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0"/></w:tblPr>' +
  `<w:tblGrid>${'<w:gridCol w:w="2400"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>`;

export const bookmarkStart = (name: string, id: number): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
export const bookmarkEnd = (id: number): string =>
  `<w:bookmarkEnd w:id="${id}"/>`;
export const footnoteReference = (id: number): string =>
  `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
export const footnote = (id: number, text: string): string =>
  `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`;

export const textParagraph = (text: string, style?: string): string =>
  paragraph(
    style === undefined
      ? { content: run(text) }
      : { content: run(text), style },
  );
