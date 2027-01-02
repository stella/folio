import { ZipArchive } from "@stll/docx-core/zip";

import { createEmptyDocx } from "../../packages/core/src/docx/rezip";
import { generateDocxFixture } from "./validatedDocxFixture";

/** Small documents under review: changes and comments in every story. */

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STAMP = 'w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';
const TWIPS_PER_PX = 15;

let revision = 0;
export const text = (value: string, properties = "") =>
  `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${value}</w:t></w:r>`;
export const changed = (
  value: string,
  { before = "old", after = "new" } = {},
) => {
  revision += 2;
  return `${text(`${value} `)}<w:del w:id="${revision}" ${STAMP}><w:r><w:delText xml:space="preserve">${before} </w:delText></w:r></w:del><w:ins w:id="${revision + 1}" ${STAMP}>${text(after)}</w:ins>`;
};
/** A passage with the document's one comment, see `DocumentOptions.comment`. */
export const commented = (value: string) =>
  `<w:commentRangeStart w:id="0"/>${text(value)}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`;
export const paragraph = (content: string, properties = "") =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
export const table = (rows: readonly string[][], rowProperties = "") => {
  const width = Math.floor(6000 / (rows[0]?.length ?? 1));
  const grid = (rows[0] ?? [])
    .map(() => `<w:gridCol w:w="${width}"/>`)
    .join("");
  const body = rows
    .map(
      (cells, index) =>
        `<w:tr>${index === 0 ? rowProperties : ""}${cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join("")}</w:tr>`,
    )
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
};
export const reference = (kind: "footnote" | "endnote") =>
  `<w:r><w:${kind}Reference w:id="1"/></w:r>`;
const notes = (kind: "footnote" | "endnote", content: string) =>
  `<w:${kind}s xmlns:w="${W}"><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}><w:${kind} w:id="1">${paragraph(content)}</w:${kind}></w:${kind}s>`;

type Story = "header" | "footer" | "footnotes" | "endnotes";

export type DocumentOptions = {
  body: string;
  marginPx?: number;
  columns?: number;
  /** A header, a footer with a table, a footnote and an endnote. */
  stories?: boolean;
  /** What a story holds, where it is not one short changed paragraph. */
  contents?: Partial<Record<Story, string>>;
  /** What the one comment says. */
  comment?: string;
};

const storyParts = (
  contents: Partial<Record<Story, string>>,
): Record<Story, string> => ({
  header: `<w:hdr xmlns:w="${W}">${paragraph(contents.header ?? changed("header"))}</w:hdr>`,
  footer: `<w:ftr xmlns:w="${W}">${table([[paragraph(text("plain")), paragraph(contents.footer ?? changed("footer cell"))]]).replace("</w:tblPr>", '<w:jc w:val="center"/></w:tblPr>')}${paragraph(contents.footer ?? changed("footer"))}</w:ftr>`,
  footnotes: notes("footnote", contents.footnotes ?? changed("footnote")),
  endnotes: notes("endnote", contents.endnotes ?? changed("endnote")),
});

export const packageBytes = async ({
  body,
  marginPx = 96,
  columns = 1,
  stories = false,
  contents = {},
  comment,
}: DocumentOptions) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const side = marginPx * TWIPS_PER_PX;
  const references = stories
    ? '<w:headerReference w:type="default" r:id="rIdheader"/><w:footerReference w:type="default" r:id="rIdfooter"/>'
    : "";
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${references}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:num="${columns}" w:space="708"/></w:sectPr></w:body></w:document>`,
  );
  const parts: [string, string][] = stories
    ? Object.entries(storyParts(contents))
    : [];
  if (comment !== undefined)
    parts.push([
      "comments",
      `<w:comments xmlns:w="${W}"><w:comment w:id="0" ${STAMP} w:initials="R">${paragraph(text(comment))}</w:comment></w:comments>`,
    ]);
  for (const [name, xml] of parts) zip.set(`word/${name}.xml`, xml);
  const add = async (path: string, entries: string, end: string) => {
    const part = (await zip.entry(path)?.text()) ?? "";
    zip.set(
      path,
      part.replace(end, () => `${entries}${end}`),
    );
  };
  await add(
    "[Content_Types].xml",
    parts
      .map(
        ([name]) =>
          `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`,
      )
      .join(""),
    "</Types>",
  );
  await add(
    "word/_rels/document.xml.rels",
    parts
      .map(
        ([name]) =>
          `<Relationship Id="rId${name}" Type="${R}/${name}" Target="${name}.xml"/>`,
      )
      .join(""),
    "</Relationships>",
  );
  return [...(await generateDocxFixture(zip, "reviewed-document"))];
};
