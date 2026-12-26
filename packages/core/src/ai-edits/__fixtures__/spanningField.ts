/** A field that opens in one paragraph and reaches its result in a later one. */
import { readDocxZip } from "@stll/docx-core/zip";

import { createEmptyDocx } from "../../docx/rezip";

const MAIN = "word/document.xml";
export const text = (value: string) =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
export const mark = (type: "begin" | "separate" | "end") =>
  `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
export const CODE = `<w:r><w:instrText xml:space="preserve"> IF 1 = 1 "yes" </w:instrText></w:r>`;
export const paragraph = (id: string, content: string) =>
  `<w:p w14:paraId="${id}">${content}</w:p>`;

export const FIRST = "10000001";
export const CODE_ONLY = "10000002";
export const LAST = "10000003";
export const AFTER = "10000004";

/** Text, then a field over three paragraphs whose result is "yes". */
export const SPANNING =
  paragraph(FIRST, text("Before") + mark("begin") + CODE) +
  paragraph(CODE_ONLY, CODE) +
  paragraph(
    LAST,
    CODE + mark("separate") + text("yes") + mark("end") + text(" after"),
  ) +
  paragraph(AFTER, text("Last"));

export const packageOf = async (body: string): Promise<ArrayBuffer> => {
  const zip = await readDocxZip(await createEmptyDocx());
  const main = await zip.entry(MAIN)?.text();
  if (main === undefined) throw new Error("The empty package has no main part");
  zip.set(
    MAIN,
    main
      .replace(/<w:body>.*?(?=<w:sectPr|<\/w:body>)/su, `<w:body>${body}`)
      .replace(
        /<w:document(?![^>]*xmlns:w14)/u,
        `<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`,
      ),
  );
  return (await zip.generate({ compression: "store" })).buffer;
};
