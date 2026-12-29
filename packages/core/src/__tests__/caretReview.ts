import { buildRawPackage, SECTION } from "./documentShapes";

const info = (id: number) =>
  `w:id="${id}" w:author="${id === 25 ? "Guest" : "Reviewer"}" w:date="2025-01-02T03:04:05Z"`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const inserted = (text: string) => `<w:ins ${info(25)}>${text}</w:ins>`;
export const mergeTable = (split = false, id = 10) =>
  '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  [0, 1, 2]
    .map((n) => {
      const current = n ? "<w:vMerge/>" : '<w:vMerge w:val="restart"/>';
      const marker = `<w:cellMerge ${info(id + n)} w:${split ? "vMergeOrig" : "vMerge"}="${n ? "cont" : "rest"}"/>`;
      const word = n ? "Coral" : "Amber";
      return `<w:tr><w:tc><w:tcPr>${split ? "" : current}${marker}</w:tcPr><w:p>${n === 1 && id === 10 ? inserted(run("Blue")) : run(word)}</w:p></w:tc><w:tc><w:p>${run("Other")}</w:p></w:tc></w:tr>`;
    })
    .join("") +
  "</w:tbl>";
export const reviewBody = async (xml: string) =>
  (
    await buildRawPackage({
      styles: null,
      body: xml + "<w:p>" + run("End") + "</w:p>" + SECTION(),
    })
  ).slice().buffer;
export const words = [
  { xml: inserted(run("Blue")), left: [] },
  {
    xml: inserted(
      run("Kept") +
        `<w:del ${info(26)}><w:r><w:delText>Blue</w:delText></w:r></w:del>`,
    ),
    left: [25],
  },
  {
    xml: inserted(
      `<w:r><w:rPr><w:b/><w:rPrChange ${info(27)}><w:rPr/></w:rPrChange></w:rPr><w:t>Blue</w:t></w:r>`,
    ),
    left: [25],
  },
];
