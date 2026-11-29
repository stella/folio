import { beforeAll, describe, expect, test } from "bun:test";

import { buildTemplate, readPart } from "./fixtures";
import { applyFor, buildSourceWith, issuesOf, unwrap } from "./planning";

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;

const table = (width: string): string =>
  `<w:p><w:r><w:t>Before.</w:t></w:r></w:p><w:tbl><w:tblPr>${width}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Item")}${cell("State")}</w:tr></w:tbl><w:p><w:r><w:t>After.</w:t></w:r></w:p>`;

let template: Uint8Array;

beforeAll(async () => {
  template = await buildTemplate();
});

const widthOf = async (width: string): Promise<string | undefined> => {
  const result = await applyFor({
    source: await buildSourceWith({ body: table(width) }),
    template,
  });
  expect(issuesOf(result)).toEqual([]);
  const document =
    (await readPart(unwrap(result).docx, "word/document.xml")) ?? "";
  return /<w:tblW [^>]*\/>/u.exec(document)?.[0];
};

describe("a source table's preferred width", () => {
  test("is no wider than the text", async () => {
    expect(await widthOf('<w:tblW w:w="5780" w:type="pct"/>')).toBe(
      '<w:tblW w:w="5000" w:type="pct"/>',
    );
  });

  test("stays as the source states it otherwise", async () => {
    for (const width of [
      '<w:tblW w:w="4000" w:type="pct"/>',
      '<w:tblW w:w="9000" w:type="dxa"/>',
      '<w:tblW w:w="0" w:type="auto"/>',
    ]) {
      expect(await widthOf(width)).toBe(width);
    }
  });
});
