import { beforeAll, describe, expect, test } from "bun:test";

import { buildTemplate, readPart } from "./fixtures";
import {
  applyFor,
  buildSourceWith,
  codeOf,
  issuesOf,
  unwrap,
} from "./planning";

const cell = (text: string, width: string, span = ""): string =>
  `<w:tc><w:tcPr>${width}${span}</w:tcPr><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;

/** Two columns of 3000 and 1000, a row whose cell spans both, and a cell
 *  whose width is a share. */
const TABLE = `<w:p><w:r><w:t>Before.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="autofit"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell("Item", '<w:tcW w:w="3000" w:type="dxa"/>')}${cell("State", '<w:tcW w:w="20" w:type="pct"/>')}</w:tr><w:tr>${cell("Both", '<w:tcW w:w="4000" w:type="dxa"/>', '<w:gridSpan w:val="2"/>')}</w:tr></w:tbl><w:p><w:r><w:t>After.</w:t></w:r></w:p>`;

let template: Uint8Array;
let source: Uint8Array;

beforeAll(async () => {
  template = await buildTemplate();
  source = await buildSourceWith({ body: TABLE });
});

const documentWith = async (width: number | undefined) => {
  const result = await applyFor({
    source,
    template,
    items: (blocks) =>
      blocks.map(({ id, hash }) => ({
        kind: "source" as const,
        blockId: id,
        hash,
        ...(id.startsWith("t") && width !== undefined ? { width } : {}),
      })),
  });
  return result;
};

describe("a table the plan gives a width", () => {
  test("has its columns and cells scaled to it, at a fixed layout", async () => {
    const result = await documentWith(8000);
    expect(issuesOf(result)).toEqual([]);
    const document =
      (await readPart(unwrap(result).docx, "word/document.xml")) ?? "";
    expect(document).toContain(
      '<w:tblW w:w="8000" w:type="dxa"/><w:tblLayout w:type="fixed"/>',
    );
    expect(document).toContain(
      '<w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="2000"/></w:tblGrid>',
    );
    expect(document).toContain('<w:tcW w:w="6000" w:type="dxa"/>');
    // A share stays a share; a spanning cell keeps its span.
    expect(document).toContain('<w:tcW w:w="20" w:type="pct"/>');
    expect(document).toContain(
      '<w:tcW w:w="8000" w:type="dxa"/><w:gridSpan w:val="2"/>',
    );
  });

  test("keeps the source's widths without one", async () => {
    const document =
      (await readPart(
        unwrap(await documentWith(undefined)).docx,
        "word/document.xml",
      )) ?? "";
    expect(document).toContain(
      '<w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="autofit"/>',
    );
    expect(document).toContain('<w:gridCol w:w="3000"/>');
  });

  test("refuses a width that is no length", async () => {
    expect(codeOf(await documentWith(0))).toBe("plan-invalid");
  });
});
