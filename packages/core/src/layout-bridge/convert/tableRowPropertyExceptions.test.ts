import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { parseDocx } from "../../docx/parser";
import { createEmptyDocx } from "../../docx/rezip";
import { resolveTableInlineOffset } from "../../layout-engine/measure/tableInlinePlacement";
import type { TableBlock } from "../../layout-engine/types";
import { fromProseDoc } from "../../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import type { Document } from "../../types/document";
import { twipsToPixels } from "./flowConversionShared";
import { toFlowBlocks } from "./toFlowBlocks";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const side = (name: string, twips: number) =>
  `<w:${name} w:w="${twips}" w:type="dxa"/>`;
const border = (name: string, value: string, size = 4) =>
  `<w:${name} w:val="${value}" w:sz="${size}" w:space="0" w:color="000000"/>`;
const allBorders = (value: string, size = 4) =>
  ["top", "left", "bottom", "right", "insideH", "insideV"]
    .map((name) => border(name, value, size))
    .join("");

const cell = (text: string, properties = "") =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>` +
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (exceptions: string | undefined, ...cells: string[]) =>
  `<w:tr>${exceptions === undefined ? "" : `<w:tblPrEx>${exceptions}</w:tblPrEx>`}` +
  `${cells.join("")}</w:tr>`;

/**
 * A table with 200-twip side margins and single borders, whose rows restate
 * some of those properties in `w:tblPrEx`.
 */
const TABLE_XML =
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>' +
  `<w:tblBorders>${allBorders("single")}</w:tblBorders>` +
  `<w:tblCellMar>${side("top", 0)}${side("left", 200)}${side("bottom", 0)}${side("right", 200)}</w:tblCellMar>` +
  '</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  // 0: no exceptions.
  row(undefined, cell("A"), cell("B")) +
  // 1: the leading margin restated as zero, and the row centred.
  row(
    `<w:jc w:val="center"/><w:tblCellMar>${side("left", 0)}</w:tblCellMar>`,
    cell("C"),
    cell("D"),
  ) +
  // 2: a row-level w:tblInd (no effect on placement); a cell's own trailing
  // margin over the row's leading one.
  row(
    `<w:tblInd w:w="720" w:type="dxa"/><w:tblCellMar>${side("left", 0)}</w:tblCellMar>`,
    cell("E", `<w:tcMar>${side("right", 50)}</w:tcMar>`),
    cell("F"),
  ) +
  // 3: the row's inside horizontal edges restated thick; the others kept.
  row(
    `<w:tblBorders>${border("insideH", "single", 24)}</w:tblBorders>`,
    cell("G"),
    cell("H"),
  ) +
  // 4: the row's own w:trPr/w:jc over its w:tblPrEx/w:jc.
  '<w:tr><w:tblPrEx><w:jc w:val="center"/></w:tblPrEx><w:trPr><w:jc w:val="right"/></w:trPr>' +
  cell("I") +
  cell("J") +
  "</w:tr>" +
  "</w:tbl>";

const parsedFixture = async (xml = TABLE_XML): Promise<Document> => {
  const archive = await ZipArchive.read(await createEmptyDocx());
  archive.set(
    "word/document.xml",
    `<w:document xmlns:w="${W_NS}"><w:body>${xml}<w:p/><w:sectPr/></w:body></w:document>`,
  );
  const { buffer } = await archive.generate({ compression: "store" });
  return parseDocx(buffer, { preloadFonts: false });
};

const tableBlock = (document: Document): TableBlock => {
  const block = toFlowBlocks(toProseDoc(document)).find(
    (candidate) => candidate.kind === "table",
  );
  if (block?.kind !== "table") return panic("Expected a table block");
  return block;
};

const padding = (block: TableBlock, rowIndex: number, cellIndex: number) =>
  block.rows[rowIndex]?.cells[cellIndex]?.padding;

describe("row table property exceptions (w:tblPrEx)", () => {
  test("a row's w:tblCellMar replaces the table's margins side by side", async () => {
    const block = tableBlock(await parsedFixture());

    expect(padding(block, 0, 0)).toMatchObject({
      left: twipsToPixels(200),
      right: twipsToPixels(200),
    });
    expect(padding(block, 1, 0)).toMatchObject({
      left: 0,
      right: twipsToPixels(200),
    });
    expect(padding(block, 1, 1)).toMatchObject({
      left: 0,
      right: twipsToPixels(200),
    });
  });

  test("a cell's w:tcMar sits over the row's exception margins", async () => {
    const block = tableBlock(await parsedFixture());

    expect(padding(block, 2, 0)).toMatchObject({
      left: 0,
      right: twipsToPixels(50),
    });
    expect(padding(block, 2, 1)).toMatchObject({
      left: 0,
      right: twipsToPixels(200),
    });
  });

  test("a row's w:jc places that row, under the row's own w:trPr/w:jc", async () => {
    const block = tableBlock(await parsedFixture());
    const offset = (rowIndex: number) =>
      resolveTableInlineOffset({
        table: block,
        rowJustification: block.rows[rowIndex]?.justification,
        frameWidth: 600,
        tableWidth: 300,
      });

    expect(block.rows[0]?.justification).toBeUndefined();
    expect(offset(0)).toBe(0);
    expect(block.rows[1]?.justification).toBe("center");
    expect(offset(1)).toBe(150);
    expect(block.rows[2]?.justification).toBeUndefined();
    expect(offset(2)).toBe(0);
    expect(block.rows[4]?.justification).toBe("right");
  });

  test("a row's w:tblBorders replace the table's edges it states, side by side", async () => {
    const block = tableBlock(await parsedFixture());
    const width = (
      rowIndex: number,
      cellIndex: number,
      edge: "top" | "bottom" | "left" | "right",
    ) => block.rows[rowIndex]?.cells[cellIndex]?.borders?.[edge]?.width ?? 0;

    for (const cellIndex of [0, 1]) {
      expect(width(3, cellIndex, "top")).toBeGreaterThan(
        width(2, cellIndex, "top"),
      );
      expect(width(3, cellIndex, "bottom")).toBeGreaterThan(
        width(2, cellIndex, "bottom"),
      );
    }
    expect(width(3, 0, "left")).toBe(width(0, 0, "left"));
    expect(width(3, 0, "left")).toBeGreaterThan(0);
    expect(width(3, 1, "right")).toBe(width(0, 1, "right"));
    expect(width(3, 0, "right")).toBe(width(0, 0, "right"));
  });

  test("the resolved exceptions save as the row's, not as cell formatting", async () => {
    const source = await parsedFixture();
    const saved = fromProseDoc(toProseDoc(source), source, {
      stylesheetSource: { type: "package" },
    });
    const table = saved.package.document.content.at(0);
    if (table?.type !== "table") return panic("The table did not save.");

    for (const [rowIndex, savedRow] of table.rows.entries()) {
      for (const [cellIndex, savedCell] of savedRow.cells.entries()) {
        const authored =
          rowIndex === 2 && cellIndex === 0
            ? { right: { value: 50, type: "dxa" as const } }
            : undefined;
        expect(savedCell.formatting?.margins).toEqual(authored);
        expect(savedCell.formatting?.borders).toBeUndefined();
      }
    }
    expect(table.rows[1]?.tablePropertyExceptions?.justification).toBe(
      "center",
    );
  });
});

test("vertical margins resolve across physical rows before merged cells collapse", async () => {
  const local = `<w:tcMar>${side("top", 0)}${side("bottom", 0)}${side("left", 60)}</w:tcMar>`;
  const continuation = '<w:vMerge w:val="continue"/>';
  const neighbor = cell("B", local);
  const exceptions = `<w:tblCellMar>${side("top", 300)}</w:tblCellMar>`;
  const xml =
    `<w:tbl><w:tblPr><w:tblCellMar>${side("top", 120)}${side("bottom", 240)}${side("left", 360)}</w:tblCellMar></w:tblPr>` +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    row(undefined, cell("A", '<w:vMerge w:val="restart"/>'), neighbor) +
    row(exceptions, cell("", continuation), neighbor) +
    row(exceptions, cell("", continuation + local), neighbor) +
    row(
      undefined,
      cell("", continuation + `<w:tcMar>${side("bottom", 0)}</w:tcMar>`),
      neighbor,
    ) +
    row(undefined, cell("C", local), neighbor) +
    "</w:tbl>";
  const block = tableBlock(await parsedFixture(xml));
  expect(padding(block, 0, 1)).toMatchObject({ top: 8, bottom: 16, left: 4 });
  expect(padding(block, 1, 0)).toMatchObject({ top: 20, bottom: 16, left: 4 });
  expect(padding(block, 2, 0)).toMatchObject({ top: 0, bottom: 0, left: 4 });
  expect(padding(block, 3, 0)).toMatchObject({ top: 8, bottom: 0, left: 4 });
  expect(padding(block, 4, 0)).toMatchObject({ top: 0, bottom: 0, left: 4 });
});

test("a row states whether the merged first cell it continues keeps with next", async () => {
  const kept = "<w:pPr><w:keepNext/></w:pPr>";
  const member = (merge: string, properties: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr><w:p>${properties}</w:p></w:tc>`;
  const restart = '<w:vMerge w:val="restart"/>';
  const xml =
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    row(undefined, member(restart, kept), cell("A")) +
    row(undefined, member("<w:vMerge/>", ""), member("", kept)) +
    row(undefined, member("<w:vMerge/>", kept), cell("B")) +
    row(undefined, cell("C"), member(restart, kept)) +
    row(undefined, cell("D"), member("<w:vMerge/>", kept)) +
    "</w:tbl>";
  expect(
    tableBlock(await parsedFixture(xml)).rows.map(
      ({ continuedFirstCell }) => continuedFirstCell?.keepNext,
    ),
  ).toEqual([undefined, false, true, undefined, undefined]);
});

test("a merge beside a grid offset leaves the row its own first cell", async () => {
  const kept = "<w:pPr><w:keepNext/></w:pPr>";
  const member = (merge: string, properties = "") =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr><w:p>${properties}</w:p></w:tc>`;
  const restart = '<w:vMerge w:val="restart"/>';
  const offsetRow = (...cells: string[]) =>
    `<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${cells.join("")}</w:tr>`;
  const ties = async (...gridRows: string[]) =>
    tableBlock(
      await parsedFixture(
        `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${gridRows.join("")}</w:tbl>`,
      ),
    ).rows.map(({ continuedFirstCell }) => continuedFirstCell);

  expect(
    await ties(
      offsetRow(member(restart)),
      row(undefined, member("", kept), member("<w:vMerge/>")),
    ),
  ).toEqual([undefined, undefined]);
  expect(
    await ties(
      row(undefined, member(""), member(restart), member("")),
      offsetRow(member("<w:vMerge/>", kept), member("")),
    ),
  ).toEqual([undefined, { keepNext: true }]);
});

type GridCell = {
  span: number;
  keepNext: boolean;
  /** Whether it takes up a merge that stands at its columns, or starts one. */
  merge: "none" | "join" | "start";
};
type GridRow = { before: number; cells: GridCell[] };

const GRID_COLUMNS = 12;
const gridRow: fc.Arbitrary<GridRow> = fc.record({
  before: fc.nat(2),
  cells: fc.array(
    fc.record({
      span: fc.constantFrom(1, 1, 2),
      keepNext: fc.boolean(),
      merge: fc.constantFrom("none", "join", "join", "start"),
    }),
    { minLength: 1, maxLength: 3 },
  ),
});

const gridCell = (
  span: number,
  merge: GridCell["merge"] = "none",
  keepNext = false,
): GridCell => ({ span, merge, keepNext });
// A merge whose second row spans another width than its first, then a row
// that starts one column in, where a second merge goes on.
const MERGE_WIDENED_BELOW: GridRow[] = [
  { before: 0, cells: [gridCell(1, "start"), gridCell(1), gridCell(2)] },
  {
    before: 0,
    cells: [gridCell(2, "join"), gridCell(1, "start"), gridCell(1)],
  },
  {
    before: 1,
    cells: [gridCell(1, "none", true), gridCell(1, "join"), gridCell(1)],
  },
];
const MERGE_NARROWED_BELOW: GridRow[] = [
  { before: 0, cells: [gridCell(2, "start"), gridCell(2)] },
  {
    before: 0,
    cells: [gridCell(1, "join"), gridCell(1, "start"), gridCell(2)],
  },
  { before: 1, cells: [gridCell(1, "join", true), gridCell(2)] },
];

test(
  "a row is tied by the first cell its markup holds, wherever merges stand",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(gridRow, { minLength: 2, maxLength: 5 }),
        async (gridRows) => {
          let above = new Set<number>();
          const expected: boolean[] = [];
          const markup = gridRows.map(({ before, cells }) => {
            const merged = new Set<number>();
            let column = before;
            const content = cells.map(({ span, keepNext, merge }) => {
              // The rows of one merge may state different spans.
              const continued = merge === "join" && above.has(column);
              if (merge !== "none") merged.add(column);
              column += span;
              const vMerge = {
                none: "",
                start: '<w:vMerge w:val="restart"/>',
                join: `<w:vMerge w:val="${continued ? "continue" : "restart"}"/>`,
              }[merge];
              return (
                `<w:tc><w:tcPr><w:tcW w:w="${span * 1000}" w:type="dxa"/>` +
                `<w:gridSpan w:val="${span}"/>${vMerge}</w:tcPr><w:p>` +
                `${keepNext ? "<w:pPr><w:keepNext/></w:pPr>" : ""}${continued ? "" : "<w:r><w:t>x</w:t></w:r>"}</w:p></w:tc>`
              );
            });
            above = merged;
            expected.push(cells.at(0)?.keepNext === true);
            const after = GRID_COLUMNS - column;
            return `<w:tr><w:trPr><w:gridBefore w:val="${before}"/><w:gridAfter w:val="${after}"/></w:trPr>${content.join("")}</w:tr>`;
          });
          const xml =
            `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(GRID_COLUMNS)}</w:tblGrid>` +
            `${markup.join("")}</w:tbl>`;
          expect(
            tableBlock(await parsedFixture(xml)).rows.map(
              ({ cells, continuedFirstCell }) => {
                const opening = cells.at(0)?.blocks.at(0);
                return continuedFirstCell
                  ? continuedFirstCell.keepNext
                  : opening?.kind === "paragraph" &&
                      opening.attrs?.keepNext === true;
              },
            ),
          ).toEqual(expected);
        },
      ),
      {
        id: "tables.first-cell-tie-by-grid-column",
        numRuns: 150,
        examples: [[MERGE_WIDENED_BELOW], [MERGE_NARROWED_BELOW]],
      },
    );
  },
  propertyTestTimeout(30_000),
);
