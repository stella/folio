import { describe, expect, test } from "bun:test";

import { twipsToPixels } from "../../utils/units";
import type { TableBlock, TableCell, TableRow } from "../types";
import { measureTableBlock } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";

const cell = (id: number, width: number): TableCell => ({
  id,
  blocks: [],
  preferredWidth: { type: "dxa", value: width },
});

const first = cell(1, 1440);
const second = cell(2, 5760);
const row: TableRow = { id: 1, cells: [first, second] };

const measure = (options: Partial<TableBlock>) =>
  measureTableBlock(
    {
      kind: "table",
      id: "tbl-1",
      layout: "fixed",
      width: 7200,
      widthType: "dxa",
      columnWidths: [1440, 1440].map(twipsToPixels),
      rows: [row],
      ...options,
    },
    twipsToPixels(9360),
    NO_FIELD_VALUES,
  );

describe("fixed table column widths", () => {
  test("uses consistent first-row widths for both layout and cell measurement", () => {
    const table = measure({});
    const expected = [1440, 5760].map(twipsToPixels);
    expect(table.columnWidths).toEqual(expected);
    expect(table.rows.at(0)?.cells.map((c) => c.width)).toEqual(expected);
    expect(table.totalWidth).toBeCloseTo(twipsToPixels(7200));
  });

  test("absorbs one twip of rounding without changing the table width", () => {
    const table = measure({ rows: [{ id: 1, cells: [first, cell(2, 5761)] }] });
    expect(table.columnWidths[0]).toBeCloseTo(
      twipsToPixels(1440) * (7200 / 7201),
      6,
    );
    expect(table.totalWidth).toBeCloseTo(twipsToPixels(7200), 6);
  });

  test("preserves unequal grid proportions within a merged cell", () => {
    const table = measure({
      columnWidths: [480, 960, 1440].map(twipsToPixels),
      rows: [
        { id: 1, cells: [{ ...cell(1, 2880), colSpan: 2 }, cell(2, 4320)] },
        { id: 2, cells: [cell(3, 960), cell(4, 1920), cell(5, 4320)] },
      ],
    });
    const expected = [960, 1920, 4320].map(twipsToPixels);
    expect(table.columnWidths).toEqual(expected);
    expect(table.rows.at(1)?.cells.map((c) => c.width)).toEqual(expected);
    expect(table.rows.at(0)?.cells.at(0)?.width).toBeCloseTo(
      twipsToPixels(2880),
    );
  });

  const fallbackCases = {
    autofit: { layout: "autofit" },
    hidden: { rows: [{ ...row, hidden: true }] },
    leading: { rows: [{ ...row, gridBefore: 1 }] },
    trailing: { rows: [{ ...row, gridAfter: 1 }] },
    sparse: { rows: [{ id: 1, cells: [cell(1, 7200)] }] },
    missing: { rows: [{ id: 1, cells: [first, { id: 2, blocks: [] }] }] },
    inconsistent: { rows: [{ id: 1, cells: [first, cell(2, 5762)] }] },
    zero: { rows: [{ id: 1, cells: [cell(1, 0), cell(2, 7200)] }] },
    percentage: {
      rows: [
        {
          id: 1,
          cells: [
            first,
            { ...second, preferredWidth: { type: "pct", value: 4000 } },
          ],
        },
      ],
    },
  } satisfies Record<string, Partial<TableBlock>>;

  for (const [name, options] of Object.entries(fallbackCases)) {
    test(`keeps proportional grid scaling for ${name}`, () => {
      expect(measure(options).columnWidths).toEqual(
        [3600, 3600].map(twipsToPixels),
      );
    });
  }
});
