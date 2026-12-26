/**
 * Every table reader counts a cell's span as the operation layer does: a
 * span of 0 or none covers one column (MS-OI29500 §2.1.130).
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { gridColumnsInRows, gridSpanInColumns } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Table, TableCell } from "../types/document";
import { getCellAt, getColumnCount } from "./tableOperations";

setDefaultTimeout(propertyTestTimeout(30_000));

const SPANS = [undefined, 0, 1, 2, 3] as const;
type Span = (typeof SPANS)[number];

const cellOf = (gridSpan: Span): TableCell => ({
  type: "tableCell",
  content: [],
  ...(gridSpan === undefined ? {} : { formatting: { gridSpan } }),
});

const tableOf = (rows: readonly Span[][]): Table => ({
  type: "table",
  rows: rows.map((spans) => ({ type: "tableRow", cells: spans.map(cellOf) })),
});

test.each([
  [undefined, 1],
  [0, 1],
  [1, 1],
  [2, 2],
] as const)("a span of %p occupies %i columns", (span, expected) =>
  expect(gridSpanInColumns(span)).toBe(expected),
);

const expectedWidth = (span: number | undefined) =>
  span === undefined || span === 0 ? 1 : span;

test("table readers count each cell's span as the grid does", async () => {
  await assertProperty(
    fc.property(
      fc.array(
        fc.array(fc.constantFrom(...SPANS), { minLength: 1, maxLength: 4 }),
        {
          minLength: 1,
          maxLength: 3,
        },
      ),
      (rows) => {
        const table = tableOf(rows);
        let widest = 0;
        for (const [rowIndex, row] of table.rows.entries()) {
          const covered = row.cells.flatMap((cell) =>
            Array.from(
              { length: expectedWidth(cell.formatting?.gridSpan) },
              () => cell,
            ),
          );
          widest = Math.max(widest, covered.length);
          const located = covered.map((_, column) =>
            getCellAt(table, rowIndex, column),
          );
          expect(located).toEqual(covered);
        }
        expect(getColumnCount(table)).toBe(widest);
        expect(gridColumnsInRows(table.rows)).toBe(widest);
      },
    ),
    {
      id: "table readers count a zero cell span as one column",
      numRuns: 50,
      examples: [[[[0, 2]]], [[[undefined], [0]]]],
    },
  );
});
