import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  getTableFromDocument,
  TableSelectionManager,
} from "../managers/TableSelectionManager";
import type { Table, TableCell, TableRow } from "../types/document";
import { createEmptyDocument } from "./createDocument";
import {
  addColumn,
  addRow,
  createTableContext,
  deleteColumn,
  deleteRow,
  getCellAt,
  getColumnCount,
  mergeCells,
  splitCell,
} from "./tableOperations";

setDefaultTimeout(propertyTestTimeout(30_000));

// Each owner occupies a run of slots. Omitted slots have no owner.
const slots = (row: TableRow) => {
  const result: (TableCell | undefined)[] = Array.from(
    {
      length: row.formatting?.gridBefore ?? 0,
    },
    () => undefined,
  );
  for (const cell of row.cells) {
    const span = cell.formatting?.gridSpan;
    for (let i = 0; i < (span === undefined || span === 0 ? 1 : span); i++)
      result.push(cell);
  }
  for (let i = 0; i < (row.formatting?.gridAfter ?? 0); i++)
    result.push(undefined);
  return result;
};

const rowPlan = fc.record({
  before: fc.nat(2),
  after: fc.nat(2),
  spans: fc.array(fc.integer({ min: 0, max: 3 }), {
    minLength: 1,
    maxLength: 5,
  }),
  vertical: fc.boolean(),
});

type RowPlan = typeof rowPlan extends fc.Arbitrary<infer T> ? T : never;
const buildTable = (width: number, plans: RowPlan[]): Table => {
  const rows: TableRow[] = [];
  for (const plan of plans) {
    const spans: number[] = [];
    let remaining = width - plan.before - plan.after;
    for (const span of plan.spans) {
      if (remaining === 0) break;
      spans.push(Math.min(remaining, span));
      remaining -= Math.min(remaining, Math.max(span, 1));
    }
    for (let i = 0; i < remaining; i++) spans.push(1);
    for (const vMerge of plan.vertical
      ? (["restart", "continue"] as const)
      : [undefined]) {
      const row = rows.length;
      rows.push({
        type: "tableRow",
        formatting: { gridBefore: plan.before, gridAfter: plan.after },
        cells: spans.map((gridSpan, index) => ({
          type: "tableCell",
          formatting: { gridSpan, ...(vMerge === undefined ? {} : { vMerge }) },
          content: [
            {
              type: "paragraph",
              paraId: String(20000000 + row * 100 + index),
              content: [],
            },
          ],
        })),
      });
    }
  }
  return {
    type: "table",
    rows,
    columnWidths: Array.from({ length: width }, (_, i) => 100 + i),
  };
};

const contents = (row: TableRow) => slots(row).map((cell) => cell?.content);
const checkColumns = (table: Table, column: number) => {
  const widths = table.columnWidths ?? [];
  const unmeasured = {
    type: table.type,
    rows: table.rows,
    unmeasuredColumnCount: widths.length,
  } satisfies Table;
  const mixed = {
    ...table,
    columnWidths: widths.map((w, i) => (i === column ? 0 : w)),
    omittedColumnWidthIndices: [column],
  };
  const original = table.rows.map(slots);
  expect(getColumnCount(table)).toBe(widths.length);
  for (const [rowIndex, row] of original.entries()) {
    expect(getCellAt(table, rowIndex, column)).toBe(row.at(column) ?? null);
    expect(
      createTableContext(table, {
        tableIndex: 0,
        columnIndex: column,
        rowIndex,
      }).columnCount,
    ).toBe(widths.length);
  }
  expect(deleteColumn(unmeasured, column).unmeasuredColumnCount).toBe(
    widths.length - 1,
  );
  expect(deleteColumn(mixed, column).omittedColumnWidthIndices).toBeUndefined();
  const removed = deleteColumn(table, column);
  checkContinuations(removed);
  expect(removed.columnWidths).toEqual(widths.toSpliced(column, 1));
  expect(removed.rows.map(contents)).toEqual(
    original.map((row) =>
      row.toSpliced(column, 1).map((cell) => cell?.content),
    ),
  );
  for (const position of ["before", "after"] as const) {
    const at = position === "before" ? column : column + 1;
    const added = addColumn(table, column, position);
    expect(addColumn(unmeasured, column, position).unmeasuredColumnCount).toBe(
      widths.length + 1,
    );
    expect(
      addColumn(mixed, column, position).omittedColumnWidthIndices,
    ).toEqual([column, column + 1]);
    checkContinuations(added);
    expect(added.columnWidths).toEqual(
      widths.toSpliced(at, 0, widths[column] ?? 0),
    );
    expect(added.rows.map((row) => contents(row).toSpliced(at, 1))).toEqual(
      table.rows.map(contents),
    );
    for (const row of added.rows)
      expect(slots(row)).toHaveLength(widths.length + 1);
  }
};

const checkContinuations = (table: Table) => {
  const grid = table.rows.map(slots);
  for (const [i, row] of grid.entries()) {
    for (const [j, cell] of row.entries()) {
      if (cell?.formatting?.vMerge !== "continue") continue;
      const above = i > 0 ? grid.at(i - 1) : undefined;
      const previous = above?.at(j);
      expect(previous?.formatting?.vMerge).toBeDefined();
      expect(above?.indexOf(previous)).toBe(row.indexOf(cell));
      expect(above?.lastIndexOf(previous)).toBe(row.lastIndexOf(cell));
    }
  }
};

const checkRows = (table: Table, index: number) => {
  for (const position of ["before", "after"] as const) {
    const at = position === "before" ? index : index + 1;
    const added = addRow(table, index, position);
    expect(added.rows.map(contents).toSpliced(at, 1)).toEqual(
      table.rows.map(contents),
    );
    expect(added.rows.map(slots).at(at)).toHaveLength(
      table.columnWidths?.length ?? 0,
    );
    checkContinuations(added);
    expect(added.columnWidths).toEqual(table.columnWidths);
  }
  const removed = deleteRow(table, index);
  expect(removed.rows.map(contents)).toEqual(
    table.rows.map(contents).toSpliced(index, 1),
  );
  checkContinuations(removed);
  expect(removed.columnWidths).toEqual(table.columnWidths);
};

const checkCells = (table: Table, rowIndex: number) => {
  const row = table.rows.at(rowIndex);
  if (!row) return expect.unreachable("expected generated row");
  const grid = slots(row);
  const startCol = grid.findIndex(Boolean);
  const endCol = grid.findLastIndex(Boolean);
  const owner = grid.at(startCol);
  if (!owner) return expect.unreachable("expected generated cell");
  const split = splitCell(table, rowIndex, startCol);
  checkContinuations(split);
  expect(split.columnWidths).toEqual(table.columnWidths);
  for (const [i, after] of split.rows.entries()) {
    const before = table.rows.at(i);
    if (!before) return expect.unreachable("unexpected row");
    const affected =
      (i === rowIndex && owner.formatting?.vMerge !== "continue") ||
      (owner.formatting?.vMerge === "restart" && i === rowIndex + 1);
    if (!affected) expect(after).toEqual(before);
    const previous = slots(before);
    const next = slots(after);
    expect(next).toHaveLength(grid.length);
    if (affected) {
      expect(next.at(startCol)?.formatting?.vMerge).toBeUndefined();
      expect(next.lastIndexOf(next.at(startCol))).toBe(startCol);
    }
    for (const [column, cell] of previous.entries()) {
      if (affected && column > startCol && cell === previous.at(startCol))
        continue;
      expect(next.at(column)?.content).toEqual(cell?.content);
    }
  }
  if (owner.formatting?.vMerge !== undefined) return;
  const merged = mergeCells(table, {
    tableIndex: 0,
    rowIndex,
    columnIndex: startCol,
    selectedCells: { startRow: rowIndex, endRow: rowIndex, startCol, endCol },
  });
  expect(merged.columnWidths).toEqual(table.columnWidths);
  expect(merged.rows.toSpliced(rowIndex, 1)).toEqual(
    table.rows.toSpliced(rowIndex, 1),
  );
  const result = merged.rows.at(rowIndex);
  if (!result) return expect.unreachable("expected merged row");
  expect(slots(result)).toHaveLength(grid.length);
  expect(result.cells).toHaveLength(1);
  expect(result.cells.flatMap((cell) => cell.content)).toEqual(
    row.cells.flatMap((cell) => cell.content),
  );
};

const checkInsertionSides = (table: Table) => {
  const document = createEmptyDocument();
  document.package.document.content = [table];
  for (const [rowIndex, row] of table.rows.entries()) {
    const grid = slots(row);
    for (const [columnIndex, cell] of grid.entries()) {
      if (!cell) continue;
      const start = grid.indexOf(cell);
      const end = grid.lastIndexOf(cell) + 1;
      if (end - start < 2) continue;
      for (const action of ["addColumnLeft", "addColumnRight"] as const) {
        const manager = new TableSelectionManager();
        manager.selectCell(document, { tableIndex: 0, rowIndex, columnIndex });
        const result = manager.handleAction(document, action);
        if (result.type !== "updated")
          return expect.unreachable("expected an inserted column");
        const updated = getTableFromDocument(result.document, 0);
        const selectedRow = updated?.rows.at(rowIndex);
        if (!updated || !selectedRow)
          return expect.unreachable("expected the selected row");
        const left = action === "addColumnLeft";
        const at = left ? start : end;
        const index = row.cells.indexOf(cell) + (left ? 0 : 1);
        expect(selectedRow.cells).toHaveLength(row.cells.length + 1);
        expect(selectedRow.cells.toSpliced(index, 1)).toEqual(row.cells);
        expect(result.context.columnCount).toBe(grid.length + 1);
        expect(result.context.selection.columnIndex).toBe(
          columnIndex + (left ? 1 : 0),
        );
        expect(
          slots(selectedRow).at(result.context.selection.columnIndex),
        ).toEqual(cell);
        expect(updated.columnWidths?.toSpliced(at, 1)).toEqual(
          table.columnWidths,
        );
        expect(updated.rows.map((r) => contents(r).toSpliced(at, 1))).toEqual(
          table.rows.map(contents),
        );
      }
    }
  }
};

test("column actions use either edge of a two-slot cell beside a single cell", () => {
  checkInsertionSides(
    buildTable(3, [
      { before: 0, after: 0, spans: [2, 1], vertical: false },
      { before: 0, after: 0, spans: [3], vertical: false },
    ]),
  );
});

test("table operations preserve the slots and content outside their selection", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 5, max: 9 }),
      fc.array(rowPlan, { minLength: 2, maxLength: 4 }),
      fc.nat(50),
      (width, plans, choice) => {
        const table = buildTable(width, plans);
        const original = structuredClone(table);
        checkInsertionSides(table);
        checkColumns(table, choice % width);
        checkRows(table, choice % table.rows.length);
        checkCells(table, choice % table.rows.length);
        expect(table).toEqual(original);
      },
    ),
    {
      id: "table operations preserve the slots and content outside their selection",
      numRuns: 100,
    },
  );
});
