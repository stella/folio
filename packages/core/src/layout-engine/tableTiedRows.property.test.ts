/**
 * Rows a merged cell ties together break across pages as one band. Every line
 * of every cell shows whole on one page and in order, against what each
 * fragment's clip shows, and no page opens with the empty rest of a row that
 * only a minimum height makes taller than its text. Such a row ends early only
 * by filling its page, what follows it opens the next one, and a row no page
 * can hold keeps its whole height.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import {
  buildTableCellGrid,
  getTableCellBorderInsets,
  getTableCellSpacingInsetsY,
  tableRowsAboveInFlow,
} from "./measure/tableCellGrid";
import {
  tableFragmentMeasure,
  tablePlacedCellContentBox,
  tableRowsHeight,
} from "./measure/tableFragmentRows";
import { tableRowBaseHeight } from "./measure/tableRowHeight";
import {
  bandCellBreaks,
  tableGeometrySource,
  tableRowBandEnds,
} from "./tableRowBreak";
import type {
  LayoutOptions,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableFragment,
  TableMeasure,
} from "./types";

const BODY = 100;
const WIDTH = 60;
const COLUMNS = 3;
const EPSILON = 0.01;
const OPTIONS: LayoutOptions = {
  pageSize: { w: 300, h: BODY },
  margins: { top: 0, right: 0, bottom: 0, left: 0 },
};

const paragraph = (id: string, lines: number, lineHeight: number) => {
  const block: ParagraphBlock = {
    kind: "paragraph",
    id,
    runs: [{ kind: "text", text: "x" }],
  };
  const measure: ParagraphMeasure = {
    kind: "paragraph",
    lines: Array.from({ length: lines }, () => ({
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 10,
      ascent: lineHeight - 4,
      descent: 4,
      lineHeight,
    })),
    totalHeight: lines * lineHeight,
  };
  return { block, measure };
};

type Cell = {
  /** The rows the cell takes, cut off at the table's end. */
  span: number;
  lines: number;
  lineHeight: number;
  /** The width of its bottom border, 0 for none. */
  border: number;
  /** Its padding above and below the text. */
  padding: number;
};
type Row = { minimum: number; cells: readonly Cell[] };

const cellArbitrary = fc.record({
  span: fc.integer({ min: 1, max: 3 }),
  lines: fc.integer({ min: 1, max: 9 }),
  lineHeight: fc.constantFrom(13, 17, 20),
  border: fc.constantFrom(0, 1, 4, 10),
  padding: fc.constantFrom(0, 0, 6),
});
const rowArbitrary = fc.record({
  minimum: fc.constantFrom(0, 25, 45, 70, 130, 270),
  cells: fc.array(cellArbitrary, { minLength: COLUMNS, maxLength: COLUMNS }),
});

/** A cell the grid keeps: one a merged cell above covers is not there. */
type Placed = {
  row: number;
  end: number;
  block: TableCell;
  measure: TableCellMeasure;
};

const tableOf = (rows: readonly Row[], cellSpacing: number) => {
  const placed: Placed[] = [];
  for (let column = 0; column < COLUMNS; column += 1) {
    let next = 0;
    for (const [row, { cells }] of rows.entries()) {
      const cell = cells[column];
      if (row < next || cell === undefined) continue;
      next = Math.min(rows.length, row + cell.span);
      const id = `${row}-${column}`;
      const text = paragraph(id, cell.lines, cell.lineHeight);
      placed.push({
        row,
        end: next,
        block: {
          id,
          padding: {
            top: cell.padding,
            right: 0,
            bottom: cell.padding,
            left: 0,
          },
          ...(cell.border > 0
            ? {
                borders: {
                  bottom: {
                    width: cell.border,
                    style: "solid",
                    color: "#000000",
                  },
                },
              }
            : {}),
          ...(next - row > 1 ? { rowSpan: next - row } : {}),
          blocks: [text.block],
        },
        measure: {
          blocks: [text.measure],
          width: WIDTH,
          height: text.measure.totalHeight + 2 * cell.padding,
          ...(next - row > 1 ? { rowSpan: next - row } : {}),
        },
      });
    }
  }
  const columnWidths = Array.from({ length: COLUMNS }, () => WIDTH);
  const block: TableBlock = {
    kind: "table",
    id: "table",
    columnWidths,
    ...(cellSpacing > 0 ? { cellSpacing } : {}),
    rows: rows.map(({ minimum }, index) => ({
      id: `r${index}`,
      ...(minimum > 0
        ? { height: minimum, heightRule: "atLeast" as const }
        : {}),
      cells: placed
        .filter(({ row }) => row === index)
        .map((cell) => cell.block),
    })),
  };
  const grid = buildTableCellGrid(block.rows, COLUMNS);
  const rowsAbove = tableRowsAboveInFlow(block.rows);
  // Border bands and cell spacing, which a row's height adds to its cells.
  const bandsOf = (cell: TableCell | undefined, row: number) =>
    getTableCellBorderInsets({
      grid,
      cell,
      rowAbove: rowsAbove[row] ?? { kind: "opensFragment" },
      bordersSeparated: cellSpacing > 0,
    });
  const spacingOf = (row: number, span: number) => {
    const { top, bottom } = getTableCellSpacingInsetsY(
      cellSpacing,
      row,
      span,
      rows.length,
    );
    return top + bottom;
  };
  const measured: TableMeasure["rows"] = block.rows.map((row, index) => {
    const cells = placed
      .filter((cell) => cell.row === index)
      .map(({ measure }) => measure);
    const { height, source } = tableRowBaseHeight({
      row,
      cells,
      sourceCells: row.cells,
      insets: (cell) => bandsOf(cell, index),
    });
    return {
      cells,
      height: Math.max(13, height) + spacingOf(index, 1),
      ...(source === "minimum" ? { heightSource: source } : {}),
    };
  });
  // A merged cell taller than its rows makes the last of them taller.
  for (const { row, end, block: cell, measure } of placed.toSorted(
    (left, right) => left.end - right.end,
  )) {
    const last = measured[end - 1];
    const height = measured
      .slice(row, end)
      .reduce((total, { height: one }) => total + one, 0);
    const { top, bottom } = bandsOf(cell, row);
    const needed = measure.height + top + bottom + spacingOf(row, end - row);
    if (last !== undefined) last.height += Math.max(0, needed - height);
  }
  const measure: TableMeasure = {
    kind: "table",
    rows: measured,
    columnWidths,
    totalWidth: WIDTH * COLUMNS,
    totalHeight: measured.reduce((total, { height }) => total + height, 0),
  };
  return { block, measure };
};

type LayOutOptions = {
  rows: readonly Row[];
  above: number;
  cellSpacing?: number;
};

/** The table below `above` px of text, with a line of text after it. */
const layOut = ({ rows, above, cellSpacing = 0 }: LayOutOptions) =>
  layOutTable(tableOf(rows, cellSpacing), above);

const layOutTable = (
  { block, measure }: ReturnType<typeof tableOf>,
  above: number,
) => {
  const spacer = paragraph("above", 1, above);
  const after = paragraph("after", 1, 20);
  const placed = layoutDocument(
    [spacer.block, block, after.block],
    [spacer.measure, measure, after.measure],
    OPTIONS,
  ).pages.flatMap((page, index) =>
    page.fragments.map((fragment) => ({ fragment, page: index })),
  );
  const fragments = placed.flatMap(({ fragment, page }) =>
    fragment.kind === "table" ? [{ fragment, page }] : [],
  );
  const following = placed.find(({ fragment }) => fragment.blockId === "after");
  if (following === undefined) throw new Error("the text after is not placed");
  return { block, measure, fragments, following };
};

type LaidOut = ReturnType<typeof layOut>;

/** What a fragment shows of the height of each row, from its first. */
const shownRows = (
  { block, measure }: LaidOut,
  { fromRow, toRow, topClip = 0, bottomClip, opening }: TableFragment,
) => {
  const heights = tableGeometrySource(block, measure, opening)
    .measure.rows.slice(fromRow, toRow)
    .map(({ height }) => height);
  const end =
    bottomClip ?? heights.reduce((total, height) => total + height, 0);
  let top = 0;
  return heights.map((height) => {
    const shown = Math.min(end, top + height) - Math.max(topClip, top);
    top += height;
    return Math.max(0, shown);
  });
};

const expectRowsKeepTheirHeight = (laidOut: LaidOut) => {
  const { measure, fragments } = laidOut;
  const parts = fragments.map(({ fragment }) => shownRows(laidOut, fragment));
  for (const [row, { height }] of measure.rows.entries()) {
    let total = 0;
    let filled = false;
    for (const [index, { fragment }] of fragments.entries()) {
      const shown = parts[index]?.[row - fragment.fromRow] ?? 0;
      if (shown <= EPSILON) continue;
      total += shown;
      filled ||= fragment.y + fragment.height >= BODY - EPSILON;
    }
    if (total >= height - EPSILON) continue;
    // The row ended early: a page can hold it, and it filled its page.
    expect(height).toBeLessThanOrEqual(BODY);
    expect({ row, filled }).toEqual({ row, filled: true });
  }
};

const expectNothingBeside = ({ fragments, following }: LaidOut) => {
  const inOrder = [...fragments, following];
  for (const [index, { fragment, page }] of inOrder.entries()) {
    const previous = inOrder[index - 1];
    if (previous === undefined) continue;
    expect(page).toBeGreaterThanOrEqual(previous.page);
    if (page === previous.page)
      expect(fragment.y).toBeGreaterThanOrEqual(
        previous.fragment.y +
          (fragments[index - 1]?.fragment.height ?? 0) -
          EPSILON,
      );
  }
};

const expectTableEndsWhole = ({ fragments }: LaidOut) => {
  for (const [index, { fragment }] of fragments.entries()) {
    const isLast = index === fragments.length - 1;
    expect(fragment.continuesOnNext === true).toBe(!isLast);
    // A clip without a continuation draws no bottom border.
    if (isLast) expect(fragment.bottomClip).toBeUndefined();
  }
};

/** Where a fragment's cells keep their text, by row then cell, in its band. */
const contentBottoms = (
  { block, measure }: Pick<LaidOut, "block" | "measure">,
  fragment: TableFragment,
) => {
  const placed = tableFragmentMeasure({ fragment, block, measure });
  const grid = buildTableCellGrid(block.rows, COLUMNS);
  const { fromRow, toRow } = fragment;
  return block.rows.slice(fromRow, toRow).map((row, offset) => {
    const rowIndex = fromRow + offset;
    const rowTop = tableRowsHeight(placed, fromRow, rowIndex);
    return row.cells.map((cell, index) => {
      const { rowSpan = 1 } = cell;
      const spacing = getTableCellSpacingInsetsY(
        block.cellSpacing,
        rowIndex,
        rowSpan,
        block.rows.length,
      );
      const { innerBottom, clip } = tablePlacedCellContentBox({
        measure: placed,
        grid,
        cell,
        rowIndex,
        measuredHeight: placed.rows[rowIndex]?.cells[index]?.height ?? 0,
        boxHeight:
          tableRowsHeight(placed, rowIndex, rowIndex + rowSpan) -
          spacing.top -
          spacing.bottom,
        bordersSeparated: (block.cellSpacing ?? 0) > 0,
      });
      return rowTop + spacing.top + Math.min(innerBottom, clip.bottom);
    });
  });
};

const expectTextInsideCells = (laidOut: LaidOut) => {
  const { block, measure, fragments } = laidOut;
  for (const { fragment } of fragments) {
    const { fromRow, toRow, topClip = 0, bottomClip, opening } = fragment;
    const table = tableGeometrySource(block, measure, opening);
    const end = bottomClip ?? tableRowsHeight(table.measure, fromRow, toRow);
    const bottoms = contentBottoms(laidOut, fragment);
    for (const [row, cells] of bandCellBreaks(table, fromRow, toRow).entries())
      for (const [cell, { lines }] of cells.entries())
        for (const { top, bottom } of lines)
          if (top >= topClip - EPSILON && bottom <= end + EPSILON)
            expect(bottom).toBeLessThanOrEqual(
              (bottoms[row]?.[cell] ?? 0) + EPSILON,
            );
  }
};

const one = (span = 1, border = 0): Cell => ({
  span,
  lines: 1,
  lineHeight: 20,
  border,
  padding: 0,
});
const tiedRows = (minimum: number): Row[] => [
  { minimum: 0, cells: [one(2), one(), one()] },
  { minimum, cells: [one(), one(), one()] },
];
const placedRows = (laidOut: LaidOut) =>
  laidOut.fragments.map(({ fragment, page }) => ({
    page,
    y: fragment.y,
    rows: shownRows(laidOut, fragment),
  }));

test("a tied row whose text ended fills its page and the next row opens the next page", () => {
  const laidOut = layOut({
    rows: [...tiedRows(70), { minimum: 0, cells: [one(), one(), one()] }],
    above: 30,
  });
  expect(placedRows(laidOut)).toEqual([
    { page: 0, y: 30, rows: [20, 50] },
    { page: 1, y: 0, rows: [20] },
  ]);
});

test("a tied row that ends the table ends with its page", () => {
  const laidOut = layOut({ rows: tiedRows(70), above: 30 });
  expect(placedRows(laidOut)).toEqual([{ page: 0, y: 30, rows: [20, 50] }]);
  expectTableEndsWhole(laidOut);
  expect(laidOut.following).toMatchObject({ page: 1, fragment: { y: 0 } });
});

test("a tied row no page can hold keeps its height across pages", () => {
  const laidOut = layOut({ rows: tiedRows(270), above: 30 });
  expect(placedRows(laidOut)).toEqual([
    { page: 0, y: 30, rows: [20, 50] },
    { page: 1, y: 0, rows: [0, 100] },
    { page: 2, y: 0, rows: [0, 100] },
    { page: 3, y: 0, rows: [0, 20] },
  ]);
  expect(laidOut.following).toMatchObject({ page: 3, fragment: { y: 20 } });
});

const borderedLast: Row[] = [
  { minimum: 0, cells: [one(2), one(), one()] },
  { minimum: 70, cells: [one(1, 10), one(1, 10), one(1, 10)] },
];

test("a tied row ends the table with its page only where its text fits above its border", () => {
  const short = layOut({ rows: borderedLast, above: 55 });
  expect(short.measure.rows[1]?.height).toBe(80);
  expectTextInsideCells(short);
  expectTableEndsWhole(short);
  // The 25 px left cannot hold the line above the border, so the row goes on.
  expect(placedRows(short)).toEqual([
    { page: 0, y: 55, rows: [20, 25] },
    { page: 1, y: 0, rows: [0, 55] },
  ]);

  const roomy = layOut({ rows: borderedLast, above: 50 });
  expectTextInsideCells(roomy);
  expect(placedRows(roomy)).toEqual([{ page: 0, y: 50, rows: [20, 30] }]);
});

test("a tied row above others keeps its cell box where it ends with its page", () => {
  const laidOut = layOut({
    rows: [...borderedLast, { minimum: 0, cells: [one(), one(), one()] }],
    above: 55,
  });
  expectTextInsideCells(laidOut);
  expect(placedRows(laidOut)).toEqual([
    { page: 0, y: 55, rows: [20, 25] },
    { page: 1, y: 0, rows: [20] },
  ]);
});

test("a tied row goes on where its page cuts a table nested in it above its end", () => {
  const nested = tableOf([{ minimum: 70, cells: [one(), one(), one()] }], 0);
  const table = tableOf(
    [...tiedRows(80), { minimum: 0, cells: [one(), one(), one()] }],
    0,
  );
  const cell = table.block.rows[1]?.cells[0];
  const measured = table.measure.rows[1]?.cells[0];
  if (!cell || !measured) throw new Error("the row has no cell");
  cell.blocks = [{ ...nested.block, id: "nested" }];
  measured.blocks = [nested.measure];
  measured.height = nested.measure.totalHeight;
  const laidOut = layOutTable(table, 30);
  expect(placedRows(laidOut)).toEqual([
    { page: 0, y: 30, rows: [20, 50] },
    { page: 1, y: 0, rows: [0, 30] },
    { page: 1, y: 30, rows: [20] },
  ]);
});

test(
  "tied rows show every line once, in order, and no page opens with an empty rest",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(rowArbitrary, { minLength: 2, maxLength: 5 }),
        fc.integer({ min: 0, max: BODY - 15 }),
        fc.constantFrom(0, 0, 3),
        (rows, above, cellSpacing) => {
          const laidOut = layOut({ rows, above: above + 5, cellSpacing });
          const { block, measure } = laidOut;
          const fragments = laidOut.fragments.map(({ fragment }) => fragment);
          expectRowsKeepTheirHeight(laidOut);
          expectNothingBeside(laidOut);
          expectTableEndsWhole(laidOut);
          expectTextInsideCells(laidOut);
          const bandEnds = tableRowBandEnds(block);
          // The fragments that show each line whole, by row, cell and line.
          const shownBy = new Map<string, number[]>();
          for (const [index, fragment] of fragments.entries()) {
            expect(fragment.height).toBeLessThanOrEqual(BODY + EPSILON);
            const { fromRow, toRow, topClip = 0 } = fragment;
            const table = tableGeometrySource(block, measure, fragment.opening);
            const heights = table.measure.rows
              .slice(fromRow, toRow)
              .map(({ height }) => height);
            const bottomClip =
              fragment.bottomClip ??
              heights.reduce((total, height) => total + height, 0);
            const cells = bandCellBreaks(table, fromRow, toRow);
            for (const [offset, row] of cells.entries()) {
              for (const [cell, { lines }] of row.entries()) {
                const clip = fragment.cellBands?.[offset]?.[cell] ?? {
                  top: topClip,
                  bottom: bottomClip,
                };
                for (const [line, { top, bottom }] of lines.entries()) {
                  const key = `${fromRow + offset}/${cell}/${line}`;
                  const seen = shownBy.get(key) ?? [];
                  shownBy.set(key, seen);
                  if (
                    top >= clip.top - EPSILON &&
                    bottom <= clip.bottom + EPSILON
                  )
                    seen.push(index);
                }
              }
            }
            if (topClip === 0 || bandEnds[fromRow] === fromRow + 1) continue;
            let rowTop = 0;
            for (const [offset, height] of heights.entries()) {
              const rowBottom = rowTop + height;
              if (
                rowTop < topClip - EPSILON &&
                topClip < rowBottom - EPSILON &&
                // Only a row a page can hold gives up its empty rest.
                height <= BODY &&
                measure.rows[fromRow + offset]?.heightSource === "minimum"
              ) {
                const owes = (cell: number) =>
                  cells[offset]?.[cell]?.lines.some(
                    ({ bottom }) => bottom > topClip + EPSILON,
                  ) === true;
                const opensWithText =
                  block.rows[fromRow + offset]?.cells.some(
                    ({ rowSpan = 1 }, cell) => rowSpan === 1 && owes(cell),
                  ) === true ||
                  cells
                    .flat()
                    .some(({ lines }) =>
                      lines.some(
                        ({ top }) => Math.abs(top - topClip) < EPSILON,
                      ),
                    );
                // The table's last row goes on where, ended at the cut, it
                // would not hold its text above its padding and border.
                const bottoms = contentBottoms(laidOut, fragment);
                const cannotEnd =
                  fromRow + offset === block.rows.length - 1 &&
                  cells.some((row, start) =>
                    row.some(
                      ({ lines }, cell) =>
                        start +
                          (block.rows[fromRow + start]?.cells[cell]?.rowSpan ??
                            1) ===
                          offset + 1 &&
                        (lines.at(-1)?.bottom ?? 0) >
                          (bottoms[start]?.[cell] ?? 0) -
                            (rowBottom - topClip) +
                            EPSILON,
                    ),
                  );
                expect(opensWithText || cannotEnd).toBe(true);
              }
              rowTop = rowBottom;
            }
          }
          for (const [key, seen] of shownBy) {
            expect({ key, times: seen.length }).toEqual({ key, times: 1 });
            const [row, cell, line] = key.split("/").map(Number);
            const previous = shownBy.get(`${row}/${cell}/${(line ?? 0) - 1}`);
            if (previous !== undefined)
              expect(seen[0] ?? 0).toBeGreaterThanOrEqual(previous[0] ?? 0);
          }
        },
      ),
      {
        id: "tied rows show every line once, in order, and no page opens with an empty rest",
      },
    );
  },
  propertyTestTimeout(15_000),
);
