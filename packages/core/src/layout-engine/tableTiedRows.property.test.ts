/**
 * Rows a merged cell ties together break across pages as one band. Every line
 * of every cell shows whole on one page and in order, against what each
 * fragment's clip shows, and no page opens with the empty rest of a row that
 * only a minimum height makes taller than its text.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { assertProperty } from "../../../../test/property-testing";
import { layoutDocument } from "./index";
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
};
type Row = { minimum: number; cells: readonly Cell[] };

const cellArbitrary = fc.record({
  span: fc.integer({ min: 1, max: 3 }),
  lines: fc.integer({ min: 1, max: 9 }),
  lineHeight: fc.constantFrom(13, 17, 20),
});
const rowArbitrary = fc.record({
  minimum: fc.constantFrom(0, 25, 45, 70),
  cells: fc.array(cellArbitrary, { minLength: COLUMNS, maxLength: COLUMNS }),
});

/** A cell the grid keeps: one a merged cell above covers is not there. */
type Placed = {
  row: number;
  end: number;
  block: TableCell;
  measure: TableCellMeasure;
};

const tableOf = (rows: readonly Row[]) => {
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
          padding: { top: 0, right: 0, bottom: 0, left: 0 },
          ...(next - row > 1 ? { rowSpan: next - row } : {}),
          blocks: [text.block],
        },
        measure: {
          blocks: [text.measure],
          width: WIDTH,
          height: text.measure.totalHeight,
          ...(next - row > 1 ? { rowSpan: next - row } : {}),
        },
      });
    }
  }
  const measured: TableMeasure["rows"] = rows.map(({ minimum }, index) => {
    const own = placed.filter(
      ({ row, end }) => row === index && end === row + 1,
    );
    const content = Math.max(13, ...own.map(({ measure }) => measure.height));
    return {
      cells: placed
        .filter(({ row }) => row === index)
        .map(({ measure }) => measure),
      height: Math.max(minimum, content),
      ...(minimum > content ? { heightSource: "minimum" as const } : {}),
    };
  });
  // A merged cell taller than its rows makes the last of them taller.
  for (const { row, end, measure } of placed.toSorted(
    (left, right) => left.end - right.end,
  )) {
    const last = measured[end - 1];
    const height = measured
      .slice(row, end)
      .reduce((total, { height: one }) => total + one, 0);
    if (last !== undefined) last.height += Math.max(0, measure.height - height);
  }
  const columnWidths = Array.from({ length: COLUMNS }, () => WIDTH);
  const block: TableBlock = {
    kind: "table",
    id: "table",
    columnWidths,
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
  const measure: TableMeasure = {
    kind: "table",
    rows: measured,
    columnWidths,
    totalWidth: WIDTH * COLUMNS,
    totalHeight: measured.reduce((total, { height }) => total + height, 0),
  };
  return { block, measure };
};

test("tied rows show every line once, in order, and no page opens with an empty rest", async () => {
  await assertProperty(
    fc.property(
      fc.array(rowArbitrary, { minLength: 2, maxLength: 5 }),
      fc.integer({ min: 0, max: BODY - 15 }),
      (rows, above) => {
        const { block, measure } = tableOf(rows);
        const spacer = paragraph("above", 1, above + 5);
        const fragments = layoutDocument(
          [spacer.block, block],
          [spacer.measure, measure],
          OPTIONS,
        )
          .pages.flatMap((page) => page.fragments)
          .filter(
            (fragment): fragment is TableFragment => fragment.kind === "table",
          );
        const table = tableGeometrySource(block, measure);
        const bandEnds = tableRowBandEnds(block);
        // The fragments that show each line whole, by row, cell and line.
        const shownBy = new Map<string, number[]>();
        for (const [index, fragment] of fragments.entries()) {
          expect(fragment.height).toBeLessThanOrEqual(BODY + EPSILON);
          const { fromRow, toRow, topClip = 0 } = fragment;
          const heights = measure.rows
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
                    lines.some(({ top }) => Math.abs(top - topClip) < EPSILON),
                  );
              expect(opensWithText).toBe(true);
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
});
