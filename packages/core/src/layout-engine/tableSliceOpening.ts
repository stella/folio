/**
 * The opening a later slice of a split table band adds to the band's
 * opening so far. The cells whose top is where the band resumes, and that
 * showed nothing, open under what the slice's page shows above them. The
 * cells crossing the cut keep their row above, and their unshown content
 * moves down by what the opening grew inside them, so nothing an earlier
 * page showed moves.
 *
 * A table nested in a crossing cell that the cut crosses opens by the same
 * rule in its own coordinates (located top-down from the holding cut), and
 * what it grows, the holding cell grows by (sized bottom-up), as space after
 * the nested table.
 */

import { panic } from "better-result";

import type {
  TableCellOpening,
  TableFragmentOpening,
  TableRowAbove,
} from "./measure/measureTypes";
import { openedTableMeasure } from "./measure/tableFragmentRows";
import {
  exactTableRowHeight,
  tableFragmentOpening,
} from "./measure/tableRowHeight";
import {
  bandCellLineBands,
  BREAK_OFFSET_EPSILON,
  type TableBandRow,
  tableCellGapAnchor,
  tableCellNestedTables,
  type TableGeometrySource,
} from "./tableRowBreak";
import type { BlockId, TableMeasure } from "./types";

/**
 * How the fragment above the cut showed each cell: everything above the cut,
 * or, where a cell line band cut through some cell's line, only each cell's
 * whole lines.
 */
export type TableSliceShown = "throughCut" | "wholeLines";

type TableSliceOpeningOptions = {
  /** The table's measure before any opening. */
  readonly measure: TableMeasure;
  readonly before: TableFragmentOpening | undefined;
  /** The band as `before` lays it out. */
  readonly band: {
    readonly source: TableGeometrySource;
    readonly rows: readonly TableBandRow[];
  };
  readonly bandStart: number;
  /** Where the band resumes after the cut. */
  readonly nextTop: number;
  /** Lines ending at or above this were shown by an earlier fragment. */
  readonly shownThrough: number;
  readonly shown: TableSliceShown;
  /** What the slice's page shows above the cells it opens. */
  readonly rowAbove: TableRowAbove;
};

type CrossingCell = {
  readonly rowIndex: number;
  readonly cellIndex: number;
  /** The cell's top, in band coordinates. */
  readonly top: number;
  readonly spanEnd: number;
};

/** What a crossing cell's content must grow by, at least, for a nested table. */
type CellDemand = {
  readonly rowIndex: number;
  readonly spanEnd: number;
  readonly by: number;
  readonly table: BlockId;
  /** The nested table's opening before this slice. */
  readonly before: TableFragmentOpening | undefined;
};

const placedHeight = (
  { block }: TableGeometrySource,
  measure: TableMeasure,
  opening: TableFragmentOpening | undefined,
): number => openedTableMeasure({ block, measure, opening }).totalHeight;

export function tableSliceOpening({
  measure,
  before,
  band,
  bandStart,
  nextTop,
  shownThrough,
  shown,
  rowAbove,
}: TableSliceOpeningOptions): TableFragmentOpening | undefined {
  const { block, grid } = band.source;
  const rows = measure.rows;
  const bandRowEnd = bandStart + band.rows.length;
  const lines = bandCellLineBands(band.source, bandStart, bandRowEnd);
  const opened: TableCellOpening[] = [];
  const crossing: CrossingCell[] = [];
  band.rows.forEach(({ row, top }, index) => {
    if (row.hidden) {
      return;
    }
    const rowIndex = bandStart + index;
    row.cells.forEach((cell, cellIndex) => {
      const column =
        grid.sourceColumnsByCell.get(cell) ??
        panic("table slice opening: the cell is not in the grid");
      const spanEnd = Math.min(
        bandRowEnd,
        rowIndex + Math.max(1, Math.trunc(cell.rowSpan ?? 1)),
      );
      const bottom = band.rows[spanEnd - 1 - bandStart]?.bottom ?? top;
      const showed = (lines[index]?.[cellIndex] ?? []).some(
        (line) => line.bottom <= shownThrough + BREAK_OFFSET_EPSILON,
      );
      if (Math.abs(top - nextTop) <= BREAK_OFFSET_EPSILON && !showed) {
        opened.push({ rowIndex, column, rowAbove });
      } else if (
        top < nextTop + BREAK_OFFSET_EPSILON &&
        bottom > nextTop + BREAK_OFFSET_EPSILON
      ) {
        crossing.push({ rowIndex, cellIndex, top, spanEnd });
      }
    });
  });
  // Top-down: a table nested in a crossing cell that the cut crosses opens
  // at the same cut, in its own coordinates; nothing in it the cut leaves
  // above moves, since the holding cell's gap goes after it. A cell line
  // band shows each cell only its whole lines, read as merged ranges across
  // a nested table's columns; an opening that moved those columns apart
  // would regroup the ranges and hide lines no page showed, so there nested
  // tables stay as they are.
  const nested = new Map(before?.nested ?? []);
  const demands: CellDemand[] = [];
  for (const { rowIndex, cellIndex, top, spanEnd } of shown === "throughCut"
    ? crossing
    : []) {
    for (const inner of tableCellNestedTables(
      band.source,
      rowIndex,
      cellIndex,
    )) {
      const innerTop = top + inner.top;
      const innerBefore = before?.nested.get(inner.table.block.id);
      const innerHeight = inner.table.measure.totalHeight;
      if (
        innerTop >= nextTop - BREAK_OFFSET_EPSILON ||
        innerTop + innerHeight <= nextTop + BREAK_OFFSET_EPSILON
      ) {
        continue;
      }
      const innerRows: TableBandRow[] = [];
      let rowTop = 0;
      for (const [index, row] of inner.table.block.rows.entries()) {
        const height = inner.table.measure.rows[index]?.height ?? 0;
        innerRows.push({ row, top: rowTop, bottom: rowTop + height });
        rowTop += height;
      }
      const innerOpening = tableSliceOpening({
        measure: inner.measure,
        before: innerBefore,
        band: { source: inner.table, rows: innerRows },
        bandStart: 0,
        nextTop: nextTop - innerTop,
        shownThrough: shownThrough - innerTop,
        shown,
        rowAbove: { kind: "opensFragment" },
      });
      if (innerOpening === undefined) {
        continue;
      }
      nested.set(inner.table.block.id, innerOpening);
      // Bottom-up: what the nested table grew, its holding cell grows by.
      const by =
        placedHeight(inner.table, inner.measure, innerOpening) - innerHeight;
      if (by > BREAK_OFFSET_EPSILON) {
        demands.push({
          rowIndex,
          spanEnd,
          by,
          table: inner.table.block.id,
          before: innerBefore,
        });
      }
    }
  }
  // Cells earlier slices opened keep their top edge bands reserved.
  const cellsAbove = [...(before?.cellsAbove ?? []), ...(before?.cells ?? [])];
  if (opened.length === 0 && demands.length === 0) {
    return before === undefined && nested.size === 0
      ? undefined
      : {
          cells: [],
          cellsAbove,
          gaps: before?.gaps ?? [],
          rows: before?.rows ?? [],
          nested,
        };
  }
  const heightsBefore = new Map(
    (before?.rows ?? []).map(({ rowIndex, height }) => [rowIndex, height]),
  );
  const heightIn = (heights: ReadonlyMap<number, number>, index: number) =>
    heights.get(index) ?? rows[index]?.height ?? 0;
  const growthIn = (
    heights: ReadonlyMap<number, number>,
    from: number,
    to: number,
  ) => {
    let growth = 0;
    for (let index = from; index < to; index++) {
      growth += heightIn(heights, index) - heightIn(heightsBefore, index);
    }
    return growth;
  };
  const openedRows = [...new Set(opened.map(({ rowIndex }) => rowIndex))].sort(
    (a, b) => a - b,
  );
  const sized = (exactBand: "drops" | "keeps") => {
    const heights = new Map(heightsBefore);
    for (const rowIndex of openedRows) {
      const placedSoFar = openedTableMeasure({
        block,
        measure,
        opening: {
          cells: [],
          cellsAbove,
          gaps: before?.gaps ?? [],
          rows: [...heights].map(([index, height]) => ({
            rowIndex: index,
            height,
          })),
          nested,
        },
      });
      for (const placed of tableFragmentOpening({
        block,
        measure: placedSoFar,
        grid,
        rowIndex,
        cells: opened.filter((cell) => cell.rowIndex === rowIndex),
        exactBand,
      })) {
        heights.set(placed.rowIndex, placed.height);
      }
    }
    // A cell holding a nested table that grew needs its rows to grow at
    // least as much: its last row that may grow takes what they lack.
    for (const { rowIndex, spanEnd, by } of demands) {
      const lacking = by - growthIn(heights, rowIndex, spanEnd);
      if (lacking <= BREAK_OFFSET_EPSILON) {
        continue;
      }
      const target = block.rows
        .slice(rowIndex, spanEnd)
        .findLastIndex(
          (row) => !row.hidden && exactTableRowHeight(row) === undefined,
        );
      if (target >= 0) {
        const index = rowIndex + target;
        heights.set(index, heightIn(heights, index) + lacking);
      }
    }
    return heights;
  };
  // An exact-height row gives up the band above it only where no cell
  // crossing the cut would lose that space too.
  const heights = sized(crossing.length === 0 ? "drops" : "keeps");
  // Where only exact-height rows hold a grown nested table, they cannot grow
  // for it, and the blocks after it in its cell would not move: it stays as
  // it was.
  for (const demand of demands) {
    if (
      demand.by - growthIn(heights, demand.rowIndex, demand.spanEnd) >
      BREAK_OFFSET_EPSILON
    ) {
      if (demand.before === undefined) {
        nested.delete(demand.table);
      } else {
        nested.set(demand.table, demand.before);
      }
    }
  }
  // A cell crossing the cut grows with the rows it spans: its content the
  // cut left unshown moves down by that much, what it showed stays.
  const gaps = crossing.flatMap(({ rowIndex, cellIndex, top, spanEnd }) => {
    const by = growthIn(heights, rowIndex, spanEnd);
    return by > BREAK_OFFSET_EPSILON
      ? [
          {
            rowIndex,
            cellIndex,
            anchor: tableCellGapAnchor({
              table: band.source,
              rowIndex,
              cellIndex,
              from: shownThrough - top,
            }),
            by,
          },
        ]
      : [];
  });
  if (
    before === undefined &&
    opened.length === 0 &&
    gaps.length === 0 &&
    heights.size === 0 &&
    nested.size === 0
  ) {
    return undefined;
  }
  return {
    cells: opened,
    cellsAbove,
    gaps: [...(before?.gaps ?? []), ...gaps],
    rows: [...heights].map(([rowIndex, height]) => ({ rowIndex, height })),
    nested,
  };
}
