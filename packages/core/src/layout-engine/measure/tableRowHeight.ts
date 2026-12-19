/**
 * How tall a table row is. Measurement sizes every row against the unbroken
 * table; pagination sizes a continuation's opening row again against the row
 * its page shows above it and records it on the fragment
 * (`TableFragment.opening`), which every reader takes it from
 * (`tableFragmentMeasure`).
 */

import { paintsCssBorder } from "../../utils/borderCss";
import {
  resolveTableCellPadding,
  type TableBlock,
  type TableCell,
  type TableCellMeasure,
  type TableMeasure,
  type TableRow,
} from "../types";
import type { TableFragmentOpening, TableRowAbove } from "./measureTypes";
import { tableCellEdgeInset } from "./tableBorderBands";
import {
  effectiveCellBottomBorder,
  effectiveCellTopBorder,
  getTableCellBorderInsets,
  type TableCellBorderInsets,
  type TableCellGrid,
} from "./tableCellGrid";

const statedHeight = (height: number | undefined) =>
  height === 0 || Number.isNaN(height) ? undefined : height;

export const exactTableRowHeight = (row: TableRow | undefined) =>
  row?.heightRule === "exact" ? statedHeight(row.height) : undefined;

type TableRowBaseHeightOptions = {
  readonly row: TableRow | undefined;
  /** The row's measured cells; each height is content plus padding. */
  readonly cells: readonly TableCellMeasure[];
  readonly sourceCells: readonly (TableCell | undefined)[];
  readonly insets: (cell: TableCell | undefined) => TableCellBorderInsets;
};

export type TableRowBaseHeight = {
  readonly height: number;
  /** What sets it: the tallest cell, or the row's stated minimum. */
  readonly source: "content" | "minimum";
};

/**
 * A row's height before cell spacing and the rows merged cells close, for a
 * row without an exact height: the tallest cell with its border bands, or
 * the row's stated minimum (`atLeast`, or auto with a value), which counts
 * cell padding and border bands outside it. A merged cell sizes the row it
 * closes instead.
 */
export const tableRowBaseHeight = ({
  row,
  cells,
  sourceCells,
  insets,
}: TableRowBaseHeightOptions): TableRowBaseHeight => {
  let tallest = 0;
  let widestInsets = 0;
  for (const [index, cell] of cells.entries()) {
    const source = sourceCells[index];
    if (Math.trunc(source?.rowSpan ?? 1) > 1) {
      continue;
    }
    const { top: padTop, bottom: padBottom } = resolveTableCellPadding(source);
    const bands = insets(source);
    tallest = Math.max(tallest, cell.height + bands.top + bands.bottom);
    widestInsets = Math.max(
      widestInsets,
      padTop + padBottom + bands.top + bands.bottom,
    );
  }
  const stated = statedHeight(row?.height);
  if (stated === undefined) {
    return { height: tallest, source: "content" };
  }
  const minimum = stated + widestInsets;
  return minimum > tallest
    ? { height: minimum, source: stated > 0 ? "minimum" : "content" }
    : { height: tallest, source: "content" };
};

/**
 * The band an exact-height row (`w:trHeight w:hRule="exact"`) gives up when
 * it opens a continuation: without a top edge of its own, the band its
 * height kept for the previous row's bottom edge goes.
 */
const exactRowBorderDrop = (
  block: TableBlock,
  rowIndex: number,
  grid: TableCellGrid,
): number => {
  if (rowIndex <= 0 || (block.cellSpacing ?? 0) > 0) {
    return 0;
  }
  const row = block.rows[rowIndex];
  if (
    !row ||
    row.hidden ||
    row.cells.some((cell) => {
      const top = effectiveCellTopBorder(cell);
      return top !== undefined && paintsCssBorder(top.style);
    })
  ) {
    return 0;
  }
  let prevRowIndex = rowIndex - 1;
  while (prevRowIndex >= 0 && block.rows[prevRowIndex]?.hidden) {
    prevRowIndex -= 1;
  }
  const prevRowCells = grid.sourceCellsByRow.get(prevRowIndex);
  if (!prevRowCells) {
    return 0;
  }
  let maxBottomWidth = 0;
  for (const cell of new Set(prevRowCells.values())) {
    const bottom = effectiveCellBottomBorder(cell);
    if (bottom !== undefined && paintsCssBorder(bottom.style)) {
      maxBottomWidth = Math.max(maxBottomWidth, tableCellEdgeInset(bottom));
    }
  }
  return maxBottomWidth;
};

type TableFragmentOpeningOptions = {
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly grid: TableCellGrid;
  readonly rowIndex: number;
  /** What the continuation shows above the row: nothing, or a header row. */
  readonly rowAbove: TableRowAbove;
};

/**
 * The row a continuation opens with, sized against the row its page shows
 * above it, which measurement could not know. The row grows by what its
 * cells' top bands need beyond its measured height; an exact-height row keeps
 * its height, less the previous row's bottom band when it opens the page
 * without a top edge of its own. A merged cell starting there grows the last
 * row of its span that can grow, as measurement does. Pagination calls it
 * once per continuation; readers take the result from the fragment.
 */
export const tableFragmentOpening = ({
  block,
  measure,
  grid,
  rowIndex,
  rowAbove,
}: TableFragmentOpeningOptions): TableFragmentOpening => {
  const row = block.rows[rowIndex];
  const heights = new Map<number, number>();
  const heightOf = (index: number): number =>
    heights.get(index) ?? measure.rows[index]?.height ?? 0;
  const opening = (): TableFragmentOpening => ({
    rowIndex,
    rowAbove,
    rows: [...heights].map(([index, height]) => ({ rowIndex: index, height })),
  });
  // Separated borders paint every top edge, wherever the row lands.
  if (!row || row.hidden || (block.cellSpacing ?? 0) > 0) {
    return opening();
  }
  const measured = heightOf(rowIndex);
  const cells = measure.rows[rowIndex]?.cells ?? [];
  const opened = (cell: TableCell | undefined) =>
    getTableCellBorderInsets({
      grid,
      cell,
      rowAbove,
      bordersSeparated: false,
    });
  if (exactTableRowHeight(row) !== undefined) {
    const drop =
      rowAbove.kind === "opensFragment"
        ? exactRowBorderDrop(block, rowIndex, grid)
        : 0;
    if (drop > 0) {
      heights.set(rowIndex, Math.max(0, measured - drop));
    }
  } else {
    // Against the measured height, which already holds the in-flow bands and
    // anything a merged cell added to the row.
    const base = tableRowBaseHeight({
      row,
      cells,
      sourceCells: row.cells,
      insets: opened,
    }).height;
    if (base > measured) {
      heights.set(rowIndex, base);
    }
  }
  // By increasing target row, as measurement resolves merged cells, so a
  // longer span counts what a shorter one already added to the rows they
  // share.
  const merged = row.cells
    .flatMap((cell, index) => {
      const span = Math.trunc(cell.rowSpan ?? 1);
      if (span <= 1) {
        return [];
      }
      const spanEnd = Math.min(block.rows.length, rowIndex + span);
      const target = block.rows
        .slice(rowIndex, spanEnd)
        .findLastIndex(
          (spanned) =>
            !spanned.hidden && exactTableRowHeight(spanned) === undefined,
        );
      return target < 0
        ? []
        : [{ cell, index, spanEnd, targetRow: rowIndex + target }];
    })
    .sort((a, b) => a.targetRow - b.targetRow);
  for (const { cell, index, spanEnd, targetRow } of merged) {
    const bands = opened(cell);
    let slot = 0;
    for (let spanned = rowIndex; spanned < spanEnd; spanned++) {
      slot += heightOf(spanned);
    }
    const deficit =
      (cells[index]?.height ?? 0) + bands.top + bands.bottom - slot;
    if (deficit > 0) {
      heights.set(targetRow, heightOf(targetRow) + deficit);
    }
  }
  return opening();
};
