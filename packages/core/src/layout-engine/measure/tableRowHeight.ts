/**
 * How tall a table row is. Measurement sizes every row against the unbroken
 * table; pagination sizes the rows a fragment opens cells in again against
 * what its page shows above them and records them on the fragment
 * (`TableFragment.opening`), which every reader takes them from
 * (`tableFragmentMeasure`).
 */

import { panic } from "better-result";

import { paintsCssBorder } from "../../utils/borderCss";
import { BREAK_OFFSET_EPSILON } from "../tableRowBreak";
import {
  resolveTableCellPadding,
  type TableBlock,
  type TableCell,
  type TableCellMeasure,
  type TableRow,
} from "../types";
import type { TableCellOpening, TableRowPlacedHeight } from "./measureTypes";
import { tableCellEdgeInset } from "./tableBorderBands";
import {
  effectiveCellBottomBorder,
  effectiveCellTopBorder,
  getTableCellBorderInsets,
  type TableCellBorderInsets,
  type TableCellGrid,
} from "./tableCellGrid";
import {
  tablePlacedCellAbove,
  type TablePlacedMeasure,
} from "./tableFragmentRows";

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
  /** The rows as the placement lays them out before this opening. */
  readonly measure: TablePlacedMeasure;
  readonly grid: TableCellGrid;
  readonly rowIndex: number;
  /** The row's cells the placement opens; its other cells keep the row above. */
  readonly cells: readonly TableCellOpening[];
  /**
   * Whether an exact-height row opening with nothing above may give up the
   * band its height kept for the previous row's bottom edge: not when a cell
   * crossing the cut above the row would lose that space too.
   */
  readonly exactBand: "drops" | "keeps";
};

/**
 * The heights an opening gives a row and the rows its merged cells close,
 * sized against what the page shows above the cells it opens, which
 * measurement could not know. The row grows by what its cells' top bands need
 * beyond its height; an exact-height row keeps its height, less the previous
 * row's bottom band when every cell opens with nothing above and none has a
 * top edge of its own. A merged cell the opening opens grows the last row of
 * its span that can grow, as measurement does. Pagination records the
 * result on the fragment; readers take it from there.
 */
export const tableFragmentOpening = ({
  block,
  measure,
  grid,
  rowIndex,
  cells: openedCells,
  exactBand,
}: TableFragmentOpeningOptions): readonly TableRowPlacedHeight[] => {
  const row = block.rows[rowIndex];
  const heights = new Map<number, number>();
  const heightOf = (index: number): number =>
    heights.get(index) ?? measure.rows[index]?.height ?? 0;
  const placed = (): readonly TableRowPlacedHeight[] =>
    [...heights].map(([index, height]) => ({ rowIndex: index, height }));
  // Separated borders paint every top edge, wherever the row lands.
  if (!row || row.hidden || (block.cellSpacing ?? 0) > 0) {
    return placed();
  }
  const columnOf = (cell: TableCell | undefined) =>
    cell === undefined
      ? panic("table opening: a measured cell has no source cell")
      : (grid.sourceColumnsByCell.get(cell) ??
        panic("table opening: the cell is not in the grid"));
  const openingOf = (cell: TableCell | undefined) =>
    openedCells.find((opened) => opened.column === columnOf(cell));
  const opened = (cell: TableCell | undefined) =>
    getTableCellBorderInsets({
      grid,
      cell,
      rowAbove:
        openingOf(cell)?.rowAbove ??
        tablePlacedCellAbove({ measure, rowIndex, column: columnOf(cell) }),
      bordersSeparated: false,
    });
  const measured = heightOf(rowIndex);
  const cells = measure.rows[rowIndex]?.cells ?? [];
  if (exactTableRowHeight(row) !== undefined) {
    const drop =
      exactBand === "drops" &&
      row.cells.every(
        (cell) => openingOf(cell)?.rowAbove.kind === "opensFragment",
      )
        ? exactRowBorderDrop(block, rowIndex, grid)
        : 0;
    // Only while the row keeps more than the break tolerance of its own: a
    // row it would empty keeps the band, so a fragment never opens on
    // nothing, nor on less than a cut can land inside.
    if (drop > 0 && measured - drop > BREAK_OFFSET_EPSILON) {
      heights.set(rowIndex, measured - drop);
    }
  } else {
    // Against the row's height so far, which already holds the in-flow bands
    // and anything a merged cell added to the row.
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
      if (span <= 1 || openingOf(cell) === undefined) {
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
  return placed();
};
