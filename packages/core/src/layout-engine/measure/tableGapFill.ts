/**
 * The gaps `w:tblCellSpacing` (§17.4.43) leaves around the cells of a row,
 * which the table's shading (§17.4.32), or the row's `w:tblPrEx` exception to
 * it, fills. A cell keeps its own fill or none: an unshaded cell shows what
 * lies behind the table, so the gaps are painted as rectangles around the
 * cells rather than as one fill under them.
 */

import type { TableCell } from "../types";
import {
  getSourceCellAt,
  getTableCellSpacingInsetsY,
  type TableCellGrid,
  type TableCellPlacements,
  tableCellShownRowSpan,
} from "./tableCellGrid";

/** A filled rectangle, from the table's left edge and the row's top. */
export type TableGapRect = {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
};

type Span = { readonly start: number; readonly end: number };

export type TableRowGapRectsOptions = {
  readonly rowCount: number;
  readonly rowIndex: number;
  /** The row the call shows merged cells down to (`tableCellShownRowSpan`). */
  readonly lastRow: number;
  /** Row tops over the whole table: `rows.length + 1` entries. */
  readonly rowTops: readonly number[];
  readonly grid: TableCellGrid;
  readonly placements: TableCellPlacements;
  readonly columnWidths: readonly number[];
  readonly cellSpacing: number | undefined;
  readonly bidi: boolean;
};

/** The first row a cell covers, walking up while the grid still holds it. */
const cellStartRow = (
  grid: TableCellGrid,
  cell: TableCell,
  rowIndex: number,
  column: number,
): number => {
  let start = rowIndex;
  while (start > 0 && getSourceCellAt(grid, start - 1, column) === cell) {
    start -= 1;
  }
  return start;
};

/** `[from, to]` less `cuts`, which never overlap. */
const subtractSpans = (
  from: number,
  to: number,
  cuts: readonly Span[],
): Span[] => {
  const rest: Span[] = [];
  let cursor = from;
  for (const cut of [...cuts].sort((a, b) => a.start - b.start)) {
    if (cut.start > cursor) {
      rest.push({ start: cursor, end: Math.min(cut.start, to) });
    }
    cursor = Math.max(cursor, cut.end);
  }
  if (cursor < to) {
    rest.push({ start: cursor, end: to });
  }
  return rest.filter(({ start, end }) => end > start);
};

/**
 * The gaps of one row: its band from the slot of its first cell to the slot of
 * its last one, the full row height (which holds the spacing above and below
 * the cells), less every cell box that reaches into it. Columns a row skips by
 * `w:gridBefore` or `w:gridAfter` take no fill. A cell merged down from an
 * earlier row stays a hole in every row it crosses.
 */
export const tableRowGapRects = ({
  rowCount,
  rowIndex,
  lastRow,
  rowTops,
  grid,
  placements,
  columnWidths,
  cellSpacing,
  bidi,
}: TableRowGapRectsOptions): TableGapRect[] => {
  const columnOffsets = [0];
  for (const width of columnWidths) {
    columnOffsets.push((columnOffsets.at(-1) ?? 0) + width);
  }
  const tableWidth = columnOffsets.at(-1) ?? 0;
  const rowTop = rowTops[rowIndex];
  const rowBottom = rowTops[rowIndex + 1];
  const cellsByColumn = grid.sourceCellsByRow.get(rowIndex);
  if (
    rowTop === undefined ||
    rowBottom === undefined ||
    rowBottom <= rowTop ||
    !cellsByColumn
  ) {
    return [];
  }

  const holes: { x: Span; y: Span }[] = [];
  let bandStart = Number.POSITIVE_INFINITY;
  let bandEnd = Number.NEGATIVE_INFINITY;
  for (const cell of new Set(cellsByColumn.values())) {
    const placement = placements.get(cell);
    if (!placement) {
      continue;
    }
    // The band follows the cells' grid slots, not their boxes: a box may be
    // clamped inside a slot narrower than the spacing around it.
    const slotStart = columnOffsets[placement.sourceColumn] ?? 0;
    const slotEnd =
      columnOffsets[placement.sourceColumn + placement.columnSpan] ??
      tableWidth;
    bandStart = Math.min(bandStart, bidi ? tableWidth - slotEnd : slotStart);
    bandEnd = Math.max(bandEnd, bidi ? tableWidth - slotStart : slotEnd);
    const cellLeft = placement.left;
    const cellRight = placement.left + placement.width;

    const startRow = cellStartRow(grid, cell, rowIndex, placement.sourceColumn);
    const rowSpan = tableCellShownRowSpan({
      cell,
      rowIndex: startRow,
      lastRow,
    });
    const endRow = Math.min(rowTops.length - 1, startRow + rowSpan);
    const insetsY = getTableCellSpacingInsetsY(
      cellSpacing,
      startRow,
      rowSpan,
      rowCount,
    );
    const boxTop = (rowTops[startRow] ?? rowTop) + insetsY.top;
    const boxBottom = (rowTops[endRow] ?? rowBottom) - insetsY.bottom;
    const top = Math.max(boxTop, rowTop) - rowTop;
    const bottom = Math.min(boxBottom, rowBottom) - rowTop;
    if (bottom > top && cellRight > cellLeft) {
      holes.push({
        x: { start: cellLeft, end: cellRight },
        y: { start: top, end: bottom },
      });
    }
  }
  if (!(bandEnd > bandStart)) {
    return [];
  }

  // Between two neighbouring cell edges the same cells cover the band, so each
  // slice is the row height less those cells' spans.
  const edges = [
    ...new Set([
      bandStart,
      bandEnd,
      ...holes.flatMap(({ x }) => [x.start, x.end]),
    ]),
  ]
    .filter((edge) => edge >= bandStart && edge <= bandEnd)
    .sort((a, b) => a - b);
  const height = rowBottom - rowTop;
  const rects: TableGapRect[] = [];
  for (let index = 0; index + 1 < edges.length; index += 1) {
    const start = edges[index]!; // SAFETY: index + 1 < edges.length
    const end = edges[index + 1]!; // SAFETY: index + 1 < edges.length
    const covering = holes
      .filter(({ x }) => x.start < end && x.end > start)
      .map(({ y }) => y);
    for (const span of subtractSpans(0, height, covering)) {
      rects.push({
        x: start,
        y: span.start,
        width: end - start,
        height: span.end - span.start,
      });
    }
  }
  return rects;
};
