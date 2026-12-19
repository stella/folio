import { panic } from "better-result";

import { paintsCssBorder } from "../../utils/borderCss";
import type { CellBorderSpec, TableBlock, TableCell, TableRow } from "../types";
import { resolveTableCellPadding } from "../types";
import { tableCellBorderWidth, tableCellEdgeInset } from "./tableBorderBands";
import { startsInBand, type VisibleBand } from "./tableVisibleBand";

export type TableCellGrid = {
  occupiedColumnsByRow: ReadonlyMap<number, ReadonlySet<number>>;
  sourceCellsByRow: ReadonlyMap<number, ReadonlyMap<number, TableCell>>;
  sourceColumnsByCell: ReadonlyMap<TableCell, number>;
  sourceRowByCell: ReadonlyMap<TableCell, number>;
};

export type TableCellPlacement = {
  sourceColumn: number;
  columnSpan: number;
  left: number;
  width: number;
};

export type TableCellPlacements = ReadonlyMap<TableCell, TableCellPlacement>;

type BuildTableCellPlacementsOptions = {
  grid: TableCellGrid;
  columnWidths: readonly number[];
  bidi: boolean;
  /** `w:tblCellSpacing` in pixels; see {@link getTableCellSpacingInsetsX}. */
  cellSpacing?: number | undefined;
};

export type TableCellSpacingInsets = {
  readonly start: number;
  readonly end: number;
};

export type TableCellSpacingInsetsY = {
  readonly top: number;
  readonly bottom: number;
};

const spacingUnit = (cellSpacing: number | undefined): number =>
  cellSpacing !== undefined && Number.isFinite(cellSpacing) && cellSpacing > 0
    ? cellSpacing
    : 0;

/**
 * Logical inline insets of a cell box inside its grid slot under
 * `w:tblCellSpacing` (§17.4.43). The spacing separates every cell from its
 * neighbours and from the table edge: each cell keeps one unit on each side of
 * its slot, and a slot at the table's leading or trailing grid edge keeps one
 * more for the edge itself.
 */
export const getTableCellSpacingInsetsX = (
  cellSpacing: number | undefined,
  sourceColumn: number,
  columnSpan: number,
  columnCount: number,
): TableCellSpacingInsets => {
  const unit = spacingUnit(cellSpacing);
  if (unit === 0) {
    return { start: 0, end: 0 };
  }
  return {
    start: sourceColumn <= 0 ? unit * 2 : unit,
    end: sourceColumn + columnSpan >= columnCount ? unit * 2 : unit,
  };
};

/**
 * Block-direction insets of a cell box inside the rows it spans, the
 * `w:tblCellSpacing` counterpart of {@link getTableCellSpacingInsetsX}: one
 * unit above and below every cell, plus one more at the table's first and
 * last rows.
 */
export const getTableCellSpacingInsetsY = (
  cellSpacing: number | undefined,
  rowIndex: number,
  rowSpan: number,
  rowCount: number,
): TableCellSpacingInsetsY => {
  const unit = spacingUnit(cellSpacing);
  if (unit === 0) {
    return { top: 0, bottom: 0 };
  }
  return {
    top: rowIndex <= 0 ? unit * 2 : unit,
    bottom: rowIndex + Math.max(1, rowSpan) >= rowCount ? unit * 2 : unit,
  };
};

/** Bottom margins extend the exact height of the row where the cells end. */
export const getExactTableRowBottomMargins = (
  rows: readonly TableRow[],
): readonly number[] => {
  if (!rows.some((row) => row.heightRule === "exact" && !row.hidden)) {
    return [];
  }

  const margins = rows.map(() => 0);
  for (const [rowIndex, row] of rows.entries()) {
    if (row.hidden) {
      continue;
    }
    for (const cell of row.cells) {
      const rowSpan = Math.max(1, Math.trunc(cell.rowSpan ?? 1));
      const lastRow = Math.min(rows.length - 1, rowIndex + rowSpan - 1);
      const closingRow = rows[lastRow];
      if (closingRow?.heightRule === "exact" && !closingRow.hidden) {
        const { bottom } = resolveTableCellPadding(cell);
        margins[lastRow] = Math.max(margins[lastRow] ?? 0, bottom);
      }
    }
  }
  return margins;
};

// Bound the inferred grid when the package has no declared column widths.
const MAX_INFERRED_TABLE_COLUMNS = 63;

export const getTableGridColumnCount = (table: TableBlock): number => {
  const declared = table.columnWidths?.length ?? 0;
  if (declared > 0) return declared;
  const firstRow = table.rows.at(0);
  const inferred =
    firstRow?.cells.reduce((sum, cell) => sum + (cell.colSpan ?? 1), 0) ?? 0;
  return Math.min(inferred, MAX_INFERRED_TABLE_COLUMNS);
};

export const buildTableCellGrid = (
  rows: readonly TableRow[],
  columnCount: number,
): TableCellGrid => {
  const occupiedColumnsByRow = new Map<number, Set<number>>();
  const sourceCellsByRow = new Map<number, Map<number, TableCell>>();
  const sourceColumnsByCell = new Map<TableCell, number>();
  const sourceRowByCell = new Map<TableCell, number>();

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    const row = rows[rowIndex];
    if (!row) {
      continue;
    }

    const gridBefore = Math.max(
      0,
      Math.min(columnCount, Math.trunc(row.gridBefore ?? 0)),
    );
    let columnIndex = firstAvailableColumn(
      occupiedColumnsByRow.get(rowIndex),
      gridBefore,
    );
    for (const cell of row.cells) {
      const columnSpan = Math.max(1, Math.trunc(cell.colSpan ?? 1));
      const rowSpan = Math.max(1, Math.trunc(cell.rowSpan ?? 1));
      sourceColumnsByCell.set(cell, columnIndex);
      sourceRowByCell.set(cell, rowIndex);

      const rowEnd = Math.min(rows.length, rowIndex + rowSpan);
      const columnEnd = Math.min(columnCount, columnIndex + columnSpan);
      for (let gridRowIndex = rowIndex; gridRowIndex < rowEnd; gridRowIndex++) {
        const cellsByColumn = getOrCreateCellRow(
          sourceCellsByRow,
          gridRowIndex,
        );
        for (
          let gridColumnIndex = columnIndex;
          gridColumnIndex < columnEnd;
          gridColumnIndex++
        ) {
          cellsByColumn.set(gridColumnIndex, cell);
        }
      }

      if (rowSpan > 1) {
        for (
          let spannedRowIndex = rowIndex + 1;
          spannedRowIndex < rowEnd;
          spannedRowIndex++
        ) {
          const occupied = getOrCreateOccupiedRow(
            occupiedColumnsByRow,
            spannedRowIndex,
          );
          for (
            let gridColumnIndex = columnIndex;
            gridColumnIndex < columnEnd;
            gridColumnIndex++
          ) {
            occupied.add(gridColumnIndex);
          }
        }
      }

      columnIndex = firstAvailableColumn(
        occupiedColumnsByRow.get(rowIndex),
        columnIndex + columnSpan,
      );
    }
  }

  return {
    occupiedColumnsByRow,
    sourceCellsByRow,
    sourceColumnsByCell,
    sourceRowByCell,
  };
};

export const getFirstAvailableColumn = (
  grid: TableCellGrid,
  rowIndex: number,
  startingColumn: number,
): number =>
  firstAvailableColumn(grid.occupiedColumnsByRow.get(rowIndex), startingColumn);

export const getSourceCellAt = (
  grid: TableCellGrid,
  rowIndex: number,
  columnIndex: number,
): TableCell | undefined =>
  grid.sourceCellsByRow.get(rowIndex)?.get(columnIndex);

export const getSourceCellColumn = (
  grid: TableCellGrid,
  cell: TableCell,
): number | undefined => grid.sourceColumnsByCell.get(cell);

/** Resolve all source cells to canonical logical columns and physical boxes. */
export const buildTableCellPlacements = ({
  grid,
  columnWidths,
  bidi,
  cellSpacing,
}: BuildTableCellPlacementsOptions): TableCellPlacements => {
  const columnOffsets = [0];
  for (const columnWidth of columnWidths) {
    columnOffsets.push((columnOffsets.at(-1) ?? 0) + columnWidth);
  }
  const tableWidth = columnOffsets.at(-1) ?? 0;
  const placements = new Map<TableCell, TableCellPlacement>();

  for (const [cell, sourceColumn] of grid.sourceColumnsByCell) {
    if (sourceColumn < 0 || sourceColumn >= columnWidths.length) {
      continue;
    }
    const declaredColumnSpan = Math.max(1, Math.trunc(cell.colSpan ?? 1));
    const columnSpan = Math.min(
      declaredColumnSpan,
      columnWidths.length - sourceColumn,
    );
    const slotLeft = columnOffsets.at(sourceColumn) ?? 0;
    const slotRight = columnOffsets.at(sourceColumn + columnSpan) ?? slotLeft;
    const insets = getTableCellSpacingInsetsX(
      cellSpacing,
      sourceColumn,
      columnSpan,
      columnWidths.length,
    );
    const logicalLeft = Math.min(slotRight, slotLeft + insets.start);
    const logicalRight = Math.max(logicalLeft, slotRight - insets.end);
    const width = logicalRight - logicalLeft;
    placements.set(cell, {
      sourceColumn,
      columnSpan,
      left: bidi ? tableWidth - logicalRight : logicalLeft,
      width,
    });
  }

  return placements;
};

/**
 * Effective top border of a cell: for a vertically merged cell (`w:vMerge`),
 * the top edge belongs to the restart member (index `0`).
 */
export const effectiveCellTopBorder = (
  cell: TableCell | undefined,
): CellBorderSpec | undefined =>
  cell?.rowBorders?.[0]?.top ?? cell?.borders?.top;

/**
 * Effective bottom border of a cell: for a vertically merged cell (`w:vMerge`),
 * the bottom edge belongs to the last spanned member.
 */
export const effectiveCellBottomBorder = (
  cell: TableCell | undefined,
): CellBorderSpec | undefined =>
  cell?.rowBorders?.at(-1)?.bottom ?? cell?.borders?.bottom;

type TableCellTopEdgeOptions = {
  /** `w:tblCellSpacing` separates the cells, so no edge is shared. */
  readonly bordersSeparated: boolean;
  /** The cell's row is the first its fragment paints. */
  readonly opensFragment: boolean;
  readonly aboveCell: TableCell | undefined;
};

/**
 * Whether a cell paints its own top edge: a shared edge belongs to the cell
 * above, which paints it when it has a visible bottom border.
 */
export const tableCellPaintsTopEdge = ({
  bordersSeparated,
  opensFragment,
  aboveCell,
}: TableCellTopEdgeOptions): boolean => {
  const aboveBottom = effectiveCellBottomBorder(aboveCell);
  return (
    bordersSeparated ||
    opensFragment ||
    aboveBottom === undefined ||
    !paintsCssBorder(aboveBottom.style)
  );
};

/**
 * What a fragment paints directly above a row on its page: nothing, when the
 * row opens the fragment, or the row whose cells share its top edge.
 */
export type TableRowAbove =
  | { readonly kind: "opensFragment" }
  | { readonly kind: "row"; readonly rowIndex: number };

type TableRowAboveOptions = {
  readonly rowIndex: number;
  /** The first body row of the fragment. */
  readonly fromRow: number;
  /** The last header row a continuation shows above its body. */
  readonly repeatedHeaderRow: number | undefined;
  /** No earlier body row of the fragment shows on the page. */
  readonly firstShown: boolean;
  /** The row's top, in the coordinates of `visibleBand`. */
  readonly rowTop: number;
  /** What of the fragment the page shows; `undefined` for all of it. */
  readonly visibleBand: VisibleBand | undefined;
};

/**
 * The row above `rowIndex` on its page. A fragment opens at its first body
 * row, or at the first row it shows whole below rows its band cuts away; a
 * continuation's repeated header rows sit directly above that row and own
 * the shared edge.
 */
export const tableRowAbove = ({
  rowIndex,
  fromRow,
  repeatedHeaderRow,
  firstShown,
  rowTop,
  visibleBand,
}: TableRowAboveOptions): TableRowAbove => {
  const opens =
    rowIndex === fromRow ||
    (visibleBand !== undefined &&
      firstShown &&
      startsInBand(visibleBand, rowTop));
  if (!opens) {
    return { kind: "row", rowIndex: rowIndex - 1 };
  }
  return repeatedHeaderRow === undefined
    ? { kind: "opensFragment" }
    : { kind: "row", rowIndex: repeatedHeaderRow };
};

/** The {@link tableCellPaintsTopEdge} neighbour of a cell in `column`. */
export const tableCellNeighbourAbove = (
  grid: TableCellGrid,
  rowAbove: TableRowAbove,
  column: number,
): Pick<TableCellTopEdgeOptions, "opensFragment" | "aboveCell"> => {
  switch (rowAbove.kind) {
    case "opensFragment":
      return { opensFragment: true, aboveCell: undefined };
    case "row":
      return {
        opensFragment: false,
        aboveCell: getSourceCellAt(grid, rowAbove.rowIndex, column),
      };
    default:
      rowAbove satisfies never;
      return panic(`unknown table row neighbour ${String(rowAbove)}`);
  }
};

/**
 * Effective left or right border of a cell alongside `rowIndex`. For a
 * vertically merged cell (`w:vMerge`), each spanned row contributes its own
 * side border.
 */
export const effectiveCellSideBorderAt = (
  grid: TableCellGrid,
  cell: TableCell | undefined,
  side: "left" | "right",
  rowIndex: number,
): CellBorderSpec | undefined => {
  if (!cell) {
    return undefined;
  }
  const rowBorders = cell.rowBorders;
  if (rowBorders && rowBorders.length > 0) {
    const startRow = grid.sourceRowByCell.get(cell) ?? rowIndex;
    const memberIndex = rowIndex - startRow;
    if (memberIndex >= 0 && memberIndex < rowBorders.length) {
      return rowBorders[memberIndex]?.[side];
    }
  }
  return cell.borders?.[side];
};

export type TableCellSideSegment = {
  readonly rowIndex: number;
  /** Offset from the top of the cell box (after `spacingTop`). */
  readonly topOffset: number;
  readonly height: number;
  readonly left: CellBorderSpec | undefined;
  readonly right: CellBorderSpec | undefined;
  readonly drawLeft: boolean;
};

type BuildTableCellSideSegmentsOptions = {
  readonly cell: TableCell;
  readonly rowIndex: number;
  readonly rowSpan: number;
  readonly rowTops: readonly number[];
  readonly spacingTop: number;
  readonly boxHeight: number;
  readonly grid: TableCellGrid;
  readonly leftNeighborColumn: number;
  readonly isFirstColumn: boolean;
  readonly bordersSeparated: boolean;
};

/**
 * Partition a vertically merged cell's left and right edges into one segment
 * per spanned row, aligned to the shared row grid and clamped to the cell's
 * box `[0, boxHeight]` so borders and shading share the exact same grid edges
 * with and without `w:tblCellSpacing`.
 */
export const buildTableCellSideSegments = ({
  cell,
  rowIndex,
  rowSpan,
  rowTops,
  spacingTop,
  boxHeight,
  grid,
  leftNeighborColumn,
  isFirstColumn,
  bordersSeparated,
}: BuildTableCellSideSegmentsOptions): readonly TableCellSideSegment[] => {
  const segments: TableCellSideSegment[] = [];
  const originTop = rowTops[rowIndex] ?? 0;
  for (let memberOffset = 0; memberOffset < rowSpan; memberOffset++) {
    const memberRow = rowIndex + memberOffset;
    const rawTop = (rowTops[memberRow] ?? originTop) - originTop - spacingTop;
    const rawBottom =
      (rowTops[memberRow + 1] ?? rowTops[memberRow] ?? originTop) -
      originTop -
      spacingTop;
    const segTop = Math.max(0, Math.min(boxHeight, rawTop));
    const segBottom = Math.max(segTop, Math.min(boxHeight, rawBottom));
    const segHeight = segBottom - segTop;
    if (segHeight <= 0) {
      continue;
    }
    const leftNeighbor = getSourceCellAt(grid, memberRow, leftNeighborColumn);
    const leftNeighborRight = effectiveCellSideBorderAt(
      grid,
      leftNeighbor,
      "right",
      memberRow,
    );
    const drawLeft =
      bordersSeparated ||
      isFirstColumn ||
      !(
        leftNeighborRight !== undefined &&
        paintsCssBorder(leftNeighborRight.style)
      );
    segments.push({
      rowIndex: memberRow,
      topOffset: segTop,
      height: segHeight,
      left: effectiveCellSideBorderAt(grid, cell, "left", memberRow),
      right: effectiveCellSideBorderAt(grid, cell, "right", memberRow),
      drawLeft,
    });
  }
  return segments;
};

/**
 * The border bands layout reserves inside a cell box, above and below its
 * content. Their sum is the row-height reservation; the content box
 * (`tableCellContentBox.ts`) reads each band, so the two cannot disagree.
 */
export type TableCellBorderInsets = {
  readonly top: number;
  readonly bottom: number;
};

type TableCellBorderInsetsOptions = {
  readonly grid: TableCellGrid;
  readonly cell: TableCell | undefined;
  readonly rowIndex: number;
  readonly bordersSeparated: boolean;
};

export const getTableCellBorderInsets = ({
  grid,
  cell,
  rowIndex,
  bordersSeparated,
}: TableCellBorderInsetsOptions): TableCellBorderInsets => {
  const sourceColumn = cell ? getSourceCellColumn(grid, cell) : undefined;
  const paintsTop = tableCellPaintsTopEdge({
    bordersSeparated,
    opensFragment: rowIndex === 0,
    aboveCell:
      sourceColumn === undefined
        ? undefined
        : getSourceCellAt(grid, rowIndex - 1, sourceColumn),
  });
  return {
    top: paintsTop ? tableCellBorderWidth(effectiveCellTopBorder(cell)) : 0,
    bottom: tableCellBorderWidth(effectiveCellBottomBorder(cell)),
  };
};

/**
 * The band each edge a cell shows paints inside its box, whichever element
 * paints it: the cell itself, a separate bottom rule, a merged cell's per-row
 * side segment (its first row stands for the cell) or a side rule centred on
 * the grid line. Content placement reads them, so it cannot depend on how a
 * painter draws an edge.
 */
export type TableCellEdgeBands = {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
};

type TableCellEdgeBandsOptions = {
  readonly cell: TableCell;
  /** The cell shows its own top edge: no row above on its fragment owns it. */
  readonly drawTop: boolean;
  /** No neighbour on the left owns the shared edge, so the cell shows its own. */
  readonly drawLeft: boolean;
  readonly sideSegments: readonly TableCellSideSegment[] | undefined;
};

export const getTableCellEdgeBands = ({
  cell,
  drawTop,
  drawLeft,
  sideSegments,
}: TableCellEdgeBandsOptions): TableCellEdgeBands => {
  const first = sideSegments?.at(0);
  const sides = first
    ? {
        left: first.drawLeft ? tableCellEdgeInset(first.left) : 0,
        right: tableCellEdgeInset(first.right),
      }
    : {
        left: drawLeft ? tableCellEdgeInset(cell.borders?.left) : 0,
        right: tableCellEdgeInset(cell.borders?.right),
      };
  return {
    top: drawTop ? tableCellEdgeInset(effectiveCellTopBorder(cell)) : 0,
    bottom: tableCellEdgeInset(effectiveCellBottomBorder(cell)),
    left: sides.left,
    right: sides.right,
  };
};

/**
 * Height reduction when an exact-height row (`w:trHeight w:hRule="exact"`)
 * opens a continued table fragment on a new page. Without its own top border
 * or `w:insideH`, the band reserved for the previous row's bottom border is
 * dropped (callers clamp the resulting row height to `>= 0`).
 */
export const continuedExactRowBorderDrop = (
  block: TableBlock,
  rowIndex: number,
  grid?: TableCellGrid,
): number => {
  if (rowIndex <= 0 || (block.cellSpacing ?? 0) > 0) {
    return 0;
  }
  const row = block.rows[rowIndex];
  if (!row || row.hidden || row.heightRule !== "exact") {
    return 0;
  }
  if (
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
  if (prevRowIndex < 0) {
    return 0;
  }
  const resolvedGrid =
    grid ?? buildTableCellGrid(block.rows, getTableGridColumnCount(block));
  const prevRowCells = resolvedGrid.sourceCellsByRow.get(prevRowIndex);
  if (!prevRowCells) {
    return 0;
  }
  let maxBottomWidth = 0;
  const seen = new Set<TableCell>();
  for (const cell of prevRowCells.values()) {
    if (seen.has(cell)) {
      continue;
    }
    seen.add(cell);
    const bottom = effectiveCellBottomBorder(cell);
    if (bottom !== undefined && paintsCssBorder(bottom.style)) {
      maxBottomWidth = Math.max(maxBottomWidth, tableCellBorderWidth(bottom));
    }
  }
  return maxBottomWidth;
};

type CollapsedInteriorLeftInsetOptions = {
  readonly bordersSeparated: boolean;
  readonly isFirstColumn: boolean;
  readonly drawLeft: boolean;
  readonly bidi: boolean;
  readonly ownLeftBorder: CellBorderSpec | undefined;
};

/**
 * Horizontal content inset on the right cell of a collapsed interior edge:
 * clears only the cell's own `w:left`/`w:insideV` width (never the left
 * neighbor's right border), and clears nothing in `w:bidiVisual` tables.
 */
export const collapsedInteriorLeftBorderInset = ({
  bordersSeparated,
  isFirstColumn,
  drawLeft,
  bidi,
  ownLeftBorder,
}: CollapsedInteriorLeftInsetOptions): number => {
  if (bordersSeparated || isFirstColumn || drawLeft || bidi) {
    return 0;
  }
  return ownLeftBorder !== undefined && paintsCssBorder(ownLeftBorder.style)
    ? tableCellBorderWidth(ownLeftBorder)
    : 0;
};

const firstAvailableColumn = (
  occupiedColumns: ReadonlySet<number> | undefined,
  startingColumn: number,
): number => {
  let columnIndex = startingColumn;
  while (occupiedColumns?.has(columnIndex)) {
    columnIndex++;
  }
  return columnIndex;
};

const getOrCreateCellRow = (
  sourceCellsByRow: Map<number, Map<number, TableCell>>,
  rowIndex: number,
): Map<number, TableCell> => {
  const existing = sourceCellsByRow.get(rowIndex);
  if (existing !== undefined) {
    return existing;
  }
  const cellsByColumn = new Map<number, TableCell>();
  sourceCellsByRow.set(rowIndex, cellsByColumn);
  return cellsByColumn;
};

const getOrCreateOccupiedRow = (
  occupiedColumnsByRow: Map<number, Set<number>>,
  rowIndex: number,
): Set<number> => {
  const existing = occupiedColumnsByRow.get(rowIndex);
  if (existing !== undefined) {
    return existing;
  }
  const occupiedColumns = new Set<number>();
  occupiedColumnsByRow.set(rowIndex, occupiedColumns);
  return occupiedColumns;
};
