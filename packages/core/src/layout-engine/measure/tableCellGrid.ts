import { panic } from "better-result";

import { paintsCssBorder } from "../../utils/borderCss";
import type {
  CellBorders,
  CellBorderSpec,
  TableBlock,
  TableCell,
  TableRow,
} from "../types";
import { resolveTableCellPadding } from "../types";
import type { TableRowAbove } from "./measureTypes";
import { tableCellEdgeInset } from "./tableBorderBands";

export type TableCellGrid = {
  occupiedColumnsByRow: ReadonlyMap<number, ReadonlySet<number>>;
  sourceCellsByRow: ReadonlyMap<number, ReadonlyMap<number, TableCell>>;
  sourceColumnsByCell: ReadonlyMap<TableCell, number>;
  sourceRowByCell: ReadonlyMap<TableCell, number>;
  /** Rows that paint nothing (`TableRow.hidden`). */
  hiddenRows: ReadonlySet<number>;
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

/** A merge a hidden row starts that covers a shown row, if any. */
const hiddenMergeStart = (
  rows: readonly TableRow[],
): { readonly rowIndex: number; readonly cell: TableCell } | undefined => {
  for (const [rowIndex, row] of rows.entries()) {
    if (row.hidden !== true) {
      continue;
    }
    for (const cell of row.cells) {
      if (firstShownRowCovered(rows, rowIndex, cell) !== undefined) {
        return { rowIndex, cell };
      }
    }
  }
  return undefined;
};

/** The first shown row after `rowIndex` that `cell`'s merge covers. */
const firstShownRowCovered = (
  rows: readonly TableRow[],
  rowIndex: number,
  cell: TableCell,
): number | undefined => {
  const rowEnd = Math.min(
    rows.length,
    rowIndex + Math.max(1, Math.trunc(cell.rowSpan ?? 1)),
  );
  for (let covered = rowIndex + 1; covered < rowEnd; covered++) {
    if (rows[covered]?.hidden !== true) {
      return covered;
    }
  }
  return undefined;
};

/**
 * Every reader takes a cell's rows from here, and a hidden row paints none
 * of its cells: a merge a hidden row starts must already show from the
 * first shown row it covers ({@link tableRowsShowingHiddenMergeStarts}).
 */
export const buildTableCellGrid = (
  rows: readonly TableRow[],
  columnCount: number,
): TableCellGrid => {
  const hidden = hiddenMergeStart(rows);
  if (hidden !== undefined) {
    return panic(
      `table cell ${String(hidden.cell.id)}: a merge hidden row ${String(hidden.rowIndex)} starts covers a shown row`,
    );
  }
  return placeTableCells(rows, columnCount);
};

const placeTableCells = (
  rows: readonly TableRow[],
  columnCount: number,
): TableCellGrid => {
  const occupiedColumnsByRow = new Map<number, Set<number>>();
  const sourceCellsByRow = new Map<number, Map<number, TableCell>>();
  const sourceColumnsByCell = new Map<TableCell, number>();
  const sourceRowByCell = new Map<TableCell, number>();
  const hiddenRows = new Set<number>();

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    const row = rows[rowIndex];
    if (!row) {
      continue;
    }
    if (row.hidden === true) {
      hiddenRows.add(rowIndex);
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
    hiddenRows,
  };
};

/** The member borders a merge keeps from `fromMember` on, under its own top. */
const trailingRowBorders = (
  rowBorders: readonly (CellBorders | undefined)[],
  fromMember: number,
): (CellBorders | undefined)[] => {
  const [first, ...rest] = rowBorders.slice(fromMember);
  const { top: _memberTop, ...sides } = first ?? {};
  const top = rowBorders.at(0)?.top;
  return [top === undefined ? sides : { ...sides, top }, ...rest];
};

/** A one-row cell's borders: the merge's diagonals, the member's edges. */
const shownMemberBorders = (
  borders: CellBorders | undefined,
  member: CellBorders | undefined,
): CellBorders => {
  const { topLeftToBottomRight, topRightToBottomLeft } = borders ?? {};
  const { top, bottom, left, right } = member ?? {};
  return Object.fromEntries(
    Object.entries({
      top,
      bottom,
      left,
      right,
      topLeftToBottomRight,
      topRightToBottomLeft,
    }).filter(([, spec]) => spec !== undefined),
  );
};

/**
 * The rows with each merge a hidden row (`w:trPr/w:hidden`) starts moved to
 * the first shown row it covers. A hidden row paints nothing, so the merge
 * shows from there: its content, its top edge and the rows left of its span.
 * A merge continues only through a cell at its column, never through a row's
 * `gridBefore`, so the moved cell takes its own column in the shown row.
 */
export const tableRowsShowingHiddenMergeStarts = (
  rows: readonly TableRow[],
  columnCount: number,
): TableRow[] => {
  if (hiddenMergeStart(rows) === undefined) {
    return [...rows];
  }
  const columns = new Map(
    placeTableCells(rows, columnCount).sourceColumnsByCell,
  );
  const columnOf = (cell: TableCell): number =>
    columns.get(cell) ??
    panic(`table cell ${String(cell.id)} is not in the grid`);
  const cellsByRow = rows.map((row) => [...row.cells]);
  for (const [rowIndex, row] of rows.entries()) {
    if (row.hidden !== true) {
      continue;
    }
    for (const cell of row.cells) {
      const shownRow = firstShownRowCovered(rows, rowIndex, cell);
      if (shownRow === undefined) {
        continue;
      }
      const rowSpan =
        rowIndex + Math.max(1, Math.trunc(cell.rowSpan ?? 1)) - shownRow;
      const { rowSpan: _hiddenSpan, rowBorders, ...rest } = cell;
      const members =
        rowBorders === undefined
          ? undefined
          : trailingRowBorders(rowBorders, shownRow - rowIndex);
      const shown: TableCell =
        rowSpan > 1
          ? {
              ...rest,
              rowSpan,
              ...(members === undefined ? {} : { rowBorders: members }),
            }
          : {
              ...rest,
              // A single row paints `borders` alone: its sides are the
              // shown member's, not the hidden restart's.
              ...(members === undefined
                ? {}
                : { borders: shownMemberBorders(cell.borders, members.at(0)) }),
            };
      columns.set(shown, columnOf(cell));
      cellsByRow[rowIndex] = (cellsByRow[rowIndex] ?? []).filter(
        (kept) => kept !== cell,
      );
      const target = cellsByRow[shownRow] ?? [];
      const at = target.filter(
        (placed) => columnOf(placed) < columnOf(cell),
      ).length;
      cellsByRow[shownRow] = target.toSpliced(at, 0, shown);
    }
  }
  return rows.map((row, rowIndex) => {
    const cells = cellsByRow[rowIndex] ?? row.cells;
    return cells.length === row.cells.length &&
      cells.every((cell, index) => cell === row.cells[index])
      ? row
      : { ...row, cells };
  });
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

/**
 * Whether `cell` spans a shown row after `rowIndex`. A page that shows the
 * cell only down to `rowIndex` cuts it short there, and the cut shows no
 * bottom: a repeated header does, which stops at its own rows.
 */
export const tableCellSpansShownRowAfter = (
  grid: TableCellGrid,
  cell: TableCell,
  rowIndex: number,
): boolean => {
  const column =
    grid.sourceColumnsByCell.get(cell) ??
    panic("table cell span: the cell is not in the grid");
  for (
    let spanned = rowIndex + 1;
    grid.sourceCellsByRow.get(spanned)?.get(column) === cell;
    spanned++
  ) {
    if (!grid.hiddenRows.has(spanned)) {
      return true;
    }
  }
  return false;
};

type TableCellShownRowSpanOptions = {
  readonly cell: TableCell;
  /** The row the cell starts in. */
  readonly rowIndex: number;
  /** The last row the call shows. */
  readonly lastRow: number;
};

/**
 * How many rows of `cell`'s span a call shows: a repeated header shows its
 * cells only down to its own last row.
 */
export const tableCellShownRowSpan = ({
  cell,
  rowIndex,
  lastRow,
}: TableCellShownRowSpanOptions): number =>
  Math.max(1, Math.min(Math.trunc(cell.rowSpan ?? 1), lastRow + 1 - rowIndex));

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
 * The {@link tableCellPaintsTopEdge} neighbour of a cell in `column` under
 * `rowAbove`. A cell above shares the edge only where the page shows its
 * bottom: in flow every row between it and the row below is hidden, but a
 * repeated header cuts short a cell that spans on into the body
 * ({@link tableCellSpansShownRowAfter}).
 */
export const tableCellNeighbourAbove = (
  grid: TableCellGrid,
  rowAbove: TableRowAbove,
  column: number,
): Pick<TableCellTopEdgeOptions, "opensFragment" | "aboveCell"> => {
  switch (rowAbove.kind) {
    case "opensFragment":
      return { opensFragment: true, aboveCell: undefined };
    case "row": {
      const aboveCell = getSourceCellAt(grid, rowAbove.rowIndex, column);
      return {
        opensFragment: false,
        aboveCell:
          aboveCell === undefined ||
          tableCellSpansShownRowAfter(grid, aboveCell, rowAbove.rowIndex)
            ? undefined
            : aboveCell,
      };
    }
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
const buildTableCellSideSegments = ({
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
  /**
   * The row above as the cell's page shows it: a fragment's reader passes
   * its own, measurement the unbroken table's (`tableRowsAboveInFlow`).
   */
  readonly rowAbove: TableRowAbove;
  readonly bordersSeparated: boolean;
};

export const getTableCellBorderInsets = ({
  grid,
  cell,
  rowAbove,
  bordersSeparated,
}: TableCellBorderInsetsOptions): TableCellBorderInsets => {
  const sourceColumn = cell ? getSourceCellColumn(grid, cell) : undefined;
  // A cell the grid does not hold is a copy of the table's own (one spacing
  // resolution made, say): its neighbour above would be lost, and with it
  // who owns the shared edge.
  if (cell && sourceColumn === undefined) {
    return panic("table cell border insets: the cell is not in the grid");
  }
  const paintsTop = tableCellPaintsTopEdge({
    bordersSeparated,
    ...(sourceColumn === undefined
      ? {
          opensFragment: rowAbove.kind === "opensFragment",
          aboveCell: undefined,
        }
      : tableCellNeighbourAbove(grid, rowAbove, sourceColumn)),
  });
  return {
    top: paintsTop ? tableCellEdgeInset(effectiveCellTopBorder(cell)) : 0,
    bottom: tableCellEdgeInset(effectiveCellBottomBorder(cell)),
  };
};

/**
 * Each row's row above in the table laid out on one page: the nearest row
 * shown above it, since a hidden row paints no edge to share.
 */
export const tableRowsAboveInFlow = (
  rows: readonly TableRow[],
): TableRowAbove[] => {
  let shownRow: number | undefined;
  return rows.map((row, rowIndex): TableRowAbove => {
    const above: TableRowAbove =
      shownRow === undefined
        ? { kind: "opensFragment" }
        : { kind: "row", rowIndex: shownRow };
    if (!row.hidden) {
      shownRow = rowIndex;
    }
    return above;
  });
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
  /** The top and bottom bands, as the cell's page reserves them. */
  readonly insets: TableCellBorderInsets;
  /** No neighbour on the left owns the shared edge, so the cell shows its own. */
  readonly drawLeft: boolean;
  readonly sideSegments: readonly TableCellSideSegment[] | undefined;
};

const tableCellSideBands = ({
  cell,
  drawLeft,
  sideSegments,
}: Omit<TableCellEdgeBandsOptions, "insets">): Pick<
  TableCellEdgeBands,
  "left" | "right"
> => {
  const first = sideSegments?.at(0);
  return first
    ? {
        left: first.drawLeft ? tableCellEdgeInset(first.left) : 0,
        right: tableCellEdgeInset(first.right),
      }
    : {
        left: drawLeft ? tableCellEdgeInset(cell.borders?.left) : 0,
        right: tableCellEdgeInset(cell.borders?.right),
      };
};

export const getTableCellEdgeBands = ({
  insets,
  ...sides
}: TableCellEdgeBandsOptions): TableCellEdgeBands => ({
  top: insets.top,
  bottom: insets.bottom,
  ...tableCellSideBands(sides),
});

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
const collapsedInteriorLeftBorderInset = ({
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
    ? tableCellEdgeInset(ownLeftBorder)
    : 0;
};

const paintsBorder = (border: CellBorderSpec | undefined): boolean =>
  border !== undefined && paintsCssBorder(border.style);

type TableCellSidesOptions = {
  readonly grid: TableCellGrid;
  readonly cell: TableCell;
  readonly placement: TableCellPlacement;
  readonly columnCount: number;
  readonly bidi: boolean;
  readonly bordersSeparated: boolean;
  readonly rowIndex: number;
  readonly rowSpan: number;
  /** Each row's top, at least for the rows the cell covers. */
  readonly rowTops: readonly number[] | undefined;
  readonly spacingTop: number;
  readonly boxHeight: number;
};

export type TableCellSides = {
  /** Whether the cell, not its left neighbour, draws the edge between them. */
  readonly drawLeft: boolean;
  /** One per row of a merged cell whose rows state their own borders. */
  readonly sideSegments: readonly TableCellSideSegment[] | undefined;
  /** What the content clears of a left edge the neighbour draws. */
  readonly collapsedLeftInset: number;
  /** Left edge of the cell's upright content, from the cell box's. */
  readonly contentLeft: number;
};

/**
 * Which side edges a cell draws and where its content starts beside them. Both
 * painters and every reader of positions in a cell take them from here.
 */
export const tableCellSides = ({
  grid,
  cell,
  placement: { sourceColumn, columnSpan },
  columnCount,
  bidi,
  bordersSeparated,
  rowIndex,
  rowSpan,
  rowTops,
  spacingTop,
  boxHeight,
}: TableCellSidesOptions): TableCellSides => {
  // Sides are visual: right to left, the logical last column is the leftmost.
  const isFirstColumn = bidi
    ? sourceColumn + columnSpan >= columnCount
    : sourceColumn === 0;
  const leftNeighborColumn = bidi
    ? sourceColumn + columnSpan
    : sourceColumn - 1;
  const drawLeft =
    bordersSeparated ||
    isFirstColumn ||
    !paintsBorder(
      effectiveCellSideBorderAt(
        grid,
        getSourceCellAt(grid, rowIndex, leftNeighborColumn),
        "right",
        rowIndex,
      ),
    );
  const sideSegments =
    rowSpan > 1 && rowTops && cell.rowBorders !== undefined
      ? buildTableCellSideSegments({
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
        })
      : undefined;
  const firstSegment = sideSegments?.at(0);
  const collapsedLeftInset = collapsedInteriorLeftBorderInset({
    bordersSeparated,
    isFirstColumn,
    drawLeft: firstSegment ? firstSegment.drawLeft : drawLeft,
    bidi,
    ownLeftBorder: firstSegment
      ? firstSegment.left
      : effectiveCellSideBorderAt(grid, cell, "left", rowIndex),
  });
  return {
    drawLeft,
    sideSegments,
    collapsedLeftInset,
    contentLeft:
      tableCellSideBands({ cell, drawLeft, sideSegments }).left +
      collapsedLeftInset +
      resolveTableCellPadding(cell).left,
  };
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
