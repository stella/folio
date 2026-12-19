/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellLineBand` on {@link TableFragment}), and the row a
 * continuation opens with (`opening`); every reader (the painters, hit
 * testing, selection, field placement) takes the fragment's rows from here.
 */

import { panic } from "better-result";

import type {
  Measure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableFragment,
  TableMeasure,
  TableRowMeasure,
} from "../types";
import type {
  TableCellGap,
  TableFragmentOpening,
  TableRowAbove,
} from "./measureTypes";
import {
  type TableCellContentBox,
  tableCellContentBox,
} from "./tableCellContentBox";
import {
  NO_TABLE_CELL_GAPS,
  type PlacedTableCellMeasure,
} from "./tableCellFlow";
import {
  getSourceCellColumn,
  getTableCellBorderInsets,
  type TableCellGrid,
  tableRowsAboveInFlow,
} from "./tableCellGrid";
import {
  bandFromOrigin,
  startsInBand,
  type VisibleBand,
} from "./tableVisibleBand";

// One brand per placement, so neither can be made from the other by a spread.
const pagePlacedRows: unique symbol = Symbol("tablePagePlacedRows");
const nestedPlacedRows: unique symbol = Symbol("tableNestedPlacedRows");

/** A row as a placement lays it out: its cells with the space it inserted. */
type PlacedTableRowMeasure = Omit<TableRowMeasure, "cells"> & {
  cells: PlacedTableCellMeasure[];
};

type PlacedRows = Omit<TableMeasure, "rows"> & {
  rows: PlacedTableRowMeasure[];
  /** Each row's row above where the table runs unbroken. */
  readonly rowsAboveInFlow: readonly TableRowAbove[];
};

/**
 * A table's measure as pagination lays out its rows on a page: a
 * continuation's opening rows at the heights pagination gave them. Only this
 * module makes one, so a reader cannot place rows from the bare measure.
 */
export type TablePagePlacedMeasure = PlacedRows & {
  readonly [pagePlacedRows]: true;
  readonly placement: "page";
  readonly opening: TableFragmentOpening | undefined;
};

/**
 * A table laid out whole inside a cell or text box: no page places it, and
 * only the box holding it slices it.
 */
export type NestedTablePlacedMeasure = PlacedRows & {
  readonly [nestedPlacedRows]: true;
  readonly placement: "nested";
  readonly opening: undefined;
};

export type TablePlacedMeasure =
  TablePagePlacedMeasure | NestedTablePlacedMeasure;

/** The rows of a table nested in a cell or text box, laid out unbroken. */
export const nestedTableMeasure = (
  block: TableBlock,
  measure: TableMeasure,
): NestedTablePlacedMeasure => ({
  ...measure,
  rows: measure.rows.map((row) => ({
    ...row,
    cells: row.cells.map((cell) => gappedCell(cell, undefined)),
  })),
  rowsAboveInFlow: tableRowsAboveInFlow(block.rows),
  placement: "nested",
  opening: undefined,
  [nestedPlacedRows]: true,
});

type OpenedTableMeasureOptions = {
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly opening: TableFragmentOpening | undefined;
};

/** The rows a page lays out, with the heights a continuation's opening gives. */
export const openedTableMeasure = ({
  block,
  measure,
  opening,
}: OpenedTableMeasureOptions): TablePagePlacedMeasure => {
  const placed = new Map(
    (opening?.rows ?? []).map(({ rowIndex, height }) => [rowIndex, height]),
  );
  const gaps = new Map<string, TableCellGap[]>();
  for (const gap of opening?.gaps ?? []) {
    const key = `${String(gap.rowIndex)}:${String(gap.cellIndex)}`;
    gaps.set(key, [...(gaps.get(key) ?? []), gap]);
  }
  const rows = measure.rows.map((row, rowIndex) => {
    const height = placed.get(rowIndex) ?? row.height;
    const cells = row.cells.map((cell, cellIndex) =>
      gappedCell(cell, gaps.get(`${String(rowIndex)}:${String(cellIndex)}`)),
    );
    return { ...row, height, cells };
  });
  return {
    ...measure,
    rows,
    totalHeight: rows.reduce(
      (total, row, rowIndex) =>
        total + row.height - (measure.rows[rowIndex]?.height ?? 0),
      measure.totalHeight,
    ),
    rowsAboveInFlow: tableRowsAboveInFlow(block.rows),
    placement: "page",
    opening,
    [pagePlacedRows]: true,
  };
};

/** A paragraph measure with `by` more space before one of its lines. */
const gappedParagraph = (
  measure: Measure,
  line: number,
  by: number,
): Measure =>
  measure.kind === "paragraph" && line > 0
    ? {
        ...measure,
        lines: measure.lines.map((measured, index) =>
          index === line
            ? {
                ...measured,
                floatSkipBefore: (measured.floatSkipBefore ?? 0) + by,
              }
            : measured,
        ),
        totalHeight: measure.totalHeight + by,
      }
    : panic("a line gap sits before a paragraph's line after its first");

/**
 * A cell's measure with the gaps a placement inserted: before a paragraph's
 * line, the line's leading skip; before a block, the cell flow's leading
 * spacing for it; after all of it, only its height, so an aligned cell's
 * content keeps its place. Either way only the content from the gap on moves.
 */
const gappedCell = (
  cell: TableCellMeasure,
  gaps: readonly TableCellGap[] | undefined,
): PlacedTableCellMeasure => {
  if (gaps === undefined) {
    return { ...cell, gaps: NO_TABLE_CELL_GAPS };
  }
  let blocks = cell.blocks;
  const blockGaps = new Map<number, number>();
  const lineGaps = new Map<number, ReadonlyMap<number, number>>();
  let height = cell.height;
  for (const { anchor, by } of gaps) {
    height += by;
    switch (anchor.kind) {
      case "line": {
        blocks = blocks.map((measure, index) =>
          index === anchor.block
            ? gappedParagraph(measure, anchor.line, by)
            : measure,
        );
        const lines = new Map(lineGaps.get(anchor.block) ?? []);
        lines.set(anchor.line, (lines.get(anchor.line) ?? 0) + by);
        lineGaps.set(anchor.block, lines);
        break;
      }
      case "block":
        blockGaps.set(anchor.block, (blockGaps.get(anchor.block) ?? 0) + by);
        break;
      case "end":
        break;
      default:
        anchor satisfies never;
        return panic("unhandled table gap anchor");
    }
  }
  return {
    ...cell,
    blocks,
    height,
    gaps: { blocks: blockGaps, lines: lineGaps },
  };
};

type TableFragmentMeasureOptions = {
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TableMeasure;
};

/** The rows as `fragment` lays them out. */
export const tableFragmentMeasure = ({
  fragment,
  block,
  measure,
}: TableFragmentMeasureOptions): TablePagePlacedMeasure =>
  openedTableMeasure({ block, measure, opening: fragment.opening });

type TablePlacedCellOptions = {
  readonly measure: TablePlacedMeasure;
  /** The row the cell starts at. */
  readonly rowIndex: number;
  readonly column: number;
};

/**
 * The row whose cells share a cell's top edge where the placement lays it
 * out: what the page shows above it when the fragment opens the cell, else
 * the row above in the table. Both the painters and the reservation
 * (`getTableCellBorderInsets`) read it.
 */
export const tablePlacedCellAbove = ({
  measure,
  rowIndex,
  column,
}: TablePlacedCellOptions): TableRowAbove =>
  [
    ...(measure.opening?.cells ?? []),
    ...(measure.opening?.cellsAbove ?? []),
  ].find((cell) => cell.rowIndex === rowIndex && cell.column === column)
    ?.rowAbove ??
  measure.rowsAboveInFlow[rowIndex] ??
  panic(`table row ${String(rowIndex)} is outside the placed table`);

type TablePlacedCellContentBoxOptions = {
  readonly measure: TablePlacedMeasure;
  readonly grid: TableCellGrid;
  readonly cell: TableCell;
  /** The row the cell starts at. */
  readonly rowIndex: number;
  readonly measuredHeight: number;
  /** The cell box: the rows it spans less the cell spacing. */
  readonly boxHeight: number;
  readonly bordersSeparated: boolean;
};

/**
 * A cell's content box where the placement lays it out: its top edge band
 * owned as the placement opens it. Every reader placing a cell's content
 * takes it from here.
 */
export const tablePlacedCellContentBox = ({
  measure,
  grid,
  cell,
  rowIndex,
  measuredHeight,
  boxHeight,
  bordersSeparated,
}: TablePlacedCellContentBoxOptions): TableCellContentBox => {
  const placed = {
    measure,
    rowIndex,
    column:
      getSourceCellColumn(grid, cell) ??
      panic("table cell content box: the cell is not in the grid"),
  };
  return tableCellContentBox({
    cell,
    measuredHeight,
    boxHeight,
    insets: getTableCellBorderInsets({
      grid,
      cell,
      rowAbove: tablePlacedCellAbove(placed),
      bordersSeparated,
    }),
  });
};

type NestedTableRowAboveOptions = {
  readonly measure: NestedTablePlacedMeasure;
  readonly rowIndex: number;
  readonly column: number;
  /** No earlier row of the table shows in the slice. */
  readonly firstShown: boolean;
  /** The row's top, in the coordinates of `visibleBand`. */
  readonly rowTop: number;
  /** What of the table the box holding it shows; `undefined` for all of it. */
  readonly visibleBand: VisibleBand | undefined;
};

/**
 * The row above a cell of `rowIndex` as both painters paint a nested table:
 * the first row it shows whole below rows the holding box's slice cuts away
 * opens it.
 */
export const nestedTableRowAbove = ({
  measure,
  rowIndex,
  column,
  firstShown,
  rowTop,
  visibleBand,
}: NestedTableRowAboveOptions): TableRowAbove =>
  visibleBand !== undefined && firstShown && startsInBand(visibleBand, rowTop)
    ? { kind: "opensFragment" }
    : tablePlacedCellAbove({ measure, rowIndex, column });

export type TableFragmentRowClip = VisibleBand & {
  /** Each cell's lines to show, by cell index, when the cut runs per cell. */
  readonly cells?: readonly VisibleBand[];
};

/** Height of rows `[fromRow, toRow)`: a merged cell's slot when it starts at `fromRow`. */
export const tableRowsHeight = (
  measure: TableMeasure,
  fromRow: number,
  toRow: number,
): number => {
  let height = 0;
  for (let r = fromRow; r < Math.min(toRow, measure.rows.length); r++) {
    height += measure.rows[r]?.height ?? 0;
  }
  return height;
};

/**
 * Each row's visible part in its own coordinates, indexed from
 * `fragment.fromRow`; undefined for a fragment that shows its rows whole. A
 * row the band shows nothing of gets an extent outside it.
 */
export function tableFragmentRowClips(
  fragment: TableFragment,
  measure: TablePlacedMeasure,
): readonly TableFragmentRowClip[] | undefined {
  const { fromRow, toRow, topClip, bottomClip, cellLineBand } = fragment;
  if (topClip === undefined && bottomClip === undefined) {
    return undefined;
  }
  const band = {
    top: topClip ?? 0,
    bottom: bottomClip ?? tableRowsHeight(measure, fromRow, toRow),
  };
  const clips: TableFragmentRowClip[] = [];
  for (let r = fromRow; r < toRow; r++) {
    const offset = tableRowsHeight(measure, fromRow, r);
    const cells = cellLineBand?.rows[r - fromRow];
    clips.push({
      ...bandFromOrigin(band, offset),
      ...(cells && {
        cells: cells.map((cell) => bandFromOrigin(cell, offset)),
      }),
    });
  }
  return clips;
}
