/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellBands` on {@link TableFragment}), and the row a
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
  TableNestedOpenings,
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
  intersectBands,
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
 * A table laid out inside a cell or text box: no page places it, only the
 * box holding it slices it, and a cut through that box opens it as the
 * holding table's fragment records.
 */
export type NestedTablePlacedMeasure = PlacedRows & {
  readonly [nestedPlacedRows]: true;
  readonly placement: "nested";
  readonly opening: TableFragmentOpening | undefined;
};

export type TablePlacedMeasure =
  TablePagePlacedMeasure | NestedTablePlacedMeasure;

/** No table nested in a placed table's cells opens. */
export const NO_NESTED_OPENINGS: TableNestedOpenings = new Map();

/** A table's rows before any opening, which every fragment of it starts from. */
export type TableRowsInFlow = Pick<PlacedRows, "rows" | "rowsAboveInFlow">;

export const tableRowsInFlow = (
  block: TableBlock,
  measure: TableMeasure,
): TableRowsInFlow => ({
  rows: measure.rows.map((row) => {
    const cells = row.cells.map((cell) => gappedCell(cell, undefined));
    return { ...row, cells };
  }),
  rowsAboveInFlow: tableRowsAboveInFlow(block.rows),
});

type OpenedTableMeasureOptions = {
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly opening: TableFragmentOpening | undefined;
  /** {@link tableRowsInFlow} of the same table, for a reader of many fragments. */
  readonly inFlow?: TableRowsInFlow | undefined;
};

const openedRows = ({
  block,
  measure,
  opening,
  inFlow = tableRowsInFlow(block, measure),
}: OpenedTableMeasureOptions): PlacedRows => {
  const placed = new Map(
    (opening?.rows ?? []).map(({ rowIndex, height }) => [rowIndex, height]),
  );
  const gaps = new Map<number, Map<number, TableCellGap[]>>();
  for (const gap of opening?.gaps ?? []) {
    const rowGaps = gaps.get(gap.rowIndex) ?? new Map<number, TableCellGap[]>();
    rowGaps.set(gap.cellIndex, [...(rowGaps.get(gap.cellIndex) ?? []), gap]);
    gaps.set(gap.rowIndex, rowGaps);
  }
  const rows = [...inFlow.rows];
  let { totalHeight } = measure;
  for (const rowIndex of new Set([...placed.keys(), ...gaps.keys()])) {
    const row = measure.rows[rowIndex];
    if (!row) {
      continue;
    }
    const height = placed.get(rowIndex) ?? row.height;
    const rowGaps = gaps.get(rowIndex);
    const cells = row.cells.map((cell, cellIndex) =>
      gappedCell(cell, rowGaps?.get(cellIndex)),
    );
    rows[rowIndex] = { ...row, height, cells };
    totalHeight += height - row.height;
  }
  return {
    ...measure,
    rows,
    totalHeight,
    rowsAboveInFlow: inFlow.rowsAboveInFlow,
  };
};

/**
 * The rows of a table nested in a cell or text box, as the opening the
 * holding table's fragment records for it places them.
 */
export const nestedTableMeasure = (
  options: OpenedTableMeasureOptions,
): NestedTablePlacedMeasure => ({
  ...openedRows(options),
  placement: "nested",
  opening: options.opening,
  [nestedPlacedRows]: true,
});

/** The rows a page lays out, with the heights a continuation's opening gives. */
export const openedTableMeasure = (
  options: OpenedTableMeasureOptions,
): TablePagePlacedMeasure => ({
  ...openedRows(options),
  placement: "page",
  opening: options.opening,
  [pagePlacedRows]: true,
});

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
  readonly inFlow?: TableRowsInFlow | undefined;
};

/** The rows as `fragment` lays them out. */
export const tableFragmentMeasure = ({
  fragment,
  block,
  measure,
  inFlow,
}: TableFragmentMeasureOptions): TablePagePlacedMeasure =>
  openedTableMeasure({ block, measure, opening: fragment.opening, inFlow });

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

export type TableFragmentRowClip = VisibleBand & {
  /** What to show of each cell, by cell index, when the cut runs per cell. */
  readonly cells?: readonly VisibleBand[];
};

type TableCellShownBandOptions = {
  readonly contentBox: TableCellContentBox;
  /** What the page shows of the cell's row, from the row's top. */
  readonly rowClip: TableFragmentRowClip | undefined;
  readonly cellIndex: number;
  /** Top of the cell box inside its row (the `w:tblCellSpacing` inset). */
  readonly boxTop: number;
};

/**
 * What a page shows of a cell's content, from the cell box's top: its content
 * box, which an exact row height can cut, inside the page's slice of the row
 * or cell. Clicks and selection both take it from here.
 */
export const tableCellShownBand = ({
  contentBox,
  rowClip,
  cellIndex,
  boxTop,
}: TableCellShownBandOptions): VisibleBand => {
  const slice = rowClip?.cells?.[cellIndex] ?? rowClip;
  return slice === undefined
    ? contentBox.clip
    : intersectBands(bandFromOrigin(slice, boxTop), contentBox.clip);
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
  const { fromRow, toRow, topClip, bottomClip, cellBands } = fragment;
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
    const cells = cellBands?.[r - fromRow];
    clips.push({
      ...bandFromOrigin(band, offset),
      ...(cells && {
        cells: cells.map((cell) => bandFromOrigin(cell, offset)),
      }),
    });
  }
  return clips;
}
