/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellLineBand` on {@link TableFragment}), and the row a
 * continuation opens with (`opening`); every reader (the painters, hit
 * testing, selection, field placement) takes the fragment's rows from here.
 */

import { panic } from "better-result";

import type { TableBlock, TableFragment, TableMeasure } from "../types";
import type { TableFragmentOpening, TableRowAbove } from "./measureTypes";
import { tableRowsAboveInFlow } from "./tableCellGrid";
import {
  bandFromOrigin,
  startsInBand,
  type VisibleBand,
} from "./tableVisibleBand";

// One brand per placement, so neither can be made from the other by a spread.
const pagePlacedRows: unique symbol = Symbol("tablePagePlacedRows");
const nestedPlacedRows: unique symbol = Symbol("tableNestedPlacedRows");

type PlacedRows = TableMeasure & {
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
  const rows = measure.rows.map((row, rowIndex) => {
    const height = placed.get(rowIndex);
    return height === undefined ? row : { ...row, height };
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

/**
 * The row whose cells share a row's top edge where the placement lays it
 * out, as the reservation reads it (`getTableCellBorderInsets`).
 */
export const tablePlacedRowAbove = (
  measure: TablePlacedMeasure,
  rowIndex: number,
): TableRowAbove =>
  measure.opening?.rowIndex === rowIndex
    ? measure.opening.rowAbove
    : (measure.rowsAboveInFlow[rowIndex] ??
      panic(`table row ${String(rowIndex)} is outside the placed table`));

type NestedTableRowAboveOptions = {
  readonly measure: NestedTablePlacedMeasure;
  readonly rowIndex: number;
  /** No earlier row of the table shows in the slice. */
  readonly firstShown: boolean;
  /** The row's top, in the coordinates of `visibleBand`. */
  readonly rowTop: number;
  /** What of the table the box holding it shows; `undefined` for all of it. */
  readonly visibleBand: VisibleBand | undefined;
};

/**
 * The row above `rowIndex` as both painters paint a nested table: the first
 * row it shows whole below rows the holding box's slice cuts away opens it.
 * A table a page places takes its rows above from {@link pageTableRowAbove}.
 */
export const nestedTableRowAbove = ({
  measure,
  rowIndex,
  firstShown,
  rowTop,
  visibleBand,
}: NestedTableRowAboveOptions): TableRowAbove =>
  visibleBand !== undefined && firstShown && startsInBand(visibleBand, rowTop)
    ? { kind: "opensFragment" }
    : tablePlacedRowAbove(measure, rowIndex);

type PageTableRowAboveOptions = {
  readonly block: TableBlock;
  readonly measure: TablePagePlacedMeasure;
  readonly rowIndex: number;
  /** The fragment's first row, which its placement opens. */
  readonly fromRow: number;
  /** What a later slice of the fragment's first band cuts away above it. */
  readonly topClip: number;
  /** Header rows the fragment repeats above its body. */
  readonly headerRowCount: number;
  /** No earlier body row of the fragment shows. */
  readonly firstShown: boolean;
  /** The row's top, in the coordinates of `visibleBand`. */
  readonly rowTop: number;
  /** What of the body the page shows; `undefined` for all of it. */
  readonly visibleBand: VisibleBand | undefined;
};

/**
 * The row above `rowIndex` as both painters paint a table a page places. A
 * later slice of a split band paints the first row it shows whole, starting
 * below the rows the cut took, as opening the page: under the repeated header
 * rows, or with nothing above. Its content still sits where the placement
 * reserves ({@link tablePlacedRowAbove}).
 */
export const pageTableRowAbove = ({
  block,
  measure,
  rowIndex,
  fromRow,
  topClip,
  headerRowCount,
  firstShown,
  rowTop,
  visibleBand,
}: PageTableRowAboveOptions): TableRowAbove => {
  if (
    rowIndex === fromRow ||
    topClip <= 0 ||
    visibleBand === undefined ||
    !firstShown ||
    !startsInBand(visibleBand, rowTop)
  ) {
    return tablePlacedRowAbove(measure, rowIndex);
  }
  const headerRow = block.rows
    .slice(0, headerRowCount)
    .findLastIndex((row) => !row.hidden);
  return headerRow < 0
    ? { kind: "opensFragment" }
    : { kind: "row", rowIndex: headerRow };
};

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
