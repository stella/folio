/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellLineBand` on {@link TableFragment}), and the row a
 * continuation opens with (`opening`); every reader (the painters, hit
 * testing, selection, field placement) takes the fragment's rows from here.
 */

import type {
  TableFragment,
  TableFragmentOpening,
  TableMeasure,
  TableRowAbove,
} from "../types";
import { tableRowAboveInFlow } from "./tableCellGrid";
import { bandFromOrigin, type VisibleBand } from "./tableVisibleBand";

const placedRows: unique symbol = Symbol("tablePlacedRows");

/**
 * A table's measure as one placement lays out its rows: a continuation's
 * opening row at the height pagination gave it. Only this module makes one,
 * so a reader cannot place rows from the bare measure.
 */
export type TablePlacedMeasure = TableMeasure & {
  readonly opening: TableFragmentOpening | undefined;
  readonly [placedRows]: true;
};

/** The rows of a table laid out unbroken, as a nested table is. */
export const unbrokenTableMeasure = (
  measure: TableMeasure,
): TablePlacedMeasure => ({
  ...measure,
  opening: undefined,
  [placedRows]: true,
});

/** The rows with the heights a continuation's opening gives its band. */
export const openedTableMeasure = (
  measure: TableMeasure,
  opening: TableFragmentOpening | undefined,
): TablePlacedMeasure => {
  if (opening === undefined) {
    return unbrokenTableMeasure(measure);
  }
  const placed = new Map(
    opening.rows.map(({ rowIndex, height }) => [rowIndex, height]),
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
    opening,
    [placedRows]: true,
  };
};

/** The rows as `fragment` lays them out. */
export const tableFragmentMeasure = (
  fragment: TableFragment,
  measure: TableMeasure,
): TablePlacedMeasure => openedTableMeasure(measure, fragment.opening);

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
    : tableRowAboveInFlow(rowIndex);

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
