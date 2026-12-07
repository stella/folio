/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellLineBand` on {@link TableFragment}); every reader (the
 * painters, hit testing, selection) takes each row's part from here, in that
 * row's own coordinates.
 */

import type { TableCell, TableFragment, TableMeasure } from "../types";
import { bandFromOrigin, type VisibleBand } from "./tableVisibleBand";

export type TableFragmentRowClip = VisibleBand & {
  /** Each cell's lines to show, by cell index, when the cut runs per cell. */
  readonly cells?: readonly VisibleBand[];
};

/**
 * How far below the top of its slot a cell's content box starts: the spare
 * height a `w:vAlign` (§17.4.84) of center or bottom puts above it.
 */
export const tableCellAlignmentOffset = (
  cell: Pick<TableCell, "verticalAlign"> | undefined,
  contentHeight: number,
  slotHeight: number,
): number => {
  const spare = Math.max(0, slotHeight - contentHeight);
  if (cell?.verticalAlign === "bottom") {
    return spare;
  }
  return cell?.verticalAlign === "center" ? spare / 2 : 0;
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
  measure: TableMeasure,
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
