/**
 * What a table fragment shows of each of its rows. Pagination records a split
 * band's visible part once, in the band's coordinates (`topClip`,
 * `bottomClip`, `cellLineBand` on {@link TableFragment}); every reader (the
 * painters, hit testing, selection) takes each row's part from here, in that
 * row's own coordinates.
 */

import type { TableFragment, TableMeasure } from "../types";

/** A vertical extent in a row's own coordinates. */
export type TableRowExtent = { readonly top: number; readonly bottom: number };

export type TableFragmentRowClip = TableRowExtent & {
  /** Each cell's lines to show, by cell index, when the cut runs per cell. */
  readonly cells?: readonly TableRowExtent[];
};

/**
 * Each row's visible part, indexed from `fragment.fromRow`; undefined for a
 * fragment that shows its rows whole. A row the band shows nothing of gets an
 * empty or out-of-row extent: readers paint and select nothing of it.
 */
export function tableFragmentRowClips(
  fragment: TableFragment,
  measure: TableMeasure,
): readonly TableFragmentRowClip[] | undefined {
  if (fragment.topClip === undefined && fragment.bottomClip === undefined) {
    return undefined;
  }
  let bandHeight = 0;
  for (let r = fragment.fromRow; r < fragment.toRow; r++) {
    bandHeight += measure.rows[r]?.height ?? 0;
  }
  const top = fragment.topClip ?? 0;
  const bottom = fragment.bottomClip ?? bandHeight;
  const clips: TableFragmentRowClip[] = [];
  let offset = 0;
  for (let r = fragment.fromRow; r < fragment.toRow; r++) {
    const rowOffset = offset;
    const cells = fragment.cellLineBand?.rows[r - fragment.fromRow];
    clips.push({
      top: top - rowOffset,
      bottom: bottom - rowOffset,
      ...(cells
        ? {
            cells: cells.map((cell) => ({
              top: cell.top - rowOffset,
              bottom: cell.bottom - rowOffset,
            })),
          }
        : {}),
    });
    offset += measure.rows[r]?.height ?? 0;
  }
  return clips;
}
