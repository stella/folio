/**
 * What a clipped table row shows. A row that continues across flow regions is
 * painted once per region and clipped to that region's slice of it, so a nested
 * row or table wholly outside the slice can stay unbuilt. Both painters share
 * these rules.
 */

import type { TableBlock, TableCell, TableRow } from "../types";
import { isFloatingImageRun, isFloatingTextBoxBlock } from "../types";

/** A vertical span in the coordinates of whatever is being painted. */
export type VisibleBand = {
  readonly top: number;
  readonly bottom: number;
};

/** The same band in the coordinates of a child that starts at `origin`. */
export const bandFromOrigin = (
  band: VisibleBand,
  origin: number,
): VisibleBand => ({
  top: band.top - origin,
  bottom: band.bottom - origin,
});

/** The part of `band` that `clip` leaves, empty at `clip`'s nearer edge. */
export const intersectBands = (
  band: VisibleBand,
  clip: VisibleBand,
): VisibleBand => {
  const top = Math.max(band.top, clip.top);
  return { top, bottom: Math.max(top, Math.min(band.bottom, clip.bottom)) };
};

export const isOutsideBand = (
  band: VisibleBand | undefined,
  top: number,
  bottom: number,
): boolean => band !== undefined && (bottom <= band.top || top >= band.bottom);

/**
 * Where a row's paint ends: a merged cell belongs to the row that opens it and
 * reaches through every row it spans. `rowTops` has `rows.length + 1` entries.
 */
export const tableRowPaintBottom = (
  row: TableRow,
  rowIndex: number,
  rowTops: readonly number[],
): number => {
  let widestSpan = 1;
  for (const cell of row.cells) {
    widestSpan = Math.max(widestSpan, cell.rowSpan ?? 1);
  }
  const lastTop = rowTops.length - 1;
  return rowTops[Math.min(lastTop, rowIndex + widestSpan)] ?? 0;
};

/** The cell floats a text box or picture of its own out of its flow. */
const cellFloatsOwnContent = (cell: TableCell): boolean =>
  cell.blocks.some(
    (cellBlock) =>
      (cellBlock.kind === "textBox" && isFloatingTextBoxBlock(cellBlock)) ||
      (cellBlock.kind === "paragraph" &&
        cellBlock.runs.some(
          (run) => run.kind === "image" && isFloatingImageRun(run),
        )),
  );

/** Floating cell content can paint outside the row it is anchored in. */
export function tableHasFloatingCellContent(block: TableBlock): boolean {
  return block.rows.some((row) =>
    row.cells.some(
      (cell) =>
        cellFloatsOwnContent(cell) ||
        cell.blocks.some(
          (cellBlock) =>
            cellBlock.kind === "table" &&
            tableHasFloatingCellContent(cellBlock),
        ),
    ),
  );
}
