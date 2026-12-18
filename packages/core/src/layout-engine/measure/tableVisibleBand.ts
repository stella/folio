/**
 * What a clipped table row shows. A row that continues across flow regions is
 * painted once per region and clipped to that region's slice of it, so a nested
 * row or table wholly outside the slice can stay unbuilt. Both painters share
 * these rules.
 */

import type { TableBlock, TableCell, TableRow } from "../types";
import { isFloatingImageRun, isFloatingTextBoxBlock } from "../types";
import { tableCellInnerBox } from "./tableCellContentBox";
import type { TableCellBorderInsets } from "./tableCellGrid";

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

/** What a cell's box clips of content that overflows it. */
export const TABLE_CELL_CLIP: {
  readonly cellBox: "cellBox";
  readonly flowContent: "flowContent";
} = {
  /** All of it, at the cell's box. */
  cellBox: "cellBox",
  /**
   * Its flow content, at the box inside the border bands and padding: the
   * cell floats content of its own, which paints unclipped above it. Content
   * floating in a nested table stays inside the nested table's own clip and
   * this one.
   */
  flowContent: "flowContent",
} as const;
export type TableCellClipKind =
  (typeof TABLE_CELL_CLIP)[keyof typeof TABLE_CELL_CLIP];

/** The part of a cell's box, from its top, that shows its flow content. */
export type TableCellClip = VisibleBand & { readonly kind: TableCellClipKind };

type TableCellClipOptions = {
  readonly cell: TableCell | undefined;
  readonly boxHeight: number;
  readonly insets: TableCellBorderInsets;
};

/**
 * How a cell's box clips its content, for both painters: the page painter's
 * `overflow: hidden` and the display list's clip group.
 */
export function tableCellClip({
  cell,
  boxHeight,
  insets,
}: TableCellClipOptions): TableCellClip {
  if (cell === undefined || !cellFloatsOwnContent(cell)) {
    return { kind: TABLE_CELL_CLIP.cellBox, top: 0, bottom: boxHeight };
  }
  const { innerTop, innerBottom } = tableCellInnerBox({
    cell,
    boxHeight,
    insets,
  });
  return {
    kind: TABLE_CELL_CLIP.flowContent,
    top: Math.min(innerTop, boxHeight),
    bottom: Math.min(innerBottom, boxHeight),
  };
}
