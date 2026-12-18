/**
 * Where a table cell's content sits inside its cell box. Layout reserves the
 * cell's border bands in the row height (`getTableCellBorderInsets`), so the
 * content box lies inside them and inside the cell padding; a `w:vAlign`
 * (§17.4.84) of center or bottom distributes what is left of that box. Every
 * reader that places cell content (the painters, selection, click mapping,
 * row breaking) takes its offsets from here.
 */

import { panic } from "better-result";

import { resolveTableCellPadding, type TableCell } from "../types";
import type { TableCellBorderInsets } from "./tableCellGrid";

/** Offsets from the top of the cell box. */
type TableCellInnerBox = {
  /** Top of the box content aligns and clips in: below the top border band and padding. */
  readonly innerTop: number;
  /** Bottom of that box: above the bottom padding and border band. */
  readonly innerBottom: number;
};

type TableCellInnerBoxOptions = {
  readonly cell: TableCell | undefined;
  /** The cell box: the rows it spans less the cell spacing. */
  readonly boxHeight: number;
  readonly insets: TableCellBorderInsets;
};

/** The box inside a cell's border bands and padding. */
export const tableCellInnerBox = ({
  cell,
  boxHeight,
  insets,
}: TableCellInnerBoxOptions): TableCellInnerBox => {
  const padding = resolveTableCellPadding(cell);
  const innerTop = insets.top + padding.top;
  return {
    innerTop,
    innerBottom: Math.max(innerTop, boxHeight - insets.bottom - padding.bottom),
  };
};

type TableCellContentBox = TableCellInnerBox & {
  /** Top of the content's first block. */
  readonly contentTop: number;
  /** How far the measured content runs past the box inside the border bands. */
  readonly overflowPx: number;
};

type TableCellContentBoxOptions = TableCellInnerBoxOptions & {
  /** The measured cell height: its content plus vertical padding. */
  readonly measuredHeight: number;
};

const alignmentOffset = (
  verticalAlign: TableCell["verticalAlign"],
  spare: number,
): number => {
  switch (verticalAlign) {
    case "bottom":
      return spare;
    case "center":
      return spare / 2;
    case "top":
    case undefined:
      return 0;
    default:
      verticalAlign satisfies never;
      return panic(`Unknown cell vertical alignment: ${String(verticalAlign)}`);
  }
};

export const tableCellContentBox = ({
  cell,
  measuredHeight,
  boxHeight,
  insets,
}: TableCellContentBoxOptions): TableCellContentBox => {
  const inner = tableCellInnerBox({ cell, boxHeight, insets });
  const room = boxHeight - insets.top - insets.bottom;
  const spare = Math.max(0, room - measuredHeight);
  return {
    ...inner,
    contentTop: inner.innerTop + alignmentOffset(cell?.verticalAlign, spare),
    overflowPx: Math.max(0, measuredHeight - room),
  };
};
