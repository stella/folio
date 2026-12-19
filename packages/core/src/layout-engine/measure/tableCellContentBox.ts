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
import type {
  TableCellBorderInsets,
  TableCellEdgeBands,
} from "./tableCellGrid";
import type { VisibleBand } from "./tableVisibleBand";

/** Offsets from the top of the cell box. */
export type TableCellContentBox = {
  /** Top of the content's first block. */
  readonly contentTop: number;
  /** Top of the box content aligns in: below the top border band and padding. */
  readonly innerTop: number;
  /** Bottom of that box: above the bottom padding and border band. */
  readonly innerBottom: number;
  /**
   * What of the box shows the cell's content: everything inside its border
   * bands, padding included. Layout reserves no band for the side borders,
   * so the clip spans the box's full width. Both painters clip the content,
   * and content floating in tables nested in it, to exactly this band;
   * content the cell floats of its own paints unclipped above it.
   */
  readonly clip: VisibleBand;
};

type TableCellContentBoxOptions = {
  readonly cell: TableCell | undefined;
  /** The measured cell height: its content plus vertical padding. */
  readonly measuredHeight: number;
  /** The cell box: the rows it spans less the cell spacing. */
  readonly boxHeight: number;
  readonly insets: TableCellBorderInsets;
  /**
   * How far a slice opening below the cell's top moved its content
   * (`tablePlacedCellShift`): the content aligns in the box less that much
   * at its top, so lines an earlier page showed keep their place.
   */
  readonly shift: number;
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
  shift,
}: TableCellContentBoxOptions): TableCellContentBox => {
  const padding = resolveTableCellPadding(cell);
  const innerTop = insets.top + padding.top;
  const innerBottom = Math.max(
    innerTop,
    boxHeight - insets.bottom - padding.bottom,
  );
  const spare = Math.max(
    0,
    boxHeight - insets.top - insets.bottom - measuredHeight,
  );
  const clipTop = Math.min(insets.top, boxHeight);
  return {
    contentTop:
      innerTop +
      shift +
      alignmentOffset(cell?.verticalAlign, Math.max(0, spare - shift)),
    innerTop,
    innerBottom,
    clip: {
      top: clipTop,
      bottom: Math.max(clipTop, boxHeight - insets.bottom),
    },
  };
};

type TableCellTurnCentreOptions = {
  readonly boxWidth: number;
  readonly boxHeight: number;
  readonly bands: TableCellEdgeBands;
};

/**
 * The point a cell's turned content (`w:textDirection` `btLr`, `tbRl`) turns
 * about, from the cell box's corner: the centre between its painted edge
 * bands.
 */
export const tableCellTurnCentre = ({
  boxWidth,
  boxHeight,
  bands,
}: TableCellTurnCentreOptions): { readonly x: number; readonly y: number } => ({
  x: (boxWidth + bands.left - bands.right) / 2,
  y: (boxHeight + bands.top - bands.bottom) / 2,
});
