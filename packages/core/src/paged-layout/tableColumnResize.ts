import {
  MIN_CELL_WIDTH_TWIPS,
  type TableDragMove,
  type TableDragStep,
  tableDragStep,
} from "../prosemirror/tableResize";

/**
 * Resize a pair of adjacent column widths (in twips) as the boundary handle
 * between them is dragged by `deltaTwips`.
 *
 * For RTL (`w:bidiVisual`) tables the two columns either side of the boundary
 * are visually mirrored — the `left` column paints on the right — so the drag
 * delta is inverted: dragging the handle right grows the visual-left (logical
 * `right`) column and shrinks the visual-right (logical `left`) one, which also
 * keeps the committed boundary under the cursor. Returns the original widths
 * unchanged when either side would drop below `minWidth`.
 * eigenpal/docx-editor#940.
 */
export const resizeColumnPair = (
  left: number,
  right: number,
  deltaTwips: number,
  bidi: boolean,
  minWidth: number,
): { left: number; right: number } => {
  const signedDelta = bidi ? -deltaTwips : deltaTwips;
  const newLeft = left + signedDelta;
  const newRight = right - signedDelta;
  if (newLeft >= minWidth && newRight >= minWidth) {
    return { left: newLeft, right: newRight };
  }
  return { left, right };
};

type ColumnDragStepOptions = TableDragMove & {
  /** The widths either side of the boundary now, in twips. */
  widths: { left: number; right: number };
  bidi: boolean;
};

type ColumnDragStep = Omit<TableDragStep, "twips"> & {
  widths: { left: number; right: number };
};

/** One pointer move of the boundary between two columns. */
export const columnDragStep = ({
  widths: { left, right },
  bidi,
  ...move
}: ColumnDragStepOptions): ColumnDragStep => {
  // The columns painted on either side, mirrored in an RTL table.
  const before = bidi ? right : left;
  const after = bidi ? left : right;
  const { twips, offset, nextAnchor } = tableDragStep({
    ...move,
    least: MIN_CELL_WIDTH_TWIPS - before,
    most: after - MIN_CELL_WIDTH_TWIPS,
  });
  return {
    widths: resizeColumnPair(left, right, twips, bidi, MIN_CELL_WIDTH_TWIPS),
    offset,
    nextAnchor,
  };
};
