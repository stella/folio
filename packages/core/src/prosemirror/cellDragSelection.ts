/**
 * When a pointer drag that starts in a table cell selects cells instead of
 * text, so multi-cell commands (delete row or column, fill, merge) are
 * reachable by dragging. Pure steps over the document; the pointer gesture
 * holds the state and the adapters apply the selection.
 */

import type { Node as PMNode } from "prosemirror-model";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";

/** Pixels a drag goes on past the end of a cell's text to select the cell. */
export const CELL_SELECT_OVERFLOW_PX = 5;

/**
 * The position before the `tableCell`/`tableHeader` enclosing `pmPos` (what
 * `CellSelection` resolves against), or null outside a table cell.
 */
export const findCellPos = (doc: PMNode, pmPos: number): number | null => {
  // A painted position can outlive the document it was painted from.
  if (pmPos < 0 || pmPos > doc.content.size) return null;
  const $pos = doc.resolve(pmPos);
  for (let depth = $pos.depth; depth > 0; depth--) {
    const { name } = $pos.node(depth).type;
    if (name === "tableCell" || name === "tableHeader")
      return $pos.before(depth);
  }
  return null;
};

/** Dispatch a `CellSelection` spanning the two cell positions. */
export function applyCellSelection(
  view: EditorView,
  anchorCellPos: number,
  headCellPos: number,
): boolean {
  try {
    const $a = view.state.doc.resolve(anchorCellPos);
    const $h = view.state.doc.resolve(headCellPos);
    view.dispatch(view.state.tr.setSelection(new CellSelection($a, $h)));
    return true;
  } catch {
    // Positions no longer resolve to cells (e.g. not inside a table).
    return false;
  }
}

/**
 * What turns a drag that starts in a cell into a cell selection: reaching
 * another cell or going on past the cell's text, or any move at all.
 */
export type CellDragStart = "pastText" | "firstMove";

export type CellDrag = {
  anchorCellPos: number;
  /**
   * The last text position of the anchor cell. A drag that has not come this
   * far and stays on one position has not crossed a glyph yet; it is not past
   * the text.
   */
  contentEnd: number;
  start: CellDragStart;
  /** The last position the drag was at while it selected text. */
  lastPmPos: number | null;
  /** Where the pointer was when the drag stopped advancing at the text's end. */
  overflowX: number | null;
};

type BeginCellDragOptions = {
  doc: PMNode;
  pmPos: number;
  start: CellDragStart;
};

/** The cell drag a press at `pmPos` can become, or null outside a table. */
export const beginCellDrag = ({
  doc,
  pmPos,
  start,
}: BeginCellDragOptions): CellDrag | null => {
  const anchorCellPos = findCellPos(doc, pmPos);
  const cell = anchorCellPos === null ? null : doc.nodeAt(anchorCellPos);
  if (anchorCellPos === null || cell === null) return null;
  return {
    anchorCellPos,
    // Before the closing tokens of the cell and of its last block.
    contentEnd: anchorCellPos + cell.nodeSize - 2,
    start,
    lastPmPos: null,
    overflowX: null,
  };
};

type ContinueCellDragOptions = {
  doc: PMNode;
  pmPos: number;
  clientX: number;
  /** What the drag selects so far. */
  selecting: "text" | "cells";
};

type CellDragStep = {
  drag: CellDrag;
  /** The cell the selection now reaches, or null while it selects text. */
  headCellPos: number | null;
};

export const continueCellDrag = (
  drag: CellDrag,
  { doc, pmPos, clientX, selecting }: ContinueCellDragOptions,
): CellDragStep => {
  const { anchorCellPos } = drag;
  const cellPos = findCellPos(doc, pmPos);
  if (drag.start === "firstMove") return { drag, headCellPos: cellPos };
  if (cellPos !== null && selecting === "cells")
    return { drag, headCellPos: cellPos };
  if (cellPos !== null && cellPos !== anchorCellPos)
    return { drag: { ...drag, overflowX: null }, headCellPos: cellPos };
  // Only a pointer still in its cell can be past that cell's text.
  if (
    cellPos !== anchorCellPos ||
    pmPos < drag.contentEnd ||
    pmPos !== drag.lastPmPos
  )
    return {
      drag: { ...drag, lastPmPos: pmPos, overflowX: null },
      headCellPos: null,
    };
  if (drag.overflowX === null)
    return { drag: { ...drag, overflowX: clientX }, headCellPos: null };
  if (Math.abs(clientX - drag.overflowX) < CELL_SELECT_OVERFLOW_PX)
    return { drag, headCellPos: null };
  return { drag: { ...drag, overflowX: null }, headCellPos: anchorCellPos };
};
