/**
 * Spans of the document a reader meets as one piece: the caret never rests
 * inside one, and a selection covers it whole or not at all. The text itself
 * stays ordinary text, so saving, copying, undo and tracked changes need no
 * case of their own.
 */

import { type Selection, TextSelection } from "prosemirror-state";

export type AtomicRange = {
  /** Inclusive doc position of the span start. */
  from: number;
  /** Exclusive doc position of the span end. */
  to: number;
};

/**
 * On a transaction that only changes what is shown while an input method
 * composes: the browser holds its caret there, wherever a span appears.
 */
export const HOLD_SELECTION_META = "folioHoldSelection";

const around = (
  ranges: readonly AtomicRange[],
  position: number,
): AtomicRange | undefined =>
  ranges.find(({ from, to }) => position > from && position < to);

const nearestEdge = ({ from, to }: AtomicRange, position: number): number =>
  position - from <= to - position ? from : to;

/**
 * The selection moved off the inside of every span, or null when it already is.
 *
 * A step from one edge of a span into it goes on to the other edge, whichever
 * way it runs, so an arrow key crosses the span in one press and Shift with the
 * arrow takes or gives back the whole span. A caret put inside any other way
 * goes to the nearer edge, and any other selection grows over the span.
 */
export const selectionOutsideAtomicRanges = (
  previous: Selection,
  next: Selection,
  ranges: readonly AtomicRange[],
): TextSelection | null => {
  if (!(next instanceof TextSelection)) return null;
  const { anchor, head } = next;
  const atHead = around(ranges, head);
  const atAnchor = around(ranges, anchor);
  if (atHead === undefined && atAnchor === undefined) return null;
  const { doc } = next.$head;
  const stepped = (range: AtomicRange): number | undefined => {
    if (previous.head === range.from) return range.to;
    if (previous.head === range.to) return range.from;
    return undefined;
  };
  if (next.empty && atHead !== undefined)
    return TextSelection.create(
      doc,
      stepped(atHead) ?? nearestEdge(atHead, head),
    );
  const forward = head > anchor;
  let nextAnchor = anchor;
  if (atAnchor !== undefined)
    nextAnchor = forward ? atAnchor.from : atAnchor.to;
  if (atHead === undefined) return TextSelection.create(doc, nextAnchor, head);
  const step = previous.anchor === anchor ? stepped(atHead) : undefined;
  return TextSelection.create(
    doc,
    nextAnchor,
    step ?? (forward ? atHead.to : atHead.from),
  );
};

/**
 * The selection after an arrow key, or null where no span stands ahead of the
 * caret. The span's text is not on show, so the browser's own move would pass
 * it and the character beyond it as well.
 */
export const selectionAcrossAtomicRange = (
  { $anchor, $head, empty }: Selection,
  step: { direction: -1 | 1; extend: boolean },
  ranges: readonly AtomicRange[],
): TextSelection | null => {
  // An arrow on a selection first lets go of it.
  if (!empty && !step.extend) return null;
  const head = $head.pos;
  const ahead = ranges.find(({ from, to }) =>
    step.direction === 1 ? from === head : to === head,
  );
  if (ahead === undefined) return null;
  const next = step.direction === 1 ? ahead.to : ahead.from;
  return TextSelection.create(
    $head.doc,
    step.extend ? $anchor.pos : next,
    next,
  );
};
