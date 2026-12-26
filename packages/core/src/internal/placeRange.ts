import type { Node as PMNode } from "prosemirror-model";
import type { Selection, Transaction } from "prosemirror-state";

import { positionText } from "./positionText";

type Range = { from: number; to: number };

/** Where a range of one document stands in another; it can come out empty. */
export type PlaceRange = (range: Readonly<Range>) => Range;

export type RepeatMessage = (options: {
  /** The transaction that brought the message, and the one that repeats it. */
  told: Transaction;
  tr: Transaction;
  place: PlaceRange;
}) => void;

/** The text of a document that stands for a composition, and what it replaced. */
type Composed = { replaced: Range; shown: Range };

/** The innermost textblock around a position, or the document. */
const textblockAt = (doc: PMNode, position: number) => {
  const $position = doc.resolve(position);
  for (let { depth } = $position; depth > 0; depth -= 1)
    if ($position.node(depth).isTextblock)
      return { node: $position.node(depth), start: $position.start(depth) };
  return { node: doc, start: 0 };
};

type ComposedInOptions = {
  baseline: PMNode;
  /** What was selected when the composition began. */
  selection: Pick<Selection, "from" | "to">;
  doc: PMNode;
};

/**
 * What a composition changed in a document, or null where it holds nothing of
 * it. The selection it began with says where, if the text around it is the same;
 * an input method may also replace a letter beside it.
 */
const composedIn = ({
  baseline,
  selection,
  doc,
}: ComposedInOptions): Composed | null => {
  if (doc.eq(baseline)) return null;
  const grown = doc.content.size - baseline.content.size;
  const block = textblockAt(baseline, selection.from);
  const { start } = block;
  const selected = {
    replaced: { from: selection.from, to: selection.to },
    shown: {
      from: selection.from,
      to: Math.max(selection.from, selection.to + grown),
    },
  };
  // A selection of several blocks is replaced whole.
  if (selection.to > start + block.node.content.size) return selected;
  const old = positionText(block.node.children);
  const next = positionText(textblockAt(doc, start).node.children);
  let from = selection.from - start;
  let oldEnd = selection.to - start;
  let nextEnd = oldEnd + next.length - old.length;
  const isSelection =
    nextEnd >= from &&
    old.slice(0, from) === next.slice(0, from) &&
    old.slice(oldEnd) === next.slice(nextEnd);
  if (isSelection) {
    // Suggested text leaves what it replaces struck in its place.
    const { deletion } = doc.type.schema.marks;
    while (
      deletion !== undefined &&
      from < oldEnd &&
      from < nextEnd &&
      old[from] === next[from] &&
      doc.rangeHasMark(start + from, start + from + 1, deletion)
    )
      from += 1;
  } else {
    const shorter = Math.min(old.length, next.length);
    from = 0;
    while (from < shorter && old[from] === next[from]) from += 1;
    let tail = 0;
    while (
      tail < shorter - from &&
      old[old.length - 1 - tail] === next[next.length - 1 - tail]
    )
      tail += 1;
    oldEnd = old.length - tail;
    nextEnd = next.length - tail;
  }
  return {
    replaced: { from: start + from, to: start + oldEnd },
    shown: { from: start + from, to: start + nextEnd },
  };
};

type PlaceAcrossOptions = Omit<ComposedInOptions, "doc"> & {
  /** The document the ranges name, and the one they are wanted in. */
  named: PMNode;
  held: PMNode;
};

/**
 * Place ranges across two readings of a composition. What stood on part of the
 * composed text stands on the whole of its other reading, and nothing stands on
 * a text that only took its place.
 */
export const placeAcross = ({
  baseline,
  selection,
  named,
  held,
}: PlaceAcrossOptions): PlaceRange => {
  if (named.eq(held)) return ({ from, to }) => ({ from, to });
  const inNamed = composedIn({ baseline, selection, doc: named });
  const inHeld = composedIn({ baseline, selection, doc: held });
  const isSame = inNamed !== null && inHeld !== null;
  // A document without the composition holds the text it replaced.
  const before = inNamed?.shown ?? inHeld?.replaced ?? selection;
  const after = inHeld?.shown ?? inNamed?.replaced ?? selection;
  const shift = held.content.size - named.content.size;
  return ({ from, to }) => {
    let placedFrom = Math.min(from, after.from);
    if (from >= before.to) placedFrom = Math.max(from + shift, after.to);
    else if (from >= before.from) placedFrom = isSame ? after.from : after.to;
    let placedTo = Math.min(to, after.from);
    if (to > before.to) placedTo = Math.max(to + shift, after.to);
    else if (to > before.from) placedTo = isSame ? after.to : after.from;
    return { from: placedFrom, to: Math.max(placedFrom, placedTo) };
  };
};
