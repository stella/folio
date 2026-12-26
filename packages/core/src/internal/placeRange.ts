import type { Transaction } from "prosemirror-state";

type Range = { from: number; to: number };

/** Where a range of one document stands in another; it can come out empty. */
export type PlaceRange = (range: Readonly<Range>) => Range;

export type RepeatMessage = (options: {
  /** The transaction that brought the message, and the one that repeats it. */
  told: Transaction;
  tr: Transaction;
  place: PlaceRange;
}) => void;

type ReplacedText = {
  start: number;
  /** The size of the text at `start` where the range was named, and here. */
  named: number;
  held: number;
  /** Two readings of one text, or one text in the other's place. */
  relation: "same" | "other";
};

/**
 * Place ranges across two documents that differ in the text at one position.
 * What stood on part of a text stands on the whole of its other reading, and
 * nothing stands on a text that only took its place.
 */
export const placeAcross = ({
  start,
  named,
  held,
  relation,
}: ReplacedText): PlaceRange => {
  const isSame = relation === "same";
  const end = start + named;
  const shift = held - named;
  return ({ from, to }) => {
    if (isSame && shift === 0) return { from, to };
    let placedFrom = from;
    if (from >= end) placedFrom = from + shift;
    else if (from >= start) placedFrom = isSame ? start : start + held;
    let placedTo = to;
    if (to > end) placedTo = to + shift;
    else if (to > start) placedTo = isSame ? start + held : start;
    return { from: placedFrom, to: Math.max(placedFrom, placedTo) };
  };
};
