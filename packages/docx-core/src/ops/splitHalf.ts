import { SPLIT_HALVES, type SplitHalf } from "./types";

/**
 * The half of a split paragraph its new id names: the stated one, or, where
 * the split states none, the second at the paragraph's end and the first
 * before it. `length` is the paragraph's before the split.
 */
export const newHalfOfSplit = ({
  newHalf,
  offset,
  length,
}: {
  newHalf: SplitHalf | undefined;
  offset: number;
  length: number;
}): SplitHalf =>
  newHalf ?? (offset === length ? SPLIT_HALVES.SECOND : SPLIT_HALVES.FIRST);
