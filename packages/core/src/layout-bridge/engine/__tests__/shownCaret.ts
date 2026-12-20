import { panic } from "better-result";

import type { CaretPosition, CaretResult } from "../selectionRects";

/** The caret of a position the test expects the page to show. */
export const shownCaret = (result: CaretResult): CaretPosition =>
  result.type === "shown"
    ? result.caret
    : panic(`Expected a shown caret, got "${result.type}".`);
