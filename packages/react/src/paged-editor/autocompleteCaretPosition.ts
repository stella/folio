import type {
  CaretPosition,
  CaretResult,
} from "@stll/folio-core/layout-bridge/engine/selectionRects";

/**
 * Where ghost text starts, or nothing where it is not offered. It wraps at
 * the page's margin, which is not a table cell's edge, so cells go without.
 */
export const autocompleteCaretPosition = (
  result: CaretResult,
): CaretPosition | null =>
  result.type === "shown" && result.container === "page" ? result.caret : null;
