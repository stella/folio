import type { LayoutOptions } from "./types";

const FIRST_PARAGRAPH_START_BREAK_DROPS_SPACING_COMPATIBILITY_MODE = 15;

/**
 * From `compatibilityMode` 15 a paragraph that a page break starts on a new
 * page (`w:pageBreakBefore`, or a page break before all of its content) drops
 * its `w:spacing/@w:before` there, like one the flow carries over. Earlier
 * modes, and documents that declare no mode, keep it.
 */
export const paragraphStartBreakSpacingForCompatibility = (
  compatibilityMode: number | undefined,
): NonNullable<LayoutOptions["paragraphStartBreakSpacing"]> =>
  compatibilityMode !== undefined &&
  compatibilityMode >=
    FIRST_PARAGRAPH_START_BREAK_DROPS_SPACING_COMPATIBILITY_MODE
    ? "drop"
    : "keep";
