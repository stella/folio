import type { ParagraphAttrs } from "../types";
import { DEFAULT_FONT_FAMILY } from "./measureHelpers";

const DEFAULT_FONT_SIZE = 11;

type ParagraphMarkFont = {
  /** In points. */
  fontSize: number;
  fontFamily: string;
  alternateFontFamily?: string;
};

/**
 * The font of the paragraph mark: it sizes an empty paragraph and a last line
 * of only tabs and breaking spaces. A block whose mark states no font takes
 * the paragraph's default font.
 */
export const resolveParagraphMarkFont = (
  attrs: ParagraphAttrs | undefined,
): ParagraphMarkFont => {
  const mark = attrs?.paragraphMarkFont;
  const alternateFontFamily =
    mark?.fontFamily === undefined
      ? attrs?.defaultAlternateFontFamily
      : mark.alternateFontFamily;
  return {
    fontSize: mark?.fontSize ?? attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE,
    fontFamily:
      mark?.fontFamily ?? attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY,
    ...(alternateFontFamily === undefined ? {} : { alternateFontFamily }),
  };
};
