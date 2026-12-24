import { isCjkCodePoint } from "../../utils/scriptSegments";
import {
  defaultLineBreakProvider,
  getLineBreakProvider,
  isBreakAfterCharacter,
  isNonBreakingGlue,
} from "./lineBreakProvider";
import type { LineBreakPolicy } from "./lineBreakProvider";

/**
 * Indices in `text` where a line may end. Latin text breaks after
 * whitespace, a hyphen or a dash; CJK text can break after every ideograph so a
 * partial line is filled instead of pushing the whole run to the next line.
 */
export const findWordBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] => getLineBreakProvider().findBreaks(text, policy);

export const findGraphemeBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] => getLineBreakProvider().findGraphemeBreaks(text, policy);

export const findHyphenationBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] =>
  getLineBreakProvider().findHyphenationBreaks?.(text, policy) ?? [];

export const isHangingPunctuation = (
  text: string,
  policy?: LineBreakPolicy,
): boolean => {
  const provider = getLineBreakProvider();
  const classify =
    provider.isHangingPunctuation ??
    defaultLineBreakProvider.isHangingPunctuation;
  return classify?.(text, policy) ?? false;
};

export function isBreakChar(char: string | undefined): boolean {
  if (char === undefined || isNonBreakingGlue(char)) {
    return false;
  }
  if (/\s/u.test(char) || isBreakAfterCharacter(char)) {
    return true;
  }
  if (char >= "\uDC00" && char <= "\uDFFF") {
    return true;
  }
  const codePoint = char.codePointAt(0);
  return codePoint !== undefined && isCjkCodePoint(codePoint);
}
