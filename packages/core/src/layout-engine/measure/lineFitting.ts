/**
 * Line-fitting helpers: character-level fit search, the hyphenation zone,
 * final-candidate admission, and the trailing whitespace, letter-spacing and
 * hanging-punctuation widths a line break may exclude.
 */

import { getHorizontalScaleFactor } from "../../utils/horizontalScale";
import type { MeasuredLine, ParagraphBlock, Run } from "../types";
import {
  automaticRunGap,
  automaticTextBoundaryGap,
} from "./automaticTextSpacing";
import {
  defaultLineBreakProvider,
  getLineBreakProvider,
} from "./lineBreakProvider";
import type { LineBreakPolicy } from "./lineBreakProvider";
import { findGraphemeBreaks, isHangingPunctuation } from "./lineBreaks";
import { twipsToPx } from "./measureHelpers";
import { measureTextWidth } from "./measureProvider";
import type { FontStyle } from "./measureTypes";
import {
  isTextRun,
  runToFontStyle,
  WIDTH_TOLERANCE,
} from "./paragraphMeasureShared";
import type { LineState } from "./paragraphMeasureShared";

/** Find the longest fitting prefix in UTF-16 units for a single line. */
export function findMaxFittingLength(
  text: string,
  style: FontStyle,
  maxWidth: number,
  forceMin: boolean = false,
  policy?: LineBreakPolicy,
): number {
  return createWordChunker(text, style, policy)(maxWidth, forceMin);
}

/** Return successive absolute UTF-16 ends, keeping whole graphemes together. */
export function createWordChunker(
  text: string,
  style: FontStyle,
  policy?: LineBreakPolicy,
) {
  const offsets = findGraphemeBreaks(text, policy);
  // A custom provider may supply only internal breaks.
  const boundaries =
    offsets.at(-1) === text.length ? offsets : [...offsets, text.length];
  let first = 0;
  let start = 0;

  return (maxWidth: number, forceMin: boolean): number => {
    // Bound the search by the line capacity. Probing half of every remaining
    // suffix makes shaping work quadratic for long words in narrow columns.
    const fits = (index: number) =>
      measureTextWidth(text.slice(start, boundaries[index]), style) <= maxWidth;
    let best = first - 1;
    let step = 1;
    while (best + step < boundaries.length && fits(best + step)) {
      best += step;
      step *= 2;
    }
    let high = Math.min(best + step, boundaries.length);
    while (high - best > 1) {
      const mid = Math.floor((best + high) / 2);
      if (fits(mid)) best = mid;
      else high = mid;
    }

    if (best < first) {
      if (!forceMin) return start;
      best = first;
    }
    start = boundaries.at(best) ?? text.length;
    first = best + 1;
    return start;
  };
}

export function exceedsHyphenationZone(
  line: LineState,
  zoneTwips: number,
): boolean {
  if (line.width <= 0) {
    return true;
  }

  const visibleWidth = Math.max(0, line.width - line.trailingWhitespaceWidth);
  const unusedWidth = Math.max(0, line.availableWidth - visibleWidth);
  return unusedWidth > twipsToPx(zoneTwips) + WIDTH_TOLERANCE;
}

export const isIgnorableFinalTailRun = (run: Run): boolean =>
  run.kind === "renderedPageBreak" || (isTextRun(run) && run.text.length === 0);

export function isFinalTextCandidate(
  block: ParagraphBlock,
  runIndex: number,
  nextBreak: number,
): boolean {
  const currentRun = block.runs[runIndex];
  if (
    !currentRun ||
    !isTextRun(currentRun) ||
    nextBreak !== currentRun.text.length
  ) {
    return false;
  }
  for (let index = runIndex + 1; index < block.runs.length; index += 1) {
    const run = block.runs[index];
    if (run && isIgnorableFinalTailRun(run)) {
      continue;
    }
    return false;
  }
  return true;
}

type TextCandidateFit =
  | { type: "ordinary"; tolerancePx: number }
  | {
      type: "final-contraction-admitted";
      tolerancePx: number;
      paint: NonNullable<MeasuredLine["justificationPaint"]>;
    };

/**
 * Fit of a text candidate on a justified line: the paragraph's final word may
 * be admitted by shrinking spaces, which then needs a paint plan.
 */
export function resolveTextCandidateFit(
  isFinalCandidate: boolean,
  candidateWidth: number,
  availableWidth: number,
  tolerancePx: number,
): TextCandidateFit {
  if (!isFinalCandidate) {
    return { type: "ordinary", tolerancePx };
  }
  return admitFinalCandidate(candidateWidth, availableWidth, tolerancePx);
}

/**
 * A paragraph's last line is not stretched, so a final word admitted by space
 * contraction needs an explicit paint plan; otherwise it would paint past the
 * measure. Sub-pixel rounding overflow stays on the ordinary path.
 */
function admitFinalCandidate(
  candidateWidth: number,
  availableWidth: number,
  tolerancePx: number,
): TextCandidateFit {
  const contractionPx = candidateWidth - availableWidth;
  if (contractionPx <= WIDTH_TOLERANCE || contractionPx > tolerancePx) {
    return { type: "ordinary", tolerancePx };
  }
  return {
    type: "final-contraction-admitted",
    tolerancePx,
    paint: { type: "space-contraction", contractionPx },
  };
}

const SPACE = 0x20;
const EN_QUAD = 0x2000;
const HAIR_SPACE = 0x200a;
const FIGURE_SPACE = 0x2007;

/**
 * Whether `text` between `start` and `end` holds a character that gives its
 * line a height. A breaking space gives none, whatever its size, its font or
 * its shading; a no-break space counts as a character.
 */
export function givesLineHeight(
  text: string,
  start: number,
  end: number,
): boolean {
  for (let index = start; index < end; index += 1) {
    const code = text.charCodeAt(index);
    if (
      code !== SPACE &&
      (code < EN_QUAD || code > HAIR_SPACE || code === FIGURE_SPACE)
    ) {
      return true;
    }
  }
  return false;
}

export function trimLineEndWhitespace(text: string): string {
  let end = text.length;
  while (end > 0) {
    const char = text[end - 1];
    if (char !== " " && char !== "\t" && char !== "\u200B") {
      break;
    }
    end--;
  }
  return text.slice(0, end);
}

export function measureWordWithTrailingWhitespace(
  word: string,
  style: FontStyle,
): { measuredWord: string; wordWidth: number; fullWordWidth: number } {
  const measuredWord = trimLineEndWhitespace(word);
  const wordWidth = measureTextWidth(measuredWord, style);
  const trailingWhitespace = word.slice(measuredWord.length);
  if (trailingWhitespace.length === 0) {
    return { measuredWord, wordWidth, fullWordWidth: wordWidth };
  }

  // Tabs have contextual advances, while kerning can change the advance at
  // the split boundary. Keep the exact full-string measurement for both.
  if (style.kerning || trailingWhitespace.includes("\t")) {
    return {
      measuredWord,
      wordWidth,
      fullWordWidth: measureTextWidth(word, style),
    };
  }

  const trailingWhitespaceWidth = measureTextWidth(trailingWhitespace, style);
  const boundarySpacing =
    measuredWord.length > 0
      ? (style.letterSpacing ?? 0) *
        getHorizontalScaleFactor(style.horizontalScale)
      : 0;
  return {
    measuredWord,
    wordWidth,
    fullWordWidth: wordWidth + trailingWhitespaceWidth + boundarySpacing,
  };
}

const scaledLetterSpacing = (style: FontStyle): number =>
  (style.letterSpacing ?? 0) * getHorizontalScaleFactor(style.horizontalScale);

/**
 * Character spacing still owed after the last character placed on the line,
 * or 0 when the line has no preceding character at `charIndex` of `runIndex`.
 * Within a run it is the run's own spacing; at a boundary between two text
 * runs it is the preceding run's spacing on its final character.
 */
export function precedingLetterSpacing({
  block,
  line,
  runIndex,
  charIndex,
  runStyle,
}: {
  block: ParagraphBlock;
  line: LineState;
  runIndex: number;
  charIndex: number;
  runStyle: FontStyle;
}): number {
  if (line.fromRun === line.toRun && line.fromChar === line.toChar) {
    return 0;
  }
  if (line.toRun === runIndex && line.toChar === charIndex) {
    const run = block.runs[runIndex];
    return (
      scaledLetterSpacing(runStyle) +
      (run?.kind === "text"
        ? automaticTextBoundaryGap({
            beforeText: run.text,
            beforeEnd: charIndex,
            beforeStyle: runStyle,
            afterText: run.text,
            afterStart: charIndex,
            afterStyle: runStyle,
          })
        : 0)
    );
  }
  if (charIndex !== 0 || line.toRun !== runIndex - 1) {
    return 0;
  }
  const previousRun = block.runs[runIndex - 1];
  if (
    !previousRun ||
    !isTextRun(previousRun) ||
    previousRun.text.length === 0 ||
    line.toChar !== previousRun.text.length
  ) {
    return 0;
  }
  return (
    scaledLetterSpacing(runToFontStyle(previousRun)) +
    automaticRunGap(previousRun, block.runs[runIndex])
  );
}

function trailingCodePoint(text: string): string | undefined {
  if (text.length === 0) {
    return undefined;
  }
  const trailing = text.charCodeAt(text.length - 1);
  const preceding = text.charCodeAt(text.length - 2);
  const hasSurrogatePair =
    trailing >= 0xdc00 &&
    trailing <= 0xdfff &&
    preceding >= 0xd800 &&
    preceding <= 0xdbff;
  const start = hasSurrogatePair ? text.length - 2 : text.length - 1;
  return text.slice(start);
}

const usesDefaultHangingPunctuationClassifier = (): boolean => {
  const provider = getLineBreakProvider();
  const classifier =
    provider.isHangingPunctuation ??
    defaultLineBreakProvider.isHangingPunctuation;
  return classifier === defaultLineBreakProvider.isHangingPunctuation;
};

export function trailingHangingPunctuationWidth(
  text: string,
  style: FontStyle,
  policy: LineBreakPolicy,
  enabled: boolean,
): number {
  if (!enabled || text.length === 0) {
    return 0;
  }
  const trailing = trailingCodePoint(text);
  if (
    usesDefaultHangingPunctuationClassifier() &&
    !isHangingPunctuation(trailing ?? "", policy)
  ) {
    return 0;
  }
  const offsets = findGraphemeBreaks(text, policy);
  // A custom provider may supply only internal breaks.
  const boundaries =
    offsets.at(-1) === text.length ? offsets : [...offsets, text.length];
  const lastStart = boundaries.at(-2) ?? 0;
  const lastGrapheme = text.slice(lastStart);
  if (!isHangingPunctuation(lastGrapheme, policy)) {
    return 0;
  }
  return measureTextWidth(lastGrapheme, style);
}
