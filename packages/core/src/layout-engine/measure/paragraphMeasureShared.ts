/**
 * Shared by the paragraph measurement modules: default metrics, the fit
 * tolerance, line state and typography shapes, run-kind guards, and run font
 * styles.
 */

import { getHorizontalScaleFactor } from "../../utils/horizontalScale";
import type {
  FieldRun,
  FieldTextValues,
  ImageRun,
  LineBreakRun,
  MathRun,
  MeasuredFieldText,
  MeasuredLine,
  ParagraphAttrs,
  ParagraphBlock,
  Run,
  TabRun,
  TextRun,
} from "../types";
import { isFloatingImageRun } from "../types";
import type { FloatingLineSegmentZone } from "./floatingZones";
import { getListMarkerInlineWidth } from "./listMarkerWidth";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  ptToPx,
} from "./measureHelpers";
import { getFontMetrics, measureTextWidth } from "./measureProvider";
import type { FontMetrics, FontStyle } from "./measureTypes";
import { resolveParagraphMarkFont } from "./paragraphMarkFont";

// Default values - match OOXML spec defaults
export const DEFAULT_FONT_SIZE = 11; // 11pt (Word 2007+ default)
export const DEFAULT_LINE_HEIGHT_MULTIPLIER = 1; // OOXML spec default: single spacing (line=240)

// Floating-point tolerance for line breaking (0.5px)
// Prevents premature line breaks due to measurement rounding
export const WIDTH_TOLERANCE = 0.5;

/** Text widths before floating exclusions, with the first line's marker budget. */
export const getParagraphLineGeometry = (
  block: ParagraphBlock,
  maxWidth: number,
) => {
  // Handle indentation
  const indent = block.attrs?.indent;
  const indentLeft = indent?.left ?? 0;
  const indentRight = indent?.right ?? 0;
  const firstLineOffset = (indent?.firstLine ?? 0) - (indent?.hanging ?? 0);

  // Calculate base available widths
  const bodyContentWidth = Math.max(1, maxWidth - indentLeft - indentRight);
  // First line offset: positive = first-line indent (less space), negative = hanging (more space)
  // Subtracting gives correct width in both cases
  let baseFirstLineWidth = Math.max(1, bodyContentWidth - firstLineOffset);

  // List marker on the first line: the marker renders as an inline-block
  // span that's *not* in the run list, so the run-based line breaker
  // doesn't see it. The first line's content area spans from the marker's
  // start to the right margin — for a hanging list that's
  // `bodyContentWidth + hanging` (already widened via `firstLineOffset`);
  // for a first-line indent it's `bodyContentWidth − firstLine`. Subtract
  // the marker's actual painted footprint (`getListMarkerInlineWidth`) so
  // the line breaker sees the same text room the painter leaves.
  //
  // The subtraction is unconditional:
  //
  // - Hanging + `w:suff="tab"` (fitting): markerInlineWidth = hanging, so
  //   the subtraction exactly cancels the `+ hanging` widening and the
  //   text budget reduces to bodyContentWidth (matches body wrap).
  // - Hanging + tab overflow: markerInlineWidth > hanging, subtracting
  //   yields bodyContentWidth − overflow (text budget shrinks past the
  //   body wrap column, matching Word's advance to next tab stop).
  // - Hanging + `w:suff="space"|"nothing"`: markerInlineWidth < hanging,
  //   so the budget is bodyContentWidth + (hanging − markerInlineWidth) —
  //   first line is wider than subsequent lines, matching the painter
  //   which starts body before indentLeft.
  // - First-line indent (no hanging): subtract the full marker width.
  const markerInlineWidth = getListMarkerInlineWidth(block);
  if (markerInlineWidth > 0) {
    baseFirstLineWidth = Math.max(1, baseFirstLineWidth - markerInlineWidth);
  }

  return {
    indentLeft,
    firstLineOffset,
    bodyContentWidth,
    baseFirstLineWidth,
    markerInlineWidth,
  };
};

/** Grid a finished line's width snaps to: 1/1024 px, exact in binary floating point. */
const LINE_WIDTH_GRID = 1024;

/**
 * The width a finished line reports. A line's width is a floating-point sum
 * of per-token measurements, and the same text can reach it through different
 * token groupings, e.g. a run split where a hidden revision sat measures
 * "confirm" + "ation" where the resolved text measures "confirmation". Those
 * sums agree only up to the last few bits, so the result snaps to a
 * binary-exact 1/1024 px grid (under 0.0005 px, far below a device pixel):
 * the same text yields the same width whichever grouping summed it, and the
 * alignment offsets derived from it agree too.
 */
export const canonicalLineWidth = (width: number): number =>
  Math.round(Math.max(0, width) * LINE_WIDTH_GRID) / LINE_WIDTH_GRID;

/**
 * Typography metrics for a line
 */
export type LineTypography = {
  ascent: number;
  descent: number;
  lineHeight: number;
};

/**
 * State tracking for line accumulation
 */
export type LineState = {
  hasFieldText?: true;
  fromRun: number;
  fromChar: number;
  toRun: number;
  toChar: number;
  width: number;
  /** Width of collapsible ASCII whitespace at the current line tail. */
  trailingWhitespaceWidth: number;
  /** Advance the last visible glyph may use beyond the line capacity. */
  hangingPunctuationWidth: number;
  /** Spaces the layout may compress while justifying this line. */
  regularSpaceWidth: number;
  /** Paint plan set only when final-text contraction admits a candidate. */
  justificationPaint?: NonNullable<MeasuredLine["justificationPaint"]>;
  maxFontSize: number;
  maxFontMetrics: FontMetrics | null;
  /** Maximum inline image height in pixels (already in px, not points) */
  maxImageHeightPx: number;
  /** Baseline bounds for inline pictures when one has an authored offset. */
  inlineImageBounds?: {
    ascent: number;
    descent: number;
    hasOffset: boolean;
  };
  /** Maximum exact-height embedded-object preview on the line. */
  maxExactImageHeightPx: number;
  /** Maximum inline math height in pixels (already in px, not points) */
  maxMathHeightPx: number;
  availableWidth: number;
  /** Left offset from floating images (pixels from content left edge) */
  leftOffset: number;
  /** Right offset from floating images (pixels from content right edge) */
  rightOffset: number;
  /** Optional split segment zones from centered floating exclusions */
  segmentZones?: FloatingLineSegmentZone[];
  discretionaryHyphen?: { runIndex: number };
  renderedPageBreakBefore?: boolean;
};

/**
 * Extract FontStyle from a run that carries RunFormatting (text, tab, or
 * field). All three share the same formatting shape, so they measure the
 * same way; widening the parameter keeps tab-following measurement
 * (FieldRun page numbers, etc.) consistent with TextRun handling.
 */
export function runToFontStyle(
  run: TextRun | TabRun | FieldRun | MathRun | LineBreakRun,
): FontStyle {
  return buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE);
}

/**
 * Check if a run is a text run
 */
export function isTextRun(run: Run): run is TextRun {
  return run.kind === "text";
}

/**
 * Check if a run is a tab run
 */
export function isTabRun(run: Run): run is TabRun {
  return run.kind === "tab";
}

/**
 * Check if a run is an image run
 */
export function isImageRun(run: Run): run is ImageRun {
  return run.kind === "image";
}

/**
 * Check if a run is a line break run
 */
export function isLineBreakRun(run: Run): run is LineBreakRun {
  return run.kind === "lineBreak";
}

/**
 * Check if a run is a field run
 */
export function isFieldRun(run: Run): run is FieldRun {
  return run.kind === "field";
}

/**
 * The text a field run is measured at, and that every painter paints it from:
 * the value its story's evaluation gave it, else its cached result.
 */
export function measuredFieldText(
  run: FieldRun,
  fieldValues: FieldTextValues,
): MeasuredFieldText {
  const resolved =
    run.pmStart === undefined ? undefined : fieldValues.get(run.pmStart);
  return resolved ?? { type: "fixed", text: run.fallback ?? "" };
}

/** Text a field run is measured at. */
export function fieldMeasureText(
  run: FieldRun,
  fieldValues: FieldTextValues,
): string {
  const measured = measuredFieldText(run, fieldValues);
  return measured.type === "fixed" ? measured.text : measured.measureText;
}

/** Natural single-line height of the field font, used for both sides of the box. */
export const checkboxSide = (style: FontStyle): number =>
  ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE) *
  getFontMetrics(style).singleLineRatio;

export const measureFieldWidth = (
  run: FieldRun,
  text: string,
  style = runToFontStyle(run),
): number =>
  run.resultShape === "checkbox"
    ? checkboxSide(style) * getHorizontalScaleFactor(run.horizontalScale)
    : measureTextWidth(text, style);

/** The width of a field on a line, from the text the line was measured at. */
export const measuredLineFieldWidth = (
  run: FieldRun,
  measured: MeasuredFieldText | undefined,
): number => {
  if (measured === undefined) {
    return measureFieldWidth(run, run.fallback ?? "");
  }
  return measureFieldWidth(
    run,
    measured.type === "fixed" ? measured.text : measured.measureText,
  );
};

/**
 * Check if a run is a math equation run
 */
export function isMathRun(run: Run): run is MathRun {
  return run.kind === "math";
}

/**
 * Check if text run is empty (only whitespace or no text)
 */
export function isEmptyTextRun(run: TextRun): boolean {
  return isBlankText(run.text);
}

/** Whether a text shows nothing but blanks, if that. */
export const isBlankText = (text: string): boolean =>
  !text || text.replace(/\u00a0/gu, " ").trim().length === 0;

/**
 * Sum the inline pixel widths of runs after a tab, up to (but not including)
 * the next tab or line break. Measured per-run so widths reserved match what
 * the painter draws even when trailing runs use different fonts/sizes.
 *
 * Floating/anchored images are skipped — the painter lifts them out of the
 * paragraph flow (see `isFloatingImageRun`) and `measureFollowingContentWidth`
 * in the painter already excludes them, so counting their width here would
 * desync measurer and painter on tab advance for paragraphs with a tab
 * preceding a floating image.
 */
export function isBlockLayoutImageRun(run: ImageRun): boolean {
  if (isFloatingImageRun(run)) {
    return false;
  }
  return run.wrapType === "topAndBottom" || run.displayMode === "block";
}

export function isSpaceOrTab(char: string | undefined): boolean {
  return char === " " || char === "\t";
}

type RunFont = {
  fontSize: number;
  fontFamily: string;
  alternateFontFamily?: string | undefined;
};

/** A run's font properties, with what the block says about its fonts. */
const fontIn = (
  attrs: ParagraphAttrs | undefined,
  { alternateFontFamily, ...font }: RunFont,
): Omit<TextRun, "kind" | "text"> => ({
  ...font,
  ...(alternateFontFamily === undefined ? {} : { alternateFontFamily }),
  ...(attrs?.embeddedFontFamilyMap === undefined
    ? {}
    : { embeddedFontFamilyMap: attrs.embeddedFontFamilyMap }),
  ...(attrs?.documentFontFacts === undefined
    ? {}
    : { documentFontFacts: attrs.documentFontFacts }),
});

const runInFont = (
  attrs: ParagraphAttrs | undefined,
  font: RunFont,
): TextRun => ({
  kind: "text",
  text: "",
  ...fontIn(attrs, font),
});

const defaultFont = (attrs: ParagraphAttrs | undefined): RunFont => ({
  fontSize: attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE,
  fontFamily: attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY,
  alternateFontFamily: attrs?.defaultAlternateFontFamily,
});

/** An empty run in the default font of the paragraph's runs. */
export const defaultFontRun = (attrs: ParagraphAttrs | undefined): TextRun =>
  runInFont(attrs, defaultFont(attrs));

/** A break in its own font, with the paragraph's default for what it leaves out. */
const breakInFont = (
  attrs: ParagraphAttrs | undefined,
  run: LineBreakRun,
): LineBreakRun => {
  const base = defaultFont(attrs);
  // The default face's alternate belongs to that face alone.
  const font =
    run.fontFamily === undefined
      ? base
      : { fontSize: base.fontSize, fontFamily: run.fontFamily };
  return { ...fontIn(attrs, font), ...run };
};

type BlankLineFont = {
  /** What sizes the line. */
  source: "break" | "mark" | "blank";
  run: TextRun | TabRun | FieldRun | LineBreakRun;
};

/**
 * The font that sizes a line that holds only tabs and breaking spaces:
 * the break that ends it, the paragraph mark on the last line or, where a
 * wrap ends it, its largest tab or space.
 */
export const blankLineFont = (
  { runs, attrs }: Pick<ParagraphBlock, "runs" | "attrs">,
  {
    fromRun,
    fromChar,
    toRun,
    toChar,
    fieldText,
  }: Pick<LineState, "fromRun" | "fromChar" | "toRun" | "toChar"> &
    Pick<MeasuredLine, "fieldText">,
): BlankLineFont => {
  const ending = runs[toRun];
  if (ending !== undefined && isLineBreakRun(ending)) {
    return { source: "break", run: breakInFont(attrs, ending) };
  }
  const endingField = fieldText?.get(toRun);
  const fieldGoesOn =
    endingField?.type === "fixed" &&
    endingField.piece?.shownEnd !== undefined &&
    endingField.piece.shownEnd !== "end";
  // The one line of a paragraph without visible text spans no characters.
  const isOnlyLine = fromRun === toRun && fromChar === toChar;
  const isLastLine =
    ending === undefined ||
    (toRun === runs.length - 1 &&
      !fieldGoesOn &&
      (!isTextRun(ending) || toChar >= ending.text.length));
  if (isOnlyLine || isLastLine) {
    return {
      source: "mark",
      run: runInFont(attrs, resolveParagraphMarkFont(attrs)),
    };
  }
  let largest: TextRun | TabRun | FieldRun | undefined;
  for (let index = fromRun; index <= toRun; index += 1) {
    const run = runs[index];
    if (
      run !== undefined &&
      (isTabRun(run) || isTextRun(run) || isFieldRun(run)) &&
      run.fontSize !== undefined &&
      run.fontSize > (largest?.fontSize ?? 0)
    ) {
      largest = run;
    }
  }
  return { source: "blank", run: largest ?? defaultFontRun(attrs) };
};
