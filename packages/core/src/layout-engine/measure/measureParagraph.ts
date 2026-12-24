/**
 * Paragraph measurement module
 *
 * Measures paragraph blocks and computes line breaking.
 * Converts runs into measured lines with typography metrics.
 */

import { isCjkFont } from "../../utils/fontResolver";
import { inlineImageBoundingBox } from "../../utils/rotationBoundingBox";
import { measuredLineAdvance, measuredLineBaseline } from "../lineFlow";
import type {
  FieldTextValues,
  MeasuredFieldText,
  MeasuredLine,
  ParagraphBlock,
  ParagraphMeasure,
  Run,
  TextRun,
} from "../types";
import { isFloatingImageRun } from "../types";
import {
  collectCrossRunWord,
  computeFollowingTextLeads,
  computeProtectedCrossRunGlueWidths,
  computeTrailingGlueWidths,
  measureCrossRunPrefix,
} from "./crossRunWords";
import type { CrossRunPrefix } from "./crossRunWords";
import { resolveEffectiveLineBreakPolicy } from "./effectiveLineBreakPolicy";
import {
  findClearBreakY,
  findClearLineY,
  type LineBreakClear,
  MIN_WRAP_SEGMENT_WIDTH,
} from "./floatingLineClearance";
import {
  type FloatingImageZone,
  getFloatingAvailableWidth,
  getFloatingMargins,
} from "./floatingZones";
import { rotatedBlockImageHeight } from "./inlineObjectMetrics";
import {
  compressibleSpaceWidth,
  justifyFitTolerance,
  resolveJustifyFitStrategy,
  uppercaseLetterRatio,
} from "./justification";
import type { JustificationProfile } from "./justification";
import {
  findHyphenationBreaks,
  findWordBreaks,
  isBreakBetween,
  isBreakChar,
} from "./lineBreaks";
import {
  createWordChunker,
  exceedsHyphenationZone,
  givesLineHeight,
  isFinalTextCandidate,
  isIgnorableFinalTailRun,
  measureWordWithTrailingWhitespace,
  precedingLetterSpacing,
  resolveTextCandidateFit,
  trailingHangingPunctuationWidth,
  trimLineEndWhitespace,
} from "./lineFitting";
import {
  applyDocumentGrid,
  automaticExtraLineSpacing,
  calculateEmptyParagraphMetrics,
  calculateTypographyMetrics,
  cjkLineHeightStyle,
  complexScriptLineHeightStyle,
  growLineForShiftedRuns,
  singleLineExtent,
  tallestWithListMarker,
} from "./lineTypography";
import { mathRunFontStyle, measureMathRun } from "./mathRunMetrics";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  ptToPx,
} from "./measureHelpers";
import {
  getFontMetrics,
  measureRun,
  measureTextWidth,
} from "./measureProvider";
import type { FontMetrics, FontStyle } from "./measureTypes";
import {
  openWordBreaks,
  paragraphNoBreakSpaceJoins,
} from "./noBreakSpaceJoins";
import {
  blankLineFontRun,
  canonicalLineWidth,
  DEFAULT_FONT_SIZE,
  DEFAULT_LINE_HEIGHT_MULTIPLIER,
  fieldMeasureText,
  getParagraphLineGeometry,
  isBlockLayoutImageRun,
  isEmptyTextRun,
  isFieldRun,
  isImageRun,
  isLineBreakRun,
  isMathRun,
  isTabRun,
  isTextRun,
  measuredFieldText,
  measureFieldWidth,
  runToFontStyle,
  WIDTH_TOLERANCE,
} from "./paragraphMeasureShared";
import type { LineState, LineTypography } from "./paragraphMeasureShared";
import {
  canClampTabToRightEdge,
  defaultTabStopPastLineEnd,
  hasFollowingTabOnLine,
  hasPriorTabOnLine,
  leadingSpaceWidthAfterTab,
  measureDecimalPrefixWidthAfterTab,
  measureInlineWidthAfterTab,
} from "./paragraphTabs";
import { calculateTabWidth, pixelsToTwips } from "./tabCalculator";
import type { TabContext } from "./tabCalculator";

export { clampFloatingWrapMargins } from "./clampFloatingWrapMargins";
export type { FloatingImageZone } from "./floatingZones";
export {
  MIN_WRAP_SEGMENT_WIDTH,
  findClearLineY,
} from "./floatingLineClearance";

type ScriptLineHeightStyleOptions = {
  run: TextRun;
  style: FontStyle;
  unshiftedFontSize: number;
};

const scriptLineHeightStyle = ({
  run,
  style,
  unshiftedFontSize,
}: ScriptLineHeightStyleOptions): FontStyle => {
  if (
    (!run.superscript && !run.subscript) ||
    unshiftedFontSize <= (style.fontSize ?? DEFAULT_FONT_SIZE)
  ) {
    return style;
  }
  return { ...style, fontSize: unshiftedFontSize };
};

/**
 * Field values of a measure made before any field is evaluated, or of a story
 * whose fields have no evaluated text: every field measures at its cached
 * result.
 */
export const NO_FIELD_VALUES: FieldTextValues = new Map();

/** No space inserted before any line. */
export const NO_LINE_GAPS: ReadonlyMap<number, number> = new Map();

/**
 * Pseudo-infinite measurement width (px) for content that never wraps
 * (`w:noWrap` cells, `wrap="none"` text boxes), so the line breaker inserts no
 * soft break. Large enough to exceed any realistic line; small enough to keep
 * its precision when summed downstream.
 */
export const NO_WRAP_MEASURE_WIDTH = 1_000_000;

/**
 * Options for paragraph measurement
 */
export type MeasureParagraphOptions = {
  /** Floating image exclusion zones that affect line widths */
  floatingZones?: FloatingImageZone[];
  /** Y offset of this paragraph relative to the exclusion zones (default: 0) */
  paragraphYOffset?: number;
  /** Field run `pmStart` -> its evaluated text, so a field measures at its
   *  painted width. A field it does not name measures at its cached result;
   *  a re-measure passes {@link measuredFieldValues} of the measure it
   *  replaces. */
  fieldValues: FieldTextValues;
  /** Header/footer tabs may be authored in the page margin, beyond body width. */
  allowEndTabOverflow?: boolean;
  /** Preserve unbreakable segments during sizing or respect the resulting cell edge during wrapping. */
  widthMode?: "minimum-content" | "intrinsic-cell";
};

/**
 * Measure a paragraph block and compute line breaks
 *
 * @param block - The paragraph block to measure
 * @param maxWidth - Maximum available width for the paragraph
 * @param options - Field values, plus optional floating zones and Y offset
 * @returns ParagraphMeasure with lines and total height, each line carrying
 *   the text its field runs were measured at
 */
export function measureParagraph(
  block: ParagraphBlock,
  maxWidth: number,
  options: MeasureParagraphOptions,
): ParagraphMeasure {
  return measureGappedParagraph(block, maxWidth, {
    ...options,
    lineGaps: NO_LINE_GAPS,
  });
}

/**
 * The line widths {@link measureParagraph} gives `block` in
 * `"minimum-content"` mode. Sizing a column reads nothing else, so the lines'
 * heights are not worked out.
 */
export function measureMinimumContentLineWidths(
  block: ParagraphBlock,
  fieldValues: FieldTextValues,
): number[] {
  return measureParagraphLines(block, 1, {
    fieldValues,
    lineGaps: NO_LINE_GAPS,
    widthMode: "minimum-content",
    lineHeights: "skipped",
  }).lines.map((line) => line.width);
}

type GappedParagraphOptions = MeasureParagraphOptions & {
  /**
   * Space a slice opening inserted before lines after the first, by line
   * index: each such line starts that much lower and wraps around the
   * floats there.
   */
  readonly lineGaps: ReadonlyMap<number, number>;
};

/**
 * {@link measureParagraph} with the space a table slice opening inserted
 * before its lines, for the cell flow's re-measure only.
 */
export function measureGappedParagraph(
  block: ParagraphBlock,
  maxWidth: number,
  options: GappedParagraphOptions,
): ParagraphMeasure {
  const measure = measureParagraphLines(block, maxWidth, options);
  if (!block.runs.some(isFieldRun)) {
    return measure;
  }
  // The lines are this call's own, so each takes its fields' text in place.
  for (const line of measure.lines) {
    const fieldText = new Map<number, MeasuredFieldText>();
    for (let index = line.fromRun; index <= line.toRun; index += 1) {
      const run = block.runs[index];
      if (run !== undefined && isFieldRun(run)) {
        fieldText.set(index, measuredFieldText(run, options.fieldValues));
      }
    }
    if (fieldText.size > 0) {
      line.fieldText = fieldText;
    }
  }
  return measure;
}

/**
 * The field values `measure` of `block` was made with, so a re-measure (at
 * another width, around floats) gives each field the text it was measured at.
 * A `perPage` field stays `perPage` and keeps painting its own page's value.
 */
export function measuredFieldValues(
  block: ParagraphBlock,
  measure: ParagraphMeasure,
): FieldTextValues {
  const values = new Map<number, MeasuredFieldText>();
  for (const line of measure.lines) {
    for (const [runIndex, text] of line.fieldText ?? []) {
      const pmStart = block.runs[runIndex]?.pmStart;
      if (pmStart !== undefined) {
        values.set(pmStart, text);
      }
    }
  }
  return values;
}

type ParagraphLinesOptions =
  | (GappedParagraphOptions & { lineHeights?: undefined })
  // Floats are cleared by height, so they need the heights worked out.
  | (Omit<GappedParagraphOptions, "floatingZones"> & {
      floatingZones?: undefined;
      lineHeights: "skipped";
    });

const NO_LINE_HEIGHT: LineTypography = { ascent: 0, descent: 0, lineHeight: 0 };

/** Line breaks and heights; `measureParagraph` adds each line's field text. */
function measureParagraphLines(
  block: ParagraphBlock,
  maxWidth: number,
  options: ParagraphLinesOptions,
): ParagraphMeasure {
  const runs = block.runs;
  const attrs = block.attrs;
  const spacing = attrs?.spacing;
  const minimumContent = options.widthMode === "minimum-content";
  const skipsHeights = options.lineHeights === "skipped";
  const ordinaryTolerance =
    options.widthMode === "intrinsic-cell" ? 0 : WIDTH_TOLERANCE;
  const isJustifiedParagraph = attrs?.alignment === "justify";
  const justificationProfile: JustificationProfile = {
    hasTabRuns: isJustifiedParagraph && runs.some(isTabRun),
    uppercaseRatio: isJustifiedParagraph
      ? uppercaseLetterRatio(
          runs.map((run) => (isTextRun(run) ? (run.text ?? "") : "")).join(""),
        )
      : 0,
  };
  const firstLineJustifyFitStrategy = resolveJustifyFitStrategy(
    block,
    true,
    justificationProfile,
  );
  const continuationJustifyFitStrategy = resolveJustifyFitStrategy(
    block,
    false,
    justificationProfile,
  );

  // Floating image support
  const floatingZones = options.floatingZones;
  const paragraphYOffset = options.paragraphYOffset ?? 0;
  const lineGapBefore = (line: number): number =>
    options.lineGaps.get(line) ?? 0;

  const {
    indentLeft,
    firstLineOffset,
    bodyContentWidth,
    baseFirstLineWidth,
    markerInlineWidth,
  } = getParagraphLineGeometry(block, maxWidth);

  // Track cumulative height for floating zone calculations
  let cumulativeHeight = 0;
  // Vertical space queued for the next line to finalize — set when we hop
  // past a float that leaves no usable horizontal width at the current Y.
  // Cleared each time finalizeLine attaches it to a MeasuredLine.
  let pendingFloatSkip = 0;

  /**
   * If floats leave no usable horizontal room at `cumulativeHeight`, advance
   * past them by mutating cumulativeHeight + pendingFloatSkip.
   */
  const skipObstructingFloats = (
    lineHeight: number,
    lineMaxWidth: number,
  ): void => {
    if (!floatingZones || floatingZones.length === 0) {
      return;
    }
    const absoluteY = paragraphYOffset + cumulativeHeight;
    const clearY = findClearLineY(
      absoluteY,
      lineHeight,
      floatingZones,
      lineMaxWidth,
      MIN_WRAP_SEGMENT_WIDTH,
    );
    const skip = clearY - absoluteY;
    if (skip > 0) {
      cumulativeHeight += skip;
      pendingFloatSkip += skip;
    }
  };

  /**
   * Full-width vertical bands reserve space even for a paragraph whose mark
   * is its only line. Side wraps affect the width available to visible text.
   */
  const emptyLineFloatSkip = (lineHeight: number): number => {
    if (!floatingZones || floatingZones.length === 0) {
      return 0;
    }
    const clearY = findClearLineY(
      paragraphYOffset,
      lineHeight,
      floatingZones.filter((zone) => zone.fullWidthBlock),
      baseFirstLineWidth,
      MIN_WRAP_SEGMENT_WIDTH,
    );
    return Math.max(0, clearY - paragraphYOffset);
  };

  // Calculate first line width with floating zone adjustment
  // Estimate first line height for floating margin calculation
  const estimatedFirstLineHeight =
    ptToPx(DEFAULT_FONT_SIZE) * DEFAULT_LINE_HEIGHT_MULTIPLIER;
  skipObstructingFloats(estimatedFirstLineHeight, baseFirstLineWidth);
  const firstLineFloatingMargins = getFloatingMargins(
    cumulativeHeight,
    estimatedFirstLineHeight,
    floatingZones,
    paragraphYOffset,
  );
  const firstLineWidth = Math.max(
    1,
    getFloatingAvailableWidth(firstLineFloatingMargins, baseFirstLineWidth),
  );

  const lines: MeasuredLine[] = [];
  let consecutiveHyphenatedLines = 0;

  if (attrs?.suppressEmptyParagraphHeight) {
    const finalRunIndex = Math.max(0, runs.length - 1);
    const finalRun = runs.at(-1);
    lines.push({
      fromRun: 0,
      fromChar: 0,
      toRun: finalRunIndex,
      toChar: finalRun?.kind === "text" ? finalRun.text.length : 0,
      width: 0,
      ascent: 0,
      descent: 0,
      lineHeight: 0,
    });

    return {
      kind: "paragraph",
      lines,
      totalHeight: 0,
    };
  }

  // Handle empty paragraph
  if (runs.length === 0) {
    const emptyFontSize = attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE;
    const emptyFontFamily = attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY;
    const emptyMetrics = calculateEmptyParagraphMetrics(
      emptyFontSize,
      spacing,
      emptyFontFamily,
      attrs,
    );
    // Reference layout reserves a second line box for a story-leading empty top-level
    // outline paragraph. Keep it as one logical/caret line while expanding
    // the line's advance; later and ordinary empty paragraphs stay at the
    // normal single-line height.
    const outlineLineHeight = attrs?.reserveEmptyOutlineHeight
      ? emptyMetrics.lineHeight * 2
      : emptyMetrics.lineHeight;
    const floatSkip = emptyLineFloatSkip(outlineLineHeight);
    lines.push({
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 0,
      ...emptyMetrics,
      lineHeight: outlineLineHeight,
      ...(floatSkip > 0 ? { floatSkipBefore: floatSkip } : {}),
    });

    let totalHeight = outlineLineHeight + floatSkip;
    if (spacing?.before) {
      totalHeight += spacing.before;
    }
    if (spacing?.after) {
      totalHeight += spacing.after;
    }

    return {
      kind: "paragraph",
      lines,
      totalHeight,
    };
  }

  // Whitespace-only text is layout-empty: use the paragraph-mark formatting
  // carried by attrs rather than formatting from an otherwise invisible run.
  if (
    runs.length > 0 &&
    runs.every((run) => isTextRun(run) && isEmptyTextRun(run))
  ) {
    const fontSize = attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE;
    const fontFamily = attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY;
    const emptyMetrics = calculateEmptyParagraphMetrics(
      fontSize,
      spacing,
      fontFamily,
      attrs,
    );

    const floatSkip = emptyLineFloatSkip(emptyMetrics.lineHeight);
    lines.push({
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 0,
      ...emptyMetrics,
      ...(floatSkip > 0 ? { floatSkipBefore: floatSkip } : {}),
    });

    let totalHeight = emptyMetrics.lineHeight + floatSkip;
    if (spacing?.before) {
      totalHeight += spacing.before;
    }
    if (spacing?.after) {
      totalHeight += spacing.after;
    }

    return {
      kind: "paragraph",
      lines,
      totalHeight,
    };
  }

  const noBreakSpaceJoins = paragraphNoBreakSpaceJoins(
    block,
    options.fieldValues,
  );
  const trailingGlueWidths = computeTrailingGlueWidths(
    block,
    options.fieldValues,
    noBreakSpaceJoins,
  );
  const protectedCrossRunGlueWidths = computeProtectedCrossRunGlueWidths(block);
  const followingTextLeads = computeFollowingTextLeads(
    block,
    options.fieldValues,
  );

  // Initialize line state
  let currentLine: LineState = {
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 0,
    width: 0,
    trailingWhitespaceWidth: 0,
    hangingPunctuationWidth: 0,
    regularSpaceWidth: 0,
    maxFontSize: DEFAULT_FONT_SIZE,
    maxFontMetrics: null,
    maxImageHeightPx: 0,
    maxExactImageHeightPx: 0,
    maxMathHeightPx: 0,
    availableWidth: firstLineWidth,
    leftOffset: firstLineFloatingMargins.leftMargin,
    rightOffset: firstLineFloatingMargins.rightMargin,
    ...(firstLineFloatingMargins.segments?.length
      ? { segmentZones: firstLineFloatingMargins.segments }
      : {}),
  };

  const calculateLineTypography = (
    line: LineState,
  ): LineTypography &
    Pick<
      MeasuredLine,
      "characterFillBand" | "textHeight" | "baselineShiftPx"
    > => {
    const paragraphFontSize = attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE;
    const paragraphFontFamily = attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY;
    let lineFontMetrics = line.maxFontMetrics;
    let fontSize = line.maxFontSize;
    if (!lineFontMetrics) {
      const blankRun =
        line.maxImageHeightPx === 0 && line.maxMathHeightPx === 0
          ? blankLineFontRun(runs, line)
          : undefined;
      const blankStyle = blankRun ? runToFontStyle(blankRun) : undefined;
      lineFontMetrics = blankStyle ? getFontMetrics(blankStyle) : null;
      fontSize = blankStyle?.fontSize ?? paragraphFontSize;
    }
    let consumedText: { fontSize: number; metrics: FontMetrics } | undefined;
    let shifted: { above: number; below: number } | undefined;
    let consumesText = false;
    for (let runIndex = line.fromRun; runIndex <= line.toRun; runIndex++) {
      const run = runs[runIndex];
      if (!run || !isTextRun(run)) {
        continue;
      }
      const start = runIndex === line.fromRun ? line.fromChar : 0;
      const end = runIndex === line.toRun ? line.toChar : run.text.length;
      if (end <= start) {
        continue;
      }
      consumesText = true;
      if (!givesLineHeight(run.text, start, end)) {
        continue;
      }
      const style = runToFontStyle(run);
      const lineHeightStyle = scriptLineHeightStyle({
        run,
        style: cjkLineHeightStyle(
          run,
          complexScriptLineHeightStyle(run, style),
        ),
        unshiftedFontSize:
          run.fontSize ?? attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE,
      });
      const scriptFontSize = lineHeightStyle.fontSize ?? DEFAULT_FONT_SIZE;
      const textMetrics = getFontMetrics(lineHeightStyle);
      const shiftPx = run.positionPx ?? 0;
      if (shiftPx !== 0) {
        const extent = singleLineExtent(scriptFontSize, textMetrics);
        shifted = {
          above: Math.max(shifted?.above ?? 0, extent.above + shiftPx),
          below: Math.max(shifted?.below ?? 0, extent.below - shiftPx),
        };
      }
      if (
        !consumedText ||
        scriptFontSize > consumedText.fontSize ||
        (scriptFontSize === consumedText.fontSize &&
          isCjkFont(lineHeightStyle.fontFamily ?? "") &&
          textMetrics.singleLineRatio > consumedText.metrics.singleLineRatio)
      ) {
        consumedText = { fontSize: scriptFontSize, metrics: textMetrics };
      }
    }
    if (consumedText) {
      const replacesCurrentMetrics =
        !line.maxFontMetrics ||
        consumedText.fontSize > fontSize ||
        (consumedText.fontSize === fontSize &&
          isCjkFont(consumedText.metrics.fontFamily ?? "") &&
          consumedText.metrics.singleLineRatio >
            (lineFontMetrics?.singleLineRatio ?? 0));
      if (replacesCurrentMetrics) {
        fontSize = consumedText.fontSize;
        lineFontMetrics = consumedText.metrics;
      }
    }
    let metrics =
      lineFontMetrics ??
      getFontMetrics({
        fontSize: paragraphFontSize,
        fontFamily: paragraphFontFamily,
        ...(attrs?.embeddedFontFamilyMap
          ? { embeddedFontFamilyMap: attrs.embeddedFontFamilyMap }
          : {}),
        ...(attrs?.documentFontFacts
          ? { documentFontFacts: attrs.documentFontFacts }
          : {}),
        ...(attrs?.defaultAlternateFontFamily !== undefined
          ? { alternateFontFamily: attrs.defaultAlternateFontFamily }
          : {}),
      });
    if (lines.length === 0) {
      ({ fontSize, metrics } = tallestWithListMarker(fontSize, metrics, attrs));
    }
    const typography = growLineForShiftedRuns(
      calculateTypographyMetrics(fontSize, spacing, metrics),
      singleLineExtent(fontSize, metrics),
      shifted,
      spacing,
    );

    const soleContentRun = (): Run | undefined => {
      let found: Run | undefined;
      for (let i = line.fromRun; i <= line.toRun; i++) {
        const candidate = runs[i];
        if (
          !candidate ||
          isLineBreakRun(candidate) ||
          candidate.kind === "renderedPageBreak"
        ) {
          continue;
        }
        if (isTextRun(candidate)) {
          const start = i === line.fromRun ? line.fromChar : 0;
          const end = i === line.toRun ? line.toChar : candidate.text.length;
          if (end <= start) {
            continue;
          }
        }
        if (found !== undefined) {
          return undefined;
        }
        found = candidate;
      }
      return found;
    };
    const soleRun = soleContentRun();

    // If an inline image or stacked equation is taller than the text-based
    // line height, the line grows to fit it. The reference layout seats these inline objects
    // as tall glyphs on the text baseline.
    const finalTypography = { ...typography };
    const imageBounds = line.inlineImageBounds;
    const shiftedImages = imageBounds?.hasOffset ? imageBounds : undefined;
    const inlineObjectHeight = Math.max(
      line.maxImageHeightPx,
      line.maxMathHeightPx,
    );
    const isStandaloneInlineImage =
      soleRun !== undefined &&
      isImageRun(soleRun) &&
      !isFloatingImageRun(soleRun) &&
      !isBlockLayoutImageRun(soleRun);
    const standaloneImageExtraSpacing =
      isStandaloneInlineImage &&
      line.maxExactImageHeightPx < line.maxImageHeightPx
        ? automaticExtraLineSpacing({ fontSize, spacing, metrics })
        : 0;
    const requiredInlineObjectHeight =
      inlineObjectHeight + standaloneImageExtraSpacing;
    if (shiftedImages && spacing?.lineRule !== "exact") {
      if (soleRun && isImageRun(soleRun)) {
        finalTypography.ascent = shiftedImages.ascent;
        finalTypography.descent =
          shiftedImages.descent + standaloneImageExtraSpacing;
        finalTypography.lineHeight =
          finalTypography.ascent + finalTypography.descent;
      } else {
        finalTypography.ascent = Math.max(
          typography.ascent,
          shiftedImages.ascent,
          line.maxMathHeightPx,
        );
        finalTypography.descent = Math.max(
          typography.descent,
          shiftedImages.descent,
        );
        finalTypography.lineHeight = Math.max(
          typography.lineHeight,
          finalTypography.ascent + finalTypography.descent,
        );
      }
    } else if (
      inlineObjectHeight > 0 &&
      requiredInlineObjectHeight > finalTypography.lineHeight
    ) {
      const objectHeight = inlineObjectHeight;
      const buffer = finalTypography.descent;
      // An image-only line anchors a standalone inline image to the line top
      // and adds any automatic paragraph-mark extra spacing below it. Fixed
      // spacing rules and exact-height previews keep zero extra descent.
      // Keep this paired with the painter's image-only flex alignment.
      if (
        line.maxExactImageHeightPx >= objectHeight ||
        (soleRun && isImageRun(soleRun))
      ) {
        finalTypography.lineHeight = objectHeight + standaloneImageExtraSpacing;
        finalTypography.ascent = objectHeight;
        finalTypography.descent = standaloneImageExtraSpacing;
      } else {
        // Object flowing with text/tabs (e.g. a logo + label header line):
        // the full object height sits above the baseline and only the text
        // descent is reserved below — no extra leading above it. The painter
        // baseline-aligns the row so the object bottom lands on the text
        // baseline.
        finalTypography.lineHeight = objectHeight + buffer;
        finalTypography.ascent = objectHeight;
      }
    }

    const placed = applyDocumentGrid(finalTypography, attrs, spacing);
    const gridActive =
      (attrs?.documentGridLinePitch ?? 0) > 0 && attrs?.snapToGrid !== false;
    const textLine =
      (consumesText || line.hasFieldText) &&
      !shiftedImages &&
      inlineObjectHeight === 0;
    if (spacing?.lineRule === "exact") {
      // Reserve a fifth of the fixed box below the baseline, even
      // when the box is shorter than the font. Keep the full fill band.
      const fixed = textLine && !gridActive && spacing.line !== undefined;
      const targetBaseline = spacing.preserveExactBaseline
        ? Math.min(
            placed.lineHeight,
            measuredLineBaseline(
              calculateTypographyMetrics(fontSize, undefined, metrics),
            ),
          )
        : placed.lineHeight * 0.8;
      return {
        ...placed,
        ...(fixed
          ? { baselineShiftPx: targetBaseline - measuredLineBaseline(placed) }
          : {}),
        characterFillBand: { topPx: 0, heightPx: placed.lineHeight },
      };
    }
    if (
      textLine &&
      !gridActive &&
      spacing?.lineRule === "atLeast" &&
      spacing.line !== undefined &&
      placed.lineHeight === finalTypography.lineHeight
    ) {
      // The minimum's spare room belongs above the natural line. Compute
      // it before run overhang grows the box, so lowering a run cannot
      // move the surrounding text up. Centered painting supplies half.
      const natural = calculateTypographyMetrics(fontSize, undefined, metrics);
      const spare = spacing.line - natural.lineHeight;
      if (spare > 0) {
        return { ...placed, baselineShiftPx: spare / 2 };
      }
    }

    // Automatic leading follows the text box at every multiplier. Keep
    // raised/lowered run overhang in the box and grid snapping in the advance.
    if (textLine && placed.lineHeight === finalTypography.lineHeight) {
      const leading = automaticExtraLineSpacing({ fontSize, spacing, metrics });
      if (leading > 0) {
        return { ...placed, textHeight: placed.lineHeight - leading };
      }
    }

    // The picture and the text descent are the natural content at the
    // baseline. Spacing and the document grid may reserve more room.
    const pictureAscent = shiftedImages?.ascent ?? line.maxImageHeightPx;
    const pictureDescent = shiftedImages?.descent ?? 0;
    if (
      (soleRun !== undefined && isImageRun(soleRun)) ||
      line.fromRun === line.toRun ||
      pictureAscent + pictureDescent <= 0 ||
      pictureAscent + pictureDescent <=
        calculateTypographyMetrics(fontSize, undefined, metrics).lineHeight
    )
      return placed;
    const baseline = measuredLineBaseline(placed);
    const topPx = Math.max(0, baseline - pictureAscent);
    const bottomPx = Math.min(
      placed.lineHeight,
      baseline + Math.max(typography.descent, pictureDescent),
    );
    if (bottomPx <= topPx) return placed;
    return {
      ...placed,
      characterFillBand: { topPx, heightPx: bottomPx - topPx },
    };
  };

  const getPostWrapAvailableWidth = (): number => {
    if (!floatingZones || floatingZones.length === 0) {
      return bodyContentWidth;
    }

    const lineTypography = calculateLineTypography(currentLine);
    let nextCumulativeHeight =
      cumulativeHeight +
      lineTypography.lineHeight +
      lineGapBefore(lines.length + 1);
    const estimatedLineHeight =
      ptToPx(DEFAULT_FONT_SIZE) * DEFAULT_LINE_HEIGHT_MULTIPLIER;
    const absoluteY = paragraphYOffset + nextCumulativeHeight;
    const clearY = findClearLineY(
      absoluteY,
      estimatedLineHeight,
      floatingZones,
      bodyContentWidth,
      MIN_WRAP_SEGMENT_WIDTH,
    );
    const skip = clearY - absoluteY;
    if (skip > 0) {
      nextCumulativeHeight += skip;
    }

    const floatingMargins = getFloatingMargins(
      nextCumulativeHeight,
      estimatedLineHeight,
      floatingZones,
      paragraphYOffset,
    );

    return Math.max(
      1,
      getFloatingAvailableWidth(floatingMargins, bodyContentWidth),
    );
  };

  /**
   * Finalize and push the current line to the lines array
   */
  const finalizeLine = (): void => {
    const finalTypography = skipsHeights
      ? NO_LINE_HEIGHT
      : calculateLineTypography(currentLine);

    const line: MeasuredLine = {
      fromRun: currentLine.fromRun,
      fromChar: currentLine.fromChar,
      toRun: currentLine.toRun,
      toChar: currentLine.toChar,
      width: canonicalLineWidth(
        currentLine.width - currentLine.trailingWhitespaceWidth,
      ),
      ...finalTypography,
      ...(currentLine.hangingPunctuationWidth > 0
        ? { hangingPunctuationWidth: currentLine.hangingPunctuationWidth }
        : {}),
      ...(currentLine.justificationPaint !== undefined
        ? { justificationPaint: currentLine.justificationPaint }
        : {}),
      ...(currentLine.discretionaryHyphen
        ? { discretionaryHyphen: currentLine.discretionaryHyphen }
        : {}),
      ...(currentLine.renderedPageBreakBefore
        ? { renderedPageBreakBefore: true }
        : {}),
    };

    // Only add offsets if they're non-zero (for floating images)
    if (currentLine.leftOffset > 0) {
      line.leftOffset = currentLine.leftOffset;
    }
    if (currentLine.rightOffset > 0) {
      line.rightOffset = currentLine.rightOffset;
    }

    // Attach any queued float-skip to this line; the painter reserves it
    // via marginTop and totalHeight already grew by this amount above.
    if (pendingFloatSkip > 0) {
      line.floatSkipBefore = pendingFloatSkip;
      pendingFloatSkip = 0;
    }

    lines.push(line);
    consecutiveHyphenatedLines = currentLine.discretionaryHyphen
      ? consecutiveHyphenatedLines + 1
      : 0;

    // Update cumulative height for next line's floating zone calculation
    cumulativeHeight += finalTypography.lineHeight;
  };

  // A note reference with its own sign shows nothing itself: it goes to the
  // line of the sign in the next run, and takes the note there with it.
  let heldReference: { referenceRun: number; signRun: number } | undefined;

  /**
   * Start a new line after the current one
   */
  const startNewLine = (
    runIndex: number,
    charIndex: number,
    clear?: LineBreakClear,
  ): void => {
    finalizeLine();
    const fromRun =
      heldReference !== undefined &&
      heldReference.signRun === runIndex &&
      charIndex === 0
        ? heldReference.referenceRun
        : runIndex;
    const gap = lineGapBefore(lines.length);
    cumulativeHeight += gap;
    pendingFloatSkip += gap;

    // Calculate available width for new line based on floating zones
    // Estimate the new line's height for overlap calculation
    const estimatedLineHeight =
      ptToPx(DEFAULT_FONT_SIZE) * DEFAULT_LINE_HEIGHT_MULTIPLIER;
    if (clear && floatingZones && floatingZones.length > 0) {
      const absoluteY = paragraphYOffset + cumulativeHeight;
      const clearedY = findClearBreakY(
        absoluteY,
        estimatedLineHeight,
        floatingZones,
        clear,
      );
      const clearSkip = clearedY - absoluteY;
      if (clearSkip > 0) {
        cumulativeHeight += clearSkip;
        pendingFloatSkip += clearSkip;
      }
    }
    skipObstructingFloats(estimatedLineHeight, bodyContentWidth);
    const floatingMargins = getFloatingMargins(
      cumulativeHeight,
      estimatedLineHeight,
      floatingZones,
      paragraphYOffset,
    );

    // Body content width minus floating image margins
    const adjustedWidth = Math.max(
      1,
      getFloatingAvailableWidth(floatingMargins, bodyContentWidth),
    );

    currentLine = {
      fromRun,
      fromChar: charIndex,
      toRun: runIndex,
      toChar: charIndex,
      width: 0,
      trailingWhitespaceWidth: 0,
      hangingPunctuationWidth: 0,
      regularSpaceWidth: 0,
      maxFontSize: DEFAULT_FONT_SIZE,
      maxFontMetrics: null,
      maxImageHeightPx: 0,
      maxExactImageHeightPx: 0,
      maxMathHeightPx: 0,
      availableWidth: adjustedWidth,
      leftOffset: floatingMargins.leftMargin,
      rightOffset: floatingMargins.rightMargin,
      ...(floatingMargins.segments?.length
        ? { segmentZones: floatingMargins.segments }
        : {}),
    };
  };

  /**
   * Update max font tracking for the current line
   */
  const updateMaxFont = (style: FontStyle): void => {
    if (skipsHeights) return;
    const fontSize = style.fontSize ?? DEFAULT_FONT_SIZE;
    // Update when this is the first run on the line (maxFontMetrics not yet set)
    // or when we find a larger font size. Without the !maxFontMetrics check,
    // lines with only <11pt text would use the 11pt default, inflating line height.
    if (!currentLine.maxFontMetrics || fontSize > currentLine.maxFontSize) {
      currentLine.maxFontSize = fontSize;
      currentLine.maxFontMetrics = getFontMetrics(style);
      return;
    }
    // Same-size tie: an East-Asian face carries a taller single-line ratio
    // than a Latin face at the same font size, and Word sizes a mixed line to
    // its tallest run — so a CJK line-height style must be able to raise the
    // metrics even when it does not raise the font size (Latin run first, CJK
    // run after, both at the body size is the common Japanese-document case).
    // Gated on the candidate being a CJK face so Latin-only lines keep the
    // existing first-run-wins tie behaviour bit-for-bit.
    if (
      fontSize !== currentLine.maxFontSize ||
      !isCjkFont(style.fontFamily ?? "")
    ) {
      return;
    }
    const metrics = getFontMetrics(style);
    if (metrics.singleLineRatio > currentLine.maxFontMetrics.singleLineRatio) {
      currentLine.maxFontMetrics = metrics;
    }
  };

  let crossRunResume: { runIndex: number; charIndex: number } | undefined;
  // The run whose leading text the content before it already carried in its
  // wrap decision (see `computeTrailingGlueWidths`). A run boundary inside a
  // word is no break opportunity, so that text stays on the line it was fitted
  // to instead of being weighed again as if it could wrap alone.
  let gluedRunIndex: number | undefined;

  let lastContentRun: number | undefined;

  // Process each run
  for (let runIndex = 0; runIndex < runs.length; runIndex++) {
    if (crossRunResume && runIndex < crossRunResume.runIndex) {
      continue;
    }
    const leadIsGlued = gluedRunIndex === runIndex;
    gluedRunIndex = undefined;
    // SAFETY: runIndex is bounded by runs.length
    const run = runs[runIndex]!;
    if (heldReference !== undefined && heldReference.signRun < runIndex) {
      heldReference = undefined;
    }

    if (run.kind === "renderedPageBreak") {
      // Resolve the tail once, only for paragraphs with cached page boundaries.
      lastContentRun ??= runs.findLastIndex(
        (candidate) => !isIgnorableFinalTailRun(candidate),
      );
      if (runIndex >= lastContentRun) {
        currentLine.toRun = runIndex;
        currentLine.toChar = 0;
        continue;
      }
      const lineHasContent =
        currentLine.width > 0 ||
        currentLine.maxImageHeightPx > 0 ||
        currentLine.maxMathHeightPx > 0;
      if (lineHasContent) {
        startNewLine(runIndex + 1, 0);
      } else {
        currentLine.fromRun = runIndex + 1;
        currentLine.toRun = runIndex + 1;
        currentLine.fromChar = 0;
        currentLine.toChar = 0;
      }
      currentLine.renderedPageBreakBefore = true;
      continue;
    }

    if (isLineBreakRun(run)) {
      // Force line break, clearing floats on requested side(s) per w:br/@w:clear
      currentLine.toRun = runIndex;
      currentLine.toChar = 0;
      startNewLine(runIndex + 1, 0, run.clear);
      continue;
    }

    if (isTabRun(run)) {
      const followingWidth = measureInlineWidthAfterTab(
        runs,
        runIndex,
        options.fieldValues,
      );
      const decimalPrefixWidth = measureDecimalPrefixWidthAfterTab(
        runs,
        runIndex,
        options.fieldValues,
      );

      // Tab width comes from the shared tab-stop model (`calculateTabWidth` —
      // computeTabStops + alignment) that the painter also uses, so measurer
      // and painter agree on line widths. `calculateTabWidth` works in
      // content-area coordinates (tab stops are measured from the
      // content-area left edge), so the indent and any first-line offset are
      // folded in here; the line-wrap math further down stays indent-relative.
      const lineX = currentLine.width + currentLine.leftOffset;
      const isFirstLine = lines.length === 0;
      // First-line text body starts past any list marker (the marker occupies
      // the hanging zone for `suff="tab"` lists, or sits inline before the
      // body for other suffixes). Folding `markerInlineWidth` in keeps
      // `contentX` aligned with where the body cursor actually sits in the
      // content area — without it, a hanging + tab-suffix list (e.g. a TOC
      // entry style with a right-aligned dot-leader tab stop) understates
      // the cursor by `hanging`, the resulting tab width overshoots the
      // line's text budget by the same amount, and the line wrongly wraps.
      const contentX =
        indentLeft +
        (isFirstLine ? firstLineOffset + markerInlineWidth : 0) +
        lineX;
      const tabContext: TabContext = {
        ...(attrs?.tabs !== undefined ? { explicitStops: attrs.tabs } : {}),
        ...(attrs?.defaultTabStopTwips !== undefined
          ? { defaultTabInterval: attrs.defaultTabStopTwips }
          : {}),
        leftIndent: pixelsToTwips(indentLeft),
      };
      const tabResult = calculateTabWidth(contentX, tabContext, {
        followingWidth,
        ...(decimalPrefixWidth === undefined ? {} : { decimalPrefixWidth }),
      });
      let tabWidth = tabResult.width;
      const authoredEndpoint = contentX + tabWidth + followingWidth;
      const activeContentRightEdge = maxWidth - currentLine.rightOffset;
      // Explicit `w:tab` stops are authored against the content box, so one
      // past the right indent (`w:ind/@w:right`) is honoured while the content
      // it positions still ends inside the active content frame.
      const preservesAuthoredStop =
        (tabResult.alignment === "end" &&
          options.allowEndTabOverflow === true) ||
        (tabResult.explicit === true &&
          authoredEndpoint <= activeContentRightEdge + WIDTH_TOLERANCE);
      const landsOnLeftIndent =
        tabResult.alignment === "start" &&
        indentLeft > 0 &&
        Math.abs(contentX + tabWidth - indentLeft) <= WIDTH_TOLERANCE;

      const lineRightEdgeX =
        indentLeft +
        (isFirstLine ? firstLineOffset + markerInlineWidth : 0) +
        currentLine.availableWidth +
        currentLine.leftOffset;
      const lineHasContent = currentLine.width > WIDTH_TOLERANCE;
      if (
        lineHasContent &&
        !preservesAuthoredStop &&
        !landsOnLeftIndent &&
        defaultTabStopPastLineEnd(
          tabResult,
          contentX + tabWidth,
          lineRightEdgeX,
        )
      ) {
        // When preserved padding already spans the continuation stop,
        // repeating the tab can push an otherwise fitting word off the line.
        const continuation = calculateTabWidth(indentLeft, tabContext, {
          followingWidth,
        });
        if (
          !continuation.explicit &&
          !floatingZones?.length &&
          followingWidth <= bodyContentWidth + WIDTH_TOLERANCE &&
          followingWidth + continuation.width >
            bodyContentWidth + WIDTH_TOLERANCE &&
          leadingSpaceWidthAfterTab(runs, runIndex) >= continuation.width
        ) {
          currentLine.trailingWhitespaceWidth = 0;
          currentLine.hangingPunctuationWidth = 0;
          currentLine.regularSpaceWidth = 0;
          currentLine.toRun = runIndex;
          currentLine.toChar = 1;
          startNewLine(runIndex + 1, 0);
          continue;
        }
        // A tab whose next default stop lies past the line end moves to the
        // next line, where it advances again from that line's start, even
        // with nothing after it.
        startNewLine(runIndex, 0);
        runIndex--;
        continue;
      }
      if (
        !preservesAuthoredStop &&
        !landsOnLeftIndent &&
        !hasFollowingTabOnLine(runs, runIndex) &&
        canClampTabToRightEdge(
          tabResult.alignment,
          currentLine.width,
          hasPriorTabOnLine(runs, runIndex),
          followingWidth,
          currentLine.availableWidth,
        ) &&
        (tabWidth > 0 || followingWidth > 0) &&
        contentX + tabWidth + followingWidth > lineRightEdgeX + WIDTH_TOLERANCE
      ) {
        tabWidth = Math.max(1, lineRightEdgeX - contentX - followingWidth);
      }

      // A preserved explicit stop keeps enough budget for its endpoint even
      // when a paragraph right indent narrows the ordinary line edge; default
      // and out-of-frame tabs retain the clamp above.
      if (preservesAuthoredStop) {
        currentLine.availableWidth = Math.max(
          currentLine.availableWidth,
          currentLine.width + tabWidth + followingWidth,
        );
      }

      if (
        currentLine.width + tabWidth >
        currentLine.availableWidth + WIDTH_TOLERANCE
      ) {
        // Tab doesn't fit, start new line
        startNewLine(runIndex, 0);
        if (lineHasContent) {
          // Measure the tab again from the new line's start.
          runIndex--;
          continue;
        }
      }

      currentLine.width += tabWidth;
      currentLine.trailingWhitespaceWidth = 0;
      currentLine.hangingPunctuationWidth = 0;
      // The tab holds its stop, so spaces before it neither stretch nor
      // shrink when the line is justified; only later spaces can.
      currentLine.regularSpaceWidth = 0;
      currentLine.toRun = runIndex;
      currentLine.toChar = 1;
      continue;
    }

    if (isImageRun(run)) {
      const wrapType = run.wrapType;
      // Floating images paint in a page layer. The minimum-text-width pass
      // also skips inline images so their paint remains bounded by the cell.
      if (minimumContent || isFloatingImageRun(run)) {
        currentLine.toRun = runIndex;
        currentLine.toChar = 1;
        continue;
      }

      // Handle topAndBottom (block) images - they get their own line
      if (wrapType === "topAndBottom" || run.displayMode === "block") {
        // If current line has content, finish it first
        if (currentLine.width > 0) {
          startNewLine(runIndex, 0);
        }

        // The image gets its own line. For rotated images, reserve the
        // axis-aligned bounding-box height so the painter's bbox wrapper
        // (`renderBlockImage`, eigenpal #424) doesn't overflow the line
        // and bleed into the next paragraph. Non-rotated images keep
        // their intrinsic height. Helpers duplicated from the painter
        // until cross-PR dedupe with #518 lands.
        const imageHeight = rotatedBlockImageHeight(run);
        const distTop = run.distTop ?? 6;
        const distBottom = run.distBottom ?? 6;

        // Update line to contain just this image
        currentLine.toRun = runIndex;
        currentLine.toChar = 1;
        // Use image height plus margins as line height (already in pixels)
        currentLine.maxImageHeightPx = imageHeight + distTop + distBottom;

        // Start a new line after the image for subsequent content
        startNewLine(runIndex + 1, 0);
        continue;
      }

      // Handle inline image. Rotated images occupy their axis-aligned bbox,
      // not the raw `run.width × run.height`; the painter wraps them in a
      // bbox-sized span (eigenpal #424). The measurer must reserve the same
      // dims so line-break and line-height match what gets painted.
      const inlineBbox = inlineImageBoundingBox(run);
      const imageWidth = inlineBbox.width;
      const imageHeight = inlineBbox.height;

      if (
        currentLine.width > 0 &&
        currentLine.width + imageWidth >
          currentLine.availableWidth + WIDTH_TOLERANCE
      ) {
        // Image doesn't fit, start new line. Guarded on a non-empty line:
        // wrapping an image that is already alone on the line can't make it fit
        // and would just insert a blank row above it.
        startNewLine(runIndex, 0);
      }

      // The measurer reserves the image's intrinsic box. The painter fits an
      // over-wide plain inline image down with CSS `max-width: 100%`
      // (eigenpal/docx-editor#760), but that is left as a purely visual cap: a
      // CSS percentage of the line element doesn't correspond to a single
      // computed width once first-line indents, list markers, or floating-image
      // line offsets are in play, so predicting it here would under-reserve
      // height and risk overlap. Reserving the intrinsic box keeps measurement,
      // selection, and click geometry mutually consistent and never short.

      // The image's vertical footprint in the line includes its wp:inline
      // distT/distB wrap distances. These default to 0 for inline images
      // (unlike the block path's synthetic 6px). The painter applies them as
      // top/bottom margins on the <img>, so the run's flex baseline (the
      // margin-box edge) stays consistent with this reserved height. Record it
      // only after the wrap check above: the footprint belongs to the line the
      // image actually lands on, not the line it wrapped away from — otherwise
      // the previous line inflates to image height while the image's own line
      // stays text-height and following content paints over the overflow.
      // (eigenpal/docx-editor#767, fixes #766.)
      const imageFootprintPx =
        imageHeight + (run.distTop ?? 0) + (run.distBottom ?? 0);
      if (imageFootprintPx > currentLine.maxImageHeightPx) {
        currentLine.maxImageHeightPx = imageFootprintPx;
      }
      const offset = run.baselineOffsetPx ?? 0;
      const imageBounds = (currentLine.inlineImageBounds ??= {
        ascent: 0,
        descent: 0,
        hasOffset: false,
      });
      imageBounds.ascent = Math.max(
        imageBounds.ascent,
        imageHeight + (run.distTop ?? 0) + offset,
      );
      imageBounds.descent = Math.max(
        imageBounds.descent,
        (run.distBottom ?? 0) - offset,
      );
      imageBounds.hasOffset ||= offset !== 0;
      if (
        run.exactLineHeight === true &&
        imageFootprintPx > currentLine.maxExactImageHeightPx
      ) {
        currentLine.maxExactImageHeightPx = imageFootprintPx;
      }

      currentLine.width += imageWidth;
      currentLine.trailingWhitespaceWidth = 0;
      currentLine.hangingPunctuationWidth = 0;
      currentLine.toRun = runIndex;
      currentLine.toChar = 1;
      continue;
    }

    if (isFieldRun(run)) {
      // Measure the field at its resolved value when known so the line breaker
      // agrees with the painter; otherwise the cached fallback text.
      const fallback = fieldMeasureText(run, options.fieldValues);
      // Use the shared builder so the field result measures with the same fields
      // the painter renders — notably eastAsiaFontFamily, so a CJK field result
      // (DATE/TIME/PAGEREF/REF) wraps and tab-positions with its East-Asian font.
      const style = buildRunFontStyle(
        run,
        DEFAULT_FONT_FAMILY,
        DEFAULT_FONT_SIZE,
      );
      updateMaxFont(style);

      const fieldWidth = measureFieldWidth(run, fallback, style);
      const fieldSpaceWidth = compressibleSpaceWidth(fallback, style);
      // Text glued to the field's end (a closing parenthesis, a no-break
      // space) wraps with it, as a text run's last word carries its glue.
      const fieldTail = fallback.at(-1);
      const rawFieldGlueWidth =
        fieldTail !== undefined &&
        (!isBreakBetween(fieldTail, followingTextLeads[runIndex]) ||
          noBreakSpaceJoins?.closed(runIndex, fallback.length) === true)
          ? (trailingGlueWidths[runIndex] ?? 0)
          : 0;
      const fieldGlueWidth =
        rawFieldGlueWidth > 0 &&
        (minimumContent ||
          fieldWidth + rawFieldGlueWidth <=
            getPostWrapAvailableWidth() + WIDTH_TOLERANCE)
          ? rawFieldGlueWidth
          : 0;
      // Whether to shrink the line or wrap is weighed for the whole cluster,
      // the field and its glued tail, as for the same text in one run.
      const fieldTolerance = isJustifiedParagraph
        ? justifyFitTolerance(
            currentLine,
            lines.length === 0
              ? firstLineJustifyFitStrategy
              : continuationJustifyFitStrategy,
            fieldSpaceWidth,
            {
              width: currentLine.width + fieldWidth + fieldGlueWidth,
              innerSpaceWidth: fieldSpaceWidth,
            },
          )
        : WIDTH_TOLERANCE;
      if (
        !leadIsGlued &&
        currentLine.width > 0 &&
        currentLine.width + fieldWidth + fieldGlueWidth >
          currentLine.availableWidth + fieldTolerance
      ) {
        startNewLine(runIndex, 0);
        updateMaxFont(style);
      }

      if (run.resultShape !== "checkbox" && fallback.length > 0) {
        currentLine.hasFieldText = true;
      }
      currentLine.width += fieldWidth;
      currentLine.regularSpaceWidth += fieldSpaceWidth;
      currentLine.trailingWhitespaceWidth = 0;
      currentLine.hangingPunctuationWidth = 0;
      currentLine.toRun = runIndex;
      currentLine.toChar = 1;
      if (fieldGlueWidth > 0) gluedRunIndex = runIndex + 1;
      continue;
    }

    if (isMathRun(run)) {
      const style = mathRunFontStyle(run);
      updateMaxFont(style);
      const { width: mathWidth, height: mathFootprintPx } = measureMathRun(run);
      if (
        currentLine.width > 0 &&
        currentLine.width + mathWidth >
          currentLine.availableWidth + WIDTH_TOLERANCE
      ) {
        startNewLine(runIndex, 0);
        updateMaxFont(style);
      }
      if (mathFootprintPx > currentLine.maxMathHeightPx) {
        currentLine.maxMathHeightPx = mathFootprintPx;
      }
      currentLine.width += mathWidth;
      currentLine.trailingWhitespaceWidth = 0;
      currentLine.hangingPunctuationWidth = 0;
      currentLine.toRun = runIndex;
      currentLine.toChar = 1;
      continue;
    }

    if (isTextRun(run)) {
      const textRun = run as TextRun;
      const text = textRun.text;
      const style = runToFontStyle(textRun);
      const effectiveLineBreakPolicy = resolveEffectiveLineBreakPolicy({
        attrs: block.attrs,
        run: textRun,
      });
      const breakPolicy = effectiveLineBreakPolicy.provider;
      // Line height comes from the CJK-aware style; width measurement below
      // keeps `style` so wrapping is unchanged.
      const lineHeightStyle = scriptLineHeightStyle({
        run: textRun,
        style: cjkLineHeightStyle(
          textRun,
          complexScriptLineHeightStyle(textRun, style),
        ),
        unshiftedFontSize:
          textRun.fontSize ?? attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE,
      });

      if (!text || text.length === 0) {
        if (textRun.noteMarkSource === "custom" && runIndex + 1 < runs.length) {
          heldReference = {
            referenceRun: heldReference?.referenceRun ?? runIndex,
            signRun: runIndex + 1,
          };
          if (leadIsGlued) gluedRunIndex = runIndex + 1;
          continue;
        }
        // Empty text run, just update position
        updateMaxFont(lineHeightStyle);
        currentLine.toRun = runIndex;
        currentLine.toChar = 0;
        if (leadIsGlued) gluedRunIndex = runIndex + 1;
        continue;
      }

      // Find word break points for wrapping
      const wordBreaks = openWordBreaks(
        findWordBreaks(text, breakPolicy),
        noBreakSpaceJoins,
        runIndex,
      );

      // Process text word by word
      let charIndex =
        crossRunResume?.runIndex === runIndex ? crossRunResume.charIndex : 0;
      if (crossRunResume?.runIndex === runIndex) {
        crossRunResume = undefined;
      }
      let wordBreakIndex = 0;
      let activeHyphenationWord:
        | { start: number; end: number; text: string; breaks: number[] }
        | undefined;

      while (charIndex < text.length) {
        // Find next word boundary
        while (
          (wordBreaks[wordBreakIndex] ?? Number.POSITIVE_INFINITY) <= charIndex
        ) {
          wordBreakIndex += 1;
        }
        const nextBreak = wordBreaks[wordBreakIndex] ?? text.length;

        // Extract word (includes trailing space if present). Word consumes a
        // break-space without including it in the current line's fit width.
        // Keep the full width while accumulating in case another word follows
        // on this line, then remove any whitespace still trailing at finalize.
        const word = text.slice(charIndex, nextBreak);
        const { measuredWord, wordWidth, fullWordWidth } =
          measureWordWithTrailingWhitespace(word, style);
        // Word-break tokens are measured separately, but character
        // spacing (`w:spacing`) follows every character, including the last
        // one of a token or run, so the spacing owed by the previous
        // character on the line is added before this token.
        let leadingLetterSpacing = precedingLetterSpacing({
          block,
          line: currentLine,
          runIndex,
          charIndex,
          runStyle: style,
        });
        const hangingPunctuationWidth = trailingHangingPunctuationWidth(
          measuredWord,
          style,
          breakPolicy,
          effectiveLineBreakPolicy.hangingPunctuation,
        );
        const isFirstLine = lines.length === 0;
        const regularSpaceWidth = compressibleSpaceWidth(measuredWord, style);
        const justifyFitStrategy = isFirstLine
          ? firstLineJustifyFitStrategy
          : continuationJustifyFitStrategy;
        const widthTolerance = isJustifiedParagraph
          ? justifyFitTolerance(
              currentLine,
              justifyFitStrategy,
              regularSpaceWidth,
              {
                width: currentLine.width + leadingLetterSpacing + wordWidth,
                innerSpaceWidth: 0,
              },
            )
          : ordinaryTolerance;

        const automaticHyphenation =
          effectiveLineBreakPolicy.automaticHyphenation;
        const mayHyphenateLine =
          !minimumContent &&
          automaticHyphenation.type === "enabled" &&
          (automaticHyphenation.consecutiveLineLimit === 0 ||
            consecutiveHyphenatedLines <
              automaticHyphenation.consecutiveLineLimit) &&
          exceedsHyphenationZone(
            currentLine,
            automaticHyphenation.hyphenationZoneTwips,
          );
        const isRunTail = nextBreak === text.length;
        const crossRunWord =
          mayHyphenateLine &&
          isRunTail &&
          word.length > 0 &&
          !isBreakChar(word.at(-1))
            ? collectCrossRunWord({
                block,
                startRunIndex: runIndex,
                startChar: charIndex,
              })
            : undefined;
        if (
          mayHyphenateLine &&
          crossRunWord === undefined &&
          measuredWord.length > 0 &&
          (activeHyphenationWord === undefined ||
            charIndex < activeHyphenationWord.start ||
            charIndex >= activeHyphenationWord.end)
        ) {
          const fullWordEnd = charIndex + measuredWord.length;
          const fullWordText = text.slice(charIndex, fullWordEnd);
          activeHyphenationWord = {
            start: charIndex,
            end: fullWordEnd,
            text: fullWordText,
            breaks: findHyphenationBreaks(fullWordText, breakPolicy),
          };
        }

        const overflowsCurrentLine =
          wordWidth > 0 &&
          currentLine.width + leadingLetterSpacing + wordWidth >
            currentLine.availableWidth + widthTolerance;
        if (mayHyphenateLine && overflowsCurrentLine && activeHyphenationWord) {
          const consumed = charIndex - activeHyphenationWord.start;
          const spaceLeft =
            currentLine.availableWidth -
            currentLine.width -
            leadingLetterSpacing +
            widthTolerance;
          const hyphenWidth = measureTextWidth("-", style);
          let fittingBreak: number | undefined;
          for (const breakOffset of activeHyphenationWord.breaks) {
            if (
              breakOffset <= consumed ||
              breakOffset >= activeHyphenationWord.text.length
            ) {
              continue;
            }
            const prefix = activeHyphenationWord.text.slice(
              consumed,
              breakOffset,
            );
            if (measureTextWidth(prefix, style) + hyphenWidth <= spaceLeft) {
              fittingBreak = breakOffset;
            }
          }
          if (fittingBreak !== undefined) {
            const absoluteBreak = activeHyphenationWord.start + fittingBreak;
            const prefix = text.slice(charIndex, absoluteBreak);
            currentLine.width +=
              leadingLetterSpacing +
              measureTextWidth(prefix, style) +
              hyphenWidth;
            currentLine.trailingWhitespaceWidth = 0;
            currentLine.hangingPunctuationWidth = 0;
            currentLine.toRun = runIndex;
            currentLine.toChar = absoluteBreak;
            currentLine.discretionaryHyphen = { runIndex };
            startNewLine(runIndex, absoluteBreak);
            updateMaxFont(lineHeightStyle);
            charIndex = absoluteBreak;
            continue;
          }
        }

        if (
          crossRunWord &&
          currentLine.width + leadingLetterSpacing + crossRunWord.width >
            currentLine.availableWidth + widthTolerance
        ) {
          const spaceLeft =
            currentLine.availableWidth -
            currentLine.width -
            leadingLetterSpacing +
            widthTolerance;
          let fittingPrefix: CrossRunPrefix | undefined;
          for (
            let breakIndex = crossRunWord.breaks.length - 1;
            breakIndex >= 0;
            breakIndex -= 1
          ) {
            const breakOffset = crossRunWord.breaks[breakIndex];
            if (breakOffset === undefined) {
              continue;
            }
            if (breakOffset <= 0 || breakOffset >= crossRunWord.text.length) {
              continue;
            }
            const prefix = measureCrossRunPrefix(crossRunWord, breakOffset);
            if (
              prefix &&
              prefix.width + measureTextWidth("-", prefix.hyphenStyle) <=
                spaceLeft
            ) {
              fittingPrefix = prefix;
              break;
            }
          }
          if (fittingPrefix) {
            for (const segment of fittingPrefix.segments) {
              updateMaxFont(
                cjkLineHeightStyle(
                  segment.run,
                  complexScriptLineHeightStyle(segment.run, segment.style),
                ),
              );
            }
            currentLine.width +=
              leadingLetterSpacing +
              fittingPrefix.width +
              measureTextWidth("-", fittingPrefix.hyphenStyle);
            currentLine.trailingWhitespaceWidth = 0;
            currentLine.hangingPunctuationWidth = 0;
            currentLine.toRun = fittingPrefix.endRunIndex;
            currentLine.toChar = fittingPrefix.endChar;
            currentLine.discretionaryHyphen = {
              runIndex: fittingPrefix.endRunIndex,
            };
            startNewLine(fittingPrefix.endRunIndex, fittingPrefix.endChar);
            if (fittingPrefix.endRunIndex === runIndex) {
              updateMaxFont(lineHeightStyle);
              charIndex = fittingPrefix.endChar;
              continue;
            }
            crossRunResume = {
              runIndex: fittingPrefix.endRunIndex,
              charIndex: fittingPrefix.endChar,
            };
            charIndex = text.length;
            continue;
          }
        }

        // If the word itself is longer than a line, hard-break by grapheme.
        // Use substring measurement (not char-by-char accumulation) to preserve
        // kerning accuracy. Char-by-char accumulation overestimates width by
        // ~1-2px per line due to lost kerning, causing extra wraps in narrow cells.
        if (
          !minimumContent &&
          wordWidth - hangingPunctuationWidth >
            currentLine.availableWidth + widthTolerance
        ) {
          // Long word that needs hard-breaking. DON'T start a new line first —
          // fill the remaining space on the current line with as many characters
          // as possible. This prevents wasting a full line when a small run
          // (like "{" at 10pt) precedes a long word (like a variable at 5.5pt).
          const nextChunkEnd = createWordChunker(
            measuredWord,
            style,
            breakPolicy,
          );
          let chunkStart = 0;
          let chunkLeadingLetterSpacing = leadingLetterSpacing;

          while (chunkStart < measuredWord.length) {
            const spaceLeft =
              currentLine.availableWidth -
              currentLine.width -
              chunkLeadingLetterSpacing +
              WIDTH_TOLERANCE;
            const chunkEnd = nextChunkEnd(spaceLeft, currentLine.width === 0);

            // Retry on an empty line, where at least one grapheme is admitted.
            if (chunkEnd === chunkStart) {
              startNewLine(runIndex, charIndex + chunkStart);
              chunkLeadingLetterSpacing = 0;
              updateMaxFont(lineHeightStyle);
              continue;
            }

            const chunk = measuredWord.slice(chunkStart, chunkEnd);
            const chunkWidth = measureTextWidth(chunk, style);

            currentLine.width += chunkLeadingLetterSpacing + chunkWidth;
            currentLine.hangingPunctuationWidth = 0;
            chunkLeadingLetterSpacing = 0;
            currentLine.trailingWhitespaceWidth =
              chunkWidth -
              measureTextWidth(trimLineEndWhitespace(chunk), style);
            currentLine.regularSpaceWidth += compressibleSpaceWidth(
              chunk,
              style,
            );
            currentLine.toRun = runIndex;
            currentLine.toChar = charIndex + chunkEnd;

            chunkStart = chunkEnd;
            if (chunkStart < measuredWord.length) {
              startNewLine(runIndex, charIndex + chunkStart);
              updateMaxFont(lineHeightStyle);
            }
          }

          const trailingWhitespaceWidth = fullWordWidth - wordWidth;
          currentLine.width += trailingWhitespaceWidth;
          currentLine.trailingWhitespaceWidth = trailingWhitespaceWidth;
          currentLine.regularSpaceWidth += compressibleSpaceWidth(word, style);
          currentLine.toChar = nextBreak;

          charIndex = nextBreak;
          continue;
        }

        // Check if word fits on current line. If this is the last word in a
        // run and the next run starts without whitespace, include that glued
        // width in the wrap decision so a note marker or format-only word
        // split is not stranded on the next line (eigenpal/docx-editor#991).
        const wordTail = word.at(-1);
        const protectedGlueWidth = protectedCrossRunGlueWidths[runIndex] ?? 0;
        // Spaces that join a no-break space in the next run are inside the
        // cluster, not trailing whitespace that may hang past the line end.
        const tailJoinsNext =
          isRunTail &&
          noBreakSpaceJoins?.closed(runIndex, text.length) === true;
        const rawGlueWidth =
          isRunTail &&
          wordTail !== undefined &&
          (!isBreakBetween(wordTail, followingTextLeads[runIndex]) ||
            tailJoinsNext ||
            protectedGlueWidth > 0)
            ? Math.max(trailingGlueWidths[runIndex] ?? 0, protectedGlueWidth) +
              (tailJoinsNext ? fullWordWidth - wordWidth : 0)
            : 0;
        const glueWidth =
          rawGlueWidth > 0 &&
          (minimumContent ||
            wordWidth + rawGlueWidth <=
              getPostWrapAvailableWidth() + widthTolerance)
            ? rawGlueWidth
            : 0;
        const hangingAllowance = glueWidth === 0 ? hangingPunctuationWidth : 0;
        const candidateWidth =
          currentLine.width +
          leadingLetterSpacing +
          wordWidth +
          glueWidth -
          hangingAllowance;
        // Shrinking the line or wrapping is weighed for the word together
        // with the text glued to it, as for the same text in one run.
        const clusterTolerance =
          isJustifiedParagraph && glueWidth > 0
            ? justifyFitTolerance(
                currentLine,
                justifyFitStrategy,
                regularSpaceWidth,
                {
                  width:
                    currentLine.width +
                    leadingLetterSpacing +
                    wordWidth +
                    glueWidth,
                  innerSpaceWidth: 0,
                },
              )
            : widthTolerance;
        // The run's first word was fitted together with the content before
        // it, which has no break opportunity to give it up at.
        const fittedWithPrevious = leadIsGlued && charIndex === 0;
        const candidateFit = isJustifiedParagraph
          ? resolveTextCandidateFit(
              isFinalTextCandidate(block, runIndex, nextBreak),
              candidateWidth,
              currentLine.availableWidth,
              fittedWithPrevious
                ? Math.max(
                    clusterTolerance,
                    candidateWidth - currentLine.availableWidth,
                  )
                : clusterTolerance,
            )
          : undefined;
        const finalWrapTolerance = candidateFit?.tolerancePx ?? widthTolerance;
        // Let collapsible whitespace remain at the previous line's tail until
        // visible content decides whether to wrap. Starting a line from an
        // overflowed space creates whitespace-only soft-wrap lines.
        if (
          !fittedWithPrevious &&
          wordWidth > 0 &&
          currentLine.width > 0 &&
          currentLine.width + leadingLetterSpacing + wordWidth + glueWidth >
            currentLine.availableWidth + finalWrapTolerance + hangingAllowance
        ) {
          // Word doesn't fit, start new line
          startNewLine(runIndex, charIndex);
          leadingLetterSpacing = 0;
          // Re-apply font metrics to the new line (startNewLine resets maxFontSize)
          updateMaxFont(lineHeightStyle);
        }

        if (candidateFit?.type === "final-contraction-admitted") {
          currentLine.justificationPaint = candidateFit.paint;
        }

        // Add word to current line
        currentLine.width += leadingLetterSpacing + fullWordWidth;
        if (measuredWord.length > 0) {
          currentLine.hangingPunctuationWidth = hangingAllowance;
        }
        const wordTrailingWhitespaceWidth = fullWordWidth - wordWidth;
        // `findWordBreaks` yields each ASCII space separately, so consecutive
        // trailing segments must accumulate until visible content follows.
        currentLine.trailingWhitespaceWidth =
          wordWidth === 0
            ? currentLine.trailingWhitespaceWidth +
              leadingLetterSpacing +
              wordTrailingWhitespaceWidth
            : wordTrailingWhitespaceWidth;
        currentLine.regularSpaceWidth += compressibleSpaceWidth(word, style);
        currentLine.toRun = runIndex;
        currentLine.toChar = nextBreak;
        if (isRunTail && glueWidth > 0) gluedRunIndex = runIndex + 1;

        charIndex = nextBreak;
      }
    }
  }

  const listParagraphMarkFontSize = attrs?.listParagraphMarkFontSize;
  if (
    listParagraphMarkFontSize !== undefined &&
    listParagraphMarkFontSize > currentLine.maxFontSize
  ) {
    const fontFamily =
      currentLine.maxFontMetrics?.fontFamily ?? attrs?.defaultFontFamily;
    updateMaxFont({
      fontSize: listParagraphMarkFontSize,
      ...(fontFamily === undefined ? {} : { fontFamily }),
      ...(currentLine.maxFontMetrics === null &&
      attrs?.defaultAlternateFontFamily !== undefined
        ? { alternateFontFamily: attrs.defaultAlternateFontFamily }
        : {}),
    });
  }

  // Finalize the last line
  finalizeLine();

  // Calculate total height — include floatSkipBefore from lines bumped past
  // floats so containers stay sized correctly.
  const totalHeight = lines.reduce(
    (sum, line) => sum + measuredLineAdvance(line),
    0,
  );

  // Add spacing before/after
  let totalWithSpacing = totalHeight;
  if (spacing?.before) {
    totalWithSpacing += spacing.before;
  }
  if (spacing?.after) {
    totalWithSpacing += spacing.after;
  }

  return {
    kind: "paragraph",
    lines,
    totalHeight: totalWithSpacing,
  };
}

/**
 * Get per-character widths for a text run (for click positioning)
 *
 * @param run - The text run to measure
 * @returns Array of character widths
 */
export function getRunCharWidths(run: TextRun): number[] {
  const style = runToFontStyle(run);
  const result = measureRun(run.text, style);
  return result.charWidths;
}
