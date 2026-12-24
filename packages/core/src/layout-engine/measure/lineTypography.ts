/**
 * Line height and typography metrics: font-driven line heights, East Asian
 * and complex-script line height styles, empty-paragraph metrics, and
 * document-grid line pitch.
 */

import {
  CJK_FALLBACK_FONT_FAMILY,
  DEFAULT_SINGLE_LINE_RATIO,
  isCjkFont,
} from "../../utils/fontResolver";
import {
  hasCjk,
  hasComplexScript,
  hasEastAsiaSlotText,
  SCRIPT_CLASS,
  segmentByScript,
} from "../../utils/scriptSegments";
import type { ParagraphAttrs, ParagraphSpacing, TextRun } from "../types";
import { scriptStyle } from "./advanceComposition";
import {
  applyComplexScriptFormatting,
  hasComplexScriptFormatting,
} from "./complexScriptFormatting";
import { resolveListMarkerFont } from "./listMarkerWidth";
import { DEFAULT_FONT_FAMILY, ptToPx } from "./measureHelpers";
import { getFontMetrics } from "./measureProvider";
import type { FontMetrics, FontStyle } from "./measureTypes";
import { resolveParagraphMarkFont } from "./paragraphMarkFont";
import {
  DEFAULT_FONT_SIZE,
  DEFAULT_LINE_HEIGHT_MULTIPLIER,
} from "./paragraphMeasureShared";
import type { LineTypography } from "./paragraphMeasureShared";

/**
 * Line-HEIGHT style for a text run. Word derives a CJK line's height from an
 * East-Asian face, not the run's ascii font: real documents routinely put CJK
 * glyphs in runs whose ascii/eastAsia fonts are Latin (e.g. `w:eastAsia`
 * "Century"), and Word font-links those glyphs to the default East-Asian face
 * and uses its taller single-line height (≈1.303 vs the ≈1.15 Latin default).
 *
 * When the run holds CJK text, swap `fontFamily` to the face whose
 * `singleLineRatio` Word would actually use: the run's `w:eastAsia` font when
 * it is a real CJK face, the run's own ascii font when THAT is a CJK face, or
 * `CJK_FALLBACK_FONT_FAMILY` otherwise. Non-CJK runs return `baseStyle`
 * unchanged, so Latin-only documents are unaffected by construction.
 *
 * The result feeds `updateMaxFont` (line height) ONLY — width measurement
 * keeps the base style so wrapping is untouched.
 */
export function cjkLineHeightStyle(
  run: Pick<TextRun, "text">,
  baseStyle: FontStyle,
): FontStyle {
  if (!run.text) {
    return baseStyle;
  }
  const eastAsia = baseStyle.eastAsiaFontFamily;
  const eastAsiaFace = eastAsia !== undefined && isCjkFont(eastAsia);
  // Symbols a `w:hint="eastAsia"` moves paint with the run's East Asian face,
  // so they size the line only when there is one.
  if (
    !hasCjk(run.text) &&
    !(eastAsiaFace && hasEastAsiaSlotText(run.text, baseStyle.eastAsiaHint))
  ) {
    return baseStyle;
  }
  if (eastAsia !== undefined && eastAsiaFace) {
    const result = { ...baseStyle, fontFamily: eastAsia };
    delete result.alternateFontFamily;
    if (baseStyle.eastAsiaAlternateFontFamily !== undefined) {
      result.alternateFontFamily = baseStyle.eastAsiaAlternateFontFamily;
    }
    return result;
  }
  if (isCjkFont(baseStyle.fontFamily ?? DEFAULT_FONT_FAMILY)) {
    return baseStyle;
  }
  return { ...baseStyle, fontFamily: CJK_FALLBACK_FONT_FAMILY };
}

/** Pick the dominant typography metrics for a run containing complex script. */
export function complexScriptLineHeightStyle(
  run: TextRun,
  baseStyle: FontStyle,
): FontStyle {
  if (
    !hasComplexScriptFormatting(run) ||
    (!run.forceComplexScript && !hasComplexScript(run.text))
  ) {
    return baseStyle;
  }
  const complexStyle = applyComplexScriptFormatting(baseStyle, run);
  return (complexStyle.fontSize ?? DEFAULT_FONT_SIZE) >=
    (baseStyle.fontSize ?? DEFAULT_FONT_SIZE)
    ? complexStyle
    : baseStyle;
}

/**
 * Calculate typography metrics from font size and spacing settings
 *
 * @param fontSize - Font size in points
 * @param spacing - Paragraph spacing settings
 * @param metrics - Pre-calculated font metrics (in pixels)
 */
export function calculateTypographyMetrics(
  fontSize: number,
  spacing?: ParagraphSpacing,
  metrics?: FontMetrics | null,
): LineTypography {
  // Use font-box metrics (hhea / fontBoundingBox) rather than glyph ink bounds:
  // CSS line boxes and the display-list/PDF painters position baselines
  // against the font's own ascent/descent box, not the ink extent of "H"/"g".
  const fontSizePx = ptToPx(fontSize);
  const ascent = metrics?.fontBoxAscent ?? fontSizePx * 0.8;
  const descent = metrics?.fontBoxDescent ?? fontSizePx * 0.2;

  // Apply line spacing rules
  //
  // OOXML lineRule="auto" multipliers (w:line in 240ths):
  //   line=240 → 1.0x (single), line=276 → 1.15x (Word default), line=480 → 2.0x
  //
  // The multiplier base is the font's "single line" height per OOXML spec (§17.3.1.33):
  //   singleLine = (usWinAscent + usWinDescent) / unitsPerEm × fontSizePx
  // This ratio is font-specific (1.07–1.27 for common fonts). We use a hardcoded
  // lookup table of OS/2 metrics since Canvas fontBoundingBox is unreliable
  // cross-platform (Mac uses hhea, not usWin) and Google Font substitutes
  // report different metrics than the original fonts.
  const ratio = metrics?.singleLineRatio ?? DEFAULT_SINGLE_LINE_RATIO;
  const singleLineBase = fontSizePx * ratio;

  let lineHeight: number;

  if (spacing?.lineRule === "exact" && spacing.line !== undefined) {
    // Exact: use specified height exactly
    lineHeight = spacing.line;
  } else if (spacing?.lineRule === "atLeast" && spacing.line !== undefined) {
    // At least: use specified height or natural height, whichever is larger
    const defaultHeight = singleLineBase * DEFAULT_LINE_HEIGHT_MULTIPLIER;
    lineHeight = Math.max(spacing.line, defaultHeight);
  } else if (spacing?.line !== undefined && spacing.lineUnit === "multiplier") {
    // Multiplier applied to font's single-line height
    lineHeight = singleLineBase * spacing.line;
  } else if (spacing?.line !== undefined && spacing.lineUnit === "px") {
    // Pixel value
    lineHeight = spacing.line;
  } else {
    // No explicit spacing — OOXML spec default is line=240 (1.0x = single spacing).
    // Documents wanting 1.15x set w:line=276 explicitly in styles, which flows
    // through the multiplier branch above. This fallback is for paragraphs with
    // no style and no direct formatting.
    lineHeight = singleLineBase * DEFAULT_LINE_HEIGHT_MULTIPLIER;
  }

  return { ascent, descent, lineHeight };
}

type AutomaticExtraLineSpacingOptions = {
  fontSize: number;
  spacing: ParagraphSpacing | undefined;
  metrics?: FontMetrics | null;
};

/**
 * Extra vertical spacing added by automatic (`auto`/multiplier) line spacing
 * beyond single-line height (`1.0x`), in pixels.
 *
 * Fixed spacing rules (`exact`, `atLeast`, pixel `lineUnit`), unspecified
 * spacing, and multipliers at or below single spacing contribute `0`.
 */
export function automaticExtraLineSpacing({
  fontSize,
  spacing,
  metrics,
}: AutomaticExtraLineSpacingOptions): number {
  if (
    spacing?.line === undefined ||
    !Number.isFinite(spacing.line) ||
    spacing.lineUnit !== "multiplier" ||
    spacing.lineRule === "exact" ||
    spacing.lineRule === "atLeast" ||
    spacing.line <= DEFAULT_LINE_HEIGHT_MULTIPLIER
  ) {
    return 0;
  }
  const ratio = metrics?.singleLineRatio ?? DEFAULT_SINGLE_LINE_RATIO;
  const singleLineBase = ptToPx(fontSize) * ratio;
  return singleLineBase * (spacing.line - DEFAULT_LINE_HEIGHT_MULTIPLIER);
}

/**
 * The room a run of this size takes above and below the baseline in a
 * single-spaced line: the font's single-line height split in the
 * proportion of its ascender to its descender.
 */
export function singleLineExtent(
  fontSize: number,
  metrics: FontMetrics,
): { above: number; below: number } {
  const height = ptToPx(fontSize) * metrics.singleLineRatio;
  const box = metrics.fontBoxAscent + metrics.fontBoxDescent;
  const share = box > 0 ? metrics.fontBoxAscent / box : 0.8;
  return { above: height * share, below: height * (1 - share) };
}

/**
 * Grow a line for runs that `w:position` (§17.3.2.24) raises or lowers out
 * of it. A raised run's box reaches `shift` above where it would sit, so a
 * line whose tallest content already clears it keeps its height and one
 * that does not grows by the overhang, above for raised text and below for
 * lowered text. The overhang adds to the line's natural height: an
 * `atLeast` minimum that already holds the grown line keeps its height,
 * and an exact line height is fixed and clips instead.
 */
export function growLineForShiftedRuns(
  typography: LineTypography,
  line: { above: number; below: number },
  shifted: { above: number; below: number } | undefined,
  spacing: ParagraphSpacing | undefined,
): LineTypography {
  if (!shifted || spacing?.lineRule === "exact") {
    return typography;
  }
  const above = Math.max(0, shifted.above - line.above);
  const below = Math.max(0, shifted.below - line.below);
  if (above === 0 && below === 0) {
    return typography;
  }
  if (spacing?.lineRule === "atLeast") {
    // The minimum's slack absorbs the overhang first; whatever it cannot
    // hold grows the line on the side the overhang is on.
    const natural = line.above + line.below + above + below;
    const growth = natural - typography.lineHeight;
    if (growth <= 0) {
      return typography;
    }
    const aboveShare = (growth * above) / (above + below);
    return {
      ascent: typography.ascent + aboveShare,
      descent: typography.descent + growth - aboveShare,
      lineHeight: natural,
    };
  }
  return {
    ascent: typography.ascent + above,
    descent: typography.descent + below,
    lineHeight: typography.lineHeight + above + below,
  };
}

/**
 * The metrics of the tallest face a number or bullet is drawn in. Each stretch
 * of it takes the face its characters select, as the painters draw it.
 */
const listMarkerMetrics = (
  face: ReturnType<typeof resolveListMarkerFont>,
  text: string,
): FontMetrics => {
  let tallest: FontMetrics | undefined;
  const hasHAnsiFont = face.hAnsiFontFamily !== undefined;
  for (const segment of segmentByScript(text, { hasHAnsiFont })) {
    const metrics = getFontMetrics(
      segment.script === SCRIPT_CLASS.hAnsi
        ? scriptStyle(face, SCRIPT_CLASS.hAnsi)
        : cjkLineHeightStyle(segment, face),
    );
    if (!tallest || metrics.singleLineRatio > tallest.singleLineRatio) {
      tallest = metrics;
    }
  }
  return tallest ?? getFontMetrics(face);
};

/**
 * The font size and metrics that set the height of a paragraph's first line.
 * The number or bullet stands on that line as a run of its own, so it raises
 * the line when its box is taller than the text's: a Symbol bullet before
 * Arial, or a number set larger than its text.
 */
export function tallestWithListMarker(
  fontSize: number,
  metrics: FontMetrics,
  attrs: ParagraphAttrs | undefined,
): { fontSize: number; metrics: FontMetrics } {
  if (!attrs?.listMarker || attrs.listMarkerHidden) {
    return { fontSize, metrics };
  }
  const marker = resolveListMarkerFont({ attrs });
  const markerMetrics = listMarkerMetrics(marker, attrs.listMarker);
  const markerHeight = marker.fontSize * markerMetrics.singleLineRatio;
  if (markerHeight <= fontSize * metrics.singleLineRatio) {
    return { fontSize, metrics };
  }
  return marker.fontSize > fontSize
    ? { fontSize: marker.fontSize, metrics: markerMetrics }
    : {
        fontSize,
        metrics: { ...metrics, singleLineRatio: markerHeight / fontSize },
      };
}

/**
 * Word's "single line spacing" floor (≈ 1.15×) applied to empty paragraphs
 * with `auto`/`atLeast` line rules. Without this, narrow-metric fonts
 * (Arial Narrow, OS/2 ratio ≈ 1.117) collapse empty rows visibly tighter
 * than Word renders them. See eigenpal #391/#394.
 */
const WORD_SINGLE_LINE_FLOOR = 1.15;

/**
 * Calculate metrics for an empty paragraph.
 *
 * Word renders an empty paragraph as a single readable line — its line
 * height never collapses below 1.15 × font size, even when the doc
 * explicitly writes `<w:line w:val="240"/>` (1.0×). The floor is scoped to
 * `auto`/`atLeast` line rules; `exact` means exact (per OOXML §17.3.1.33)
 * and stays untouched.
 */
export function calculateEmptyParagraphMetrics(
  spacing?: ParagraphSpacing,
  attrs?: ParagraphAttrs,
): LineTypography {
  const markFont = resolveParagraphMarkFont(attrs);
  const { fontSize } = markFont;
  const metrics = getFontMetrics({
    ...(attrs?.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: attrs.embeddedFontFamilyMap }
      : {}),
    ...(attrs?.documentFontFacts
      ? { documentFontFacts: attrs.documentFontFacts }
      : {}),
    ...markFont,
  });
  const tallest = tallestWithListMarker(fontSize, metrics, attrs);
  const result = calculateTypographyMetrics(
    tallest.fontSize,
    spacing,
    tallest.metrics,
  );

  return applyDocumentGrid(
    applyParagraphMarkFloor(result, fontSize, spacing),
    attrs,
    spacing,
  );
}

/** `WORD_SINGLE_LINE_FLOOR` for a line sized by its paragraph mark alone. */
export const applyParagraphMarkFloor = (
  typography: LineTypography,
  markFontSize: number,
  spacing: ParagraphSpacing | undefined,
): LineTypography => {
  const floor = ptToPx(markFontSize) * WORD_SINGLE_LINE_FLOOR;
  return spacing?.lineRule === "exact" || typography.lineHeight >= floor
    ? typography
    : { ...typography, lineHeight: floor };
};

export function applyDocumentGrid(
  typography: LineTypography,
  attrs: ParagraphAttrs | undefined,
  spacing: ParagraphSpacing | undefined,
): LineTypography {
  const pitch = attrs?.documentGridLinePitch;
  if (pitch === undefined || pitch <= 0 || attrs?.snapToGrid === false) {
    return typography;
  }
  if (spacing?.lineRule === "exact") {
    return typography;
  }
  const lineHeight = Math.ceil(typography.lineHeight / pitch - 1e-9) * pitch;
  return lineHeight === typography.lineHeight
    ? typography
    : { ...typography, lineHeight };
}
