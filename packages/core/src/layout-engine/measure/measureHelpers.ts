/**
 * Pure measurement helpers — no canvas, no DOM, no worker.
 *
 * Unit conversions, font-string construction, run → FontStyle mapping, and
 * char-offset geometry. The layout engine imports these directly so it never
 * transitively pulls the canvas measurement backend; the canvas implementation
 * (`measureContainer.ts`) consumes them too.
 * Script sizing: eigenpal/docx-editor@585413d0 (Apache-2.0), modified for Folio.
 */

import { documentFontFactsCacheIdentity } from "../../fonts/documentFontFacts";
import {
  parseFontFamilyList,
  resolveFontFamily,
} from "../../utils/fontResolver";
import { DOCX_BOLD_FONT_WEIGHT } from "../../utils/fontWeights";
import {
  getHorizontalScaleFactor,
  normalizeHorizontalScalePercent,
} from "../../utils/horizontalScale";
import { eastAsiaHintApplies } from "../../utils/scriptSegments";
import type { RunFormatting } from "../types";
import { canvasFontSize } from "./canvasFontSize";
import type { FontStyle } from "./measureTypes";
import {
  FONT_KERNING_MODE,
  getFontKerningMode,
  getRunFontKerningMode,
} from "./textMeasurementPolicy";

// Constants for OOXML unit conversions
const TWIPS_PER_INCH = 1440;
const PX_PER_INCH = 96; // Standard CSS/DOM DPI
const TWIPS_PER_PX = TWIPS_PER_INCH / PX_PER_INCH; // 15 twips per pixel

// Default typography values
export const DEFAULT_FONT_SIZE = 11; // 11pt (Word 2007+ default)
/**
 * The face for text whose run properties name no font anywhere in the cascade:
 * no `w:rFonts` family or theme reference in the run, its styles or
 * `w:docDefaults`. ECMA-376 §17.3.2.26 leaves this to the application; its
 * default is Times New Roman. A document that names a font at any level never
 * reaches it.
 */
export const DEFAULT_FONT_FAMILY = "Times New Roman";

/**
 * Point size of `w:vertAlign="superscript"`/`"subscript"` text: two thirds
 * of the run's size, truncated to whole half-points (the `w:sz` unit) and
 * never below one half-point.
 */
export function docxScriptFontSize(fontSize: number): number {
  return Math.max(1, Math.floor((fontSize * 2 * 2) / 3)) / 2;
}

/**
 * The `textTransform`/`fontVariant` a run's caps toggles contribute.
 *
 * `w:caps` wins when both are set: full-size capitals, never synthesized
 * small ones (matching the else-if in formatToStyle.ts's live editor
 * styling).
 */
function capsStyleOf(
  run: RunFormatting,
): Pick<FontStyle, "textTransform" | "fontVariant"> {
  if (run.allCaps) {
    return { textTransform: "uppercase" };
  }
  if (run.smallCaps) {
    return { fontVariant: "small-caps" };
  }
  return {};
}

/**
 * Build a measurement `FontStyle` from a run's formatting. Single source of
 * truth for run → FontStyle so every measurement path (layout line-breaking,
 * click-to-position, selection rects) carries the same fields — notably
 * `eastAsiaFontFamily`, which must reach the measurer for CJK click/selection
 * offsets to match what was wrapped and painted. Callers pass their own family
 * and size fallbacks for runs that declare neither.
 */
export function buildRunFontStyle(
  run: RunFormatting & { templatePreview?: "highlighted" | "plain" },
  fallbackFontFamily: string,
  fallbackFontSize: number,
): FontStyle {
  const baseFontSize = run.fontSize ?? fallbackFontSize;
  const fontSize =
    run.superscript || run.subscript
      ? docxScriptFontSize(baseFontSize)
      : baseFontSize;
  const horizontalScale = normalizeHorizontalScalePercent(run.horizontalScale);
  return {
    fontFamily: run.fontFamily ?? fallbackFontFamily,
    ...(run.automaticTextSpacing === undefined ||
    run.rtl ||
    run.bidiWrapper !== undefined ||
    run.hidden ||
    run.superscript ||
    run.subscript ||
    (run.positionPx ?? 0) !== 0 ||
    run.footnoteRefId !== undefined ||
    run.endnoteRefId !== undefined ||
    run.templatePreview !== undefined
      ? {}
      : {
          automaticTextSpacing: {
            ...run.automaticTextSpacing,
            reverseFontFamily: run.fontFamily ?? null,
          },
        }),
    ...(run.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: run.embeddedFontFamilyMap }
      : {}),
    ...(run.documentFontFacts
      ? { documentFontFacts: run.documentFontFacts }
      : {}),
    ...(run.alternateFontFamily !== undefined
      ? { alternateFontFamily: run.alternateFontFamily }
      : {}),
    ...(run.hAnsiFontFamily !== undefined
      ? { hAnsiFontFamily: run.hAnsiFontFamily }
      : {}),
    ...(run.hAnsiAlternateFontFamily !== undefined
      ? { hAnsiAlternateFontFamily: run.hAnsiAlternateFontFamily }
      : {}),
    ...(run.eastAsiaFontFamily !== undefined
      ? { eastAsiaFontFamily: run.eastAsiaFontFamily }
      : {}),
    ...(run.eastAsiaAlternateFontFamily !== undefined
      ? { eastAsiaAlternateFontFamily: run.eastAsiaAlternateFontFamily }
      : {}),
    ...(eastAsiaHintApplies(run) ? { eastAsiaHint: true } : {}),
    ...(run.complexScriptFontFamily !== undefined
      ? { complexScriptFontFamily: run.complexScriptFontFamily }
      : {}),
    ...(run.complexScriptAlternateFontFamily !== undefined
      ? {
          complexScriptAlternateFontFamily:
            run.complexScriptAlternateFontFamily,
        }
      : {}),
    ...(run.complexScriptFontSize !== undefined
      ? { complexScriptFontSize: run.complexScriptFontSize }
      : {}),
    ...(run.complexScriptBold !== undefined
      ? { complexScriptBold: run.complexScriptBold }
      : {}),
    ...(run.complexScriptItalic !== undefined
      ? { complexScriptItalic: run.complexScriptItalic }
      : {}),
    ...(run.forceComplexScript !== undefined
      ? { forceComplexScript: run.forceComplexScript }
      : {}),
    fontSize,
    ...(run.bold !== undefined ? { bold: run.bold } : {}),
    ...(run.italic !== undefined ? { italic: run.italic } : {}),
    ...(run.letterSpacing !== undefined
      ? { letterSpacing: run.letterSpacing }
      : {}),
    ...capsStyleOf(run),
    ...(horizontalScale !== undefined ? { horizontalScale } : {}),
    kerning:
      getRunFontKerningMode(run, fallbackFontSize) ===
      FONT_KERNING_MODE.enabled,
  };
}

/** Cached resolved font data (CSS fallback + single-line ratio) */
type ResolvedFontCache = {
  cssFallback: string;
  singleLineRatio: number;
};

/** Cache for resolved font data */
const fontResolvedCache = new Map<string, ResolvedFontCache>();
let embeddedFontResolvedCaches = new WeakMap<
  ReadonlyMap<string, string>,
  Map<string, ResolvedFontCache>
>();

/**
 * Get the resolved font data for a font family, with caching.
 */
type ResolvedDataOptions = {
  alternateFontFamily?: string | undefined;
  embeddedFontFamilyMap?: ReadonlyMap<string, string> | undefined;
  documentFontFacts?: FontStyle["documentFontFacts"];
};

export function getResolvedData(
  fontFamily: string,
  options: ResolvedDataOptions = {},
): ResolvedFontCache {
  const { alternateFontFamily, embeddedFontFamilyMap, documentFontFacts } =
    options;
  let cache = fontResolvedCache;
  if (embeddedFontFamilyMap) {
    const owned = embeddedFontResolvedCaches.get(embeddedFontFamilyMap);
    cache = owned ?? new Map<string, ResolvedFontCache>();
    if (!owned) embeddedFontResolvedCaches.set(embeddedFontFamilyMap, cache);
  }
  const cacheKey = `${fontFamily}\u0000${alternateFontFamily ?? ""}\u0000${documentFontFactsCacheIdentity(documentFontFacts) ?? ""}`;
  let cached = cache.get(cacheKey);
  if (cached === undefined) {
    const resolved = resolveFontFamily(fontFamily, {
      alternateFontName: alternateFontFamily,
      embeddedFontFamilyMap,
      documentFontFacts,
    });
    cached = {
      cssFallback: resolved.cssFallback,
      singleLineRatio: resolved.singleLineRatio,
    };
    cache.set(cacheKey, cached);
    for (const family of parseFontFamilyList(resolved.cssFallback)) {
      layoutFontFamilies.add(normalizeFontFamilyName(family));
    }
  }
  return cached;
}

/**
 * Every family a measured font stack has named on this page, normalized.
 *
 * Recorded where measurement resolves its stacks, so it is exactly the set of
 * families whose faces can change a measured width: a face of any other family
 * loading (the host's UI font, say) cannot. Never cleared, because a family
 * stays relevant for as long as a cached or committed measurement may hold it,
 * and the set is bounded by the families the page's documents name.
 */
const layoutFontFamilies = new Set<string>();

/** CSS family names match ASCII case-insensitively, quotes aside. */
const normalizeFontFamilyName = (family: string): string =>
  family
    .trim()
    .replace(/^(["'])(.*)\1$/u, "$2")
    .toLowerCase();

/**
 * Whether a face of `family` (a `FontFace.family`, possibly quoted) can change
 * a width this page has measured.
 */
export function isLayoutFontFamily(family: string): boolean {
  return layoutFontFamilies.has(normalizeFontFamilyName(family));
}

/** Clear cached resolution after a browser font-set or font-policy change. */
export function clearFontResolvedCache(): void {
  lastMeasurementFont = undefined;
  fontResolvedCache.clear();
  embeddedFontResolvedCaches = new WeakMap();
}

/**
 * Build a CSS font string from styling properties
 *
 * Font sizes are in points and need to be converted to pixels for canvas.
 * 1pt = 96/72 px ≈ 1.333px at standard web DPI.
 *
 * Uses the font resolver to get category-appropriate fallback stacks
 * (serif fonts get serif fallbacks, sans-serif get sans-serif, etc.)
 * matching the same stacks used in rendering for consistent measurements.
 *
 * @example
 * buildFontString({ fontFamily: "Arial", fontSize: 12, bold: true })
 * // Returns: "700 16px Arial, Arimo, Helvetica, sans-serif" (12pt = 16px)
 */
export function buildFontString(style: FontStyle): string {
  return getMeasurementFont(style).font;
}

type MeasurementFont = Readonly<{
  stack: string;
  size: number;
  bold: boolean;
  italic: boolean;
  horizontalScale: number;
  fontKerning: ReturnType<typeof getFontKerningMode>;
  /** The font the painter sets. */
  font: string;
  /** The font to measure widths in: see {@link canvasFontSize}. */
  canvasFont: string;
  /** What a width measured in `canvasFont` is multiplied by. */
  sizeScale: number;
  fontCacheKey: string;
}>;

// Successive line-break probes usually share one font. Keep only the last
// resolved inputs, never a document's style object, font map or text.
let lastMeasurementFont: MeasurementFont | undefined;

export function getMeasurementFont(style: FontStyle): MeasurementFont {
  const stack = getResolvedData(
    style.fontFamily ?? DEFAULT_FONT_FAMILY,
    style,
  ).cssFallback;
  const size = ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE);
  const bold = style.bold === true;
  const italic = style.italic === true;
  const horizontalScale = getHorizontalScaleFactor(style.horizontalScale);
  const fontKerning = getFontKerningMode(style);
  const previous = lastMeasurementFont;
  if (
    previous &&
    previous.stack === stack &&
    previous.size === size &&
    previous.bold === bold &&
    previous.italic === italic &&
    previous.horizontalScale === horizontalScale &&
    previous.fontKerning === fontKerning
  ) {
    return previous;
  }

  // Small caps are scaled separately by both measurement and painting.
  const weight = bold ? `${DOCX_BOLD_FONT_WEIGHT} ` : "";
  const fontAt = (px: number) =>
    `${italic ? "italic " : ""}${weight}${px}px ${stack}`;
  const font = fontAt(size);
  const canvasSize = canvasFontSize(size);
  const fontCacheKey =
    fontKerning === FONT_KERNING_MODE.enabled
      ? `${font}|kerning:normal|scale:${horizontalScale}`
      : `${font}|scale:${horizontalScale}`;
  lastMeasurementFont = {
    stack,
    size,
    bold,
    italic,
    horizontalScale,
    fontKerning,
    font,
    canvasFont: fontAt(canvasSize.sizePx),
    sizeScale: canvasSize.scale,
    fontCacheKey,
  };
  return lastMeasurementFont;
}

/**
 * Find the character offset at a given X position within a text run
 *
 * @param x - X position relative to run start
 * @param charWidths - Per-character widths from measureRun
 * @returns Character offset (0-based index)
 */
export function findCharacterAtX(x: number, charWidths: number[]): number {
  if (charWidths.length === 0) {
    return 0;
  }
  if (x <= 0) {
    return 0;
  }

  let accumulatedWidth = 0;

  for (let i = 0; i < charWidths.length; i++) {
    // SAFETY: i < charWidths.length in for loop
    const charWidth = charWidths[i]!;
    const charMidpoint = accumulatedWidth + charWidth / 2;

    // If x is before the midpoint, the cursor is at this character
    if (x <= charMidpoint) {
      return i;
    }

    accumulatedWidth += charWidth;
  }

  // X is past all characters, return position after last character
  return charWidths.length;
}

/**
 * Get the X position of a character offset within a text run
 *
 * @param offset - Character offset (0-based index)
 * @param charWidths - Per-character widths from measureRun
 * @returns X position in pixels
 */
export function getXForCharacter(offset: number, charWidths: number[]): number {
  if (offset <= 0 || charWidths.length === 0) {
    return 0;
  }

  const clampedOffset = Math.min(offset, charWidths.length);
  let x = 0;

  for (let i = 0; i < clampedOffset; i++) {
    // SAFETY: i < clampedOffset <= charWidths.length
    x += charWidths[i]!;
  }

  return x;
}

// Unit conversion utilities

/**
 * Convert twips to pixels
 */
export function twipsToPx(twips: number): number {
  return twips / TWIPS_PER_PX;
}

/**
 * Convert pixels to twips
 */
export function pxToTwips(px: number): number {
  return Math.round(px * TWIPS_PER_PX);
}

/**
 * Convert points to pixels
 */
export function ptToPx(pt: number): number {
  return (pt * PX_PER_INCH) / 72;
}

/**
 * Convert pixels to points
 */
export function pxToPt(px: number): number {
  return (px * 72) / PX_PER_INCH;
}

/**
 * Convert OOXML half-points to pixels
 * OOXML font sizes are in half-points (24 = 12pt)
 */
export function halfPtToPx(halfPt: number): number {
  return ptToPx(halfPt / 2);
}

/**
 * Convert pixels to OOXML half-points
 */
export function pxToHalfPt(px: number): number {
  return pxToPt(px) * 2;
}
