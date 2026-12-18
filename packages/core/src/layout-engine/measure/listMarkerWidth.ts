import { isOoxmlSymbolFont } from "../../utils/ooxmlSymbol";
import { hasCjk, hasComplexScript } from "../../utils/scriptSegments";
/**
 * List marker inline-width resolution.
 *
 * The painter renders the list marker as an inline-block at the start of the
 * first body line. To match Word's rendering (ECMA-376 §17.9.25 — default
 * `w:suff="tab"` after the marker), the inline-block is sized so the body
 * text aligns at the next tab stop. Long markers like "1.1.1." take their
 * natural width and the body follows them.
 *
 * Both the painter (`renderParagraph.ts`) and the measurer (`measureParagraph`)
 * call into this so they agree on the marker's footprint — otherwise long
 * markers overflow the right edge of the first line. The painter applies the
 * returned value as a fixed inline width; the measurer subtracts the same value from
 * the first line's available width.
 */
import type { ParagraphBlock } from "../types";
import {
  applyComplexScriptFormatting,
  hasComplexScriptFormatting,
} from "./complexScriptFormatting";
import { DEFAULT_FONT_FAMILY, ptToPx } from "./measureHelpers";
import { measureTextWidth } from "./measureProvider";
import type { FontStyle } from "./measureTypes";

const DEFAULT_FONT_SIZE = 11;

/**
 * OOXML default `w:defaultTabStop` (§17.6.13) when settings.xml omits it.
 * 720 twips = 0.5 inch = 48 CSS px at 96 DPI. Folio doesn't currently parse
 * settings.xml; documents that override this fall back to the OOXML default.
 */
export const DEFAULT_TAB_STOP_TWIPS = 720;

const TWIPS_TO_PX = 96 / 1440;

/**
 * Advance of a `w:suff="space"` suffix (§17.9.25) in ems of the marker's font
 * size. The gap after the marker is this fixed fraction whatever face the
 * marker uses, so a monospaced or symbol bullet leaves the same gap as a
 * proportional one at the same size.
 */
const SPACE_SUFFIX_EM = 569 / 2048;

/** Width of a `space` suffix after a marker in `style`. */
function spaceSuffixWidth(style: Pick<FontStyle, "fontSize">): number {
  return SPACE_SUFFIX_EM * ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE);
}

/**
 * Marker font resolution per ECMA-376 §17.9: the numbering level's `w:rPr`
 * over the paragraph mark's run properties (`attrs.listMarkerFormatting`,
 * resolved by the bridge), then paragraph and document defaults. The text runs
 * of the paragraph do not format its number.
 */
export function resolveListMarkerFont(block: Pick<ParagraphBlock, "attrs">): {
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFacts?: NonNullable<FontStyle["documentFontFacts"]>;
  fontFamily: string;
  alternateFontFamily?: string;
  hAnsiFontFamily?: string;
  hAnsiAlternateFontFamily?: string;
  fontSize: number;
  bold?: boolean;
  italic?: boolean;
  rtl?: boolean;
  color?: string;
} {
  const attrs = block.attrs;
  const markerFormatting = attrs?.listMarkerFormatting;
  let fontFamily = attrs?.defaultFontFamily ?? DEFAULT_FONT_FAMILY;
  let alternateFontFamily = attrs?.defaultAlternateFontFamily;
  if (markerFormatting?.fontFamily !== undefined) {
    fontFamily = markerFormatting.fontFamily;
    alternateFontFamily = markerFormatting.alternateFontFamily;
  }
  const base = {
    ...(attrs?.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: attrs.embeddedFontFamilyMap }
      : {}),
    ...(attrs?.documentFontFacts
      ? { documentFontFacts: attrs.documentFontFacts }
      : {}),
    fontFamily,
    ...(alternateFontFamily !== undefined ? { alternateFontFamily } : {}),
    ...(markerFormatting?.hAnsiFontFamily === undefined
      ? {}
      : { hAnsiFontFamily: markerFormatting.hAnsiFontFamily }),
    ...(markerFormatting?.hAnsiAlternateFontFamily === undefined
      ? {}
      : {
          hAnsiAlternateFontFamily: markerFormatting.hAnsiAlternateFontFamily,
        }),
    fontSize:
      markerFormatting?.fontSize ?? attrs?.defaultFontSize ?? DEFAULT_FONT_SIZE,
    ...(markerFormatting?.bold !== undefined
      ? { bold: markerFormatting.bold }
      : {}),
    ...(markerFormatting?.italic !== undefined
      ? { italic: markerFormatting.italic }
      : {}),
    ...(markerFormatting?.rtl !== undefined
      ? { rtl: markerFormatting.rtl }
      : {}),
    ...(markerFormatting?.color !== undefined
      ? { color: markerFormatting.color }
      : {}),
  };
  const marker = attrs?.listMarker ?? "";
  if (
    markerFormatting &&
    hasComplexScriptFormatting(markerFormatting) &&
    (markerFormatting.forceComplexScript ||
      hasComplexScript(marker) ||
      (markerFormatting.rtl === true && !isOoxmlSymbolFont(base.fontFamily)))
  ) {
    const result = applyComplexScriptFormatting(base, markerFormatting);
    if (markerFormatting.complexScriptFontFamily !== undefined) {
      delete result.hAnsiFontFamily;
      delete result.hAnsiAlternateFontFamily;
    }
    return result;
  }
  if (markerFormatting?.eastAsiaFontFamily && hasCjk(marker)) {
    const result = { ...base, fontFamily: markerFormatting.eastAsiaFontFamily };
    delete result.alternateFontFamily;
    if (markerFormatting.eastAsiaAlternateFontFamily !== undefined) {
      result.alternateFontFamily = markerFormatting.eastAsiaAlternateFontFamily;
    }
    return result;
  }
  return base;
}

/**
 * Compute the marker's inline-block width in pixels, or 0 if the paragraph
 * has no rendered marker.
 *
 * Honors:
 *  - hanging indent — body wraps at `indentLeft`, marker sits at
 *    `indentLeft - hanging`. Width is `hanging` so the marker fills the slot.
 *  - `w:suff` (§17.9.25): `nothing` → natural width, `space` → natural +
 *    a fixed fraction of an em at the marker's size, whatever its face,
 *    `tab` (default) → grow to the next tab stop. A hanging
 *    indent remains the minimum footprint so body text cannot enter the
 *    marker slot.
 *  - `w:tabs` on the paragraph (its style and numbering level's stops merged
 *    in): non-`clear`/non-`bar` stops past the marker. `bar` (§17.3.1.37) is
 *    a vertical line and doesn't advance the cursor. A stop inside the
 *    hanging slot, past the marker, takes precedence over the hanging indent.
 *  - default tab grid: stops at multiples of `DEFAULT_TAB_STOP_TWIPS`,
 *    anchored at 0 (start of body content area, NOT `w:ind`).
 *
 * Word interleaves the two — both custom tabs and default-grid stops are
 * candidates; the closest stop past the marker wins (§17.6.13: the default
 * grid is not erased by custom tabs, just augmented).
 */
export function getListMarkerInlineWidth(block: ParagraphBlock): number {
  const attrs = block.attrs;
  if (attrs?.listMarker == null || attrs.listMarkerHidden) {
    return 0;
  }

  const style: FontStyle = resolveListMarkerFont(block);
  const naturalWidth = measureTextWidth(attrs.listMarker, style);
  const markerEndOffset = getMarkerEndOffset(
    naturalWidth,
    attrs.listMarkerAlignment,
  );

  // §17.9.25 — `w:suff` controls what follows the marker before body text.
  const suffix = attrs.listMarkerSuffix ?? "tab";
  const hanging = attrs.indent?.hanging ?? 0;
  if (suffix === "nothing") {
    return Math.max(hanging, markerEndOffset);
  }
  if (suffix === "space") {
    return Math.max(hanging, markerEndOffset + spaceSuffixWidth(style));
  }

  // Default suffix is `tab`. Body text aligns at the next stop past
  // `markerStart + naturalWidth`. `>=` (not `>`) is intentional: a tab
  // landing exactly at the marker's right edge IS valid — Word renders
  // the body at that column with zero residual gap. §17.9.27.
  const indent = attrs.indent;
  const indentLeft = indent?.left ?? 0;
  const firstLine = indent?.firstLine ?? 0;
  const markerStartPx =
    hanging > 0 ? indentLeft - hanging : indentLeft + firstLine;
  const minBodyStart = markerStartPx + markerEndOffset;

  const customTabs = (attrs.tabs ?? [])
    .filter((t) => t.val !== "clear" && t.val !== "bar")
    .map((t) => t.pos * TWIPS_TO_PX)
    .sort((a, b) => a - b);

  // A hanging slot the marker fits in: the hanging indent (`w:ind@left`) is
  // an implicit stop for the number, but not the only one. A custom stop
  // between the marker's end and the indent is nearer and wins, which starts
  // the first line left of the indent. With `w:doNotUseIndentAsNumberingTabStop`
  // the indent does not compete: the first custom stop past the marker wins
  // wherever it is, and the indent is used only when there is none. Default
  // grid stops never apply while the marker fits the slot.
  if (hanging > 0 && minBodyStart <= indentLeft) {
    const firstCustomStop = customTabs.find((px) => px >= minBodyStart);
    const useCustomStop =
      firstCustomStop !== undefined &&
      (firstCustomStop < indentLeft ||
        attrs.listNumberingTabIgnoresIndent === true);
    return (useCustomStop ? firstCustomStop : indentLeft) - markerStartPx;
  }

  // A marker that overflows its hanging slot, or a first-line-indented one:
  // the body goes to the closest custom or default-grid stop past the marker.
  // A hanging list's body never lands inside the slot, so the search starts
  // at `indentLeft`.
  const searchStart =
    hanging > 0 ? Math.max(minBodyStart, indentLeft) : minBodyStart;

  const emptyMarkerTab = naturalWidth === 0 && markerEndOffset === 0;
  const firstCustomPast = customTabs.find((px) =>
    emptyMarkerTab ? px > searchStart : px >= searchStart,
  );

  // Honor the document's `w:defaultTabStop` (§17.6.13) when stamped onto
  // the block by `toFlowBlocks`; fall back to the OOXML default otherwise.
  const defaultTabStopTwips =
    attrs.defaultTabStopTwips ?? DEFAULT_TAB_STOP_TWIPS;
  const defaultTabStopPx = defaultTabStopTwips * TWIPS_TO_PX;
  // `Math.ceil` preserves equality (§17.9.27): a tab landing exactly on
  // `searchStart` IS valid; only advance to the next interval when
  // `searchStart` is strictly between two stops.
  const firstGridPast =
    defaultTabStopPx > 0
      ? (emptyMarkerTab
          ? Math.floor(searchStart / defaultTabStopPx) + 1
          : Math.ceil(searchStart / defaultTabStopPx)) * defaultTabStopPx
      : undefined;

  // Closest wins — Word doesn't let a far custom tab override a closer
  // default-grid stop (default grid resumes between custom tabs).
  let bodyStart: number | undefined;
  if (firstCustomPast !== undefined && firstGridPast !== undefined) {
    bodyStart = Math.min(firstCustomPast, firstGridPast);
  } else {
    bodyStart = firstCustomPast ?? firstGridPast;
  }

  if (bodyStart === undefined) {
    // No tab grid available: fall back to a half-em visual gap so the
    // marker doesn't butt up against the body text.
    return naturalWidth + ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE) * 0.5;
  }
  return bodyStart - markerStartPx;
}

/** Paint-only offset that places the marker around its authored list anchor. */
export function getListMarkerVisualOffset(block: ParagraphBlock): number {
  const attrs = block.attrs;
  if (!attrs?.listMarker || attrs.listMarkerHidden) {
    return 0;
  }

  const naturalWidth = measureTextWidth(
    attrs.listMarker,
    resolveListMarkerFont(block),
  );
  if (attrs.listMarkerAlignment === "right") {
    return -naturalWidth;
  }
  if (attrs.listMarkerAlignment === "center") {
    return -naturalWidth / 2;
  }
  return 0;
}

const getMarkerEndOffset = (
  naturalWidth: number,
  alignment: NonNullable<ParagraphBlock["attrs"]>["listMarkerAlignment"],
): number => {
  if (alignment === "right") {
    return 0;
  }
  if (alignment === "center") {
    return naturalWidth / 2;
  }
  return naturalWidth;
};
