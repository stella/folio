/**
 * Paragraph Fragment Renderer
 *
 * Renders paragraph fragments with lines and text runs to DOM.
 * Handles text formatting, alignment, and positioning.
 */

import { panic } from "better-result";

import { previewBleedPx } from "../display-list/build/previewPrimitives";
import { ommlToMathml } from "../docx/mathToMathml";
import { parseXmlDocument } from "../docx/xmlParser";
import {
  type LineFieldText,
  lineFieldText,
  paintedFieldText,
  shownFieldPiece,
} from "../fields/paintedFieldText";
import { paintsLineEdgeSpaces } from "../internal/lineEdgeSpaces";
import { TEMPLATE_PREVIEW_RUN_CLASS } from "../internal/templatePreviewRunClass";
import { type PreviewTextRun, sliceTextRun } from "../internal/textRunSlice";
import { measuredLineBaseline } from "../layout-engine/measure";
import {
  automaticRunGap,
  automaticTextSpacingGaps,
} from "../layout-engine/measure/automaticTextSpacing";
import { canvasFontSize } from "../layout-engine/measure/canvasFontSize";
import {
  applyComplexScriptFormatting,
  hasComplexScriptFormatting,
  resolveComplexScriptFormatting,
} from "../layout-engine/measure/complexScriptFormatting";
import { getHyperlinkInstanceIndex } from "../layout-engine/measure/hyperlinkInstance";
import { givesLineHeight } from "../layout-engine/measure/lineFitting";
import {
  getListMarkerInlineWidth,
  getListMarkerVisualOffset,
  resolveListMarkerFont,
} from "../layout-engine/measure/listMarkerWidth";
import {
  mathRunFontStyle,
  measureMathRun,
} from "../layout-engine/measure/mathRunMetrics";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
  docxScriptFontSize,
  getResolvedData,
  ptToPx,
} from "../layout-engine/measure/measureHelpers";
import type { AutomaticTextSpacingPolicy } from "../layout-engine/measure/measureTypes";
import {
  blankLineFont,
  checkboxSide,
  defaultFontRun,
  measureFieldWidth,
  runToFontStyle,
} from "../layout-engine/measure/paragraphMeasureShared";
import { defaultTabStopPastLineEnd } from "../layout-engine/measure/paragraphTabs";
import {
  SMALL_CAPS_SCALE,
  smallCapsSegments,
} from "../layout-engine/measure/smallCapsCasing";
import { calculateTabWidth } from "../layout-engine/measure/tabCalculator";
import type {
  TabContext,
  TabStop as TabCalcStop,
  TabWidthResult,
} from "../layout-engine/measure/tabCalculator";
import {
  countCompressibleSpaces,
  FONT_KERNING_MODE,
  getFontKerningMode,
  getRunFontKerningMode,
  toPaintedText,
} from "../layout-engine/measure/textMeasurementPolicy";
import type {
  BorderStyle,
  FieldRun,
  HyperlinkInfo,
  ImageRun,
  LineBreakRun,
  MathRun,
  MeasuredLine,
  ParagraphAttrs,
  ParagraphBlock,
  ParagraphBorders,
  ParagraphFragment,
  ParagraphMeasure,
  Run,
  RunFormatting,
  TabRun,
  TabStop,
  TextRun,
} from "../layout-engine/types";
import { writeCommentAnchorIds } from "../render-dom/commentAnchorAttributes";
import { LAYOUT_IMAGE_CLASSES } from "../render-dom/imageClassNames";
import { AUTHOR_COLORS, getAuthorColorIdx } from "../utils/authorColors";
import { resolveFontFamily } from "../utils/fontResolver";
import { DOCX_BOLD_FONT_WEIGHT } from "../utils/fontWeights";
import { underlineDecorationCss } from "../utils/formatToStyle";
import { getHorizontalScaleFactor } from "../utils/horizontalScale";
import { itemBefore } from "../utils/listItems";
import { writePaintedRange } from "../utils/paintedPositions";
import { getParagraphFrame } from "../utils/paragraphFrame";
import {
  bordersFormGroup,
  fragmentBorderEdges,
  type ParagraphGroupNeighbor,
  paragraphsFormBorderGroup,
  resolveParagraphBorderVerticalOffsets,
  resolveParagraphBoxEdges,
  resolveParagraphShadingGapTopPx,
} from "../utils/paragraphGrouping";
import {
  hangingPunctuationOverflow,
  inlinePictureClipInsets,
  justifiedFinalLineStretches,
  type PhysicalParagraphInlineLayout,
  resolveParagraphLineGeometryForBlock,
  resolvePhysicalParagraphInlineLayout,
} from "../utils/paragraphInlineLayout";
import {
  inlineImageBoundingBox,
  parseRotationDegrees,
  rotatedBoundingBox,
} from "../utils/rotationBoundingBox";
import { applySanitizedImageSrc } from "../utils/sanitizeImageSrc";
import {
  eastAsiaHintApplies,
  hasComplexScript,
  hasDistinctHAnsiFont,
  hasEastAsiaSlotText,
  hasHAnsiSlotText,
  SCRIPT_CLASS,
  type ScriptClass,
  segmentByScript,
} from "../utils/scriptSegments";
import { applyTextAdvanceGaps } from "../utils/textAdvanceGapsDom";
import { trailingSpaceStart } from "../utils/trailingText";
import { anchorTargetAttrs, sanitizeExternalUrl } from "../utils/urlSecurity";
import {
  borderStrokeToCss,
  resolveParagraphBorderHorizontalOutsets,
} from "./borderStroke";
import { scheduleCharacterFillBand } from "./characterFillBand";
import { planCursiveJoiners, withCursiveJoiners } from "./cursiveJoiners";
import {
  getAutomaticTextColorForBackground,
  setAuthoredBackgroundColor,
  setAuthoredTextColor,
} from "./documentColors";
import { applyPreviewBleed, paintedImageSource } from "./previewSvg";
import {
  applyImageBorder,
  applyImageColorAttrs,
  applyImageVisualAttrs,
  hasImageCrop,
  hasImageVisualAttrs,
  wrapImageWithCrop,
} from "./renderImage";
import { isFloatingImageRun } from "./renderUtils";
import type { RenderContext } from "./renderUtils";
import { appendReviewBar } from "./reviewBar";
import { applySdtDataAttrs } from "./sdtBoundary";

/**
 * CSS class names for paragraph rendering
 */
export const PARAGRAPH_CLASS_NAMES = {
  fragment: "layout-paragraph",
  line: "layout-line",
  run: "layout-run",
  text: "layout-run-text",
  tab: "layout-run-tab",
  image: LAYOUT_IMAGE_CLASSES.runImage,
  lineBreak: "layout-run-linebreak",
};

const applyImageRunSource = (img: HTMLImageElement, src: string): void => {
  if (!applySanitizedImageSrc(img, src)) {
    // Keep an authored image's layout box without showing the browser's broken
    // image icon when its source is one the painter refuses to load.
    img.style.visibility = "hidden";
  }
};

const LEFT_TO_RIGHT_DIRECTION = "ltr";
const RIGHT_TO_LEFT_DIRECTION = "rtl";
const DISPLAYED_URL_PATTERN = /^(?:https?:\/\/|www\.)\S+$/iu;

// Text wrapping around floating images is implemented via measurement-time
// per-line leftOffset/rightOffset. renderPage.ts re-measures paragraphs with
// FloatingImageZone[] when floating images are present on the page.

/**
 * Options for rendering a paragraph
 */
export type RenderParagraphOptions = {
  /** Document to create elements in */
  document?: Document;
  /** Fragment's Y position relative to content area (for per-line margin calculation) */
  fragmentContentY?: number;
  /** Borders from the previous adjacent paragraph (for border grouping) */
  prevBorders?: ParagraphBorders;
  /** Borders from the next adjacent paragraph (for border grouping) */
  nextBorders?: ParagraphBorders;
  /** Previous adjacent paragraph and inter-paragraph gap (for grouping, shading, and between placement) */
  prevParagraph?: ParagraphGroupNeighbor;
  /** Next adjacent paragraph and inter-paragraph gap (for grouping and side-border continuity) */
  nextParagraph?: ParagraphGroupNeighbor;
  /** True when the container already includes leading spacing inside the fragment box via paddingTop */
  leadingSpacingIncludedInFragment?: boolean;
  /** Inline image runs already rendered for this paragraph block */
  renderedInlineImageKeys?: Set<string>;
};

/**
 * Check if run is a text run
 */
function isTextRun(run: Run): run is TextRun {
  return run.kind === "text";
}

function hyperlinksMatch(left: HyperlinkInfo, right: HyperlinkInfo): boolean {
  const leftInstanceIndex = getHyperlinkInstanceIndex(left);
  const rightInstanceIndex = getHyperlinkInstanceIndex(right);
  if (leftInstanceIndex !== undefined || rightInstanceIndex !== undefined) {
    return leftInstanceIndex === rightInstanceIndex;
  }
  return (
    left.href === right.href &&
    left.tooltip === right.tooltip &&
    left.noDefaultStyle === right.noDefaultStyle
  );
}

function collectLeftToRightDisplayedUrlHyperlinks(
  runs: Run[],
): ReadonlySet<HyperlinkInfo> {
  const result = new Set<HyperlinkInfo>();
  let index = 0;

  while (index < runs.length) {
    const first = runs[index];
    if (!first || !isTextRun(first) || !first.hyperlink) {
      index += 1;
      continue;
    }

    const hyperlinks: HyperlinkInfo[] = [];
    let displayedText = "";
    let groupEnd = index;
    while (groupEnd < runs.length) {
      const run = runs[groupEnd];
      if (
        !run ||
        !isTextRun(run) ||
        !run.hyperlink ||
        !hyperlinksMatch(first.hyperlink, run.hyperlink)
      ) {
        break;
      }
      displayedText += toPaintedText(run.text);
      hyperlinks.push(run.hyperlink);
      groupEnd += 1;
    }

    if (DISPLAYED_URL_PATTERN.test(displayedText.trim())) {
      for (const hyperlink of hyperlinks) {
        result.add(hyperlink);
      }
    }
    index = groupEnd;
  }

  return result;
}

/**
 * Check if run is a tab run
 */
function isTabRun(run: Run): run is TabRun {
  return run.kind === "tab";
}

/**
 * Check if run is an image run
 */
function isImageRun(run: Run): run is ImageRun {
  return run.kind === "image";
}

/**
 * Check if run is a line break run
 */
function isLineBreakRun(run: Run): run is LineBreakRun {
  return run.kind === "lineBreak";
}

/**
 * Check if run is a field run
 */
function isFieldRun(run: Run): run is FieldRun {
  return run.kind === "field";
}

/**
 * Check if run is a math equation run
 */
function isMathRun(run: Run): run is MathRun {
  return run.kind === "math";
}

const AUTOMATIC_TEXT_COLOR_VALUES = new Set(["auto", "windowtext"]);
const DEFAULT_BLACK_TEXT_COLOR_VALUES = new Set(["000000", "000"]);

// Suggested (AI-proposed) tracked changes render with a dotted stroke and a
// dedicated hue, distinct from the per-author redline palette. Driven by the
// `--suggestion-color` / `--suggestion-bg` CSS custom properties (editor.css);
// the inline fallbacks keep the painted canvas legible without the stylesheet.
const SUGGESTION_COLOR_CSS = "var(--suggestion-color, #6d3bd6)";
const SUGGESTION_TINT_CSS =
  "var(--suggestion-bg, color-mix(in oklch, #6d3bd6 12%, transparent))";
// The tint is layered as a translucent background-image so authored
// highlight/shading (w:highlight / w:shd) and the comment highlight — both
// painted via background-color earlier in applyRunStyles — stay visible
// underneath the proposal wash instead of being replaced by it.
const SUGGESTION_TINT_LAYER_CSS = `linear-gradient(${SUGGESTION_TINT_CSS}, ${SUGGESTION_TINT_CSS})`;
function normalizeTextColorValue(color: string): string {
  return color.trim().toLowerCase().replace(/^#/u, "");
}

function isAutomaticTextColor(color: string): boolean {
  return AUTOMATIC_TEXT_COLOR_VALUES.has(normalizeTextColorValue(color));
}

function isDefaultBlackTextColor(color: string): boolean {
  return DEFAULT_BLACK_TEXT_COLOR_VALUES.has(normalizeTextColorValue(color));
}

function shouldRenderTextColor(
  color: string,
  highlight: string | undefined,
  textColorSource: TextRun["textColorSource"],
): boolean {
  if (isAutomaticTextColor(color)) {
    return false;
  }

  if (highlight) {
    return (
      textColorSource !== "paragraphDefault" || !isDefaultBlackTextColor(color)
    );
  }

  return !isDefaultBlackTextColor(color);
}

export function getRenderableTextColor(
  run: TextRun | TabRun,
): string | undefined {
  const textColor = run.color;
  if (!textColor) {
    return undefined;
  }

  if (!shouldRenderTextColor(textColor, run.highlight, run.textColorSource)) {
    return undefined;
  }

  return textColor.trim();
}

/**
 * The colour a list marker paints in, or undefined for the canvas text colour.
 * Black and `auto` fall back to the canvas colour, as they do for runs.
 */
export function getRenderableListMarkerColor(
  color: string | undefined,
): string | undefined {
  if (!color || isAutomaticTextColor(color) || isDefaultBlackTextColor(color)) {
    return undefined;
  }
  return color.trim();
}

function getHyperlinkTextColor(run: TextRun, inheritedColor: string): string {
  const textColor = run.color?.trim();
  if (
    textColor &&
    !isAutomaticTextColor(textColor) &&
    run.textColorSource === "direct"
  ) {
    return textColor;
  }

  return getRenderableTextColor(run) || inheritedColor || "#0563c1";
}

function fontSizePtToPx(fontSizePt: number): number {
  return (fontSizePt * 96) / 72;
}

function getRaisedRunFontSize(run: TextRun | TabRun): string {
  // Same size and fallback as the measurer (`buildRunFontStyle`).
  return `${fontSizePtToPx(docxScriptFontSize(run.fontSize || DEFAULT_FONT_SIZE))}px`;
}

function applyHorizontalScaleTransform(
  element: HTMLElement,
  horizontalScale: number | undefined,
): void {
  const horizontalScaleFactor = getHorizontalScaleFactor(horizontalScale);
  if (horizontalScaleFactor === 1) {
    return;
  }
  element.style.display = "inline-block";
  element.style.transform = `scaleX(${horizontalScaleFactor})`;
  element.style.transformOrigin = "left center";
}

/**
 * How CSS spells each bidirectional wrapper: an override switches the
 * bidirectional algorithm off for its content, an embedding opens a level and
 * leaves it on.
 *
 * Both painters write the keyword from here, so the DOM painter and the
 * display list cannot spell the pair differently.
 */
export const UNICODE_BIDI_BY_WRAPPER_CONTROL: {
  readonly override: "bidi-override";
  readonly embedding: "embed";
} = {
  override: "bidi-override",
  embedding: "embed",
} as const satisfies Record<
  NonNullable<TextRun["bidiWrapper"]>["control"],
  string
>;

/**
 * Apply text run styles to an element
 */
function applyRunStyles(element: HTMLElement, run: TextRun | TabRun): void {
  // Font properties
  if (run.fontFamily) {
    // Use the font resolver for category-appropriate fallback stacks,
    // matching the same stacks used in measureContainer.ts
    element.style.fontFamily = resolveFontFamily(run.fontFamily, {
      alternateFontName: run.alternateFontFamily,
      embeddedFontFamilyMap: run.embeddedFontFamilyMap,
      documentFontFacts: run.documentFontFacts,
    }).cssFallback;
  }
  if (run.fontSize) {
    // fontSize is in points - convert to pixels to match Canvas measurement
    // (1pt = 96/72 px at standard web DPI)
    // Using px ensures consistent rendering with Canvas-based measurements
    element.style.fontSize = `${fontSizePtToPx(run.fontSize)}px`;
  }
  if (run.bold) {
    element.style.fontWeight = DOCX_BOLD_FONT_WEIGHT;
  }
  if (run.italic) {
    element.style.fontStyle = "italic";
  }

  // Color — black/auto are skipped so --doc-canvas-text can adapt to dark mode.
  // Explicit colors are exposed as a custom property (--doc-run-color) and read
  // back via var(); dark mode then inverts their lightness with relative-color
  // CSS (hue/chroma preserved), matching Word's dark-mode rendering instead of
  // leaving authored colors dim on the dark canvas.
  let hasExplicitTextColor = false;
  const textColor = getRenderableTextColor(run);
  if (textColor) {
    // Also expose the authored color so dark mode can invert its lightness
    // (hue/chroma preserved) via relative-color CSS. The dark rule overrides
    // this inline color with !important; light mode keeps it verbatim.
    setAuthoredTextColor(element.style, textColor);
    hasExplicitTextColor = true;
  }

  // Letter spacing
  if (run.letterSpacing) {
    element.style.letterSpacing = `${run.letterSpacing}px`;
  }

  if (run.allCaps) {
    element.style.textTransform = "uppercase";
  }
  // `w:smallCaps` is not spelled as CSS `font-variant: small-caps` here: a
  // browser synthesizes that at its own, uncontrollable, narrower ratio (see
  // smallCapsCasing.ts). `renderTextRun` paints the shrunken capitals itself,
  // at the authored ratio, in a nested span per case segment.
  if (run.positionPx) {
    element.style.verticalAlign = `${run.positionPx}px`;
  }
  applyHorizontalScaleTransform(element, run.horizontalScale);
  element.style.fontKerning = getRunFontKerningMode(run, DEFAULT_FONT_SIZE);
  if (run.emboss) {
    element.style.textShadow =
      "1px 1px 1px rgba(255,255,255,0.5), -1px -1px 1px rgba(0,0,0,0.3)";
  }
  if (run.imprint) {
    element.style.textShadow =
      "-1px -1px 1px rgba(255,255,255,0.5), 1px 1px 1px rgba(0,0,0,0.3)";
  }
  if (run.textShadow && !run.emboss && !run.imprint) {
    element.style.textShadow = "1px 1px 2px rgba(0,0,0,0.3)";
  }
  if (run.textOutline) {
    element.style.webkitTextStroke = "1px currentColor";
    (
      element.style as CSSStyleDeclaration & {
        webkitTextFillColor?: string;
      }
    ).webkitTextFillColor = "transparent";
  }
  // Per-run RTL direction (w:rtl). The browser's bidi algorithm reorders
  // just this run, independent of the paragraph direction. `false` is an
  // explicit override that disables inherited paragraph/style RTL.
  if (run.rtl === true) {
    element.dir = RIGHT_TO_LEFT_DIRECTION;
  } else if (run.rtl === false) {
    element.dir = LEFT_TO_RIGHT_DIRECTION;
  }

  // A bidirectional wrapper the author wrote around the run (`w:bdo`/`w:dir`).
  // CSS spells the pair exactly: an override switches the bidirectional
  // algorithm off for the content, an embedding opens a level and leaves it
  // on. The painter flattens the wrapper onto the run's own span, so the
  // wrapper's direction is written only when the run states none of its own.
  if (run.bidiWrapper) {
    element.style.unicodeBidi =
      UNICODE_BIDI_BY_WRAPPER_CONTROL[run.bidiWrapper.control];
    if (run.bidiWrapper.direction !== undefined && run.rtl === undefined) {
      element.dir =
        run.bidiWrapper.direction === "rtl"
          ? RIGHT_TO_LEFT_DIRECTION
          : LEFT_TO_RIGHT_DIRECTION;
    }
  }

  // Text effect animation (w:effect). Host CSS opts in to the actual
  // animation via the docx-text-effect-<name> class plus data-effect.
  if (run.textEffect) {
    element.classList.add(
      "docx-text-effect",
      `docx-text-effect-${run.textEffect}`,
    );
    element.dataset["effect"] = run.textEffect;
  }

  if (run.emphasisMark) {
    let variant = "filled dot";
    if (run.emphasisMark === "comma") {
      variant = "filled sesame";
    } else if (run.emphasisMark === "circle") {
      variant = "filled circle";
    }
    const position =
      run.emphasisMark === "underDot" ? "under right" : "over right";
    element.style.textEmphasis = variant;
    element.style.textEmphasisPosition = position;
    (
      element.style as CSSStyleDeclaration & { webkitTextEmphasis?: string }
    ).webkitTextEmphasis = variant;
    (
      element.style as CSSStyleDeclaration & {
        webkitTextEmphasisPosition?: string;
      }
    ).webkitTextEmphasisPosition = position;
  }

  // Hidden run (OOXML w:vanish, §17.3.2.41). Word's print/normal view
  // suppresses hidden text entirely, but in editing view it draws the
  // run dimmed with a dotted underline so the author can still navigate
  // to and edit it. Mirror that: keep the run in flow and selectable —
  // `display: none` would orphan PM positions and break cursor movement
  // across hidden ranges. The `docx-hidden` class hook lets host CSS
  // swap to print-style suppression when a future view-mode toggle ships.
  // eigenpal #424 (w:vanish gap 9)
  if (run.hidden) {
    element.classList.add("docx-hidden");
    element.style.opacity = "0.4";
  }

  // Background color: an explicit highlight (w:highlight) wins over run shading
  // (w:shd). Folio carries arbitrary run-background fills as `shading` because
  // they fall outside the OOXML named-highlight palette. eigenpal #722 (#712).
  const runBackground = run.highlight ?? run.shading;
  if (runBackground) {
    setAuthoredBackgroundColor(element.style, runBackground);
    const hasTrackedChangeColor = run.isInsertion || run.isDeletion;
    const hasCommentHighlight =
      run.commentIds !== undefined && run.commentIds.length > 0;
    const automaticTextColor =
      hasExplicitTextColor || hasTrackedChangeColor || hasCommentHighlight
        ? undefined
        : getAutomaticTextColorForBackground(runBackground);
    if (automaticTextColor) {
      setAuthoredTextColor(element.style, automaticTextColor);
    }
  }

  // Text decorations
  const decorations: string[] = [];
  let explicitDecorationStyle = false;

  if (run.underline) {
    // `run.underline.style` is an `ST_Underline` member, not a CSS keyword:
    // `text-decoration-style: dottedHeavy` is dropped by the browser and the
    // run paints a plain line. The one table translates it, and the editor's
    // own `toDOM` reads the same table for the same member.
    const authored =
      typeof run.underline === "object" ? run.underline.style : undefined;
    const underline =
      authored === undefined ? undefined : underlineDecorationCss(authored);
    // `w:u w:val="none"` cancels an underline inherited from the style chain
    // rather than drawing one, so it carries no `text-decoration-style` and
    // paints no line. The display-list painter reads the same member the same
    // way; this is the second reader agreeing, not a fallback.
    const paintsLine =
      underline === undefined || underline.decorationStyle !== undefined;
    if (paintsLine && !isNoteReferenceRun(run)) {
      decorations.push("underline");
      element.style.setProperty("text-decoration-skip-ink", "none");
      element.style.setProperty("text-decoration-skip-spaces", "none");
    }
    if (underline?.decorationStyle !== undefined) {
      element.style.textDecorationStyle = underline.decorationStyle;
      explicitDecorationStyle = true;
    }
    if (underline?.decorationThickness !== undefined) {
      element.style.textDecorationThickness = underline.decorationThickness;
    }
    if (typeof run.underline === "object" && run.underline.color) {
      element.style.textDecorationColor = run.underline.color;
    }
  }

  if (run.strike) {
    decorations.push("line-through");
  }

  // Hidden runs need a dotted underline alongside any explicit underline/strike.
  // Push into the shared `decorations` array (consumed at the end of this
  // function) so the line 376 longhand assignment doesn't clobber it. The
  // `textDecorationStyle` longhand is set only when no explicit underline
  // style has already won — that keeps `w:u w:val="double"` visible if a
  // hidden run also carries an underline mark.
  if (run.hidden) {
    if (!decorations.includes("underline")) {
      decorations.push("underline");
    }
    if (!explicitDecorationStyle) {
      element.style.textDecorationStyle = "dotted";
    }
  }

  // Comment highlight
  if (run.commentIds && run.commentIds.length > 0) {
    element.style.backgroundColor = "rgba(255, 212, 0, 0.08)";
    element.style.borderBottom = "1px solid rgba(180, 130, 0, 0.24)";
    writeCommentAnchorIds(element, run.commentIds);
  }

  // Tracked insertion styling — Word-style colored underline per author.
  // Suggested insertions swap the author hue for the suggestion hue and paint
  // a dotted stroke plus a faint tint so they read as proposals, not edits.
  if (run.isInsertion) {
    const authorIdx = getAuthorColorIdx(run.changeAuthor ?? "");
    const authorColor = AUTHOR_COLORS[authorIdx]!; // SAFETY: getAuthorColorIdx returns index within AUTHOR_COLORS bounds
    const strokeColor = run.isSuggestion ? SUGGESTION_COLOR_CSS : authorColor;
    element.style.color = strokeColor;
    if (!decorations.includes("underline")) {
      decorations.push("underline");
    }
    element.style.textDecorationColor = strokeColor;
    element.classList.add("docx-insertion");
    element.dataset["tcAuthorIdx"] = String(authorIdx);
    if (run.isSuggestion) {
      element.classList.add("docx-insertion--suggested");
      element.style.textDecorationStyle = "dotted";
      element.style.backgroundImage = SUGGESTION_TINT_LAYER_CSS;
      element.dataset["provenance"] = "suggested";
      if (run.suggestionId) {
        element.dataset["suggestionId"] = run.suggestionId;
      }
    }
    // Author tooltip
    const insertionParts = [
      run.changeAuthor,
      run.changeDate ? new Date(run.changeDate).toLocaleDateString() : "",
    ].filter(Boolean);
    if (insertionParts.length > 0) {
      element.title = `${run.isSuggestion ? "Suggested" : "Inserted"}: ${insertionParts.join(", ")}`;
    }
    if (run.changeAuthor) {
      element.dataset["changeAuthor"] = run.changeAuthor;
    }
    if (run.changeDate) {
      element.dataset["changeDate"] = run.changeDate;
    }
    if (run.changeRevisionId !== undefined) {
      element.dataset["revisionId"] = String(run.changeRevisionId);
    }
  }

  // Tracked deletion styling — Word-style colored strikethrough per author.
  if (run.isDeletion) {
    const authorIdx = getAuthorColorIdx(run.changeAuthor ?? "");
    const authorColor = AUTHOR_COLORS[authorIdx]!; // SAFETY: getAuthorColorIdx returns index within AUTHOR_COLORS bounds
    const strokeColor = run.isSuggestion ? SUGGESTION_COLOR_CSS : authorColor;
    element.style.color = strokeColor;
    if (!decorations.includes("line-through")) {
      decorations.push("line-through");
    }
    element.style.textDecorationColor = strokeColor;
    element.classList.add("docx-deletion");
    element.dataset["tcAuthorIdx"] = String(authorIdx);
    if (run.isSuggestion) {
      element.classList.add("docx-deletion--suggested");
      element.style.textDecorationStyle = "dotted";
      element.style.backgroundImage = SUGGESTION_TINT_LAYER_CSS;
      element.dataset["provenance"] = "suggested";
      if (run.suggestionId) {
        element.dataset["suggestionId"] = run.suggestionId;
      }
    }
    // Author tooltip
    const deletionParts = [
      run.changeAuthor,
      run.changeDate ? new Date(run.changeDate).toLocaleDateString() : "",
    ].filter(Boolean);
    if (deletionParts.length > 0) {
      element.title = `${run.isSuggestion ? "Suggested deletion" : "Deleted"}: ${deletionParts.join(", ")}`;
    }
    if (run.changeAuthor) {
      element.dataset["changeAuthor"] = run.changeAuthor;
    }
    if (run.changeDate) {
      element.dataset["changeDate"] = run.changeDate;
    }
    if (run.changeRevisionId !== undefined) {
      element.dataset["revisionId"] = String(run.changeRevisionId);
    }
  }

  if (decorations.length > 0) {
    element.style.textDecorationLine = decorations.join(" ");
  }

  // Superscript/subscript. Raise/lower the glyph with a paint-only
  // `position: relative` offset rather than `vertical-align: super/sub`. CSS
  // grows the line box to contain a vertical-align shift, so `super`/`sub`
  // inflated the height of any line carrying a superscript (e.g. a footnote
  // anchor) past the base-font height the measurer reserved. A relative offset
  // moves only where the glyph paints, leaving the line box intact
  // (eigenpal/docx-editor#846). The reduced `fontSize` from
  // `getRaisedRunFontSize` already keeps the glyph shorter than the line.
  if (run.superscript) {
    element.style.position = "relative";
    element.style.top = "-0.4em";
    element.style.fontSize = getRaisedRunFontSize(run);
  }
  if (run.subscript) {
    element.style.position = "relative";
    element.style.top = "0.2em";
    element.style.fontSize = getRaisedRunFontSize(run);
  }
}

type ReserveScaledAdvanceOptions = {
  element: HTMLElement;
  unscaledWidth: number;
  horizontalScale?: number;
  visualSpaceContractionPx?: number;
};

function reserveScaledAdvance({
  element,
  unscaledWidth,
  horizontalScale,
  visualSpaceContractionPx,
}: ReserveScaledAdvanceOptions): number {
  const horizontalScaleFactor = getHorizontalScaleFactor(horizontalScale);
  const visualAdvance = Math.max(
    0,
    unscaledWidth * horizontalScaleFactor - (visualSpaceContractionPx ?? 0),
  );
  if (horizontalScaleFactor !== 1) {
    element.style.width = `${visualAdvance}px`;
  }
  return visualAdvance;
}

/**
 * Apply PM position data attributes
 */
function applyPmPositions(
  element: HTMLElement,
  pmStart?: number,
  pmEnd?: number,
): void {
  writePaintedRange(element, pmStart, pmEnd);
}

/**
 * Render a text run
 */
type RenderTextRunOptions = {
  trailingAutomaticSpacingPx?: number;
  hyperlinkDirection?: typeof LEFT_TO_RIGHT_DIRECTION;
  visualSpaceContractionPx?: number;
  ancestorHorizontalScaleFactor?: number;
};

const NON_COMPRESSIBLE_WHITESPACE_PATTERN = /([^\S ]+)/gu;
const HAS_NON_COMPRESSIBLE_WHITESPACE_PATTERN = /[^\S ]/u;

type AppendPaintedTextOptions = {
  host: HTMLElement;
  text: string;
  doc: Document;
  contractedWordSpacing?: string;
  /**
   * The run's declared size in px, present only for a `w:smallCaps` run that
   * is not also `w:caps`. Text with no lowercase letter still paints as one
   * plain segment (see smallCapsCasing.ts); only a mixed-case run pays for
   * the nested spans below.
   */
  smallCapsFontSizePx?: number;
};

/** Fill `host` with `text`, splitting it into word-spacing segments as needed. */
function fillPaintedText({
  host,
  text,
  doc,
  contractedWordSpacing,
}: Omit<AppendPaintedTextOptions, "smallCapsFontSizePx">): void {
  if (!contractedWordSpacing) {
    host.textContent = text;
    return;
  }

  if (!HAS_NON_COMPRESSIBLE_WHITESPACE_PATTERN.test(text)) {
    host.textContent = text;
    host.style.wordSpacing =
      countCompressibleSpaces(text) > 0 ? contractedWordSpacing : "0";
    return;
  }

  // CSS word-spacing also reaches fixed separators in some engines. Keep the
  // host neutral, then opt only segments containing ordinary ASCII spaces
  // into the contraction measured for this line.
  host.style.wordSpacing = "0";
  for (const segment of text.split(NON_COMPRESSIBLE_WHITESPACE_PATTERN)) {
    if (segment.length === 0) {
      continue;
    }
    const segmentEl = doc.createElement("span");
    segmentEl.textContent = segment;
    segmentEl.style.wordSpacing =
      countCompressibleSpaces(segment) > 0 ? contractedWordSpacing : "0";
    host.append(segmentEl);
  }
}

function appendPaintedText({
  host,
  text,
  doc,
  contractedWordSpacing,
  smallCapsFontSizePx,
}: AppendPaintedTextOptions): void {
  const wordSpacing =
    contractedWordSpacing === undefined ? {} : { contractedWordSpacing };
  if (smallCapsFontSizePx === undefined) {
    fillPaintedText({ host, text, doc, ...wordSpacing });
    return;
  }

  const segments = smallCapsSegments(text);
  if (!segments.some((segment) => segment.small)) {
    // No lowercase letter: the text's own case already paints correctly at
    // full size, so this run needs no nested spans at all.
    fillPaintedText({ host, text, doc, ...wordSpacing });
    return;
  }

  // A mixed-case run: one child span per same-size stretch, in order, each
  // carrying its own word-spacing split. The shrunken spans' text is already
  // uppercased by smallCapsSegments, matching what a `smcp`-less face's
  // synthesized capitals draw.
  for (const segment of segments) {
    const segmentEl = doc.createElement("span");
    if (segment.small) {
      segmentEl.style.fontSize = `${smallCapsFontSizePx}px`;
    }
    fillPaintedText({
      host: segmentEl,
      text: segment.text,
      doc,
      ...wordSpacing,
    });
    host.append(segmentEl);
  }
}

function renderTextRun(
  run: PreviewTextRun,
  doc: Document,
  options?: RenderTextRunOptions,
): HTMLElement {
  const span = doc.createElement("span");
  span.className = `${PARAGRAPH_CLASS_NAMES.run} ${PARAGRAPH_CLASS_NAMES.text}`;

  if (run.footnoteRefId !== undefined) {
    span.dataset["noteKind"] = "footnote";
    span.dataset["noteId"] = String(run.footnoteRefId);
  } else if (run.endnoteRefId !== undefined) {
    span.dataset["noteKind"] = "endnote";
    span.dataset["noteId"] = String(run.endnoteRefId);
  }

  // Template fill preview substitution: the run's text is the typed value
  // already laid out in place of its {{marker}}, so only a class is needed —
  // `highlighted` paints the accent chip without altering the flowed width.
  if (run.templatePreview) {
    span.classList.add(TEMPLATE_PREVIEW_RUN_CLASS);
    if (run.templatePreview === "highlighted") {
      span.classList.add(`${TEMPLATE_PREVIEW_RUN_CLASS}--highlighted`);
    }
  }
  if (run.shownEnd !== undefined) span.dataset["shownEnd"] = run.shownEnd;

  applyRunStyles(span, run);
  applyPmPositions(span, run.pmStart, run.pmEnd);
  const paintedText = toPaintedText(run.text);
  // `w:caps` wins over `w:smallCaps` (matches buildRunFontStyle's measurement
  // precedence): only a smallCaps run that is not also allCaps pays for the
  // synthesized-capital segmentation.
  const smallCapsFontSizePx =
    run.smallCaps && !run.allCaps
      ? fontSizePtToPx(run.fontSize || DEFAULT_FONT_SIZE) * SMALL_CAPS_SCALE
      : undefined;
  const visualSpaceContractionPx = options?.visualSpaceContractionPx;
  const effectiveHorizontalScaleFactor =
    getHorizontalScaleFactor(run.horizontalScale) *
    (options?.ancestorHorizontalScaleFactor ?? 1);
  // CSS transforms scale word-spacing with the glyphs. Convert the visual
  // per-space plan back into the pre-transform length so every counted space
  // contributes exactly the contraction admitted by measurement.
  const contractedWordSpacing =
    visualSpaceContractionPx === undefined ||
    effectiveHorizontalScaleFactor === 0
      ? undefined
      : `${-visualSpaceContractionPx / effectiveHorizontalScaleFactor}px`;

  const isBookmarkTarget = run.hyperlink?.href.startsWith("#") === true;
  const hyperlinkHref = resolveHyperlinkHref(
    run.hyperlink?.href,
    isBookmarkTarget,
  );

  // Handle hyperlinks
  if (run.hyperlink && hyperlinkHref !== undefined) {
    const anchor = doc.createElement("a");
    anchor.href = hyperlinkHref;
    if (
      options?.hyperlinkDirection ||
      DISPLAYED_URL_PATTERN.test(paintedText.trim())
    ) {
      anchor.dir = LEFT_TO_RIGHT_DIRECTION;
    }
    // External links leave this browsing context, through the one owner of
    // what a link may target. The authored `w:tgtFrame` does not reach the
    // painter — `HyperlinkInfo` does not carry it — so nothing is honoured
    // here beyond the default; when it is threaded through, only the argument
    // changes and the clamp stays where it is.
    if (!isBookmarkTarget) {
      const { target, rel } = anchorTargetAttrs(undefined);
      anchor.target = target;
      anchor.rel = rel;
    }
    if (run.hyperlink.tooltip) {
      anchor.title = run.hyperlink.tooltip;
    }
    appendPaintedText({
      host: anchor,
      text: paintedText,
      doc,
      ...(contractedWordSpacing !== undefined ? { contractedWordSpacing } : {}),
      ...(smallCapsFontSizePx !== undefined ? { smallCapsFontSizePx } : {}),
    });
    // TOC entries opt out of the Hyperlink character style — Word renders
    // them in the paragraph's own colour, no underline. The bridge sets
    // `noDefaultStyle: true` and strips resolved colour/underline; here we
    // skip the link fallback so the anchor inherits from the wrapping span.
    if (!run.hyperlink.noDefaultStyle) {
      // Default Word hyperlink color is blue (#0563c1)
      const hyperlinkColor = getHyperlinkTextColor(run, span.style.color);
      setAuthoredTextColor(anchor.style, hyperlinkColor);
      anchor.style.textDecoration = "underline";
      // Override span color to match anchor (prevents color mismatch in selection)
      setAuthoredTextColor(span.style, hyperlinkColor);
      // Expose the link colour on the anchor (which paints over the span) so
      // dark mode inverts its lightness via the same --doc-run-color rule.
      // `noDefaultStyle` (e.g. TOC) anchors set no colour and keep inheriting
      // the paragraph's inverted colour.
    }
    span.append(anchor);
  } else {
    appendPaintedText({
      host: span,
      text: paintedText,
      doc,
      ...(contractedWordSpacing !== undefined ? { contractedWordSpacing } : {}),
      ...(smallCapsFontSizePx !== undefined ? { smallCapsFontSizePx } : {}),
    });
  }
  const gaps = automaticTextSpacingGaps(
    paintedText,
    buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE),
  );
  if ((options?.trailingAutomaticSpacingPx ?? 0) > 0)
    gaps.push({
      offset: paintedText.length,
      advancePx: options?.trailingAutomaticSpacingPx ?? 0,
    });
  applyTextAdvanceGaps(span, gaps);
  applyWhitespaceUnderline(span, run);

  return span;
}

/**
 * Bookmark targets (`#name`) scroll within the document and stay verbatim;
 * every other target is narrowed to the protocols the painter navigates to,
 * matching the image hyperlink path. `undefined` means the run gets no anchor:
 * an empty `href` resolves to the current document, so a rejected target would
 * otherwise stay navigable.
 */
function resolveHyperlinkHref(
  href: string | undefined,
  isBookmarkTarget: boolean,
): string | undefined {
  if (href === undefined) {
    return undefined;
  }
  return isBookmarkTarget ? href : sanitizeExternalUrl(href);
}

function isNoteReferenceRun(run: TextRun | TabRun): boolean {
  return run.footnoteRefId !== undefined || run.endnoteRefId !== undefined;
}

function removeUnderlineTextDecoration(element: HTMLElement): void {
  const textDecorationLines = (element.style.textDecorationLine || "")
    .split(/\s+/u)
    .filter((line) => line && line !== "underline");
  element.style.textDecorationLine = textDecorationLines.join(" ");
}

function applyContinuousUnderline(
  element: HTMLElement,
  underline: NonNullable<TextRun["underline"]>,
): void {
  removeUnderlineTextDecoration(element);
  const color =
    typeof underline === "object" && underline.color
      ? underline.color
      : "currentColor";
  // Paint inside the inline box. A bottom border grows the box by one pixel;
  // fixed line boxes then let the following line paint over that border.
  element.style.boxShadow = `inset 0 -1px 0 ${color}`;
}

function applyWhitespaceUnderline(element: HTMLElement, run: TextRun): void {
  if (!run.underline || run.text.trim().length > 0) {
    return;
  }
  applyContinuousUnderline(element, run.underline);
}

/** More than a leader of the thinnest dots needs across the widest page. */
const MAX_LEADER_CHARACTERS = 1000;
/** Characters measured together, so that kerning between them counts too. */
const LEADER_SAMPLE_LENGTH = 16;

type TabLeaderTextOptions = {
  leader: TabWidthResult["leader"];
  run: TabRun;
  /** The width of the tab the leader fills. */
  spanPx: number;
  measureText: ReturnType<typeof createTextMeasurer>;
};

/**
 * The leader characters that cover `spanPx`, and one more: the inner span
 * clips what stands past the tab, and a leader one character too long still
 * meets the tab's end where the browser sets it slightly narrower than it
 * measures.
 */
function tabLeaderText({
  leader,
  run,
  spanPx,
  measureText,
}: TabLeaderTextOptions): string | undefined {
  const leaderChar = leader === undefined ? null : getLeaderChar(leader);
  if (leaderChar === null) {
    return undefined;
  }
  // The size `applyRunStyles` paints, a raised tab's smaller one included.
  // Script faces are written on text runs only, and the scale transforms the
  // finished box.
  const { fontSize } = buildRunFontStyle(
    run,
    DEFAULT_FONT_FAMILY,
    DEFAULT_FONT_SIZE,
  );
  const samplePx = measureText(
    leaderChar.repeat(LEADER_SAMPLE_LENGTH),
    fontSize,
    run.fontFamily ?? DEFAULT_FONT_FAMILY,
    {
      ...(run.embeddedFontFamilyMap
        ? { embeddedFontFamilyMap: run.embeddedFontFamilyMap }
        : {}),
      ...(run.documentFontFacts
        ? { documentFontFacts: run.documentFontFacts }
        : {}),
      ...(run.alternateFontFamily === undefined
        ? {}
        : { alternateFontFamily: run.alternateFontFamily }),
      ...(run.bold === undefined ? {} : { bold: run.bold }),
      ...(run.italic === undefined ? {} : { italic: run.italic }),
      kerning:
        getRunFontKerningMode(run, DEFAULT_FONT_SIZE) ===
        FONT_KERNING_MODE.enabled,
    },
  );
  // CSS letter spacing follows every character, the last one included.
  const advancePx = samplePx / LEADER_SAMPLE_LENGTH + (run.letterSpacing ?? 0);
  // Characters that do not advance all stand on the first one.
  if (advancePx <= 0) {
    return leaderChar;
  }
  return leaderChar.repeat(
    Math.min(
      MAX_LEADER_CHARACTERS,
      Math.ceil(Math.max(0, spanPx) / advancePx) + 1,
    ),
  );
}

type RenderTabRunOptions = {
  run: TabRun;
  doc: Document;
  /** The tab's width, or `flex` for one that fills what the line leaves. */
  width: number | "flex";
  leaderText?: string | undefined;
};

/**
 * Render a tab run with calculated width.
 *
 * Leader characters (dot/hyphen/underscore for TOC entries) render in an
 * absolute-positioned inner span over a baseline-aligned zero-width-space.
 * The earlier SVG background-image approach sat at the line's bottom edge,
 * misaligned with the surrounding text baseline and broken under flex layout
 * (where the outer's height collapses to the inner content). The
 * outer-with-ZWSP + inner-absolute pattern keeps the tab's baseline anchored
 * to the surrounding text and lets the right-tab flex anchor compute a stable
 * height for the line.
 */
function renderTabRun({
  run,
  doc,
  width,
  leaderText,
}: RenderTabRunOptions): HTMLElement {
  const span = doc.createElement("span");
  span.className = `${PARAGRAPH_CLASS_NAMES.run} ${PARAGRAPH_CLASS_NAMES.tab}`;

  span.style.display = "inline-block";
  if (width === "flex") {
    span.style.flex = "1 1 0";
    span.style.minWidth = "0";
    span.style.width = "auto";
  } else {
    span.style.width = `${width}px`;
  }
  applyRunStyles(span, run);
  applyTabUnderline(span, run);

  applyPmPositions(span, run.pmStart, run.pmEnd);

  if (leaderText !== undefined) {
    // Outer span holds a zero-width space so its baseline aligns with the
    // surrounding text. Inner absolutely-positioned span carries the dots
    // and clips horizontally; keeping `overflow: hidden` off the outer
    // avoids the inline-block baseline-at-margin-edge problem.
    span.style.position = "relative";
    span.textContent = "\u200B"; // zero-width space

    const inner = doc.createElement("span");
    inner.style.position = "absolute";
    inner.style.left = "0";
    inner.style.right = "0";
    inner.style.top = "0";
    inner.style.bottom = "0";
    inner.style.overflow = "hidden";
    inner.style.whiteSpace = "nowrap";
    // The line's first-line indent is inherited, and would shift the leader
    // against its tab.
    inner.style.textIndent = "0";
    inner.textContent = leaderText;
    span.append(inner);
  } else {
    // No leader: a single nbsp carries the line-height for layout.
    span.textContent = "\u00A0";
  }

  return span;
}

function canClampTabToRightEdge(
  alignment: string,
  hasPriorRenderedContent: boolean,
  hasPriorTab: boolean,
  isLastLine: boolean,
): boolean {
  if (alignment === "start" || alignment === "default") {
    return hasPriorRenderedContent && (hasPriorTab || isLastLine);
  }
  return true;
}

function applyTabUnderline(element: HTMLElement, run: TabRun): void {
  if (!run.underline) {
    return;
  }
  applyContinuousUnderline(element, run.underline);
}

/**
 * Get leader character for tab
 */
export function getLeaderChar(leader: string): string | null {
  switch (leader) {
    case "dot":
      return ".";
    case "hyphen":
      return "-";
    case "underscore":
      return "_";
    case "middleDot":
      return "·";
    case "heavy":
      return "_";
    default:
      return null;
  }
}

/**
 * Render an inline image run (flows with text)
 */
type RenderInlineImageOptions = {
  run: ImageRun;
  doc: Document;
  sizing: NonNullable<RenderContext["inlinePictureSizing"]>;
};

function renderInlineImageRun({
  run,
  doc,
  sizing,
}: RenderInlineImageOptions): HTMLElement {
  const img = doc.createElement("img");
  img.className = `${PARAGRAPH_CLASS_NAMES.run} ${PARAGRAPH_CLASS_NAMES.image}`;

  applyImageRunSource(img, paintedImageSource(run));
  img.width = run.width;
  img.height = run.height;
  img.style.width = `${run.width}px`;
  img.style.height = `${run.height}px`;
  if (run.alt) {
    img.alt = run.alt;
  }
  if (run.transform) {
    img.style.transform = run.transform;
    // Word rotates around the picture's geometric centre; the CSS default
    // happens to match, but be explicit so future transforms can't drift.
    img.style.transformOrigin = "center center";
  }
  applyImageColorAttrs(img, run);
  // Cropped images clip via an overflow-hidden wrapper; paint the border on
  // that wrapper instead of the scaled `<img>` (which would be invisible).
  if (!hasImageCrop(run)) {
    applyImageBorder(img, run);
  }

  // Rotated images extend past `run.width × run.height`, so without a bbox
  // wrapper the inline line box reserves too little space and the rotated
  // picture clips into the line above/below. Wrap the `<img>` in an
  // inline-block span sized to the rotated bbox; the img positions
  // absolutely at the wrapper centre and rotates around it. Matches Word,
  // where `wp:extent` carries the post-rotation bbox.
  // eigenpal #424 (rotation bbox gap 8 follow-up).
  const rotation = parseRotationDegrees(run.transform);
  if (rotation !== 0) {
    const bbox = rotatedBoundingBox(run.width, run.height, rotation);
    const wrapper = doc.createElement("span");
    wrapper.className = PARAGRAPH_CLASS_NAMES.run;
    wrapper.style.display = "inline-block";
    wrapper.style.position = "relative";
    wrapper.style.width = `${bbox.width}px`;
    wrapper.style.height = `${bbox.height}px`;
    wrapper.style.verticalAlign = "middle";
    if (run.distTop) {
      wrapper.style.marginTop = `${run.distTop}px`;
    }
    if (run.distBottom) {
      wrapper.style.marginBottom = `${run.distBottom}px`;
    }
    img.style.position = "absolute";
    img.style.left = `${(bbox.width - run.width) / 2}px`;
    img.style.top = `${(bbox.height - run.height) / 2}px`;
    applyPreviewBleed(img, run);
    applyPmPositions(wrapper, run.pmStart, run.pmEnd);
    wrapper.append(img);
    return wrapper;
  }

  // eigenpal #424: a cropped inline image needs an overflow-clipped wrapper
  // sized to the visible (extent) box, with the inner `<img>` scaled up so
  // the cropped region fills it. See applyImageVisualAttrs for the geometry.
  if (hasImageVisualAttrs(run)) {
    const wrapper = wrapImageWithCrop(img, run, doc, {
      display: "inline-block",
      widthPx: run.width,
      heightPx: run.height,
    });
    wrapper.className = `${PARAGRAPH_CLASS_NAMES.run} ${PARAGRAPH_CLASS_NAMES.image}`;
    wrapper.style.verticalAlign = "middle";
    // wp:inline distT/distB: the measurer folds these into maxImageHeightPx;
    // applying them as margins on the wrapper keeps the margin-box footprint
    // consistent with the line height the measurer reserved.
    if (run.distTop) {
      wrapper.style.marginTop = `${run.distTop}px`;
    }
    if (run.distBottom) {
      wrapper.style.marginBottom = `${run.distBottom}px`;
    }
    if (hasImageCrop(run)) {
      applyImageBorder(wrapper, run);
    }
    applyPmPositions(wrapper, run.pmStart, run.pmEnd);
    return wrapper;
  }

  // eigenpal #424 (opacity render pipeline)
  if (hasImageVisualAttrs(run)) {
    applyImageVisualAttrs(img, run);
  }

  // Inline images should flow with text
  img.style.display = "inline";
  img.style.verticalAlign = "middle";

  // Fit the image to its container's content width (the text column or table
  // cell) while preserving the run's aspect ratio: cap the width at 100% of the
  // container and let `aspect-ratio` drive the height. Without this a wide image
  // in a narrow cell squashes (the explicit height stays while the width is
  // clamped) or overflows the page. The run's own aspect ratio is used — not the
  // image's natural one — so a deliberately stretched image keeps its shape.
  // (eigenpal/docx-editor#760.) Only the plain inline path opts in: the rotated
  // and cropped paths return earlier and need their explicit pixel geometry.
  if (run.width > 0 && run.height > 0 && sizing === "textColumnFit") {
    img.style.height = "auto";
    img.style.aspectRatio = `${run.width} / ${run.height}`;
    img.style.maxWidth = "100%";
  }
  // wp:inline distT/distB: the measurer folds these into maxImageHeightPx;
  // applying them as margins here keeps the margin-box footprint consistent
  // with the line height the measurer reserved.
  if (run.distTop) {
    img.style.marginTop = `${run.distTop}px`;
  }
  if (run.distBottom) {
    img.style.marginBottom = `${run.distBottom}px`;
  }
  applyPreviewBleed(img, run, { top: run.distTop, bottom: run.distBottom });

  applyPmPositions(img, run.pmStart, run.pmEnd);

  return img;
}

/**
 * Render a block image (on its own line, like topAndBottom)
 */
function renderBlockImage(run: ImageRun, doc: Document): HTMLElement {
  const container = doc.createElement("div");
  container.className = LAYOUT_IMAGE_CLASSES.blockImage;
  container.style.display = "block";
  container.style.textAlign = "center";
  container.style.marginTop = `${run.distTop ?? 6}px`;
  container.style.marginBottom = `${run.distBottom ?? 6}px`;

  const img = doc.createElement("img");
  applyImageRunSource(img, paintedImageSource(run));
  img.width = run.width;
  img.height = run.height;
  if (run.alt) {
    img.alt = run.alt;
  }
  if (run.transform) {
    img.style.transform = run.transform;
    // Word rotates around the picture's geometric centre; be explicit so
    // future stacked transforms can't drift. eigenpal #424.
    img.style.transformOrigin = "center center";
  }
  applyImageColorAttrs(img, run);
  // Cropped images clip via an overflow-hidden wrapper; paint the border on
  // that wrapper instead of the scaled `<img>` (which would be invisible).
  if (!hasImageCrop(run)) {
    applyImageBorder(img, run);
  }

  // Reserve the rotated bbox on the container so a rotated block image
  // doesn't bleed into the next paragraph. The container is sized to the
  // rotated bbox; the inner `<img>` positions absolutely at the offset
  // that centres it inside the wrapper, then rotates around its own
  // centre. Non-rotated images keep the fast path (auto margins for
  // horizontal centering). Mirrors the inline path that PR #518 added in
  // `renderInlineImageRun` — keep the two in sync until they dedupe.
  // eigenpal #424 (rotation bbox gap 8 follow-up).
  const rotation = parseRotationDegrees(run.transform);
  if (rotation !== 0) {
    const bbox = rotatedBoundingBox(run.width, run.height, rotation);
    // Width must be explicit: `renderLine` wraps a single-image line in a
    // flex container, and an absolutely-positioned `<img>` provides no
    // in-flow width, so the wrapper would collapse to 0 and break
    // centering.
    container.style.width = `${bbox.width}px`;
    container.style.height = `${bbox.height}px`;
    container.style.position = "relative";
    img.style.position = "absolute";
    img.style.left = `${(bbox.width - run.width) / 2}px`;
    img.style.top = `${(bbox.height - run.height) / 2}px`;
    // Tailwind preflight applies `img { max-width: 100%; height: auto }`,
    // which would shrink an absolutely-positioned `<img>`. Pin the
    // intrinsic dims explicitly, same as the inline path.
    img.style.width = `${run.width}px`;
    img.style.height = `${run.height}px`;
    img.style.marginLeft = "0";
    img.style.marginRight = "0";
    img.style.marginTop = "0";
  }

  // eigenpal #424: cropped block images need an overflow-clipped wrapper
  // sized to the visible (extent) box; see applyImageVisualAttrs.
  if (hasImageVisualAttrs(run)) {
    const wrapper = wrapImageWithCrop(img, run, doc, {
      display: "inline-block",
      widthPx: run.width,
      heightPx: run.height,
    });
    // Tailwind preflight sets img { display: block }, which would defeat
    // text-align centring on the container. The inline-block wrapper
    // restores centring via the container's text-align: center.
    if (hasImageCrop(run)) {
      applyImageBorder(wrapper, run);
    }
    applyPmPositions(container, run.pmStart, run.pmEnd);
    container.append(wrapper);
    return container;
  }

  applyPreviewBleed(img, run);

  // Global CSS reset (Tailwind preflight) sets img { display: block },
  // which makes text-align: center on the container ineffective.
  // Use margin: auto on the img itself to center it. Skip for rotated
  // images — they are already centred via absolute positioning inside
  // the bbox container above.
  if (rotation === 0) {
    img.style.marginLeft = "auto";
    img.style.marginRight = "auto";
  }

  // eigenpal #424 (opacity render pipeline)
  if (hasImageVisualAttrs(run)) {
    applyImageVisualAttrs(img, run);
  }

  applyPmPositions(container, run.pmStart, run.pmEnd);
  container.append(img);

  return container;
}

/**
 * Render an image run based on its display mode
 * Note: Floating images (square/tight/through) are handled separately at paragraph level,
 * not through this function. If they reach here, render as block.
 */
type RenderImageRunOptions = {
  run: ImageRun;
  doc: Document;
  context?: RenderContext;
  sizing: NonNullable<RenderContext["inlinePictureSizing"]>;
  imageLeft: number;
};

type ClipInlineImageToViewportOptions = {
  content: HTMLElement;
  doc: Document;
  insets: { left: number; right: number };
  /** How far the picture's paint reaches past its box, on every side. */
  bleed: number;
};

const clipInlineImageToViewport = ({
  content,
  doc,
  insets,
  bleed,
}: ClipInlineImageToViewportOptions): HTMLElement => {
  if (insets.left === 0 && insets.right === 0) return content;
  const wrapper = doc.createElement("span");
  wrapper.className = PARAGRAPH_CLASS_NAMES.run;
  wrapper.style.display = "inline-block";
  wrapper.style.verticalAlign = "middle";
  wrapper.style.clipPath = `inset(${0 - bleed}px ${insets.right - bleed}px ${0 - bleed}px ${insets.left - bleed}px)`;
  wrapper.append(content);
  return wrapper;
};

const inlinePictureSizingForParagraph = (
  block: ParagraphBlock,
  context: RenderContext | undefined,
): NonNullable<RenderContext["inlinePictureSizing"]> =>
  getParagraphFrame(block) === undefined
    ? (context?.inlinePictureSizing ?? "textColumnFit")
    : "textColumnFit";

function renderImageRun({
  run,
  doc,
  context,
  sizing,
  imageLeft,
}: RenderImageRunOptions): HTMLElement {
  // Floating images should be handled at paragraph level, not here
  // If they reach here (e.g., inside table cells), render as block
  let el: HTMLElement;
  if (
    isFloatingImageRun(run) ||
    run.displayMode === "block" ||
    run.wrapType === "topAndBottom"
  ) {
    el = renderBlockImage(run, doc);
  } else {
    el = renderInlineImageRun({ run, doc, sizing });
    if (context?.inlinePictureViewport !== undefined) {
      el = clipInlineImageToViewport({
        content: el,
        doc,
        insets: inlinePictureClipInsets({
          pictureLeft: imageLeft,
          pictureWidth: inlineImageBoundingBox(run).width,
          viewport: context.inlinePictureViewport,
        }),
        bleed: previewBleedPx(run.preview),
      });
    }
  }
  applyImageRevisionStyle(getImageRevisionStyleTarget(el), run);
  return el;
}

function isStyleableHTMLElement(
  value: Element | undefined,
): value is HTMLElement {
  return typeof value === "object" && "style" in value;
}

function getImageRevisionStyleTarget(el: HTMLElement): HTMLElement {
  if (!el.className.split(/\s+/u).includes(LAYOUT_IMAGE_CLASSES.blockImage)) {
    return el;
  }

  const firstChild = el.children[0];
  if (isStyleableHTMLElement(firstChild)) {
    return firstChild;
  }

  return el;
}

/**
 * A picture that is itself a tracked change gets a coloured outline (green for
 * an insertion, red + faded for a deletion), mirroring the text-run treatment.
 * `outline` is used over `border` so the image's box size is unchanged and
 * line metrics stay stable. eigenpal #641.
 */
function applyImageRevisionStyle(el: HTMLElement, run: ImageRun): void {
  if (run.isInsertion) {
    el.style.outline = "2px solid #2e7d32";
    el.style.outlineOffset = "1px";
    el.classList.add("docx-insertion");
  } else if (run.isDeletion) {
    el.style.outline = "2px solid #c62828";
    el.style.outlineOffset = "1px";
    el.style.opacity = "0.6";
    el.classList.add("docx-deletion");
  } else {
    return;
  }
  if (run.changeAuthor !== undefined) {
    el.dataset["changeAuthor"] = run.changeAuthor;
  }
  if (run.changeDate !== undefined) {
    el.dataset["changeDate"] = run.changeDate;
  }
  if (run.changeRevisionId !== undefined) {
    el.dataset["revisionId"] = String(run.changeRevisionId);
  }
}

type LineHeightFont = Pick<RunFormatting, "fontFamily" | "fontSize">;

/** Whether a run gives its line neither a height nor a baseline. */
const isBlankRun = (run: Run): boolean =>
  isTabRun(run) ||
  isLineBreakRun(run) ||
  run.kind === "renderedPageBreak" ||
  (isTextRun(run) && !givesLineHeight(run.text, 0, run.text.length)) ||
  (isImageRun(run) && isFloatingImageRun(run));

/**
 * The font that gives a line its height, by the measurer's rule: its largest
 * content or, in a line of only tabs and breaking spaces, `blankLineFont`.
 */
const lineHeightFont = (
  runs: readonly Run[],
  block: ParagraphBlock,
  line: MeasuredLine,
): LineHeightFont => {
  let largest: LineHeightFont | undefined;
  for (const run of runs) {
    if (!isBlankRun(run) && !isImageRun(run)) {
      if (
        largest === undefined ||
        (run.fontSize ?? DEFAULT_FONT_SIZE) >
          (largest.fontSize ?? DEFAULT_FONT_SIZE)
      ) {
        largest = run;
      }
    }
  }
  if (largest !== undefined) {
    return largest;
  }
  return runs.every(isBlankRun)
    ? blankLineFont(block, line).run
    : defaultFontRun(block.attrs);
};

/** Whether a tab or a run of breaking spaces would move its line's baseline. */
const blankMovesBaseline = (
  run: TextRun | TabRun,
  lineFont: LineHeightFont,
): boolean =>
  isBlankRun(run) &&
  ((run.fontSize ?? DEFAULT_FONT_SIZE) >
    (lineFont.fontSize ?? DEFAULT_FONT_SIZE) ||
    (run.fontFamily ?? DEFAULT_FONT_FAMILY) !==
      (lineFont.fontFamily ?? DEFAULT_FONT_FAMILY) ||
    (run.positionPx ?? 0) !== 0);

type OffBaselineBlank = { element: HTMLElement; raisedPx: number };

/**
 * Take a blank element out of its line's baseline and leave it where it is.
 * CSS seats a line on its largest inline box, whatever that box holds. Moved
 * down by its own font size the box no longer reaches above the text; the
 * offset paints it back at its place, with its width, decoration and
 * selection box. In a flex line the baseline counts margins instead.
 */
const keepOffBaseline = (
  { element: { style }, raisedPx }: OffBaselineBlank,
  lineLayout: "inline" | "flex",
): void => {
  if (lineLayout === "flex") {
    style.marginTop = "-1em";
    return;
  }
  style.position = "relative";
  style.top = `calc(-1em - ${raisedPx}px + ${style.top || "0px"})`;
  style.verticalAlign = "-1em";
};

/**
 * An element without width that seats a line on the baseline of `font`, for a
 * line whose every blank is kept off the baseline.
 */
const renderBaselineStrut = (
  { fontFamily, fontSize, ...font }: ReturnType<typeof blankLineFont>["run"],
  doc: Document,
): HTMLElement => {
  const strut = doc.createElement("span");
  strut.textContent = "\u200B"; // zero-width space
  strut.style.fontFamily = resolveFontFamily(
    fontFamily ?? DEFAULT_FONT_FAMILY,
    {
      alternateFontName: font.alternateFontFamily,
      embeddedFontFamilyMap: font.embeddedFontFamilyMap,
      documentFontFacts: font.documentFontFacts,
    },
  ).cssFallback;
  strut.style.fontSize = `${fontSizePtToPx(fontSize ?? DEFAULT_FONT_SIZE)}px`;
  return strut;
};

/**
 * Render a line break run
 */
function renderLineBreakRun(run: LineBreakRun, doc: Document): HTMLElement {
  const br = doc.createElement("br");
  br.className = `${PARAGRAPH_CLASS_NAMES.run} ${PARAGRAPH_CLASS_NAMES.lineBreak}`;

  applyPmPositions(br, run.pmStart, run.pmEnd);

  return br;
}

/**
 * A field run's text: the text its line was measured at. Used by the painter
 * and by the tab-anchor width/text helpers, so the width reserved for a field
 * after a tab and the text painted always agree. Without a render context the
 * field paints its cached result.
 */
function resolveFieldText(
  run: FieldRun,
  context: RenderContext | undefined,
): string {
  return context === undefined
    ? (run.fallback ?? "")
    : paintedFieldText(run, context.lineFields, context);
}

type RenderFieldRunOptions = {
  context: RenderContext;
  /** Spaces at a line's edge: they show no underline, shade or strike. */
  isCollapsedEdge?: boolean;
  visualSpaceContractionPx?: number;
};

function renderFieldRun(
  run: FieldRun,
  doc: Document,
  {
    context,
    isCollapsedEdge = false,
    visualSpaceContractionPx,
  }: RenderFieldRunOptions,
): HTMLElement {
  const text = resolveFieldText(run, context);

  // Spread the whole FieldRun so every RunFormatting field carries through —
  // Word renders the field result with the result run's full w:rPr. Explicit
  // enumeration silently drops future RunFormatting fields and dropped the
  // footer page-number's font/colour (eigenpal #575). The extra `fieldType`,
  // `fallback`, and `kind: "field"` keys are inert on TextRun, but we still
  // overwrite `kind` and `text` to the resolved values.
  const piece = shownFieldPiece(run, context.lineFields);
  const shownRun: PreviewTextRun = {
    ...run,
    kind: "text",
    text,
    ...(piece === undefined ? {} : { shownEnd: piece.shownEnd }),
  };
  const resolvedRun = isCollapsedEdge
    ? stripCollapsedLineEdgeFormatting(shownRun)
    : shownRun;
  if (run.resultShape === "checkbox") {
    const element = renderTextRun(resolvedRun, doc);
    element.style.display = "inline-block";
    element.style.width = `${checkboxSide(runToFontStyle(run))}px`;
    return element;
  }
  if (
    resolvedRun.forceComplexScript &&
    hasComplexScriptFormatting(resolvedRun)
  ) {
    return renderTextRun(
      applyComplexScriptFormatting(resolvedRun, resolvedRun),
      doc,
      {
        ...(visualSpaceContractionPx !== undefined
          ? { visualSpaceContractionPx }
          : {}),
      },
    );
  }

  // A CJK field result is generated text inside one atomic pm range, so the
  // measurer's per-script EA segmentation is mirrored for the font: each script
  // segment renders through renderTextRun (keeping the field's full styles, and
  // its own anchor when the field is a hyperlink) with the CJK segments switched
  // to the EA font. The pm range stays on the grouping wrapper; the segments
  // carry no pm (the field is atomic). Letter-spaced fields stay one span,
  // matching splitTextRunsByEastAsia and the measurer.
  if (needsPerScriptSpans({ ...resolvedRun, text })) {
    const wrapper = doc.createElement("span");
    applyPmPositions(wrapper, resolvedRun.pmStart, resolvedRun.pmEnd);
    if (piece !== undefined) wrapper.dataset["shownEnd"] = piece.shownEnd;
    // horizontalScale lives on the wrapper (inline-block so the reserved width
    // the render loop sets via reserveScaledAdvance applies, scaleX so the
    // segments scale uniformly); the segments drop it to avoid double-scaling.
    const horizontalScaleFactor = getHorizontalScaleFactor(
      resolvedRun.horizontalScale,
    );
    applyHorizontalScaleTransform(wrapper, resolvedRun.horizontalScale);
    // The pm range lives on the wrapper; segments carry none (the field is one
    // atomic unit), so drop pmStart/pmEnd (and the wrapper-applied scale) before
    // spreading into each segment.
    const {
      pmStart: _pmStart,
      pmEnd: _pmEnd,
      shownEnd: _shownEnd,
      horizontalScale: _horizontalScale,
      ...segmentBase
    } = resolvedRun;
    for (const segment of segmentByScript(text, {
      eastAsiaHint: eastAsiaHintApplies(resolvedRun),
      hasHAnsiFont: hasDistinctHAnsiFont(resolvedRun),
    })) {
      const segmentRun = formatTextRunForScript(
        {
          ...segmentBase,
          text: segment.text,
        },
        segment.script,
      );
      wrapper.append(
        renderTextRun(segmentRun, doc, {
          ...(visualSpaceContractionPx !== undefined
            ? { visualSpaceContractionPx }
            : {}),
          ancestorHorizontalScaleFactor: horizontalScaleFactor,
        }),
      );
    }
    return wrapper;
  }

  return renderTextRun(resolvedRun, doc, {
    ...(visualSpaceContractionPx !== undefined
      ? { visualSpaceContractionPx }
      : {}),
  });
}

/**
 * Render an OMML math run by converting it to MathML and injecting a
 * native `<math>` element. Browsers (Firefox, Safari, Chromium ≥ 109)
 * render MathML Core natively, so no JS typesetting engine is required.
 *
 * The raw OMML XML stays on the model — only the rendered DOM is derived
 * from it. If conversion fails we fall back to the existing italic
 * plain-text span so the user always sees something and the underlying
 * OMML is preserved for save.
 */
function renderMathRun(run: MathRun, doc: Document): HTMLElement {
  const fallbackText = run.plainText || "[equation]";

  let mathml: string | null = null;
  try {
    const ommlEl = parseXmlDocument(run.ommlXml);
    if (ommlEl) {
      mathml = ommlToMathml(ommlEl);
    }
  } catch {
    // Conversion-time errors land on the fallback span below.
  }

  if (!mathml) {
    return renderMathFallback(run, doc, fallbackText, "1");
  }

  // Inject the MathML via a sandbox span (`innerHTML` parses MathML in
  // HTML documents per the HTML spec). Browsers without MathML support
  // still render the inner `<mtext>` text content, so layout is preserved.
  const host = doc.createElement("span");
  host.className = `${PARAGRAPH_CLASS_NAMES.run} docx-math docx-math-${run.display}`;
  host.dataset["display"] = run.display;
  host.dataset["ommlRender"] = "mathml";

  if (run.display === "block") {
    host.style.display = "inline-block";
    host.style.verticalAlign = "middle";
  }

  const font = mathRunFontStyle(run);
  host.style.fontFamily = getResolvedData(font.fontFamily, font).cssFallback;
  applyMathFontSize(host, run);
  applyHorizontalScaleTransform(host, run.horizontalScale);

  try {
    // safe-html: mathml is built by ommlToMathml(), which escapes every text token via escapeXmlText() and emits only a fixed MathML tag vocabulary
    host.innerHTML = mathml;
  } catch {
    return renderMathFallback(run, doc, fallbackText, "1");
  }

  // Add an `alttext` attribute on the <math> root for screen-reader
  // resilience even when the engine ignores MathML structure.
  const mathRoot = host.firstElementChild;
  if (mathRoot && mathRoot.tagName.toLowerCase() === "math") {
    mathRoot.setAttribute("alttext", fallbackText);
  }

  applyPmPositions(host, run.pmStart, run.pmEnd);
  return host;
}

function renderMathFallback(
  run: MathRun,
  doc: Document,
  fallbackText: string,
  errorFlag: "1" | "0",
): HTMLElement {
  const span = doc.createElement("span");
  span.className = `${PARAGRAPH_CLASS_NAMES.run} docx-math docx-math-${run.display} docx-math-fallback`;
  span.dataset["display"] = run.display;
  span.dataset["ommlRender"] = "fallback";
  if (errorFlag === "1") {
    span.dataset["ommlRenderError"] = "1";
    span.title = "[equation render failed]";
  }
  span.style.fontStyle = "italic";
  const font = mathRunFontStyle(run);
  span.style.fontFamily = getResolvedData(font.fontFamily, font).cssFallback;
  applyMathFontSize(span, run);
  applyHorizontalScaleTransform(span, run.horizontalScale);
  span.textContent = fallbackText;
  applyPmPositions(span, run.pmStart, run.pmEnd);
  return span;
}

function applyMathFontSize(element: HTMLElement, run: MathRun): void {
  if (run.fontSize !== undefined) {
    element.style.fontSize = `${fontSizePtToPx(run.fontSize)}px`;
  }
}

/**
 * Render a single run (for non-tab runs)
 */
type RenderRunOptions = {
  run: Run;
  doc: Document;
  context?: RenderContext;
  sizing: NonNullable<RenderContext["inlinePictureSizing"]>;
  imageLeft: number;
};

function renderRun({
  run,
  doc,
  context,
  sizing,
  imageLeft,
}: RenderRunOptions): HTMLElement {
  if (isTextRun(run)) {
    return renderTextRun(run, doc);
  }
  if (isTabRun(run)) {
    // Tab runs should be handled by renderLine with proper width calculation
    // This is a fallback for cases where tab context isn't available
    return renderTabRun({ run, doc, width: 48 }); // Default 0.5 inch tab
  }
  if (isImageRun(run)) {
    return renderImageRun({
      run,
      doc,
      ...(context === undefined ? {} : { context }),
      sizing,
      imageLeft,
    });
  }
  if (isLineBreakRun(run)) {
    return renderLineBreakRun(run, doc);
  }
  if (isFieldRun(run) && context) {
    return renderFieldRun(run, doc, { context });
  }
  if (isMathRun(run)) {
    return renderMathRun(run, doc);
  }
  if (run.kind === "renderedPageBreak") {
    const span = doc.createElement("span");
    span.className = PARAGRAPH_CLASS_NAMES.run;
    span.style.display = "none";
    span.dataset["docxRenderedPageBreak"] = "true";
    applyPmPositions(span, run.pmStart, run.pmEnd);
    return span;
  }

  // Fallback for unknown run types
  const span = doc.createElement("span");
  span.className = PARAGRAPH_CLASS_NAMES.run;
  return span;
}

/**
 * Slice runs for a specific line
 *
 * @param block - The paragraph block
 * @param line - The line measurement
 * @returns Array of runs for this line
 */
export function sliceRunsForLine(
  block: ParagraphBlock,
  line: MeasuredLine,
): Run[] {
  const result: Run[] = [];
  const runs = block.runs;

  for (let runIndex = line.fromRun; runIndex <= line.toRun; runIndex++) {
    const run = runs[runIndex];
    if (!run) {
      continue;
    }

    if (isTextRun(run)) {
      // Get the character range for this run
      const startChar = runIndex === line.fromRun ? line.fromChar : 0;
      const endChar = runIndex === line.toRun ? line.toChar : run.text.length;

      result.push(sliceTextRun(run, startChar, endChar));
    } else {
      // Non-text runs are included as-is
      result.push(run);
    }
  }

  return result;
}

/**
 * The font a script segment paints with, mirroring the measurer's
 * `scriptFontFamily`. Returning undefined leaves the run's own `fontFamily`.
 */
const formatTextRunForScript = (run: TextRun, script: ScriptClass): TextRun => {
  if (run.forceComplexScript || script === SCRIPT_CLASS.complex) {
    return applyComplexScriptFormatting(run, run);
  }
  if (
    script === SCRIPT_CLASS.eastAsia &&
    run.eastAsiaFontFamily !== undefined
  ) {
    const result = { ...run, fontFamily: run.eastAsiaFontFamily };
    delete result.alternateFontFamily;
    if (run.eastAsiaAlternateFontFamily !== undefined) {
      result.alternateFontFamily = run.eastAsiaAlternateFontFamily;
    }
    return result;
  }
  if (script === SCRIPT_CLASS.hAnsi && run.hAnsiFontFamily !== undefined) {
    const result = { ...run, fontFamily: run.hAnsiFontFamily };
    delete result.alternateFontFamily;
    if (run.hAnsiAlternateFontFamily !== undefined) {
      result.alternateFontFamily = run.hAnsiAlternateFontFamily;
    }
    return result;
  }
  return run;
};

/**
 * Whether a run needs per-script sibling spans: it carries a script-specific
 * font slot AND text that selects it. A letter-spaced run is excluded because
 * CSS letter-spacing does not bridge sibling spans, and the measurer skips the
 * same case so the widths still agree.
 */
const needsPerScriptSpans = (run: TextRun): boolean => {
  if (run.letterSpacing) return false;
  if (
    run.eastAsiaFontFamily !== undefined &&
    hasEastAsiaSlotText(run.text, eastAsiaHintApplies(run))
  ) {
    return true;
  }
  if (
    hasDistinctHAnsiFont(run) &&
    hasHAnsiSlotText(run.text, {
      eastAsiaHint: eastAsiaHintApplies(run),
    })
  ) {
    return true;
  }
  return hasComplexScriptFormatting(run) && hasComplexScript(run.text);
};

/**
 * Split each text run carrying an East-Asian font into per-script sub-runs, so
 * CJK code points render with `eastAsiaFontFamily` and the rest with
 * `fontFamily`. Each sub-run gets a contiguous, exact `pmStart`/`pmEnd` (the
 * same offset math as `sliceRunsForLine`), keeping PM position mapping,
 * selection rects, and click-to-caret correct. The measurer segments the same
 * way, so the per-run advances sum to the measured run width. Non-text runs and
 * runs without CJK pass through unchanged (the common path).
 */
export function splitTextRunsByEastAsia(runs: Run[]): Run[] {
  const result: Run[] = [];

  for (const run of runs) {
    if (
      isTextRun(run) &&
      run.forceComplexScript &&
      hasComplexScriptFormatting(run)
    ) {
      result.push(applyComplexScriptFormatting(run, run));
      continue;
    }
    if (!isTextRun(run) || !needsPerScriptSpans(run)) {
      result.push(run);
      continue;
    }

    let offset = 0;
    for (const segment of segmentByScript(run.text, {
      eastAsiaHint: eastAsiaHintApplies(run),
      hasHAnsiFont: hasDistinctHAnsiFont(run),
    })) {
      result.push(
        formatTextRunForScript(
          sliceTextRun(run, offset, offset + segment.text.length),
          segment.script,
        ),
      );
      offset += segment.text.length;
    }
  }

  return result;
}

type CollapsibleLineEdgeSpacesOptions = {
  collapseLeading: boolean;
  /** What the line shows of its fields. */
  fields?: LineFieldText | undefined;
};

type CollapsibleLineEdgeSpacesResult = {
  runs: Run[];
  /** `fields`, with each field split as `runs` splits it. */
  fields: LineFieldText;
  collapsedLeadingRuns: Set<TextRun | FieldRun>;
  collapsedTrailingRuns: Set<TextRun | FieldRun>;
};

const stripCollapsedLineEdgeFormatting = (
  run: PreviewTextRun,
): PreviewTextRun => {
  if (
    run.underline === undefined &&
    run.strike === undefined &&
    run.highlight === undefined &&
    run.shading === undefined
  ) {
    return run;
  }
  const {
    underline: _underline,
    strike: _strike,
    highlight: _highlight,
    shading: _shading,
    ...rest
  } = run;
  return rest;
};

const splitTextRunAt = (run: TextRun, index: number): [TextRun, TextRun] => [
  sliceTextRun(run, 0, index),
  sliceTextRun(run, index, run.text.length),
];

type EdgeText = { run: TextRun | FieldRun; text: string };

/** The text a run has at a line's edge: its own, or that of a field laid out as text. */
const edgeTextOf = (
  run: Run | undefined,
  fields: LineFieldText,
): EdgeText | undefined => {
  if (run?.kind === "text") return { run, text: run.text };
  if (run?.kind !== "field") return undefined;
  const field = fields.get(run);
  return field?.layout === "text" && field.measured.type === "fixed"
    ? { run, text: field.measured.text }
    : undefined;
};

/**
 * Word keeps ordinary line-edge spaces addressable in the document model but
 * gives them no painted advance. Collapsible trailing spaces always collapse;
 * leading spaces collapse only after a soft wrap, not at the authored
 * paragraph start or after a manual line break. Split paint runs to preserve
 * exact PM ranges. A field laid out as text is read as text; it is one place
 * in the document, which stays with its words when its spaces are split off.
 */
export const splitCollapsibleLineEdgeSpaces = (
  sourceRuns: Run[],
  { collapseLeading, fields: sourceFields }: CollapsibleLineEdgeSpacesOptions,
): CollapsibleLineEdgeSpacesResult => {
  const runs = [...sourceRuns];
  const fields = new Map(sourceFields);
  const collapsedLeadingRuns = new Set<TextRun | FieldRun>();
  const collapsedTrailingRuns = new Set<TextRun | FieldRun>();

  /** Split the run at `index` and return its spaces. */
  const splitOffSpaces = (
    index: number,
    { run, text }: EdgeText,
    at: number,
    side: "leading" | "trailing",
  ): TextRun | FieldRun => {
    if (run.kind === "text") {
      const [before, after] = splitTextRunAt(run, at);
      runs.splice(index, 1, before, after);
      return side === "leading" ? before : after;
    }
    const { pmStart: _pmStart, pmEnd: _pmEnd, ...spaces } = run;
    const shown = fields.get(run);
    if (shown?.measured.type !== "fixed") {
      panic("Only a field laid out as text is split.");
    }
    const { measured, from, layout } = shown;
    const before = text.slice(0, at);
    const after = text.slice(at);
    const isLeading = side === "leading";
    fields.set(run, {
      measured: { ...measured, text: isLeading ? after : before },
      from: isLeading ? from + at : from,
      layout,
    });
    fields.set(spaces, {
      measured: { type: "fixed", text: isLeading ? before : after },
      from: isLeading ? from : from + at,
      layout,
    });
    runs.splice(index, 1, ...(isLeading ? [spaces, run] : [run, spaces]));
    return spaces;
  };

  for (let index = runs.length - 1; index >= 0; index--) {
    const edge = edgeTextOf(runs[index], fields);
    if (!edge) {
      break;
    }
    if (edge.text.length === 0) {
      continue;
    }

    const spacesStart = trailingSpaceStart(edge.text);
    if (spacesStart === edge.text.length || paintsLineEdgeSpaces(edge.run)) {
      break;
    }

    if (spacesStart === 0) {
      collapsedTrailingRuns.add(edge.run);
      continue;
    }

    collapsedTrailingRuns.add(
      splitOffSpaces(index, edge, spacesStart, "trailing"),
    );
    break;
  }

  if (collapseLeading) {
    for (let index = 0; index < runs.length; index++) {
      const edge = edgeTextOf(runs[index], fields);
      if (!edge) {
        break;
      }
      if (edge.text.length === 0) {
        continue;
      }

      const leadingSpaces = /^ +/u.exec(edge.text);
      if (!leadingSpaces || paintsLineEdgeSpaces(edge.run)) {
        break;
      }

      if (leadingSpaces[0].length === edge.text.length) {
        collapsedLeadingRuns.add(edge.run);
        continue;
      }

      collapsedLeadingRuns.add(
        splitOffSpaces(index, edge, leadingSpaces[0].length, "leading"),
      );
      break;
    }
  }

  return { runs, fields, collapsedLeadingRuns, collapsedTrailingRuns };
};

/**
 * Which spaces of a justified line take its slack.
 *
 * A tab (`w:tab`, ECMA-376 17.3.3.32) holds its stop, so on a line with one
 * the text before the last tab keeps its natural spacing and only the spaces
 * after it stretch or shrink. The spaces between that tab and the first
 * character after it keep their natural advance too: they sit at the stop, not
 * between words. Both page painters read the line through this plan, so they
 * cannot come to justify a tab line differently.
 */
export type JustifiedLineSpaces = {
  /**
   * The line's runs. On a justified line, a text run after the last tab that
   * starts with spaces is split where its text starts.
   */
  readonly runs: Run[];
  /** The line's last tab, or -1. */
  readonly lastTabIndex: number;
  /** The first run whose spaces take the slack: 0 on a line without a tab. */
  readonly stretchStartIndex: number;
  /** Whether a break (`w:br`) closes the line. */
  readonly closedByBreak: boolean;
};

export const planJustifiedLineSpaces = (
  sourceRuns: Run[],
  justified: boolean,
): JustifiedLineSpaces => {
  const runs = [...sourceRuns];
  const lastTabIndex = runs.findLastIndex(isTabRun);
  const closedByBreak = runs.at(-1)?.kind === "lineBreak";
  if (lastTabIndex < 0 || !justified) {
    return {
      runs,
      lastTabIndex,
      stretchStartIndex: lastTabIndex + 1,
      closedByBreak,
    };
  }

  let stretchStartIndex = runs.length;
  for (let index = lastTabIndex + 1; index < runs.length; index++) {
    const run = runs[index];
    if (!run || !isTextRun(run)) {
      stretchStartIndex = index;
      break;
    }
    const textStart = [...run.text].findIndex((char) => char !== " ");
    if (textStart === -1) {
      continue;
    }
    if (textStart === 0) {
      stretchStartIndex = index;
      break;
    }
    runs.splice(index, 1, ...splitTextRunAt(run, textStart));
    stretchStartIndex = index + 1;
    break;
  }
  return { runs, lastTabIndex, stretchStartIndex, closedByBreak };
};

/**
 * Whether the spaces of `plan.runs[index]` take the line's slack, given the
 * alignment of the stop the last tab reached once it is painted.
 *
 * A center, end or decimal stop (`ST_TabJc`, ECMA-376 17.18.84) positions the
 * text after it, so on a line a break closes that text keeps its natural
 * spacing. On a line that wraps, the text runs on past the stop and stretches
 * as plain text.
 */
export const takesJustifiedSlack = (
  plan: JustifiedLineSpaces,
  index: number,
  lastTabStop: TabWidthResult["alignment"] | undefined,
): boolean => {
  if (index < plan.stretchStartIndex) {
    return false;
  }
  if (plan.lastTabIndex < 0 || !plan.closedByBreak) {
    return true;
  }
  return (
    lastTabStop !== "center" &&
    lastTabStop !== "end" &&
    lastTabStop !== "decimal"
  );
};

export const startsAfterSoftWrap = (
  block: ParagraphBlock,
  line: MeasuredLine,
): boolean => {
  const opening = line.fieldText?.get(line.fromRun);
  const fromChar =
    opening?.type === "fixed" && opening.piece !== undefined
      ? opening.piece.from
      : line.fromChar;
  if (fromChar > 0) {
    return true;
  }
  if (line.fromRun === 0) {
    return false;
  }

  const previousRun = itemBefore(block.runs, line.fromRun);
  return (
    previousRun !== undefined &&
    !isLineBreakRun(previousRun) &&
    !isTabRun(previousRun)
  );
};

/**
 * Options for rendering a line with justify support
 */
type RenderLineOptions = {
  /** Available width for the line (content area width minus indentation) */
  availableWidth: number;
  /** Whether this is the last line of the paragraph */
  isLastLine: boolean;
  /** Whether this is the first line of the paragraph */
  isFirstLine: boolean;
  /** Whether a justified final line stretches ({@link justifiedFinalLineStretches}). */
  finalLineStretches: boolean;
  /** Tab stops from paragraph attributes */
  tabStops?: TabStop[];
  /** Render context for field substitution */
  context?: RenderContext;
  /** Page-coordinate X origin for clipping the authored image extent. */
  imageOriginX?: number;
  /** Actual shared line origin used for inline image clipping. */
  inlineImageLineStartX?: number;
  /** Left indent in pixels */
  leftIndentPx?: number;
  /** Authored OOXML left indent used by logical tab-stop calculations. */
  tabLeftIndentPx?: number;
  /** First line indent in pixels (positive) or hanging indent (negative) */
  firstLineIndentPx?: number;
  /** Paragraph base direction for logical first-line indentation. */
  isRtl?: boolean;
  /** Explicit alignment after resolving authored bidi physical sides. */
  explicitAlignment?: PhysicalParagraphInlineLayout["explicitAlignment"];
  /** Full paragraph content-box width before physical indents. */
  contentWidthPx?: number;
  /** Line-specific floating image margins (calculated per-line based on Y overlap) */
  floatingMargins?: { leftMargin: number; rightMargin: number };
  /** Track inline image runs already rendered in this paragraph fragment to prevent duplicates */
  renderedInlineImageKeys?: Set<string>;
  /** Hyperlink fragments whose complete displayed text is a URL. */
  leftToRightDisplayedUrlHyperlinks?: ReadonlySet<HyperlinkInfo>;
  /**
   * Rightmost x where inline content may render, in content-area coords. Used
   * by the right-tab anchor (TOC pattern); passed in directly rather than
   * recomposed from `leftIndentPx + availableWidth` because availableWidth
   * excludes the hung-out region for some inputs and would drift.
   */
  lineRightEdgePx?: number;
};

/**
 * Sub-pixel tolerance when comparing canvas-measured widths against the DOM's
 * actual right edge. Accumulated rounding from canvas measureText vs. browser
 * layout can leave a right-anchored tab one pixel short, so the flex anchor
 * must trigger within this slack.
 */
const RIGHT_EDGE_EPSILON_PX = 0.5;

function countShrinkableSpaces(
  runs: Run[],
  context: RenderContext | undefined,
): number {
  let count = 0;
  for (const run of runs) {
    if (isTextRun(run)) {
      if (getHorizontalScaleFactor(run.horizontalScale) === 0) {
        continue;
      }
      count += countCompressibleSpaces(run.text ?? "");
    } else if (isFieldRun(run)) {
      if (getHorizontalScaleFactor(run.horizontalScale) === 0) {
        continue;
      }
      count += countCompressibleSpaces(resolveFieldText(run, context));
    }
  }
  return count;
}

type RunVisualSpaceContractionOptions = {
  text: string;
  horizontalScale?: number;
  visualSpaceContractionPx?: number;
};

function runVisualSpaceContraction({
  text,
  horizontalScale,
  visualSpaceContractionPx,
}: RunVisualSpaceContractionOptions): number {
  if (
    visualSpaceContractionPx === undefined ||
    getHorizontalScaleFactor(horizontalScale) === 0
  ) {
    return 0;
  }
  return countCompressibleSpaces(text) * visualSpaceContractionPx;
}

/**
 * Build the shared measurement style from a paintable text run.
 */
function runMeasureStyle(run: TextRun | FieldRun | MathRun): TextMeasureStyle {
  return {
    ...buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE),
    ...(run.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: run.embeddedFontFamilyMap }
      : {}),
    ...(run.documentFontFacts
      ? { documentFontFacts: run.documentFontFacts }
      : {}),
    ...(run.bold !== undefined ? { bold: run.bold } : {}),
    ...(run.italic !== undefined ? { italic: run.italic } : {}),
    ...(run.letterSpacing !== undefined
      ? { letterSpacing: run.letterSpacing }
      : {}),
    ...(run.smallCaps !== undefined ? { smallCaps: run.smallCaps } : {}),
    ...(run.alternateFontFamily !== undefined
      ? { alternateFontFamily: run.alternateFontFamily }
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
    kerning:
      getRunFontKerningMode(run, DEFAULT_FONT_SIZE) ===
      FONT_KERNING_MODE.enabled,
  };
}

const mathMetricsForPaint = (
  run: MathRun,
  measureText: ReturnType<typeof createTextMeasurer>,
) =>
  measureMathRun(run, (text, style) =>
    measureText(text, style.fontSize, style.fontFamily, style),
  );

/**
 * Sum the pixel widths of runs that follow a tab on the same line, up to the
 * next tab or line break. Measures per-run so the right-tab anchor reserves
 * the exact space the trailing content will take when it uses a different
 * font/size from the default (e.g. TOC page numbers). Floating images
 * contribute 0 inline width — they render at the page level.
 */
function measureFollowingContentWidth(
  runs: Run[],
  tabRunIndex: number,
  measureText: (
    text: string,
    fontSize?: number,
    fontFamily?: string,
    style?: TextMeasureStyle,
  ) => number,
  context?: RenderContext,
): number {
  let width = 0;
  for (let i = tabRunIndex + 1; i < runs.length; i++) {
    // SAFETY: i < runs.length
    const run = runs[i]!;
    if (isTabRun(run) || isLineBreakRun(run)) {
      break;
    }
    // Mirror the main render loop's scale so tab-aligned trailing content
    // reserves the same width it paints.
    if (isTextRun(run)) {
      width += automaticRunGap(runs[i - 1], run);
      const text = run.allCaps ? run.text.toLocaleUpperCase() : run.text;
      width +=
        measureText(
          text,
          run.fontSize ?? 11,
          run.fontFamily ?? DEFAULT_FONT_FAMILY,
          runMeasureStyle(run),
        ) * getHorizontalScaleFactor(run.horizontalScale);
    } else if (isFieldRun(run)) {
      const fieldText = resolveFieldText(run, context);
      width +=
        run.resultShape === "checkbox"
          ? measureFieldWidth(run, fieldText)
          : measureText(
              run.allCaps ? fieldText.toLocaleUpperCase() : fieldText,
              run.fontSize ?? 11,
              run.fontFamily ?? DEFAULT_FONT_FAMILY,
              runMeasureStyle(run),
            ) * getHorizontalScaleFactor(run.horizontalScale);
    } else if (isImageRun(run) && !isFloatingImageRun(run)) {
      // Inline images aren't horizontally scaled by w:w on the surrounding
      // text run; their own width attribute is authoritative. Rotated images
      // occupy their axis-aligned bbox width, not the raw `run.width`, so
      // right-tab anchoring stays aligned with what the painter reserves.
      width += inlineImageBoundingBox(run).width || 0;
    } else if (isMathRun(run)) {
      width += mathMetricsForPaint(run, measureText).width;
    }
  }
  return width;
}

/**
 * Width of the decimal prefix (text before the first ".") that follows a tab,
 * accumulated per run so a prefix spanning multiple fonts measures each part in
 * its own font. After the EA split a prefix like `合計12` is a CJK sub-run (EA
 * font) followed by a Latin sub-run, so measuring the whole prefix in the first
 * sub-run's font would force the digits into the EA face and drift the decimal
 * point from the measured tab stop.
 */
function measureDecimalPrefixWidth(
  runs: Run[],
  tabRunIndex: number,
  decimalIndex: number,
  measureText: (
    text: string,
    fontSize?: number,
    fontFamily?: string,
    style?: TextMeasureStyle,
  ) => number,
  context?: RenderContext,
): number {
  let width = 0;
  let consumed = 0;
  for (
    let i = tabRunIndex + 1;
    i < runs.length && consumed < decimalIndex;
    i++
  ) {
    const run = runs[i]!; // SAFETY: i < runs.length
    if (isTabRun(run) || isLineBreakRun(run)) {
      break;
    }
    // Images contribute no characters to the following text (getTextAfterTab),
    // so they never shift the decimal offset.
    if (!isTextRun(run) && !isFieldRun(run) && !isMathRun(run)) {
      continue;
    }

    let runText: string;
    if (isFieldRun(run)) {
      const resolved = resolveFieldText(run, context);
      runText = run.allCaps ? resolved.toLocaleUpperCase() : resolved;
    } else if (isMathRun(run)) {
      runText = run.plainText;
    } else {
      runText = run.allCaps ? run.text.toLocaleUpperCase() : run.text;
    }

    const take = Math.min(runText.length, decimalIndex - consumed);
    if (take > 0) {
      width += automaticRunGap(runs[i - 1], run);
      const horizontalScaleFactor = getHorizontalScaleFactor(
        run.horizontalScale,
      );
      width +=
        measureText(
          runText.slice(0, take),
          run.fontSize ?? 11,
          run.fontFamily ?? DEFAULT_FONT_FAMILY,
          runMeasureStyle(run),
        ) * horizontalScaleFactor;
    }
    consumed += runText.length;
  }
  return width;
}

/**
 * Build a stable key for an inline image run.
 * PM positions are preferred because they uniquely identify the source node.
 */
function getInlineImageRunKey(run: ImageRun): string {
  return [
    run.pmStart ?? "no-start",
    run.pmEnd ?? "no-end",
    run.src,
    run.width,
    run.height,
    run.displayMode ?? "inline",
    run.wrapType ?? "none",
  ].join("|");
}

/**
 * Convert layout engine TabStop to tab calculator TabStop format
 */
function convertTabStopToCalc(stop: TabStop): TabCalcStop {
  return {
    val: stop.val,
    pos: stop.pos,
    ...(stop.leader !== undefined
      ? { leader: stop.leader as NonNullable<TabCalcStop["leader"]> }
      : {}),
  };
}

/**
 * Get the text content immediately following a tab run in the runs array
 * Used for center/end/decimal tab alignment calculations
 */
function getTextAfterTab(
  runs: Run[],
  tabRunIndex: number,
  context?: RenderContext,
): string {
  let text = "";
  for (let i = tabRunIndex + 1; i < runs.length; i++) {
    const run = runs[i]!; // SAFETY: i < runs.length
    if (isTextRun(run)) {
      text += run.text;
    } else if (isFieldRun(run)) {
      text += resolveFieldText(run, context);
    } else if (isTabRun(run) || isLineBreakRun(run)) {
      // Stop at next tab or line break
      break;
    } else if (isMathRun(run)) {
      text += run.plainText;
    }
  }
  return text;
}

/**
 * Create a text measurement function using a temporary canvas
 * Uses the same font fallback chain as measureContainer.ts
 */
type TextMeasureStyle = {
  automaticTextSpacing?: AutomaticTextSpacingPolicy;
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFacts?: NonNullable<TextRun["documentFontFacts"]>;
  bold?: boolean;
  italic?: boolean;
  letterSpacing?: number;
  smallCaps?: boolean;
  alternateFontFamily?: string;
  hAnsiFontFamily?: string;
  hAnsiAlternateFontFamily?: string;
  /** EA font for CJK code points; segments the measured text by script when set
   * (and the run has no letter spacing), mirroring measureContainer. */
  eastAsiaFontFamily?: string;
  eastAsiaAlternateFontFamily?: string;
  /** The run's effective `w:hint="eastAsia"`. */
  eastAsiaHint?: boolean;
  /** Complex-script font for Arabic/Hebrew/Indic code points; same contract. */
  complexScriptFontFamily?: string;
  complexScriptAlternateFontFamily?: string;
  complexScriptFontSize?: number;
  complexScriptBold?: boolean;
  complexScriptItalic?: boolean;
  forceComplexScript?: boolean;
  kerning?: boolean;
};

function applyLetterSpacingToMeasuredWidth(
  width: number,
  text: string,
  letterSpacing: number | undefined,
): number {
  if (!letterSpacing || text.length <= 1) {
    return width;
  }

  return width + letterSpacing * (text.length - 1);
}

function createTextMeasurer(
  doc: Document,
): (
  text: string,
  fontSize?: number,
  fontFamily?: string,
  style?: TextMeasureStyle,
) => number {
  const canvas = doc.createElement("canvas");
  const ctx = canvas.getContext("2d");

  const naturalWidth = (
    text: string,
    fontSize = 11,
    fontFamily = DEFAULT_FONT_FAMILY,
    style: TextMeasureStyle = {},
  ) => {
    if (!ctx) {
      return applyLetterSpacingToMeasuredWidth(
        text.length * 7,
        text,
        style.letterSpacing,
      );
    } // Fallback estimate
    ctx.fontKerning = getFontKerningMode(style);
    // Use font resolver for category-appropriate fallback stacks,
    // matching measureContainer.ts
    const measuringFont = (
      family: string,
      size: number,
      bold: boolean | undefined,
      italic: boolean | undefined,
      alternateFamily?: string,
    ) => {
      const fontPrefixParts: string[] = [];
      if (italic) {
        fontPrefixParts.push("italic");
      }
      if (style.smallCaps) {
        fontPrefixParts.push("small-caps");
      }
      if (bold) {
        fontPrefixParts.push(DOCX_BOLD_FONT_WEIGHT);
      }
      const { sizePx, scale } = canvasFontSize(ptToPx(size));
      fontPrefixParts.push(`${sizePx}px`);
      // `getResolvedData` also records the family as measured, so that a face
      // of it loading later is heard.
      const { cssFallback } = getResolvedData(family, {
        alternateFontFamily: alternateFamily,
        embeddedFontFamilyMap: style.embeddedFontFamilyMap,
        documentFontFacts: style.documentFontFacts,
      });
      return { font: `${fontPrefixParts.join(" ")} ${cssFallback}`, scale };
    };
    const advanceIn = (
      { font, scale }: ReturnType<typeof measuringFont>,
      measured: string,
    ): number => {
      ctx.font = font;
      return ctx.measureText(measured).width * scale;
    };
    const baseFont = measuringFont(
      fontFamily,
      fontSize,
      style.bold,
      style.italic,
      style.alternateFontFamily,
    );
    const complex = resolveComplexScriptFormatting(style);
    const complexFont = measuringFont(
      complex.fontFamily ?? fontFamily,
      complex.fontSize ?? fontSize,
      complex.bold ?? style.bold,
      complex.italic ?? style.italic,
      complex.alternateFontFamily ?? style.alternateFontFamily,
    );

    if (style.forceComplexScript) {
      return applyLetterSpacingToMeasuredWidth(
        advanceIn(complexFont, text),
        text,
        style.letterSpacing,
      );
    }

    if (
      !style.letterSpacing &&
      ((style.eastAsiaFontFamily &&
        hasEastAsiaSlotText(text, style.eastAsiaHint)) ||
        (hasDistinctHAnsiFont(style) &&
          hasHAnsiSlotText(text, { eastAsiaHint: style.eastAsiaHint })) ||
        (hasComplexScriptFormatting(style) && hasComplexScript(text)))
    ) {
      let segmentedWidth = 0;
      let segmentFont = baseFont;
      for (const segment of segmentByScript(text, {
        eastAsiaHint: style.eastAsiaHint,
        hasHAnsiFont: hasDistinctHAnsiFont(style),
      })) {
        if (
          segment.script === SCRIPT_CLASS.eastAsia &&
          style.eastAsiaFontFamily
        ) {
          segmentFont = measuringFont(
            style.eastAsiaFontFamily,
            fontSize,
            style.bold,
            style.italic,
            style.eastAsiaAlternateFontFamily,
          );
        } else if (
          segment.script === SCRIPT_CLASS.hAnsi &&
          style.hAnsiFontFamily
        ) {
          segmentFont = measuringFont(
            style.hAnsiFontFamily,
            fontSize,
            style.bold,
            style.italic,
            style.hAnsiAlternateFontFamily,
          );
        } else if (segment.script === SCRIPT_CLASS.complex) {
          segmentFont = complexFont;
        } else {
          segmentFont = baseFont;
        }
        segmentedWidth += advanceIn(segmentFont, segment.text);
      }
      return segmentedWidth;
    }

    return applyLetterSpacingToMeasuredWidth(
      advanceIn(baseFont, text),
      text,
      style.letterSpacing,
    );
  };
  return (
    text,
    fontSize = DEFAULT_FONT_SIZE,
    fontFamily = DEFAULT_FONT_FAMILY,
    style = {},
  ) => {
    let width = naturalWidth(text, fontSize, fontFamily, style);
    for (const gap of automaticTextSpacingGaps(text, {
      ...style,
      fontSize,
      fontFamily,
    }))
      width += gap.advancePx;
    return width;
  };
}

/**
 * Render a single line
 *
 * @param block - The paragraph block
 * @param line - The line measurement
 * @param alignment - Text alignment
 * @param doc - Document to create elements in
 * @param options - Additional options for justify calculation
 * @returns The line DOM element
 */
export function renderLine(
  block: ParagraphBlock,
  line: MeasuredLine,
  alignment: "left" | "center" | "right" | "justify" | undefined,
  doc: Document,
  lineOptions?: RenderLineOptions,
): HTMLElement {
  // Get runs for this line
  const splitRuns = splitTextRunsByEastAsia(sliceRunsForLine(block, line));
  const {
    runs: lineEdgeRuns,
    fields: lineFields,
    collapsedLeadingRuns: collapsedLeadingSpaceRuns,
    collapsedTrailingRuns: collapsedTrailingSpaceRuns,
  } = splitCollapsibleLineEdgeSpaces(splitRuns, {
    collapseLeading: startsAfterSoftWrap(block, line),
    fields:
      lineOptions?.context === undefined
        ? undefined
        : lineFieldText(block, line),
  });
  const options: RenderLineOptions | undefined =
    lineOptions?.context === undefined
      ? lineOptions
      : { ...lineOptions, context: { ...lineOptions.context, lineFields } };
  const lineEl = doc.createElement("div");
  lineEl.className = PARAGRAPH_CLASS_NAMES.line;
  lineEl.style.boxSizing = "content-box";

  // Apply line height
  lineEl.style.height = `${line.lineHeight}px`;
  lineEl.style.lineHeight = `${line.textHeight ?? line.lineHeight}px`;
  if (line.baselineShiftPx !== undefined && line.baselineShiftPx !== 0) {
    // Relative positioning moves the ink without advancing following lines.
    lineEl.style.position = "relative";
    lineEl.style.top = `${line.baselineShiftPx}px`;
  }

  // The width the measurer decided this line would be, stamped next to what the
  // painter actually drew. Folio measures with canvas and paints with the
  // browser's own text layout: two engines, and until this attribute existed
  // nothing compared their answers, so they could disagree and every test still
  // pass. `tests/visual/measure-parity.spec.ts` is that comparison.
  lineEl.dataset["measuredWidth"] = String(line.width);

  const justifiedSpaces = planJustifiedLineSpaces(
    lineEdgeRuns,
    alignment === "justify",
  );
  const runsForLine = justifiedSpaces.runs;
  const isCollapsedLineEdgeSpaceRun = (run: TextRun | FieldRun): boolean =>
    collapsedLeadingSpaceRuns.has(run) || collapsedTrailingSpaceRuns.has(run);
  const hasCollapsedLineEdgeSpaceRuns =
    collapsedLeadingSpaceRuns.size > 0 || collapsedTrailingSpaceRuns.size > 0;
  const trailingAutomaticSpacing = new Map(
    runsForLine.map((run, index) => [
      run,
      automaticRunGap(run, runsForLine.at(index + 1)),
    ]),
  );
  const trailingAutomaticSpacingOf = (run: TextRun): number =>
    trailingAutomaticSpacing.get(run) ??
    panic("Missing automatic spacing for a run on this line.");
  const collapsedSpaceMeasureText = hasCollapsedLineEdgeSpaceRuns
    ? createTextMeasurer(doc)
    : undefined;
  // A face change between two adjacent runs stops shaping, which breaks a
  // cursive word apart mid-word. Planned over the run array (not the painted
  // DOM) so the joiners are appended through the same path as every other run.
  // Non-text runs stay in the array so they still break adjacency (an image
  // between two words means those words were never connected), but they carry
  // no run styles, so the probe skips them.
  const applyJoinerRunStyles = (element: HTMLElement, run: Run): void => {
    if (isTextRun(run) || isTabRun(run)) {
      applyRunStyles(element, run);
    }
  };
  const cursiveJoinerPlan = planCursiveJoiners({
    runs: runsForLine,
    textOf: (run) => (isTextRun(run) ? toPaintedText(run.text) : undefined),
    applyRunStyles: applyJoinerRunStyles,
    doc,
  });
  const withJoiners = (runEl: HTMLElement, run: Run): HTMLElement[] => {
    // A flex line makes every child its own formatting context, and shaping
    // never crosses a flex item, so a joiner in its own item joins nothing and
    // would only add an inert node. Cursive words already break apart on these
    // lines; repairing that needs the runs kept inside one inline item, which
    // is a change to the tab layout rather than to joining.
    if (lineEl.style.display === "flex") {
      return [runEl];
    }
    return withCursiveJoiners(
      runEl,
      run,
      cursiveJoinerPlan,
      applyJoinerRunStyles,
      doc,
    );
  };
  // The per-space contraction the line's justification plans (negative
  // stretches), and the share of it the run being painted takes: only runs
  // `takesJustifiedSlack` admits, so on a tab line only the text after the
  // last tab.
  const lineFont = lineHeightFont(runsForLine, block, line);
  const blanksOffBaseline: OffBaselineBlank[] = [];
  let lineSpaceContractionPx: number | undefined;
  let lastTabStop: TabWidthResult["alignment"] | undefined;
  let visualSpaceContractionPx: number | undefined;
  const takeSpaceContractionAt = (index: number): void => {
    visualSpaceContractionPx = takesJustifiedSlack(
      justifiedSpaces,
      index,
      lastTabStop,
    )
      ? lineSpaceContractionPx
      : undefined;
  };
  const renderLineTab = (
    tab: Omit<RenderTabRunOptions, "doc">,
  ): HTMLElement => {
    const { run } = tab;
    const tabEl = renderTabRun({ ...tab, doc });
    if (blankMovesBaseline(run, lineFont)) {
      // In the line's height a larger face's box would end above the text.
      tabEl.style.lineHeight = "normal";
      blanksOffBaseline.push({
        element: tabEl,
        raisedPx: run.positionPx ?? 0,
      });
    }
    return tabEl;
  };
  /** Keep a line-edge run addressable and give it no width. */
  const collapseLineEdgeSpaces = (
    element: HTMLElement,
    run: TextRun | FieldRun,
  ): void => {
    if (collapsedLeadingSpaceRuns.has(run)) {
      element.dataset["collapsedLeadingSpaces"] = "true";
    }
    if (collapsedTrailingSpaceRuns.has(run)) {
      element.dataset["collapsedTrailingSpaces"] = "true";
    }
    const spaceAdvance =
      (collapsedSpaceMeasureText?.(
        " ",
        run.fontSize || 11,
        run.fontFamily || DEFAULT_FONT_FAMILY,
        runMeasureStyle(run),
      ) ?? 0) * getHorizontalScaleFactor(run.horizontalScale);
    element.dataset["collapsedSpaceAdvance"] = String(spaceAdvance);
    element.style.fontSize = "0";
    element.style.letterSpacing = "0";
    element.style.wordSpacing = "0";
  };
  const renderLineFieldRun = (
    run: FieldRun,
    context: RenderContext,
  ): HTMLElement => {
    const isCollapsedEdge = isCollapsedLineEdgeSpaceRun(run);
    const runEl = renderFieldRun(run, doc, {
      context,
      isCollapsedEdge,
      ...(visualSpaceContractionPx !== undefined
        ? { visualSpaceContractionPx }
        : {}),
    });
    if (isCollapsedEdge) collapseLineEdgeSpaces(runEl, run);
    const from = lineFields.get(run)?.from ?? 0;
    if (from > 0 || shownFieldPiece(run, lineFields) !== undefined) {
      runEl.dataset["decorationTextOffset"] = String(from);
    }
    return runEl;
  };
  const renderLineTextRun = (run: TextRun): HTMLElement => {
    const isCollapsedEdge = isCollapsedLineEdgeSpaceRun(run);
    const hyperlinkDirection =
      run.hyperlink &&
      options?.leftToRightDisplayedUrlHyperlinks?.has(run.hyperlink)
        ? LEFT_TO_RIGHT_DIRECTION
        : undefined;
    const runEl = renderTextRun(
      isCollapsedEdge ? stripCollapsedLineEdgeFormatting(run) : run,
      doc,
      {
        trailingAutomaticSpacingPx: trailingAutomaticSpacingOf(run),
        ...(hyperlinkDirection !== undefined ? { hyperlinkDirection } : {}),
        ...(visualSpaceContractionPx !== undefined
          ? { visualSpaceContractionPx }
          : {}),
      },
    );
    if (isCollapsedEdge) {
      collapseLineEdgeSpaces(runEl, run);
    } else if (blankMovesBaseline(run, lineFont)) {
      blanksOffBaseline.push({
        element: runEl,
        raisedPx: run.positionPx ?? 0,
      });
    }
    return runEl;
  };
  // OOXML `<m:oMathPara>` (display math) defaults to `jc="centerGroup"` —
  // Word renders display math centred on its own paragraph. When the line
  // holds a single block math run, centre it horizontally so the equation
  // sits in the middle of the column instead of hugging the left margin.
  const nonBreakRuns = runsForLine.filter((r) => !isLineBreakRun(r));
  const onlyRun = nonBreakRuns.length === 1 ? nonBreakRuns[0] : undefined;
  if (
    onlyRun &&
    isMathRun(onlyRun) &&
    onlyRun.display === "block" &&
    // Only an EXPLICIT right alignment suppresses display-math centering; a
    // right default synthesized from RTL base direction must not (the equation
    // still centres in an RTL paragraph). (#723)
    (options?.explicitAlignment ??
      resolvePhysicalParagraphInlineLayout(block).explicitAlignment) !== "right"
  ) {
    lineEl.style.textAlign = "center";
  }
  if (onlyRun && isImageRun(onlyRun)) {
    lineEl.style.display = "flex";
    // When the image defines the ascent, the descent belongs below it.
    const footprint =
      inlineImageBoundingBox(onlyRun).height +
      (onlyRun.distTop ?? 0) +
      (onlyRun.distBottom ?? 0);
    lineEl.style.alignItems =
      line.descent > 0 && line.ascent === footprint ? "flex-start" : "center";
    // Flex defaults to flex-start regardless of the parent's text-align, so
    // an image-only line in a centred / right-aligned paragraph would
    // left-align after the flex switch. An ANCHORED image is positioned by its
    // own `wp:positionH` (defaulting to left like Word); an inline image
    // follows the paragraph alignment. Mirror the resolved alignment onto
    // justify-content so logo-only header lines stay placed like Word
    // (eigenpal/docx-editor#787).
    const imageAlign = alignment;
    if (imageAlign === "center") {
      lineEl.style.justifyContent = "center";
    } else if (imageAlign === "right") {
      lineEl.style.justifyContent = "flex-end";
    }
  } else if (runsForLine.some((r) => isImageRun(r) && !isFloatingImageRun(r))) {
    // Inline image flowing alongside text/tabs (logo + label header). Word
    // seats an inline image as a tall glyph on the text baseline, so
    // baseline-align the row — the image bottom then lands on the text
    // baseline. The line height was measured to match (imageH + text
    // descent). Stays paired with the measurer's `fromRun !== toRun` branch.
    //
    // Gated to NON-floating images: floating images render in a page-level
    // (or cell-level) layer and `continue` in the main loop, so a line that
    // only contains floating images shouldn't be flex-promoted — that would
    // change alignment / indent / line-height semantics for normal text
    // wrapping around a floating object.
    lineEl.style.display = "flex";
    lineEl.style.alignItems = "baseline";
    // Flex defaults to flex-start regardless of the parent's text-align, so
    // a centred / right-aligned paragraph would left-align after the flex
    // switch. Mirror the paragraph alignment onto justify-content so
    // image+text header lines stay centred / right-aligned like Word.
    if (alignment === "center") {
      lineEl.style.justifyContent = "center";
    } else if (alignment === "right") {
      lineEl.style.justifyContent = "flex-end";
    }
    // Flex blockifies the run spans, so they'd otherwise inherit the line's
    // image-inflated line-height as their own box height — fattening each
    // text run to the full band and breaking baseline alignment. Reset to
    // the font's natural line box; the line div keeps its explicit `height`.
    lineEl.style.lineHeight = "normal";
  }

  // Handle empty lines
  if (runsForLine.length === 0) {
    const emptySpan = doc.createElement("span");
    emptySpan.className = `${PARAGRAPH_CLASS_NAMES.run} layout-empty-run`;
    // A paragraph that ends with a hard break has a trailing blank row whose
    // sliced runs are empty (measurement starts it past the last run), so it
    // lands here rather than in the line-break marker path below. Resolve it to
    // the position *after* that break (the break's `pmEnd`, since a break spans
    // `[pmStart, pmEnd)`), not the paragraph start, so a click or caret on the
    // blank line lands after the break rather than back on the previous line.
    // (eigenpal/docx-editor#752.)
    const trailingRun = block.runs.at(-1);
    const trailingBreakEnd =
      line.fromRun > block.runs.length - 1 &&
      trailingRun !== undefined &&
      isLineBreakRun(trailingRun)
        ? trailingRun.pmEnd
        : undefined;
    const contentStart =
      trailingBreakEnd ??
      (block.pmStart === undefined ? undefined : block.pmStart + 1);
    // For a trailing break, collapse the span to the after-break position. Its
    // `&nbsp;` is matched by the generic `span[data-pm-start][data-pm-end]`
    // resolver (which runs before the empty-run fallback), so a wide range would
    // let a right-half click resolve to the paragraph end instead of after the
    // break — disagreeing with vertical navigation. (eigenpal/docx-editor#752.)
    const contentEnd =
      trailingBreakEnd !== undefined
        ? contentStart
        : (block.pmEnd ?? contentStart);
    applyPmPositions(emptySpan, contentStart, contentEnd);
    emptySpan.innerHTML = "&nbsp;";
    lineEl.append(emptySpan);
    return lineEl;
  }

  const hasTabRuns = runsForLine.some(isTabRun);

  // Calculate justify spacing if needed
  const isJustify = alignment === "justify";

  if (isJustify && options) {
    const firstLineIndentPx = options.isFirstLine
      ? (options.firstLineIndentPx ?? 0)
      : 0;
    const firstLinePositiveIndentPx = Math.max(0, firstLineIndentPx);
    const firstLineHangingPx = Math.max(0, -firstLineIndentPx);
    const hasVisibleListMarker =
      options.isFirstLine &&
      block.attrs?.listMarker != null &&
      !block.attrs.listMarkerHidden;
    // A list marker consumes the hanging slot inline. When the marker starts
    // before the content edge, its negative margin cancels the part of that
    // slot outside the paragraph; only the portion between the content edge
    // and the body start can expand the line box. Letting the full hanging
    // value expand a zero-left list pushed justified text past the right
    // margin by exactly one hanging slot.
    const firstLineHangingExpansionPx = hasVisibleListMarker
      ? Math.min(firstLineHangingPx, Math.max(0, options.leftIndentPx ?? 0))
      : firstLineHangingPx;
    // Keep the explicit word-spacing budget identical to the measurer's
    // first-line width. The line box itself stays at the full paragraph
    // width because CSS text-indent consumes the positive first-line region.
    // Counting that region again here lets tab-bearing justified lines
    // distribute it as extra word spacing, shifting their right edge past
    // the paragraph margin by exactly the first-line indent.
    //
    // A visible list marker sits inline in the line box, so the room left
    // for the measured runs is the first-line width minus the marker's
    // footprint (`getParagraphLineGeometry`'s `baseFirstLineWidth`). Without
    // that, a first line admitted by shrinking its spaces past a hanging
    // marker read as underfull and was painted at natural width past the
    // right margin.
    const justifyCapacityPx = hasVisibleListMarker
      ? options.availableWidth -
        firstLinePositiveIndentPx +
        firstLineHangingPx -
        getListMarkerInlineWidth(block)
      : options.availableWidth -
        firstLinePositiveIndentPx +
        firstLineHangingExpansionPx;
    const hangingOverflowPx = hangingPunctuationOverflow(
      line,
      justifyCapacityPx,
    );
    const overfullPx = line.width - justifyCapacityPx - hangingOverflowPx;
    const shrinkableSpaces = countShrinkableSpaces(
      runsForLine
        .slice(justifiedSpaces.stretchStartIndex)
        .filter(
          (run) =>
            !(isTextRun(run) || isFieldRun(run)) ||
            !isCollapsedLineEdgeSpaceRun(run),
        ),
      options.context,
    );
    // Underfull final lines remain ragged unless the paragraph stretches its
    // final line. A measured final-line paint plan contracts ordinary spaces
    // only; any separately admitted hanging glyph remains outside the content
    // edge.
    const shouldJustify = !options.isLastLine || options.finalLineStretches;
    const finalContractionPx =
      line.justificationPaint?.type === "space-contraction"
        ? line.justificationPaint.contractionPx
        : undefined;
    const shouldCompressFinalLine =
      options.isLastLine &&
      finalContractionPx !== undefined &&
      finalContractionPx > RIGHT_EDGE_EPSILON_PX &&
      overfullPx > RIGHT_EDGE_EPSILON_PX &&
      shrinkableSpaces > 0;

    if (shouldJustify || shouldCompressFinalLine) {
      const contractionPx = shouldCompressFinalLine
        ? finalContractionPx
        : overfullPx;
      if (contractionPx > RIGHT_EDGE_EPSILON_PX && shrinkableSpaces > 0) {
        lineEl.style.textAlign = "left";
        lineEl.style.textAlignLast = "auto";
        lineSpaceContractionPx = contractionPx / shrinkableSpaces;
        // Keep non-text hosts (MathML, images, tabs) neutral. Text and field
        // segments opt into this contraction only where they contain counted
        // ASCII spaces.
        lineEl.style.wordSpacing = "0";
      } else if (hasTabRuns) {
        // CSS justification would stretch every space, the ones before the
        // tab included, and does not expand preserved spaces reliably beside
        // an inline tab span. The layout engine has already fixed the line
        // break, so distribute the remaining width explicitly over the spaces
        // the plan admits; this is paint-only and cannot change pagination.
        lineEl.style.textAlign = "left";
        lineEl.style.textAlignLast = "auto";
        lineEl.style.wordSpacing = "0";
        if (shrinkableSpaces > 0 && -overfullPx > RIGHT_EDGE_EPSILON_PX) {
          lineSpaceContractionPx = overfullPx / shrinkableSpaces;
        }
      } else {
        // Use CSS text-align: justify with text-align-last: justify
        // This forces the browser to justify even single-line blocks
        lineEl.style.textAlign = "justify";
        lineEl.style.textAlignLast = "justify";
      }
      // Set explicit width so browser knows how wide to justify/compress to.
      const listFirstLineOffset = hasVisibleListMarker
        ? Math.max(firstLineIndentPx, -firstLineHangingExpansionPx)
        : 0;
      lineEl.style.width = `${options.availableWidth - listFirstLineOffset + hangingOverflowPx}px`;
    }
  }

  // Use white-space: pre to prevent internal wrapping AND preserve consecutive spaces.
  // All line breaking is done during measurement. 'pre' ensures multiple spaces
  // are rendered visually (unlike 'nowrap' which collapses them).
  lineEl.style.whiteSpace = "pre";

  lineEl.style.overflow = block.attrs?.suppressEmptyParagraphHeight
    ? "hidden"
    : "visible";

  // Per-line floating margins (leftOffset/rightOffset) are now applied by
  // renderParagraphFragment via MeasuredLine offsets from re-measurement.

  // Build tab context if we have tab runs.
  let tabContext: TabContext | undefined;

  const hasScaledTextRun = runsForLine.some(
    (run) =>
      (isTextRun(run) || isFieldRun(run) || isMathRun(run)) &&
      getHorizontalScaleFactor(run.horizontalScale) !== 1,
  );
  const measureText =
    collapsedSpaceMeasureText ??
    (hasTabRuns || hasScaledTextRun ? createTextMeasurer(doc) : undefined);

  if (hasTabRuns) {
    // Convert tab stops from layout engine format to tab calculator format
    const explicitStops = options?.tabStops?.map(convertTabStopToCalc);

    // Convert left indent from pixels to twips for tab calculation
    // The leftIndent serves two purposes in the tab calculator:
    // 1. For hanging indent paragraphs, it adds an implicit tab stop at the left margin
    // 2. Default tab stops are generated at regular intervals from the left margin
    const tabLeftIndentPx =
      options?.tabLeftIndentPx ?? options?.leftIndentPx ?? 0;
    const leftIndentTwips = Math.round(tabLeftIndentPx * 15);

    tabContext = {
      ...(explicitStops !== undefined ? { explicitStops } : {}),
      ...(block.attrs?.defaultTabStopTwips !== undefined
        ? { defaultTabInterval: block.attrs.defaultTabStopTwips }
        : {}),
      leftIndent: leftIndentTwips,
    };
  }

  // Track current X position for tab calculations
  // Tab stops are measured from the content area left edge (page text area)
  // We need to track where on that coordinate system our text is
  let currentX: number;
  const leftIndentPx = options?.leftIndentPx ?? 0;
  const tabLeftIndentPx = options?.tabLeftIndentPx ?? leftIndentPx;
  const floatingLeftOffsetPx = options?.floatingMargins?.leftMargin ?? 0;

  if (options?.isFirstLine) {
    // First line position depends on first-line indent or hanging indent:
    // - With hanging indent (firstLineIndentPx < 0): starts at leftIndent + firstLineIndent
    // - With first-line indent (firstLineIndentPx > 0): starts at leftIndent + firstLineIndent
    // - No indent: starts at leftIndent
    // Add the list marker's painted footprint so the body cursor aligns with
    // where text actually starts after the marker (matches the measurer; see
    // measureParagraph.ts contentX comment).
    const firstLineIndentPx = options.firstLineIndentPx ?? 0;
    const markerInlineWidth = getListMarkerInlineWidth(block);
    currentX =
      tabLeftIndentPx +
      firstLineIndentPx +
      markerInlineWidth +
      floatingLeftOffsetPx;
  } else {
    // Non-first lines start at the left indent position
    currentX = tabLeftIndentPx + floatingLeftOffsetPx;
  }
  const imageFlowStartX = currentX;
  const imageLeftAtCurrentX = (): number =>
    options?.inlineImageLineStartX === undefined
      ? (options?.imageOriginX ?? 0) + currentX
      : options.inlineImageLineStartX + currentX - imageFlowStartX;
  const fixedLineHeight = block.attrs?.spacing?.lineRule === "exact";
  const onlyImage = onlyRun !== undefined && isImageRun(onlyRun);
  const renderLineImage = (run: ImageRun): HTMLElement => {
    const element = renderImageRun({
      run,
      doc,
      ...(options?.context === undefined ? {} : { context: options.context }),
      sizing: inlinePictureSizingForParagraph(block, options?.context),
      imageLeft: imageLeftAtCurrentX(),
    });
    const offset = run.baselineOffsetPx;
    if (!offset) return element;

    if (onlyImage) {
      lineEl.style.alignItems = "flex-start";
      const top =
        measuredLineBaseline(line) -
        inlineImageBoundingBox(run).height -
        offset;
      element.style.position = "relative";
      element.style.top = `${top - (run.distTop ?? 0)}px`;
    } else if (fixedLineHeight) {
      element.style.position = "relative";
      element.style.top = `${-offset}px`;
    } else {
      // A mixed line is a flex row with a shared baseline. Redistributing
      // its margins raises or lowers the picture relative to that baseline.
      const { marginTop, marginBottom } = element.style;
      element.style.marginTop = `${(Number.parseFloat(marginTop) || 0) + offset}px`;
      element.style.marginBottom = `${(Number.parseFloat(marginBottom) || 0) - offset}px`;
    }
    return element;
  };

  // Render each run
  for (let i = 0; i < runsForLine.length; i++) {
    const run = runsForLine[i]!; // SAFETY: i < runsForLine.length
    takeSpaceContractionAt(i);

    if (isTabRun(run) && tabContext && measureText) {
      // Per-run measurement (not a single-font pass over the joined string)
      // keeps the tab width accurate when trailing runs differ in font/size.
      const followingWidth = measureFollowingContentWidth(
        runsForLine,
        i,
        measureText,
        options?.context,
      );
      const followingText = getTextAfterTab(runsForLine, i, options?.context);
      const decimalIndex = followingText.indexOf(".");
      // Measure the decimal prefix run-by-run so each part uses its own
      // font/size/style. A single-font pass over the joined prefix drifts on
      // sized/bold/italic runs (eigenpal #576) and, after the EA split, on
      // mixed CJK+Latin prefixes (eigenpal/docx-editor follow-up).
      // Text without a decimal separator states no prefix: a decimal stop
      // aligns its end instead.
      const tabResult = calculateTabWidth(currentX, tabContext, {
        followingWidth,
        ...(decimalIndex === -1
          ? {}
          : {
              decimalPrefixWidth: measureDecimalPrefixWidth(
                runsForLine,
                i,
                decimalIndex,
                measureText,
                options?.context,
              ),
            }),
      });
      if (i === justifiedSpaces.lastTabIndex) {
        lastTabStop = tabResult.alignment;
      }

      // Right-tab anchor (TOC pattern): when an end-aligned tab's stop is at
      // (or past) the line's right edge AND no later tab follows on this
      // line, promote the line to flex and let flex layout pin the trailing
      // content flush right. This sidesteps canvas-vs-DOM measurement drift
      // that otherwise leaves the page number a pixel short of the margin.
      const lineRightEdgeX = options?.lineRightEdgePx;
      const followingWidthForCheck = followingWidth;
      let hasFollowingTab = false;
      for (let j = i + 1; j < runsForLine.length; j++) {
        // SAFETY: j < runsForLine.length
        const next = runsForLine[j]!;
        if (isLineBreakRun(next)) {
          break;
        }
        if (isTabRun(next)) {
          hasFollowingTab = true;
          break;
        }
      }
      const authoredEndpoint =
        currentX + tabResult.width + followingWidthForCheck;
      const activeContentRightEdge =
        options?.contentWidthPx === undefined
          ? undefined
          : options.contentWidthPx -
            (options.floatingMargins?.rightMargin ?? 0);
      const preservesAuthoredEndStop =
        activeContentRightEdge !== undefined &&
        tabResult.alignment === "end" &&
        (options?.context?.section === "header" ||
          options?.context?.section === "footer" ||
          authoredEndpoint <= activeContentRightEdge + RIGHT_EDGE_EPSILON_PX);
      const preservesAuthoredEndStopPastIndent =
        lineRightEdgeX !== undefined &&
        preservesAuthoredEndStop &&
        authoredEndpoint > lineRightEdgeX + RIGHT_EDGE_EPSILON_PX;
      const useRightAnchor =
        lineRightEdgeX !== undefined &&
        options?.isRtl !== true &&
        tabResult.alignment === "end" &&
        !hasFollowingTab &&
        !preservesAuthoredEndStopPastIndent &&
        authoredEndpoint >= lineRightEdgeX - RIGHT_EDGE_EPSILON_PX;

      if (useRightAnchor) {
        // Promote to flex row. text-indent applies per flex item (not to the
        // group), so a hanging-indent paragraph would pull every text item
        // left including the page number — we re-apply the first-line
        // indent as margin-left on the first flex child after the tab is
        // appended (see below).
        lineEl.style.display = "flex";
        lineEl.style.alignItems = "baseline";
        // `pre` matches the non-flex path on the same renderLine: it both
        // preserves consecutive spaces (TOC titles can carry XML-preserved
        // multi-spaces) and disallows mid-line wrap, which is the property
        // the flex anchor needs. `nowrap` would prevent wrap but collapse
        // consecutive spaces, silently changing rendered content.
        lineEl.style.whiteSpace = "pre";
        lineEl.style.textIndent = "0";
        // Centered / right-aligned paragraphs need explicit justify-content:
        // flex defaults to flex-start regardless of the parent's text-align,
        // so without this the page number is still flush right (the anchor's
        // whole point) but the title — and any other trailing content — would
        // ignore the paragraph's alignment.
        if (alignment === "center") {
          lineEl.style.justifyContent = "center";
        } else if (alignment === "right") {
          lineEl.style.justifyContent = "flex-end";
        }
        lineEl.dataset["flexLine"] = "true";

        // The tab flex-grows to fill the remaining line space; the leader
        // inside is absolutely positioned and clips to the tab's box.
        const tabEl = renderLineTab({
          run,
          width: "flex",
          leaderText: tabLeaderText({
            leader: tabResult.leader,
            run,
            // The browser gives the tab what the text after it leaves, so
            // that text's measured width does not shorten the leader.
            spanPx: lineRightEdgeX - currentX,
            measureText,
          }),
        });
        lineEl.append(tabEl);

        // Re-apply the first-line indent on the first child now that we know
        // what it is (the tab itself when no prior
        // runs rendered, or the earlier text/image otherwise). Done AFTER
        // append so we don't no-op on tab-first lines (firstElementChild
        // would be null pre-append). Both negative (hanging) and positive
        // (firstLine) offsets are honoured.
        const firstFlexChild = lineEl.firstElementChild ?? undefined;
        if (
          options?.isFirstLine &&
          options.firstLineIndentPx !== undefined &&
          options.firstLineIndentPx !== 0 &&
          isStyleableHTMLElement(firstFlexChild)
        ) {
          firstFlexChild.style.marginLeft = `${options.firstLineIndentPx}px`;
        }

        // Render the remaining runs into the line at their natural width.
        // Flex layout puts them flush against the line's right edge.
        for (let j = i + 1; j < runsForLine.length; j++) {
          // SAFETY: j < runsForLine.length
          const next = runsForLine[j]!;
          if (isTabRun(next) || isLineBreakRun(next)) {
            break;
          }
          takeSpaceContractionAt(j);
          if (isTextRun(next)) {
            lineEl.append(...withJoiners(renderLineTextRun(next), next));
          } else if (isFieldRun(next) && options?.context) {
            lineEl.append(renderLineFieldRun(next, options.context));
          } else if (isImageRun(next)) {
            // Floating images render in dedicated layers — skip here so we
            // don't double-render. Inline images render via getInlineImageRunKey
            // bookkeeping so the orchestrator doesn't repaint them.
            if (isFloatingImageRun(next)) {
              continue;
            }
            const imageKey = getInlineImageRunKey(next);
            if (!options?.renderedInlineImageKeys?.has(imageKey)) {
              options?.renderedInlineImageKeys?.add(imageKey);
              lineEl.append(renderLineImage(next));
            }
          } else {
            lineEl.append(
              renderRun({
                run: next,
                doc,
                ...(options?.context === undefined
                  ? {}
                  : { context: options.context }),
                sizing: inlinePictureSizingForParagraph(
                  block,
                  options?.context,
                ),
                imageLeft: imageLeftAtCurrentX(),
              }),
            );
          }
        }

        break;
      }

      // Fallback path: not a right-anchored tab. Clamp the tab width so it
      // doesn't overshoot the line's right edge when the stop sits just past
      // the content area (Word TOC styles author stops a hair beyond the
      // margin); without this, the painted tab spills into the right margin.
      let tabWidth = tabResult.width;
      const landsOnLeftIndent =
        tabResult.alignment === "start" &&
        tabLeftIndentPx > 0 &&
        Math.abs(currentX + tabWidth - tabLeftIndentPx) <=
          RIGHT_EDGE_EPSILON_PX;
      // Mirrors the measurer: any explicit stop past the right indent is
      // honoured while its content ends inside the active content frame. The
      // measurer sizes that content across line wraps, so content that
      // continues onto the next line never qualifies.
      const followingContentEndsOnLine =
        options?.isLastLine === true ||
        runsForLine
          .slice(i + 1)
          .some((next) => isTabRun(next) || isLineBreakRun(next));
      const preservesAuthoredStop =
        preservesAuthoredEndStop ||
        (activeContentRightEdge !== undefined &&
          tabResult.explicit === true &&
          followingContentEndsOnLine &&
          authoredEndpoint <= activeContentRightEdge + RIGHT_EDGE_EPSILON_PX);
      if (
        !preservesAuthoredStop &&
        !landsOnLeftIndent &&
        i > 0 &&
        i === runsForLine.length - 1 &&
        options?.isLastLine !== true &&
        lineRightEdgeX !== undefined &&
        defaultTabStopPastLineEnd(
          tabResult,
          currentX + tabWidth,
          lineRightEdgeX,
        )
      ) {
        tabWidth = 0;
      } else if (
        !preservesAuthoredStop &&
        !landsOnLeftIndent &&
        lineRightEdgeX !== undefined &&
        canClampTabToRightEdge(
          tabResult.alignment,
          i > 0,
          runsForLine.slice(0, i).some(isTabRun),
          options?.isLastLine === true,
        ) &&
        currentX + tabWidth + followingWidthForCheck > lineRightEdgeX
      ) {
        tabWidth = Math.max(
          1,
          lineRightEdgeX - currentX - followingWidthForCheck,
        );
      }

      const tabEl = renderLineTab({
        run,
        width: tabWidth,
        leaderText: tabLeaderText({
          leader: tabResult.leader,
          run,
          spanPx: tabWidth,
          measureText,
        }),
      });
      lineEl.append(tabEl);

      // Update X position
      currentX += tabWidth;
    } else if (isTextRun(run)) {
      const runEl = renderLineTextRun(run);

      lineEl.append(...withJoiners(runEl, run));

      // Measure text width for accurate tab position tracking
      if (isCollapsedLineEdgeSpaceRun(run)) {
        continue;
      }
      if (!measureText) {
        continue;
      }
      const fontSize = run.fontSize || 11;
      const fontFamily = run.fontFamily || DEFAULT_FONT_FAMILY;
      const measuredWidth = measureText(
        run.allCaps ? run.text.toLocaleUpperCase() : run.text,
        fontSize,
        fontFamily,
        runMeasureStyle(run),
      );
      const runContractionPx = runVisualSpaceContraction({
        text: run.text,
        ...(run.horizontalScale !== undefined
          ? { horizontalScale: run.horizontalScale }
          : {}),
        ...(visualSpaceContractionPx !== undefined
          ? { visualSpaceContractionPx }
          : {}),
      });
      currentX += reserveScaledAdvance({
        element: runEl,
        unscaledWidth: measuredWidth,
        ...(run.horizontalScale !== undefined
          ? { horizontalScale: run.horizontalScale }
          : {}),
        ...(runContractionPx === 0
          ? {}
          : { visualSpaceContractionPx: runContractionPx }),
      });
      currentX += trailingAutomaticSpacingOf(run);
    } else if (isImageRun(run)) {
      // Skip floating images - they're rendered separately at page level.
      // Exception: inside table cells, floating images must render in-flow
      // Floating images are rendered in dedicated floating layers (page-level
      // or cell-level), not inline. Skip them here to avoid double rendering.
      if (isFloatingImageRun(run)) {
        continue;
      }
      const imageKey = getInlineImageRunKey(run);
      if (options?.renderedInlineImageKeys?.has(imageKey)) {
        continue;
      }
      options?.renderedInlineImageKeys?.add(imageKey);
      // Inline or block image - render in the text flow
      lineEl.append(renderLineImage(run));
      // Block images don't contribute to horizontal position. Rotated inline
      // images advance by their axis-aligned bbox width — the wrapper span
      // the painter emits has that width, so currentX must agree to keep
      // following tab/text positions in sync.
      if (run.displayMode !== "block" && run.wrapType !== "topAndBottom") {
        currentX += inlineImageBoundingBox(run).width;
      }
    } else if (isLineBreakRun(run)) {
      const runEl = renderLineBreakRun(run, doc);
      lineEl.append(runEl);
    } else if (isFieldRun(run) && options?.context) {
      // Render field run with context for PAGE/NUMPAGES substitution
      const runEl = renderLineFieldRun(run, options.context);
      lineEl.append(runEl);
      if (isCollapsedLineEdgeSpaceRun(run) || !measureText) {
        continue;
      }
      // Estimate field text width for tab calculations (same value the field
      // painted, so tab math matches).
      const fieldText = resolveFieldText(run, options.context);
      const fontSize = run.fontSize || 11;
      const fontFamily = run.fontFamily || DEFAULT_FONT_FAMILY;
      const measuredWidth =
        run.resultShape === "checkbox"
          ? checkboxSide(runToFontStyle(run))
          : measureText(
              run.allCaps ? fieldText.toLocaleUpperCase() : fieldText,
              fontSize,
              fontFamily,
              runMeasureStyle(run),
            );
      const runContractionPx = runVisualSpaceContraction({
        text: fieldText,
        ...(run.horizontalScale !== undefined
          ? { horizontalScale: run.horizontalScale }
          : {}),
        ...(visualSpaceContractionPx !== undefined
          ? { visualSpaceContractionPx }
          : {}),
      });
      currentX += reserveScaledAdvance({
        element: runEl,
        unscaledWidth: measuredWidth,
        ...(run.horizontalScale !== undefined
          ? { horizontalScale: run.horizontalScale }
          : {}),
        ...(runContractionPx === 0
          ? {}
          : { visualSpaceContractionPx: runContractionPx }),
      });
    } else if (isMathRun(run)) {
      const runEl = renderMathRun(run, doc);
      lineEl.append(runEl);
      if (!measureText) {
        continue;
      }
      currentX += reserveScaledAdvance({
        element: runEl,
        unscaledWidth: mathMetricsForPaint(run, measureText).naturalWidth,
        ...(run.horizontalScale !== undefined
          ? { horizontalScale: run.horizontalScale }
          : {}),
      });
    } else {
      // Fallback for unknown run types
      const runEl = renderRun({
        run,
        doc,
        ...(options?.context === undefined ? {} : { context: options.context }),
        sizing: inlinePictureSizingForParagraph(block, options?.context),
        imageLeft: imageLeftAtCurrentX(),
      });
      lineEl.append(runEl);
    }
  }

  if (blanksOffBaseline.length > 0 && runsForLine.every(isBlankRun)) {
    lineEl.prepend(renderBaselineStrut(blankLineFont(block, line).run, doc));
  }
  const lineLayout = lineEl.style.display === "flex" ? "flex" : "inline";
  for (const blank of blanksOffBaseline) {
    keepOffBaseline(blank, lineLayout);
  }

  if (line.discretionaryHyphen) {
    const sourceRun = block.runs[line.discretionaryHyphen.runIndex];
    if (sourceRun && (isTextRun(sourceRun) || isFieldRun(sourceRun))) {
      const hyphenRun: TextRun = { ...sourceRun, kind: "text", text: "-" };
      Reflect.deleteProperty(hyphenRun, "pmStart");
      Reflect.deleteProperty(hyphenRun, "pmEnd");
      const hyphenEl = renderTextRun(hyphenRun, doc);
      hyphenEl.dataset["discretionaryHyphen"] = "true";
      lineEl.append(hyphenEl);
    }
  }

  // A line whose in-flow runs are all line breaks (a blank row from consecutive
  // `<w:br/>`) renders as just a `<br>`, whose PM position the click/caret/
  // visual-line resolvers don't read — they query `span[data-pm-start]`. With no
  // positioned span on the row those resolvers fall back to the paragraph start,
  // collapsing clicks, the caret, and arrow navigation onto the first line. Emit
  // a zero-width positioned marker carrying the break's position so the existing
  // resolvers can locate the row. (eigenpal/docx-editor#752; derived from the
  // runs instead of a `querySelector` so the painter stays testable with a
  // minimal fake Document.) Prepended ahead of the `<br>`: the break pushes any
  // following node onto the next visual line, so a marker after it would carry
  // the wrong Y and the caret would land a row too low.
  //
  // Floating image runs stay in the line's run range but the painter renders
  // them in a separate layer (it `continue`s past them), so a break row that
  // also carries a floating image still paints as only a `<br>`. Exclude them
  // when deciding whether the row is blank, else the marker is suppressed.
  const inFlowRuns = runsForLine.filter(
    (run) => !(isImageRun(run) && isFloatingImageRun(run)),
  );
  const blankBreakRun =
    inFlowRuns.length > 0 && inFlowRuns.every(isLineBreakRun)
      ? inFlowRuns.find(isLineBreakRun)
      : undefined;
  if (blankBreakRun?.pmStart !== undefined) {
    const marker = doc.createElement("span");
    marker.className = PARAGRAPH_CLASS_NAMES.run;
    applyPmPositions(marker, blankBreakRun.pmStart, blankBreakRun.pmStart);
    marker.textContent = "\u200B";
    lineEl.prepend(marker);
  }

  if (
    line.characterFillBand &&
    runsForLine.some(
      (run) =>
        (isTextRun(run) || isFieldRun(run)) &&
        (run.highlight || run.shading) &&
        !run.commentIds?.length,
    )
  )
    scheduleCharacterFillBand(
      lineEl,
      // The line box follows the ink, but fills cover the logical advance.
      {
        topPx: line.characterFillBand.topPx - (line.baselineShiftPx ?? 0),
        heightPx: line.characterFillBand.heightPx,
      },
      PARAGRAPH_CLASS_NAMES.text,
    );

  return lineEl;
}

export const paragraphHasTrackedChanges = (block: ParagraphBlock): boolean =>
  block.reviewIndicator === "change-bar" ||
  block.attrs?.listMarkerRevision !== undefined ||
  block.attrs?.formattingRevision === true ||
  block.runs.some(
    (run) =>
      run.kind !== "lineBreak" &&
      (run.isInsertion === true || run.isDeletion === true),
  );

/**
 * Render a paragraph fragment
 *
 * @param fragment - The fragment to render
 * @param block - The paragraph block
 * @param measure - The paragraph measurement
 * @param context - Rendering context
 * @param options - Rendering options
 * @returns The fragment DOM element
 */
export function renderParagraphFragment(
  fragment: ParagraphFragment,
  block: ParagraphBlock,
  measure: ParagraphMeasure,
  context: RenderContext,
  options: RenderParagraphOptions = {},
): HTMLElement {
  const doc = options.document ?? document;
  const renderContext: RenderContext =
    getParagraphFrame(block) === undefined
      ? context
      : {
          ...context,
          inlinePictureSizing: "textColumnFit",
          inlinePictureViewport: {
            left: fragment.x,
            right: fragment.x + fragment.width,
          },
          inlinePictureOriginX: fragment.x,
        };

  const fragmentEl = doc.createElement("div");
  fragmentEl.className = PARAGRAPH_CLASS_NAMES.fragment;
  fragmentEl.style.position = "relative"; // For absolute positioning of floating images

  // Store block and fragment metadata
  fragmentEl.dataset["blockId"] = String(fragment.blockId);
  if (block.paraId) {
    fragmentEl.dataset["paraId"] = block.paraId;
  }
  fragmentEl.dataset["fromLine"] = String(fragment.fromLine);
  fragmentEl.dataset["toLine"] = String(fragment.toLine);

  // A review bar is a paragraph-level invariant: inline revision marks can be
  // split across runs and page fragments, but any fragment of a paragraph that
  // contains a tracked change has its bar. In a table the table paints it.
  if (paragraphHasTrackedChanges(block)) {
    fragmentEl.dataset["trackedChanges"] = "true";
    if (context.reviewBarX !== undefined) {
      appendReviewBar(fragmentEl, {
        doc,
        x: context.reviewBarX - fragment.x,
        band: "whole",
      });
    }
  }

  applyPmPositions(fragmentEl, fragment.pmStart, fragment.pmEnd);
  applySdtDataAttrs(fragmentEl, fragment.sdtGroups);

  if (fragment.continuesFromPrev) {
    fragmentEl.dataset["continuesFromPrev"] = "true";
  }
  if (fragment.continuesOnNext) {
    fragmentEl.dataset["continuesOnNext"] = "true";
  }

  // Text wrapping around floating images is handled at measurement time via
  // per-line leftOffset/rightOffset in MeasuredLine. Floating images themselves
  // skip inline rendering - they're rendered at page level.
  // NOTE: Floating images are rendered at page level in renderPage.ts for
  // cross-paragraph positioning. Inside table cells, they render in-flow
  // since page-level extraction doesn't reach into cell paragraphs.

  // Get the lines for this fragment
  const lines = measure.lines.slice(fragment.fromLine, fragment.toLine);
  const inlineLayout = resolvePhysicalParagraphInlineLayout(block);
  const { alignment, indentLeft, indentRight, isRtl } = inlineLayout;

  // Apply paragraph-level styles
  if (block.attrs?.styleId) {
    fragmentEl.dataset["styleId"] = block.attrs.styleId;
  }

  // Apply RTL direction. An explicit `w:bidi` flag wins: `true` ⇒ RTL, and an
  // explicit `w:val="0"` (parsed as `false`) ⇒ LTR even when the paragraph
  // carries `w:rtl` runs. Only when the flag is absent do we fall back to
  // first-strong base-direction detection: Word/UBA order the runs by the
  // paragraph's base direction, but the painter lays them out as independently
  // `dir`-marked spans (each an isolate), so without a base `dir` on the
  // fragment the runs stay in logical LTR order and reversed Hebrew/Arabic
  // reads backwards. eigenpal #723 (#719).
  if (isRtl) {
    fragmentEl.dir = "rtl";
  }

  // Apply text alignment at paragraph level
  // For justify: use text-align: left and apply word-spacing per line
  // For RTL paragraphs, default alignment is right
  // Justify is implemented via word-spacing on individual lines; the
  // fragment retains the paragraph's physical base-side alignment.
  let fragmentAlignment = alignment;
  if (alignment === "justify") {
    fragmentAlignment = isRtl ? "right" : "left";
  }
  fragmentEl.style.textAlign = fragmentAlignment;

  // Track indentation for line-level application
  // Indentation is applied per-line, not at fragment level
  const indent = block.attrs?.indent;

  // Note: Line spacing is applied per-line div (renderLine sets lineEl.style.height
  // and lineEl.style.lineHeight), not at fragment level. Fragment-level line-height
  // was removed to avoid conflicts with the explicit per-line pixel heights.

  // Apply borders
  const allBorders = block.attrs?.borders;
  if (allBorders) {
    // Ensure box-sizing is set for proper border calculations
    fragmentEl.style.boxSizing = "border-box";

    // `block.attrs.borders` reaches the painter already mapped to CSS by the
    // layout bridge, so there is nothing left to translate here. A second
    // OOXML→CSS switch used to live at this spot and had drifted: it rendered
    // `wave` as `wavy`, which is not a CSS `border-style` at all.
    const borderToCss = (border: BorderStyle) => borderStrokeToCss(border);

    // Paragraph border grouping (ECMA-376 §17.3.1.24):
    // Adjacent paragraphs with identical borders and matching horizontal box
    // edges in whole twips form a single group.
    const groupedWithPrev = options.prevParagraph
      ? paragraphsFormBorderGroup(options.prevParagraph.block, block)
      : bordersFormGroup(options.prevBorders, allBorders);
    const groupedWithNext = options.nextParagraph
      ? paragraphsFormBorderGroup(block, options.nextParagraph.block)
      : bordersFormGroup(allBorders, options.nextBorders);

    // Paragraph borders paint on an absolutely positioned overlay so they
    // follow the text extents and indents rather than stretching across the
    // full paragraph fragment width.
    const borders = fragmentBorderEdges(fragment, allBorders);
    const renderedTopBorder = groupedWithPrev ? borders.between : borders.top;
    const renderedBottomBorder = !groupedWithNext ? borders.bottom : undefined;

    const borderBox = doc.createElement("div");
    borderBox.className = "layout-paragraph-border";
    borderBox.style.position = "absolute";
    borderBox.style.pointerEvents = "none";
    borderBox.style.boxSizing = "border-box";
    // With box-sizing: border-box, the border paints inside the box, so each
    // side's outer edge must shift outward by both `space` (text↔border gap
    // in ECMA-376 §17.3.1.24) and the border width to keep the visible gap.
    const horizontalOutsets = resolveParagraphBorderHorizontalOutsets(
      borders,
      renderedTopBorder !== undefined || renderedBottomBorder !== undefined,
    );
    const boxEdges = resolveParagraphBoxEdges(block);
    const verticalOffsets = resolveParagraphBorderVerticalOffsets({
      block,
      borders,
      groupedWithPrev,
      groupedWithNext,
      ...(options.prevParagraph === undefined
        ? {}
        : { prevParagraph: options.prevParagraph }),
      ...(options.nextParagraph === undefined
        ? {}
        : { nextParagraph: options.nextParagraph }),
    });
    borderBox.style.left = `${boxEdges.leftPx - horizontalOutsets.left}px`;
    borderBox.style.right = `${boxEdges.rightPx - horizontalOutsets.right}px`;
    borderBox.style.top = `${verticalOffsets.topOffsetPx}px`;
    borderBox.style.bottom = `${-verticalOffsets.bottomExtendPx}px`;

    if (renderedTopBorder) {
      borderBox.style.borderTop = borderToCss(renderedTopBorder);
    }
    if (renderedBottomBorder) {
      borderBox.style.borderBottom = borderToCss(renderedBottomBorder);
    }
    if (borders.left) {
      borderBox.style.borderLeft = borderToCss(borders.left);
    }
    if (borders.right) {
      borderBox.style.borderRight = borderToCss(borders.right);
    }

    const hasBorder =
      renderedTopBorder ||
      renderedBottomBorder ||
      borders.left ||
      borders.right;
    if (hasBorder) {
      fragmentEl.style.position = "relative";
      fragmentEl.append(borderBox);
    }

    // Bar border — vertical decorative bar on the left side (ECMA-376 §17.3.1.4)
    // Rendered independently of the regular left border
    if (borders.bar) {
      const barEl = doc.createElement("div");
      barEl.style.position = "absolute";
      barEl.style.left = "-8px";
      barEl.style.top = "0";
      barEl.style.bottom = "0";
      barEl.style.borderLeft = borderToCss(borders.bar);
      fragmentEl.style.position = "relative";
      fragmentEl.append(barEl);
    }
  }

  // Apply shading (background color)
  if (block.attrs?.shading) {
    setAuthoredBackgroundColor(fragmentEl.style, block.attrs.shading);
    const automaticTextColor = getAutomaticTextColorForBackground(
      block.attrs.shading,
    );
    if (automaticTextColor) {
      setAuthoredTextColor(fragmentEl.style, automaticTextColor);
    }
    if (!options.leadingSpacingIncludedInFragment) {
      const shadingGapTopPx = resolveParagraphShadingGapTopPx({
        block,
        ...(options.prevParagraph === undefined
          ? {}
          : { prevParagraph: options.prevParagraph }),
      });
      if (shadingGapTopPx > 0) {
        const shadingGapEl = doc.createElement("div");
        shadingGapEl.className = "layout-paragraph-shading-gap";
        shadingGapEl.style.position = "absolute";
        shadingGapEl.style.pointerEvents = "none";
        shadingGapEl.style.left = "0";
        shadingGapEl.style.right = "0";
        shadingGapEl.style.top = `${-shadingGapTopPx}px`;
        shadingGapEl.style.height = `${shadingGapTopPx}px`;
        setAuthoredBackgroundColor(shadingGapEl.style, block.attrs.shading);
        fragmentEl.prepend(shadingGapEl);
      }
    }
  }

  // Calculate available width for justify
  // Subtract indentation since those are applied as CSS margins on the fragment
  const availableWidth = fragment.width - indentLeft - indentRight;

  const finalLineStretches = justifiedFinalLineStretches(block);

  // Total number of lines in the paragraph (not just this fragment)
  const totalLines = measure.lines.length;

  // Calculate first line indent for tab positioning
  // Hanging indent is stored as positive value but means negative offset for first line
  let firstLineIndentPx = 0;
  if (indent?.hanging && indent.hanging > 0) {
    firstLineIndentPx = -indent.hanging; // Negative because first line starts further left
  } else if (indent?.firstLine && indent.firstLine > 0) {
    firstLineIndentPx = indent.firstLine; // Positive because first line is indented right
  }

  // Render each line with per-line floating margin calculation
  let _cumulativeLineY = 0; // Track Y position within the fragment
  const renderedInlineImageKeys =
    options.renderedInlineImageKeys ?? new Set<string>();
  const leftToRightDisplayedUrlHyperlinks = isRtl
    ? collectLeftToRightDisplayedUrlHyperlinks(block.runs)
    : undefined;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!; // SAFETY: i < lines.length
    // Calculate the actual line index in the full paragraph
    const lineIndex = fragment.fromLine + i;
    const isLastLine = lineIndex === totalLines - 1;
    // First line of the paragraph (not just this fragment)
    const isFirstLine = lineIndex === 0 && !fragment.continuesFromPrev;

    // Get per-line floating margins from measurement phase
    const lineLeftOffset = line.leftOffset ?? 0;
    const lineRightOffset = line.rightOffset ?? 0;

    // The justify box width (and the floating-image width constraint below) is
    // the full content width on every line, including the first. The first
    // line's hanging/firstLine shift is realized purely by `text-indent` /
    // padding further down: the shift moves where the line STARTS, but justify
    // still stretches to the content box's right edge. Narrowing the box by
    // `firstLine` (or widening it by `hanging`) here as well double-counted the
    // indent, so the first line's right edge fell short of (or past) the margin
    // while body lines reached it. Measurement separately accounts for the
    // indent when deciding how much text fits the first line (eigenpal/docx-editor#868).
    const lineAvailableWidth = availableWidth;
    const lineGeometry = resolveParagraphLineGeometryForBlock({
      fragment,
      block,
      line,
      lineTopYPx: fragment.y + _cumulativeLineY + (line.floatSkipBefore ?? 0),
      isFirstLine,
    });

    const lineEl = renderLine(block, line, lineGeometry.alignment, doc, {
      availableWidth: lineAvailableWidth - lineLeftOffset - lineRightOffset,
      isLastLine,
      isFirstLine,
      finalLineStretches,
      ...(block.attrs?.tabs !== undefined
        ? { tabStops: block.attrs.tabs }
        : {}),
      leftIndentPx: indentLeft,
      tabLeftIndentPx: indent?.left ?? 0,
      firstLineIndentPx: isFirstLine ? firstLineIndentPx : 0,
      isRtl,
      ...(inlineLayout.explicitAlignment === undefined
        ? {}
        : { explicitAlignment: inlineLayout.explicitAlignment }),
      contentWidthPx: fragment.width,
      context: renderContext,
      imageOriginX: renderContext.inlinePictureOriginX ?? fragment.x,
      inlineImageLineStartX:
        (renderContext.inlinePictureOriginX ?? fragment.x) +
        lineGeometry.paintStartXPx -
        fragment.x,
      floatingMargins: {
        leftMargin: lineLeftOffset,
        rightMargin: lineRightOffset,
      },
      renderedInlineImageKeys,
      ...(leftToRightDisplayedUrlHyperlinks === undefined
        ? {}
        : { leftToRightDisplayedUrlHyperlinks }),
      // Absolute right edge in content-area coords. The fragment starts at
      // content-area-x=0 with full content-area width; the rightmost x where
      // inline content can land is `fragment.width - indentRight - lineRightOffset`.
      // Used by the right-tab anchor — see RenderLineOptions.lineRightEdgePx.
      lineRightEdgePx: fragment.width - indentRight - lineRightOffset,
    });

    // If renderLine promoted this line to flex (right-tab anchor for TOC
    // entries), text-indent must NOT apply: it would shift the first inline
    // content INSIDE EACH flex item (e.g. the page-number anchor), pulling
    // it left by `hanging`. Right-tab anchored lines re-apply the hanging
    // offset as margin-left on the first item inside renderLine itself.
    const isFlexLine = lineEl.dataset["flexLine"] === "true";

    // Apply left offset from floating images (lines start after the floating image)
    // Also constrain width so text doesn't overflow into the image area
    const lineMarginLeft = Math.min(indentLeft, 0) + lineLeftOffset;
    const lineMarginRight = Math.min(indentRight, 0) + lineRightOffset;
    if (
      lineMarginLeft !== 0 ||
      lineRightOffset > 0 ||
      indentLeft < 0 ||
      indentRight < 0
    ) {
      lineEl.style.marginLeft = `${lineMarginLeft}px`;
      if (lineMarginRight !== 0) {
        lineEl.style.marginRight = `${lineMarginRight}px`;
      }
      // Constrain line width to prevent text from extending into floating image area
      const constrainedWidth =
        lineAvailableWidth - lineLeftOffset - lineRightOffset;
      if (constrainedWidth > 0) {
        lineEl.style.width = `${constrainedWidth}px`;
      }
    }

    // Update cumulative Y for next line
    _cumulativeLineY += line.lineHeight;

    // Lead skip: a line bumped past obstructing floats reserves vertical
    // space above itself via marginTop. measureParagraph adds the same
    // amount to totalHeight so containers stay sized correctly.
    if (line.floatSkipBefore !== undefined && line.floatSkipBefore > 0) {
      lineEl.style.marginTop = `${line.floatSkipBefore}px`;
      _cumulativeLineY += line.floatSkipBefore;
    }

    // Apply line-level indentation
    // Indentation is applied per-line for correct text wrapping
    const hasHanging = indent?.hanging && indent.hanging > 0;
    const hasFirstLine = indent?.firstLine && indent.firstLine > 0;

    if (isFirstLine) {
      if (indentLeft > 0) {
        lineEl.style.paddingLeft = `${indentLeft}px`;
      }
      // CSS text-indent follows the inline start edge, so it applies at the
      // right for an RTL line. Keep it independent of physical left padding:
      // asymmetric RTL indents can have no left padding while still carrying
      // a logical hanging indent at the right edge.
      if (hasHanging && !isFlexLine) {
        lineEl.style.textIndent = `-${indent.hanging ?? 0}px`;
      } else if (hasFirstLine && !isFlexLine) {
        lineEl.style.textIndent = `${indent.firstLine ?? 0}px`;
      }
    } else if (indentLeft > 0) {
      // Body lines (not first line)
      lineEl.style.paddingLeft = `${indentLeft}px`;
    }

    if (indentRight > 0) {
      lineEl.style.paddingRight = `${indentRight}px`;
    }

    // Add list marker to first line
    // List first lines have special handling:
    // - Marker starts at (inline-start indent - hanging)
    // - Text starts at the inline-start indent
    // - The marker box fills the hanging space
    if (
      isFirstLine &&
      block.attrs?.listMarker != null &&
      !block.attrs.listMarkerHidden
    ) {
      // Override padding for list first lines.
      //
      // Two list-indent shapes are common in OOXML:
      //
      // 1. Hanging — `<w:ind w:left="X" w:hanging="Y"/>`. Body text
      //    wraps at X, marker sits at X-Y (further left). The marker
      //    box fills the Y-px hanging space and the body text picks
      //    up at indentLeft.
      //
      // 2. First-line — `<w:ind w:left="X" w:firstLine="Y"/>`. Body
      //    text wraps at X, the FIRST line is shifted right by Y.
      //    Marker sits at X+Y; body text on subsequent lines wraps to
      //    the page margin (indentLeft). NVCA-style legal templates
      //    use this shape — the body of "(i) Tranche Closing..."
      //    wraps to the page margin, only the first line's marker is
      //    indented.
      // The marker occupies a `hanging`-wide slot before the body. The offset
      // rides on the physical inline-start padding (NOT text-indent: Chrome folds
      // text-indent into the first inline-block's box, overriding the marker's
      // min-width and breaking tab-stop alignment).
      const hanging = indent?.hanging ?? 0;
      const firstLine = indent?.firstLine ?? 0;
      const markerPhysicalStart = isRtl ? "right" : "left";
      const markerIndent =
        markerPhysicalStart === "right" ? indentRight : indentLeft;
      const markerStart =
        hanging > 0 ? markerIndent - hanging : markerIndent + firstLine;
      const logicalMarkerVisualOffset = getListMarkerVisualOffset(block);
      if (markerPhysicalStart === "right") {
        lineEl.style.paddingRight = `${Math.max(0, markerStart)}px`;
      } else {
        lineEl.style.paddingLeft = `${Math.max(0, markerStart)}px`;
      }
      lineEl.style.textIndent = "0"; // Don't use textIndent for lists

      // Marker typography per ECMA-376 §17.9: numbering level rPr over the
      // paragraph mark's run properties, then paragraph defaults.
      const marker = renderListMarker({
        marker: block.attrs.listMarker,
        inlineWidth: getListMarkerInlineWidth(block),
        visualOffset:
          markerPhysicalStart === "right"
            ? -logicalMarkerVisualOffset
            : logicalMarkerVisualOffset,
        doc,
        formatting: resolveListMarkerFont(block),
        ...(block.attrs.listMarkerRevision === undefined
          ? {}
          : { revision: block.attrs.listMarkerRevision }),
        ...(block.attrs.listMarkerSecondSlotOffsetTwips === undefined
          ? {}
          : {
              secondSlotOffsetTwips:
                block.attrs.listMarkerSecondSlotOffsetTwips,
            }),
        physicalStart: markerPhysicalStart,
      });
      // When the marker sits left of the line's own start it belongs in the
      // left margin — exactly where Word puts it (a list whose direct `w:ind`
      // has `hanging` > `left`, eigenpal #730 / #729, OR a NEGATIVE `left`, e.g.
      // `w:ind w:left="-180" w:hanging="360"`). CSS padding can't be negative,
      // so the negative portion rides on the marker's own margin-left. The line
      // element already carries `margin-left = min(indentLeft, 0)`, so subtract
      // that so the marker only takes the REMAINING negative offset: for a
      // positive left indent the line margin is 0 and this is just `markerStart`;
      // for a negative left indent it is `markerStart - indentLeft = -hanging`.
      const markerLineMargin =
        markerPhysicalStart === "right"
          ? Math.min(indentRight, 0)
          : Math.min(indentLeft, 0);
      const markerMarginLeft = markerStart - markerLineMargin;
      if (markerMarginLeft < 0) {
        if (markerPhysicalStart === "right") {
          marker.style.marginRight = `${markerMarginLeft}px`;
        } else {
          marker.style.marginLeft = `${markerMarginLeft}px`;
        }
      }
      lineEl.prepend(marker);
    }

    // Append line directly to fragment (per-line margins are applied in renderLine)
    fragmentEl.append(lineEl);
  }

  return fragmentEl;
}

/**
 * Render a list marker element as an inline-block at the start of the first
 * body line. `inlineWidth` (from `getListMarkerInlineWidth`) sizes the marker
 * so the body text aligns at the next tab stop per ECMA-376 §17.9.25 —
 * this honours `w:suff` (`tab` / `space` / `nothing`) and the document's
 * tab grid. Long markers like "1.1.1." therefore grow to the next stop
 * instead of butting against the body text.
 */
type RenderListMarkerOptions = {
  marker: string;
  inlineWidth: number;
  visualOffset: number;
  doc: Document;
  formatting: ReturnType<typeof resolveListMarkerFont>;
  revision?: ParagraphAttrs["listMarkerRevision"];
  secondSlotOffsetTwips?: number;
  physicalStart: "left" | "right";
};

function renderListMarker({
  marker,
  inlineWidth,
  visualOffset,
  doc,
  formatting,
  revision,
  secondSlotOffsetTwips,
  physicalStart,
}: RenderListMarkerOptions): HTMLElement {
  const span = doc.createElement("span");
  span.className = "layout-list-marker";
  span.style.display = "inline-block";

  // Per ECMA-376 §17.9, marker formatting comes from level rPr over the
  // paragraph mark, then paragraph defaults, then document defaults.
  span.style.fontFamily = resolveFontFamily(formatting.fontFamily, {
    alternateFontName: formatting.alternateFontFamily,
    embeddedFontFamilyMap: formatting.embeddedFontFamilyMap,
    documentFontFacts: formatting.documentFontFacts,
  }).cssFallback;
  if (formatting.fontSize) {
    // 1pt = 96/72 px
    span.style.fontSize = `${(formatting.fontSize * 96) / 72}px`;
  }
  if (formatting.bold !== undefined) {
    span.style.fontWeight = formatting.bold ? DOCX_BOLD_FONT_WEIGHT : "normal";
  }
  if (formatting.italic !== undefined) {
    span.style.fontStyle = formatting.italic ? "italic" : "normal";
  }
  if (formatting.rtl !== undefined) {
    span.dir = formatting.rtl ? "rtl" : "ltr";
  }
  const appendMarkerText = (container: HTMLElement, text: string): void => {
    if (!hasDistinctHAnsiFont(formatting)) {
      container.textContent = text;
      return;
    }
    for (const segment of segmentByScript(text, { hasHAnsiFont: true })) {
      const part = doc.createElement("span");
      if (segment.script === SCRIPT_CLASS.hAnsi) {
        part.style.fontFamily = resolveFontFamily(
          formatting.hAnsiFontFamily ?? formatting.fontFamily,
          {
            alternateFontName: formatting.hAnsiAlternateFontFamily,
            embeddedFontFamilyMap: formatting.embeddedFontFamilyMap,
          },
        ).cssFallback;
      }
      part.textContent = segment.text;
      container.append(part);
    }
  };
  const markerColor = revision
    ? undefined
    : getRenderableListMarkerColor(formatting.color);
  if (markerColor) {
    setAuthoredTextColor(span.style, markerColor);
  }

  // `text-align-last` inherits, so a justified paragraph would distribute the
  // marker's internal whitespace across its minWidth box — pushing folded
  // LISTNUM markers like "(a)" away from "7.1" to the right edge. Force the
  // marker's own last (only) line back to the paragraph's physical start edge.
  span.style.textAlign = physicalStart;
  span.style.textAlignLast = physicalStart;
  span.style.boxSizing = "border-box";
  span.style.width = `${inlineWidth}px`;
  if (visualOffset !== 0) {
    span.style.transform = `translateX(${visualOffset}px)`;
  }

  if (revision) {
    const authorIdx = getAuthorColorIdx(revision.author ?? "");
    const authorColor = AUTHOR_COLORS[authorIdx]!; // SAFETY: getAuthorColorIdx returns index within AUTHOR_COLORS bounds
    span.style.color = authorColor;
    span.style.textDecorationColor = authorColor;
    span.dataset["tcAuthorIdx"] = String(authorIdx);
    if (revision.author) {
      span.dataset["changeAuthor"] = revision.author;
    }
    if (revision.date) {
      span.dataset["changeDate"] = revision.date;
    }
    if (revision.revisionId !== undefined) {
      span.dataset["revisionId"] = String(revision.revisionId);
    }
    const titleParts = [
      revision.author,
      revision.date ? new Date(revision.date).toLocaleDateString() : "",
    ].filter(Boolean);
    if (revision.kind === "ins") {
      span.classList.add("docx-insertion");
      span.style.textDecorationLine = "underline";
      if (titleParts.length > 0) {
        span.title = `Inserted: ${titleParts.join(", ")}`;
      }
    } else {
      span.classList.add("docx-deletion");
      span.style.textDecorationLine = "line-through";
      if (titleParts.length > 0) {
        span.title = `Deleted: ${titleParts.join(", ")}`;
      }
    }
  }

  // Tab-separated markers carry a folded LISTNUM cached value in their
  // second slot ("7.1\t(a)"). Render the slots as inline children with the
  // second one pinned at the deeper level's marker column (twips → px at
  // 1440 twips/inch, 96px/inch → divide by 15) so it lines up with the
  // following OutNum3 "(b)".
  const tabIdx = marker.indexOf("\t");
  if (tabIdx !== -1 && secondSlotOffsetTwips !== undefined) {
    const firstSlot = doc.createElement("span");
    appendMarkerText(firstSlot, marker.slice(0, tabIdx));
    firstSlot.style.display = "inline-block";
    const secondSlot = doc.createElement("span");
    appendMarkerText(secondSlot, marker.slice(tabIdx + 1));
    secondSlot.style.display = "inline-block";
    // Position the second slot via absolute offset inside a relative
    // container so its left edge sits at the desired column regardless of
    // the first slot's width.
    span.style.position = "relative";
    secondSlot.style.position = "absolute";
    if (physicalStart === "right") {
      secondSlot.style.right = `${secondSlotOffsetTwips / 15}px`;
    } else {
      secondSlot.style.left = `${secondSlotOffsetTwips / 15}px`;
    }
    secondSlot.style.top = "0";
    span.append(firstSlot, secondSlot);
    return span;
  }

  appendMarkerText(span, marker);
  return span;
}
