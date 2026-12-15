/**
 * Page Renderer
 *
 * Renders a single page from Layout data to DOM elements.
 * Each page contains positioned fragments within a content area.
 */

import { panic } from "better-result";

import { statesNoBorder } from "@stll/docx-core/model";

import { releaseDisplayPageResources } from "../display-list/pageResourceOwnership";
import type { RunningStyleReferences } from "../fields/runningStyleReferences";
import {
  type DocumentFontFacts,
  documentFontFactsCacheIdentity,
} from "../fonts/documentFontFacts";
import { embeddedFontFingerprint } from "../fonts/embeddedFontFingerprint";
import {
  measureParagraph,
  rectsToFloatingZones,
  resolveFloatingTableX,
} from "../layout-engine/measure";
import type {
  FloatingExclusionRect,
  FloatingImageZone,
} from "../layout-engine/measure";
import { DEFAULT_FONT_FAMILY } from "../layout-engine/measure/measureHelpers";
import { MIN_WRAP_SEGMENT_WIDTH } from "../layout-engine/measure/measureParagraph";
import {
  fragmentMeasureSignature,
  measureSignature,
} from "../layout-engine/measure/measureSignature";
import { hasSettledRaisedTableWrap } from "../layout-engine/measure/raisedTableWrap";
import { resolveTableInlineOffset } from "../layout-engine/measure/tableInlinePlacement";
import { tableCellKeepsNoWrap } from "../layout-engine/measure/tableNoWrapWidths";
import {
  DEFAULT_FOOTNOTE_SEPARATOR_BAND,
  floatingTextBoxReservesBand,
  floatingTextBoxWrapsText,
  FOOTNOTE_ENTRY_MARGIN_BOTTOM,
  FOOTNOTE_FALLBACK_LINE_HEIGHT,
  footnoteSeparatorBandOf,
  isFloatingTextBoxBlock,
  NOTE_SEPARATOR_RULE_THICKNESS,
  NOTE_SEPARATOR_WIDTH_FRACTION,
  stripFlowBlockPmAnchors,
} from "../layout-engine/types";
import type {
  FlowBlock,
  FootnoteContent,
  FootnoteSeparatorBand,
  FootnoteWindow,
  Fragment,
  HeaderFooterContent,
  ImageBlock,
  ImageFragment,
  ImageMeasure,
  ImageRun,
  Measure,
  Page,
  PageMargins,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  Run,
  TableBlock,
  TableFragment,
  TableMeasure,
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../layout-engine/types";
import { getEditorScrollRoot } from "../paged-layout/editorScrollRoot";
import type {
  BorderSpec,
  PreviewDescriptor,
  Theme,
  Watermark,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { cssBorderStyle } from "../utils/borderCss";
import { resolveFontFamily } from "../utils/fontResolver";
import { borderToStyle } from "../utils/formatToStyle";
import { normalizeHorizontalScalePercent } from "../utils/horizontalScale";
import {
  shiftPaintedPositions,
  writePaintedRange,
} from "../utils/paintedPositions";
import {
  pageHorizontalColumns,
  paragraphInlinePictureViewport,
} from "../utils/paragraphInlineLayout";
import { applySanitizedImageSrc } from "../utils/sanitizeImageSrc";
import { eighthsToPixels, pointsToPixels } from "../utils/units";
import {
  type AnchoredImagePosition,
  type PageGeometry,
  resolveAnchoredImagePosition as resolveAnchoredImagePositionShared,
} from "./anchoredImagePosition";
import type { BlockLookup } from "./index";
import { appendPageLayers, insertPageLayer } from "./pagePaintLayers";
import { applyPageShellStyles } from "./pageShellStyles";
import {
  adjacentParagraphNeighbor,
  type ParagraphGroupNeighbor,
} from "./paragraphGrouping";
import { paintedImageSource } from "./previewSvg";
import { reconcileRenderedContent } from "./reconcileRenderedContent";
import { renderFragment } from "./renderFragment";
import {
  applyImageVisualAttrs,
  hasImageVisualAttrs,
  renderImageFragment,
} from "./renderImage";
import { renderParagraphFragment } from "./renderParagraph";
import { renderNestedTable, renderTableFragment } from "./renderTable";
import { renderTextBoxFragment } from "./renderTextBox";
import {
  emuToPixels,
  isFloatingImageRun,
  isTextWrappingFloatingImageRun,
} from "./renderUtils";
import type { RenderContext } from "./renderUtils";
import { renderWatermarkLayer } from "./renderWatermark";

const TEXT_BOX_ANCHOR_BLOCK_ID = Symbol.for("stll.textBoxAnchorBlockId");

/**
 * Page-level floating image that has been extracted from paragraphs.
 * These are positioned absolutely within the page's content area.
 */
export type PageFloatingImage = {
  src: string;
  preview?: PreviewDescriptor;
  width: number;
  height: number;
  alt?: string;
  transform?: string;
  /**
   * Opacity in [0, 1] from `<a:alphaModFix amt>`. Undefined / 1 means fully
   * opaque. eigenpal #424 (opacity render pipeline).
   */
  opacity?: number;
  brightness?: number;
  contrast?: number;
  /** Which side: 'left' for left margin, 'right' for right margin */
  side: "left" | "right";
  /** X position relative to content area (0 = left edge of content) */
  x: number;
  /** Y position relative to content area (0 = top of content) */
  y: number;
  /** Wrap distances */
  distTop: number;
  distBottom: number;
  distLeft: number;
  distRight: number;
  /** ProseMirror start position for click-to-select */
  pmStart?: number;
  /** ProseMirror end position */
  pmEnd?: number;
  /** OOXML wrapText: which side(s) TEXT flows on */
  wrapText?: "bothSides" | "left" | "right" | "largest";
  /** Wrap type (square, tight, through, topAndBottom, behind, inFront) */
  wrapType?: string;
  /**
   * Whether this image creates a text-wrap exclusion zone (line widths shrink
   * around it). False for `behind`/`inFront` (wrapNone) and `topAndBottom`.
   */
  affectsTextWrap: boolean;
  /**
   * Whether this image paints behind body text. True only for `wrapType ===
   * "behind"` — the page-level layer is split into a behind-text and
   * above-text layer so wrapNone semantics survive in the DOM.
   */
  behindDoc: boolean;
};

type FloatingTableBandOptions = {
  contentX: number;
  tableWidth: number;
  contentWidth: number;
  distLeft: number;
  distRight: number;
};

export const floatingTableReservesBand = ({
  contentX,
  tableWidth,
  contentWidth,
  distLeft,
  distRight,
}: FloatingTableBandOptions): boolean => {
  const leftClearance = Math.max(0, contentX - distLeft);
  const rightClearance = Math.max(
    0,
    contentWidth - contentX - tableWidth - distRight,
  );
  return Math.max(leftClearance, rightClearance) < MIN_WRAP_SEGMENT_WIDTH;
};

type ScopedFloatingRect = {
  startsAtFragmentIndex: number;
  rect: FloatingExclusionRect;
};

type ScopedFloatingZone = {
  startsAtFragmentIndex: number;
  zone: FloatingImageZone;
};

/**
 * CSS class names for page elements
 */
export const PAGE_CLASS_NAMES = {
  page: "layout-page",
  content: "layout-page-content",
  header: "layout-page-header",
  footer: "layout-page-footer",
};

const HEADER_FOOTER_RULE_CLIP_MARGIN = pointsToPixels(1.5);
const DEFAULT_MARGIN_GUIDE_COLOR = "#c0c0c0";

// RenderContext is re-exported from renderUtils
export type { RenderContext } from "./renderUtils";

export const getDefaultPageFontFamily = (): string =>
  resolveFontFamily(DEFAULT_FONT_FAMILY).cssFallback;

// HeaderFooterContent lives in `layout-engine/types` so the bridge can
// build it without importing across the layer boundary. Re-exported here
// for back-compat with callers that imported it from this module.
export type { HeaderFooterContent } from "../layout-engine/types";

/** The part of a note a page shows, when the note continues across pages. */
const windowOfNote = (
  windows: readonly FootnoteWindow[] | undefined,
  noteId: number | undefined,
): FootnoteWindow | undefined =>
  windows?.find((candidate) => candidate.noteId === noteId);

/**
 * A single footnote item ready for rendering at page bottom.
 */
export type FootnoteRenderItem = {
  /** Stable story id used by editable-note surfaces. */
  noteId?: number;
  /** Display number (e.g. "1", "2") */
  displayNumber: string;
  /** Plain text content */
  text?: string;
  /** Pre-measured structured footnote content. */
  content?: Pick<FootnoteContent, "blocks" | "measures" | "height">;
};

/**
 * Options for rendering a page
 */
/** Everything a replacement page renderer is handed. */
export type PaintPageRequest = {
  readonly page: Page;
  readonly context: RenderContext;
  readonly options: RenderPageOptions;
};

export type RenderPageOptions = {
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFacts?: DocumentFontFacts;
  /** Document to create elements in (default: window.document) */
  document?: Document;
  /** Bookmark name -> 1-indexed page, for resolving PAGEREF fields at paint. */
  bookmarkPages?: ReadonlyMap<string, number>;
  /** Bookmark name -> paragraph text, for resolving REF fields at paint. */
  bookmarkText?: ReadonlyMap<string, string>;
  /** Field run `pmStart` -> precomputed SEQ value, for resolving SEQ fields. */
  seqValues?: ReadonlyMap<number, number>;
  runningStyleReferences?: RunningStyleReferences;
  /** Section index -> page count in that section, for SECTIONPAGES fields. */
  sectionPageCounts?: ReadonlyMap<number, number>;
  /** Custom page class name */
  pageClassName?: string;
  /** Show page borders (for debugging) */
  showBorders?: boolean;
  /** Background color for pages */
  backgroundColor?: string;
  /** Drop shadow on pages */
  showShadow?: boolean;
  /** Show the effective body-content boundary for each page. */
  showMarginGuides?: boolean;
  /** CSS color used for margin guides. */
  marginGuideColor?: string;
  /** Header content to render (used for all pages, or pages 2+ when titlePg is set). */
  headerContent?: HeaderFooterContent;
  /** Footer content to render (used for all pages, or pages 2+ when titlePg is set). */
  footerContent?: HeaderFooterContent;
  /** Header content by part relationship id, used for section-scoped rendering. */
  headerContentByRId?: ReadonlyMap<string, HeaderFooterContent>;
  /** Footer content by part relationship id, used for section-scoped rendering. */
  footerContentByRId?: ReadonlyMap<string, HeaderFooterContent>;
  /** Header content for the first page only (when titlePg is set). */
  firstPageHeaderContent?: HeaderFooterContent;
  /** Footer content for the first page only (when titlePg is set). */
  firstPageFooterContent?: HeaderFooterContent;
  /** Whether different first page headers/footers are enabled (w:titlePg). */
  titlePg?: boolean;
  /** Distance from page top to header content. */
  headerDistance?: number;
  /** Distance from page bottom to footer content. */
  footerDistance?: number;
  /** Block lookup for rendering actual content. */
  blockLookup?: BlockLookup;
  /** OOXML page borders from section properties. */
  pageBorders?: {
    top?: BorderSpec;
    bottom?: BorderSpec;
    left?: BorderSpec;
    right?: BorderSpec;
    display?: "allPages" | "firstPage" | "notFirstPage";
    offsetFrom?: "page" | "text";
    zOrder?: "front" | "back";
  };
  /** Theme for resolving border colors. */
  theme?: DeepReadonly<Theme> | null;
  /** Footnotes to render at the bottom of this page. */
  footnoteArea?: FootnoteRenderItem[];
  /**
   * Document watermark to paint behind page content. Applies to every
   * page that doesn't have a more specific match in
   * `watermarkByHeaderRId` — the right shape for single-header
   * documents.
   */
  watermark?: Watermark;
  /**
   * Per-header-rId watermarks. When a section uses titlePg, even/odd,
   * or section-scoped headers, each page's active header may carry a
   * different watermark; this map lets `applySectionHeaderFooterOptions`
   * select the right one without painting one header's watermark over
   * the others.
   */
  watermarkByHeaderRId?: ReadonlyMap<string, Watermark>;
  /**
   * Resolved image src for a picture watermark. The renderer cannot
   * resolve `imageRId` itself — relationship-id → asset URL belongs to
   * the package layer; without a resolved src a picture watermark is
   * silently skipped.
   */
  watermarkImageSrc?: string;
  /**
   * Paints the page in place of this module, returning the finished element.
   *
   * The one seam a second page renderer needs: everything around it (page
   * shells, virtualization, the fingerprint comparison, the intersection
   * observer, the painted event) is a page-container concern rather than a
   * painting one, and stays shared. Returning `null` falls back to this
   * module for that page, so a renderer that cannot express a page yields
   * rather than painting it wrong.
   */
  paintPage?: (request: PaintPageRequest) => HTMLElement | null;
};

export type HeaderFooterLayoutInfo = {
  flowTop: number;
  flowLeft: number;
  contentWidth: number;
  pageWidth: number;
  pageHeight: number;
  margins: {
    top: number;
    right: number;
    bottom: number;
    left: number;
  };
};

/**
 * Apply page styles to an element
 */
function applyPageStyles(
  element: HTMLElement,
  width: number,
  height: number,
  options: RenderPageOptions,
): void {
  applyPageShellStyles(element, width, height, options);
}

function pageBorderShouldRender(
  pageNumber: number,
  display?: "allPages" | "firstPage" | "notFirstPage",
): boolean {
  switch (display ?? "allPages") {
    case "firstPage":
      return pageNumber === 1;
    case "notFirstPage":
      return pageNumber !== 1;
    case "allPages":
      return true;
  }
}

function pageBorderSpacePx(border: BorderSpec | undefined): number {
  return border?.space !== undefined ? pointsToPixels(border.space) : 0;
}

/**
 * Effective rendered border width in pixels. Mirrors `borderToStyle` (1px
 * floor for hairlines) and the 3px floor applied to double borders in
 * `applyPageBorderSide`, so callers can shift the overlay outward by the
 * exact stroke they will see on screen.
 */
function pageBorderWidthPx(border: BorderSpec | undefined): number {
  if (!border || statesNoBorder(border.style)) {
    return 0;
  }
  const widthPx =
    border.size !== undefined && border.size !== 0
      ? eighthsToPixels(border.size)
      : 1;
  const floored = Math.max(1, widthPx);
  // Every member that paints as a CSS `double` takes the 3px floor, not just
  // `w:val="double"`: `triple` and the nine thin/thick gap styles render the
  // same way, and a 2px one collapsed to a single line on screen.
  return cssBorderStyle(border.style) === "double"
    ? Math.max(3, floored)
    : floored;
}

function applyPageBorderSide(
  element: HTMLElement,
  border: BorderSpec | undefined,
  side: "Top" | "Bottom" | "Left" | "Right",
  theme?: DeepReadonly<Theme> | null,
): void {
  if (!border || statesNoBorder(border.style)) {
    return;
  }

  const styles = borderToStyle(border, side, theme);
  for (const [key, value] of Object.entries(styles)) {
    (element.style as unknown as Record<string, string>)[key] = String(value);
  }

  // Browsers collapse double borders narrower than 3px into a single line.
  const styleKey = `border${side}Style`;
  const widthKey = `border${side}Width`;
  const styleValue = (element.style as unknown as Record<string, string>)[
    styleKey
  ];
  if (styleValue === "double") {
    const widthValue = Number.parseFloat(
      (element.style as unknown as Record<string, string>)[widthKey] ?? "",
    );
    if (!Number.isFinite(widthValue) || widthValue < 3) {
      (element.style as unknown as Record<string, string>)[widthKey] = "3px";
    }
  }
}

function renderPageBorderOverlay(
  page: Page,
  options: RenderPageOptions,
  doc: Document,
): HTMLElement | null {
  const pb = options.pageBorders;
  if (!pb || !pageBorderShouldRender(page.number, pb.display)) {
    return null;
  }

  const hasBorder = [pb.top, pb.bottom, pb.left, pb.right].some(
    (border) => border !== undefined && !statesNoBorder(border.style),
  );
  if (!hasBorder) {
    return null;
  }

  const offsetFrom = pb.offsetFrom ?? "text";
  const topOffset = pageBorderSpacePx(pb.top);
  const rightOffset = pageBorderSpacePx(pb.right);
  const bottomOffset = pageBorderSpacePx(pb.bottom);
  const leftOffset = pageBorderSpacePx(pb.left);

  const overlay = doc.createElement("div");
  overlay.className = "layout-page-border";
  overlay.style.position = "absolute";
  overlay.style.pointerEvents = "none";
  overlay.style.boxSizing = "border-box";
  overlay.style.zIndex = pb.zOrder === "back" ? "0" : "20";

  if (offsetFrom === "page") {
    overlay.style.top = `${topOffset}px`;
    overlay.style.right = `${rightOffset}px`;
    overlay.style.bottom = `${bottomOffset}px`;
    overlay.style.left = `${leftOffset}px`;
  } else {
    // With box-sizing: border-box, the border paints inside the overlay,
    // so for offsetFrom="text" we must shift each side outward by both
    // `space` (text↔border gap) and the visible stroke width to preserve
    // the OOXML gap when borders are thick or doubled.
    const topWidth = pageBorderWidthPx(pb.top);
    const rightWidth = pageBorderWidthPx(pb.right);
    const bottomWidth = pageBorderWidthPx(pb.bottom);
    const leftWidth = pageBorderWidthPx(pb.left);
    overlay.style.top = `${Math.max(0, page.margins.top - topOffset - topWidth)}px`;
    overlay.style.right = `${Math.max(0, page.margins.right - rightOffset - rightWidth)}px`;
    overlay.style.bottom = `${Math.max(0, page.margins.bottom - bottomOffset - bottomWidth)}px`;
    overlay.style.left = `${Math.max(0, page.margins.left - leftOffset - leftWidth)}px`;
  }

  applyPageBorderSide(overlay, pb.top, "Top", options.theme);
  applyPageBorderSide(overlay, pb.bottom, "Bottom", options.theme);
  applyPageBorderSide(overlay, pb.left, "Left", options.theme);
  applyPageBorderSide(overlay, pb.right, "Right", options.theme);

  return overlay;
}

function renderPageMarginGuideOverlay(
  page: Page,
  options: RenderPageOptions,
  doc: Document,
): HTMLElement | null {
  if (options.showMarginGuides !== true) {
    return null;
  }

  const overlay = doc.createElement("div");
  overlay.className = "layout-page-margin-guide";
  overlay.style.position = "absolute";
  overlay.style.top = `${page.margins.top}px`;
  overlay.style.right = `${page.margins.right}px`;
  overlay.style.bottom = `${page.margins.bottom}px`;
  overlay.style.left = `${page.margins.left}px`;
  overlay.style.boxSizing = "border-box";
  overlay.style.border = `1px dashed ${options.marginGuideColor ?? DEFAULT_MARGIN_GUIDE_COLOR}`;
  overlay.style.pointerEvents = "none";
  overlay.style.zIndex = "19";
  return overlay;
}

function syncPageMarginGuideOverlay(
  pageEl: HTMLElement,
  page: Page,
  options: RenderPageOptions,
  doc: Document,
): void {
  for (const stale of Array.from(
    pageEl.querySelectorAll<HTMLElement>(":scope > .layout-page-margin-guide"),
  )) {
    releaseDisplayPageResources(stale);
    stale.remove();
  }

  const overlay = renderPageMarginGuideOverlay(page, options, doc);
  if (overlay) {
    pageEl.append(overlay);
  }
}

/**
 * Refresh the page-border overlay on an existing page shell so incremental
 * rerenders pick up changes to size, margins, page number, or pageBorders
 * options. Removes any stale `.layout-page-border` child before re-attaching
 * it in the page layer its current z-order names.
 */
function syncPageBorderOverlay(
  pageEl: HTMLElement,
  page: Page,
  options: RenderPageOptions,
  doc: Document,
): void {
  for (const stale of Array.from(
    pageEl.querySelectorAll<HTMLElement>(":scope > .layout-page-border"),
  )) {
    releaseDisplayPageResources(stale);
    stale.remove();
  }
  const overlay = renderPageBorderOverlay(page, options, doc);
  if (!overlay) {
    return;
  }
  insertPageLayer(
    pageEl,
    options.pageBorders?.zOrder === "back" ? "backBorder" : "frontBorder",
    overlay,
  );
}

/**
 * Refresh the watermark overlay on a rendered page shell. Incremental
 * rerenders replace only the body content area, so the watermark sibling
 * must be reconciled separately when per-section header resolution changes.
 */
function syncPageWatermarkOverlay(
  pageEl: HTMLElement,
  page: Page,
  options: RenderPageOptions,
  doc: Document,
): void {
  for (const stale of Array.from(
    pageEl.querySelectorAll<HTMLElement>(":scope > .layout-page-watermark"),
  )) {
    releaseDisplayPageResources(stale);
    stale.remove();
  }

  const watermark = options.watermark;
  if (!watermark) {
    return;
  }

  const overlay = renderWatermarkLayer(watermark, page, doc, {
    ...(options.watermarkImageSrc !== undefined
      ? { imageSrc: options.watermarkImageSrc }
      : {}),
    ...(options.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: options.embeddedFontFamilyMap }
      : {}),
    ...(options.documentFontFacts
      ? { documentFontFacts: options.documentFontFacts }
      : {}),
  });
  if (!overlay) {
    return;
  }

  insertPageLayer(pageEl, "watermark", overlay);
}

function floatingZonesForFragment(
  pageWideZones: FloatingImageZone[],
  scopedZones: ScopedFloatingZone[],
  fragmentIndex: number,
): FloatingImageZone[] {
  if (scopedZones.length === 0) {
    return pageWideZones;
  }

  let activeZones: FloatingImageZone[] | undefined;
  for (const scopedZone of scopedZones) {
    if (scopedZone.startsAtFragmentIndex > fragmentIndex) {
      continue;
    }
    activeZones ??= [...pageWideZones];
    activeZones.push(scopedZone.zone);
  }

  return activeZones ?? pageWideZones;
}

/**
 * Apply content area styles to an element
 */
function applyContentAreaStyles(element: HTMLElement, page: Page): void {
  const margins = page.margins;

  element.style.position = "absolute";
  element.style.top = `${margins.top}px`;
  element.style.left = `${margins.left}px`;
  element.style.right = `${margins.right}px`;
  element.style.bottom = `${margins.bottom}px`;
  element.style.overflow = "visible";
}

function getPositionAlignment(
  position: { align?: string; alignment?: string } | undefined,
): string | undefined {
  return position?.align ?? position?.alignment;
}

type HeaderFooterHorizontalAnchorPoint = {
  left: number;
  alignment: "left" | "center" | "right";
};

type HeaderFooterHorizontalPosition = {
  relativeTo?: string;
  posOffset?: number;
  align?: string;
  alignment?: string;
};

function resolveHeaderFooterHorizontalAnchorPoint(
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): HeaderFooterHorizontalAnchorPoint {
  if (!h) {
    return { left: 0, alignment: "left" };
  }

  if (h.posOffset !== undefined) {
    const pageOffset = h.relativeTo === "page" ? -layout.flowLeft : 0;
    return { left: emuToPixels(h.posOffset) + pageOffset, alignment: "left" };
  }

  let align = getPositionAlignment(h);
  if (align === "inside") {
    align = "left";
  } else if (align === "outside") {
    align = "right";
  }
  const alignment = align === "center" || align === "right" ? align : "left";
  const frameWidth =
    h.relativeTo === "page" ? layout.pageWidth : layout.contentWidth;
  const frameLeft = h.relativeTo === "page" ? -layout.flowLeft : 0;
  if (alignment === "center") {
    return { left: frameLeft + frameWidth / 2, alignment };
  }
  if (alignment === "right") {
    return { left: frameLeft + frameWidth, alignment };
  }
  return { left: frameLeft, alignment };
}

function resolveHeaderFooterFloatTop(
  floatImg: {
    height: number;
    paragraphY: number;
    position: {
      vertical?: {
        relativeTo?: string;
        posOffset?: number;
        align?: string;
        alignment?: string;
      };
    };
  },
  layout: HeaderFooterLayoutInfo,
): number {
  const v = floatImg.position.vertical;
  if (!v) {
    return floatImg.paragraphY;
  }

  const align = getPositionAlignment(v);
  const offsetPx =
    v.posOffset !== undefined ? emuToPixels(v.posOffset) : undefined;

  if (v.relativeTo === "page") {
    if (offsetPx !== undefined) {
      return offsetPx - layout.flowTop;
    }
    if (align === "top") {
      return -layout.flowTop;
    }
    if (align === "bottom") {
      return layout.pageHeight - floatImg.height - layout.flowTop;
    }
    if (align === "center") {
      return (layout.pageHeight - floatImg.height) / 2 - layout.flowTop;
    }
  }

  if (v.relativeTo === "margin") {
    const marginTop = layout.margins.top;
    const marginHeight =
      layout.pageHeight - layout.margins.top - layout.margins.bottom;
    if (offsetPx !== undefined) {
      return marginTop + offsetPx - layout.flowTop;
    }
    if (align === "top") {
      return marginTop - layout.flowTop;
    }
    if (align === "bottom") {
      return marginTop + marginHeight - floatImg.height - layout.flowTop;
    }
    if (align === "center") {
      return marginTop + (marginHeight - floatImg.height) / 2 - layout.flowTop;
    }
  }

  if (offsetPx !== undefined) {
    return floatImg.paragraphY + offsetPx;
  }

  return floatImg.paragraphY;
}

/**
 * Resolve the on-page position of a floating header/footer table
 * (`<w:tbl><w:tblpPr ...>`). ECMA-376 §17.4.57. Returns coordinates
 * relative to the HF container (which itself is positioned at the page's
 * header or footer slot).
 */
function resolveHeaderFooterFloatingTablePosition(
  floating: NonNullable<TableBlock["floating"]>,
  measure: TableMeasure,
  layout: HeaderFooterLayoutInfo,
  sourceY: number,
): { left: number; top: number } {
  // Anchor-aware spec resolution: "right"/"bottom"/"center" are computed
  // relative to whichever frame the anchor selects (page vs margin).
  // Coordinates are returned relative to the HF container, so the page
  // anchor subtracts the HF flow origin (`flowLeft` / `flowTop`).
  const horzAnchor = floating.horzAnchor ?? "margin";
  const vertAnchor = floating.vertAnchor ?? "margin";
  const horzFrameWidth =
    horzAnchor === "page" ? layout.pageWidth : layout.contentWidth;
  const horzFrameOffset = horzAnchor === "page" ? -layout.flowLeft : 0;
  const vertFrameHeight =
    vertAnchor === "page"
      ? layout.pageHeight
      : layout.pageHeight - layout.margins.top - layout.margins.bottom;
  const vertFrameOffset =
    vertAnchor === "page"
      ? -layout.flowTop
      : layout.margins.top - layout.flowTop;

  // Horizontal. Match the body's resolveFloatingTableX order (§17.4.57):
  // tblpXSpec supersedes tblpX; inside/outside alias left/right (no facing pages).
  const left =
    horzFrameOffset +
    resolveFloatingTableX(
      floating,
      undefined,
      measure.totalWidth,
      horzFrameWidth,
    );

  // Vertical
  let top = sourceY;
  if (floating.tblpYSpec === "top") {
    top = vertFrameOffset;
  } else if (floating.tblpYSpec === "bottom") {
    top = vertFrameOffset + vertFrameHeight - measure.totalHeight;
  } else if (floating.tblpYSpec === "center") {
    top = vertFrameOffset + (vertFrameHeight - measure.totalHeight) / 2;
  } else if (floating.tblpY !== undefined) {
    top = vertFrameOffset + floating.tblpY;
  }

  return { left, top };
}

/**
 * Resolve the CSS `left` (px string) for an anchored object (image or text box)
 * in a header/footer, honoring `wp:positionH` (relativeTo page/margin, align
 * left/center/right, or posOffset). Shared by floating images and text boxes so
 * a page-centered banner in the header lands centered like Word, not pinned to
 * the left. Ported from eigenpal/docx-editor#700.
 */
export function resolveHeaderFooterFloatLeft(
  width: number,
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): string {
  const anchor = resolveHeaderFooterHorizontalAnchorPoint(h, layout);
  let widthFactor = 0;
  if (anchor.alignment === "right") {
    widthFactor = 1;
  } else if (anchor.alignment === "center") {
    widthFactor = 0.5;
  }
  const left = anchor.left - width * widthFactor;
  return left === 0 ? "0" : `${left}px`;
}

export function resolveHeaderFooterIntrinsicFrameHorizontalPosition(
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): { left: string; transform?: string } {
  const anchor = resolveHeaderFooterHorizontalAnchorPoint(h, layout);
  if (anchor.alignment === "center") {
    return { left: `${anchor.left}px`, transform: "translateX(-50%)" };
  }
  if (anchor.alignment === "right") {
    return { left: `${anchor.left}px`, transform: "translateX(-100%)" };
  }
  return { left: anchor.left === 0 ? "0" : `${anchor.left}px` };
}

function applyHeaderFooterFloatHorizontalPosition(
  img: HTMLImageElement,
  floatImg: {
    width: number;
    position: {
      horizontal?: {
        relativeTo?: string;
        posOffset?: number;
        align?: string;
        alignment?: string;
      };
    };
  },
  layout: HeaderFooterLayoutInfo,
): void {
  img.style.left = resolveHeaderFooterFloatLeft(
    floatImg.width,
    floatImg.position.horizontal,
    layout,
  );
}

/**
 * Apply fragment positioning styles
 * Note: Fragment x/y include page margins, but fragments are positioned
 * inside the content area which already has margin offsets applied.
 * So we subtract the margins to get content-area-relative positions.
 */
function applyFragmentStyles(
  element: HTMLElement,
  fragment: Fragment,
  margins: { left: number; top: number },
): void {
  element.style.position = "absolute";
  element.style.left = `${fragment.x - margins.left}px`;
  element.style.top = `${fragment.y - margins.top}px`;
  element.style.width = `${fragment.width}px`;

  // Height handling varies by fragment type
  if ("height" in fragment) {
    element.style.height = `${fragment.height}px`;
  }
}

// emuToPixels and isFloatingImageRun are re-exported from renderUtils
export { emuToPixels, isFloatingImageRun } from "./renderUtils";

/**
 * Page geometry needed to translate OOXML `relativeFrom` anchors into
 * painter coordinates. All values are in CSS pixels. Mirrors the upstream
 * (eigenpal docx-editor) `PageGeometry` shape introduced in #424 so the
 * anchor math stays identical across the two codebases.
 */
export type { PageGeometry } from "./anchoredImagePosition";
export type { AnchoredImagePosition } from "./anchoredImagePosition";

/**
 * Resolve the on-page coordinates of an anchored floating image.
 *
 * Pure function — no DOM, no side effects — so the math is unit-testable
 * without spinning up a full page render. Used by
 * `extractFloatingImagesFromParagraph` for body anchors; mirrors the
 * upstream painter helper introduced in eigenpal #424.
 *
 * The OOXML position is `posOffset` (EMUs from the relativeFrom origin)
 * XOR `align` (symbolic top|center|bottom / left|center|right). When
 * neither is present, the spec means "anchor at the band origin"; for
 * paragraph/line that's the paragraph itself, otherwise the band origin
 * picked by `relativeFrom`.
 */
export function resolveAnchoredImagePosition(
  imgRun: ImageRun,
  fragmentY: number,
  geometry: PageGeometry,
): AnchoredImagePosition {
  return resolveAnchoredImagePositionShared(imgRun, fragmentY, geometry);
}

/**
 * Extract floating images from a paragraph block and determine their page-level positions.
 * Returns extracted images and info for the paragraph about space reserved.
 */
function extractFloatingImagesFromParagraph(
  block: ParagraphBlock,
  fragmentY: number, // Y position of the paragraph fragment on the page (relative to content area)
  geometry: PageGeometry,
): PageFloatingImage[] {
  const floatingImages: PageFloatingImage[] = [];

  for (const run of block.runs) {
    if (run.kind !== "image") {
      continue;
    }
    const imgRun = run as ImageRun;

    if (!isFloatingImageRun(imgRun)) {
      continue;
    }

    const distTop = imgRun.distTop ?? 0;
    const distBottom = imgRun.distBottom ?? 0;
    const distLeft = imgRun.distLeft ?? 12;
    const distRight = imgRun.distRight ?? 12;

    const { x, y, side } = resolveAnchoredImagePosition(
      imgRun,
      fragmentY,
      geometry,
    );

    // Derive wrapText from cssFloat:
    // cssFloat='left' → image floats left → text on right → wrapText='right'
    // cssFloat='right' → image floats right → text on left → wrapText='left'
    // cssFloat='none' or undefined → omit wrapText; rect.side drives the side
    // (preserves pre-eigenpal-#474 image wrap behavior — text boxes opt in to
    // the new bothSides splitting separately).
    let wrapText: "bothSides" | "left" | "right" | "largest" | undefined;
    if (imgRun.cssFloat === "left") {
      wrapText = "right";
    } else if (imgRun.cssFloat === "right") {
      wrapText = "left";
    }

    floatingImages.push({
      src: imgRun.src,
      ...(imgRun.preview ? { preview: imgRun.preview } : {}),
      width: imgRun.width,
      height: imgRun.height,
      ...(imgRun.alt !== undefined ? { alt: imgRun.alt } : {}),
      ...(imgRun.transform !== undefined
        ? { transform: imgRun.transform }
        : {}),
      // eigenpal #424 (opacity render pipeline). `!= null` so a PM null
      // schema default doesn't leak into PageFloatingImage.opacity.
      ...(imgRun.opacity != null ? { opacity: imgRun.opacity } : {}),
      ...(imgRun.brightness != null ? { brightness: imgRun.brightness } : {}),
      ...(imgRun.contrast != null ? { contrast: imgRun.contrast } : {}),
      side,
      x,
      y,
      distTop,
      distBottom,
      distLeft,
      distRight,
      ...(imgRun.pmStart !== undefined ? { pmStart: imgRun.pmStart } : {}),
      ...(imgRun.pmEnd !== undefined ? { pmEnd: imgRun.pmEnd } : {}),
      ...(wrapText !== undefined ? { wrapText } : {}),
      ...(imgRun.wrapType !== undefined ? { wrapType: imgRun.wrapType } : {}),
      affectsTextWrap: isTextWrappingFloatingImageRun(imgRun),
      behindDoc: imgRun.wrapType === "behind",
    });
  }

  return floatingImages;
}

/**
 * Render floating images into a page-level layer.
 *
 * `layerMode === "behind"` paints below body text (used for `behindDoc`
 * wrapNone images, e.g. full-page letterhead backgrounds). `"front"` paints
 * above text (default for `inFront` wrapNone and side-wrapping images).
 */
export function renderFloatingImagesLayer(
  floatingImages: PageFloatingImage[],
  doc: Document,
  layerMode: "front" | "behind" = "front",
): HTMLElement {
  const layer = doc.createElement("div");
  layer.className =
    layerMode === "behind"
      ? "layout-floating-images-layer layout-floating-images-layer-behind"
      : "layout-floating-images-layer";
  layer.style.position = "absolute";
  layer.style.top = "0";
  layer.style.left = "0";
  layer.style.right = "0";
  layer.style.bottom = "0";
  layer.style.pointerEvents = "none"; // Allow clicks to pass through
  // Behind layer: leave default stacking so content (rendered after) paints
  // above. Front layer: lift above content fragments.
  if (layerMode === "front") {
    layer.style.zIndex = "10";
  }

  for (const floatImg of floatingImages) {
    const container = doc.createElement("div");
    container.className = "layout-page-floating-image";
    container.style.position = "absolute";
    container.style.pointerEvents = "auto"; // Make images clickable
    container.style.top = `${floatImg.y}px`;
    container.style.left = `${floatImg.x}px`;
    writePaintedRange(container, floatImg.pmStart, floatImg.pmEnd);

    const img = doc.createElement("img");
    applySanitizedImageSrc(img, paintedImageSource(floatImg));
    img.style.width = `${floatImg.width}px`;
    img.style.height = `${floatImg.height}px`;
    img.style.display = "block";
    // A floating image is sized explicitly from its OOXML extent and may be
    // anchored so it bleeds into the page margin (e.g. a logo flush to the
    // right edge). Opt out of the global `img { max-width: 100% }` reset, which
    // would otherwise cap the width to the remaining content area and squash
    // the image against its fixed height. eigenpal/docx-editor#694.
    img.style.maxWidth = "none";
    img.style.maxHeight = "none";
    if (floatImg.alt) {
      img.alt = floatImg.alt;
    }
    if (floatImg.transform) {
      img.style.transform = floatImg.transform;
    }
    // eigenpal #424 (opacity render pipeline)
    if (hasImageVisualAttrs(floatImg)) {
      applyImageVisualAttrs(img, floatImg);
    }

    container.append(img);
    layer.append(container);
  }

  return layer;
}

/**
 * Render header or footer content
 */
function renderHeaderFooterContent(
  content: HeaderFooterContent,
  context: RenderContext,
  options: RenderPageOptions,
  layout: HeaderFooterLayoutInfo,
): HTMLElement {
  const doc = options.document ?? document;
  const containerEl = doc.createElement("div");
  containerEl.style.position = "relative";

  // Use content width from context if available, otherwise default to reasonable width
  const contentWidth = context.contentWidth ?? 600;

  // Collect floating images to render separately, with their paragraph's Y position
  const floatingImages: {
    src: string;
    preview?: PreviewDescriptor;
    width: number;
    height: number;
    alt?: string;
    /**
     * Opacity in [0, 1] from `<a:alphaModFix amt>`. Undefined / 1 means
     * fully opaque. eigenpal #424 (opacity render pipeline).
     */
    opacity?: number;
    brightness?: number;
    contrast?: number;
    /** Run-level PM position so the pointer pipeline can NodeSelect HF images. */
    pmStart?: number;
    pmEnd?: number;
    paragraphY: number; // Y position of the containing paragraph
    behindDoc?: boolean;
    position: {
      horizontal?: {
        relativeTo?: string;
        posOffset?: number;
        align?: string;
        alignment?: string;
      };
      vertical?: {
        relativeTo?: string;
        posOffset?: number;
        align?: string;
        alignment?: string;
      };
    };
  }[] = [];

  let cursorY = 0;
  // Pass `positioning: 'absolute'` so renderers (and downstream readers of
  // RenderContext) know the HF caller is supplying its own top/left, rather
  // than the body case where the layout engine assigns fragment coordinates.
  const hfContext: RenderContext = { ...context, positioning: "absolute" };
  const paragraphStartYByBlockId = new Map<ParagraphBlock["id"], number>();

  for (let i = 0; i < content.blocks.length; i++) {
    const block = content.blocks[i];
    const measure = content.measures[i];
    if (!block || !measure) {
      continue;
    }

    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      const paragraphBlock = block;
      const paragraphMeasure = measure;

      // Track the Y position where this paragraph starts
      const paragraphStartY = cursorY;
      paragraphStartYByBlockId.set(paragraphBlock.id, paragraphStartY);

      // Extract floating images and filter them from runs. Match the
      // body's classification (`isFloatingImageRun`) so images that are
      // floating by `wrapType`/`displayMode` alone — without an explicit
      // `<wp:positionH>`/`<wp:positionV>` — are still lifted out.
      // `renderParagraphFragment` skips them inline; without the matching
      // extraction here, a wrapped or behind header image without
      // explicit positioning would never render. Synthesize an empty
      // `position` for those runs; the float helpers fall through to a
      // paragraph-relative default.
      const inlineRuns: typeof paragraphBlock.runs = [];
      for (const run of paragraphBlock.runs) {
        if (run.kind === "image" && (isFloatingImageRun(run) || run.position)) {
          floatingImages.push({
            src: run.src,
            ...(run.preview ? { preview: run.preview } : {}),
            width: run.width,
            height: run.height,
            ...(run.alt !== undefined ? { alt: run.alt } : {}),
            // eigenpal #424 (opacity render pipeline). `!= null` so a PM
            // null schema default doesn't leak into the HF floating-image
            // collector.
            ...(run.opacity != null ? { opacity: run.opacity } : {}),
            ...(run.brightness != null ? { brightness: run.brightness } : {}),
            ...(run.contrast != null ? { contrast: run.contrast } : {}),
            ...(run.pmStart !== undefined ? { pmStart: run.pmStart } : {}),
            ...(run.pmEnd !== undefined ? { pmEnd: run.pmEnd } : {}),
            paragraphY: paragraphStartY,
            behindDoc: run.wrapType === "behind",
            position: run.position ?? {},
          });
        } else {
          // Keep non-floating runs for inline rendering
          inlineRuns.push(run);
        }
      }

      // Create a modified paragraph block without floating images
      const inlineBlock: ParagraphBlock = {
        ...paragraphBlock,
        runs: inlineRuns,
      };

      // Create a synthetic fragment for the paragraph
      const syntheticFragment: ParagraphFragment = {
        kind: "paragraph",
        blockId: paragraphBlock.id,
        x: 0,
        y: cursorY,
        width: contentWidth,
        height: paragraphMeasure.totalHeight,
        fromLine: 0,
        toLine: paragraphMeasure.lines.length,
      };

      const fragEl = renderParagraphFragment(
        syntheticFragment,
        inlineBlock,
        paragraphMeasure,
        hfContext,
        { document: doc },
      );

      // `paragraphMeasure.totalHeight` includes `spaceBefore + lines +
      // spaceAfter`, but `renderParagraphFragment` paints its first line at
      // the fragment top. The body's layout engine compensates by setting
      // `fragment.y = cursorY + spaceBefore` (see core/layout-engine
      // `addFragment`). Mirror that here so authored `w:spacing w:before`
      // visually pushes the first line down instead of being swallowed.
      // Only honor *explicit* spaceBefore: `normalizeHeaderFooterMeasureBlocks`
      // strips inherited (style-only) spacing from the measurement copy
      // (#380), so totalHeight already excludes it; offsetting by inherited
      // spaceBefore would shift the line below its reserved space and break
      // cursorY accumulation for following paragraphs.
      const explicitBefore =
        paragraphBlock.attrs?.spacingExplicit?.before === true;
      const spaceBefore = explicitBefore
        ? (paragraphBlock.attrs?.spacing?.before ?? 0)
        : 0;
      fragEl.style.position = "absolute";
      fragEl.style.top = `${cursorY + spaceBefore}px`;
      fragEl.style.left = "0";
      fragEl.style.width = `${contentWidth}px`;

      containerEl.append(fragEl);
      cursorY += paragraphMeasure.totalHeight;
    } else if (block.kind === "table" && measure.kind === "table") {
      // HF tables don't paginate — synthetic fragment covers all rows.
      const syntheticFragment: TableFragment = {
        kind: "table",
        blockId: block.id,
        x: 0,
        y: cursorY,
        width: measure.totalWidth,
        height: measure.totalHeight,
        fromRow: 0,
        toRow: measure.rows.length,
        ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
        ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
      };
      const fragEl = renderTableFragment(
        syntheticFragment,
        block,
        measure,
        hfContext,
        {
          document: doc,
        },
      );

      // Floating tables (`<w:tblpPr>`) opt out of the cursorY flow. They
      // anchor at (tblpX, tblpY) per ECMA-376 §17.4.57 and don't advance
      // cursorY. Inline tables stack within the HF container at cursorY.
      // `renderTableFragment` already sets `position: absolute` on its
      // returned element; we re-assert it here for parity with the
      // paragraph branch and so future changes to renderTableFragment
      // don't silently break HF positioning.
      if (block.floating) {
        const { left, top } = resolveHeaderFooterFloatingTablePosition(
          block.floating,
          measure,
          layout,
          cursorY,
        );
        fragEl.style.position = "absolute";
        fragEl.style.top = `${top}px`;
        fragEl.style.left = `${left}px`;
        containerEl.append(fragEl);
        // No cursorY advance — surrounding HF blocks flow as if the
        // floating table weren't there (Word semantics for unwrapped
        // floating tables).
      } else {
        // Inline header/footer tables resolve `w:jc` / `w:tblInd` through the
        // same owner as the body pagination path, so one placement rule covers
        // both stories.
        const inlineLeft = resolveTableInlineOffset({
          table: block,
          frameWidth: contentWidth,
          tableWidth: measure.totalWidth,
        });
        fragEl.style.position = "absolute";
        fragEl.style.top = `${cursorY}px`;
        fragEl.style.left = `${inlineLeft}px`;
        containerEl.append(fragEl);
        cursorY += measure.totalHeight;
      }
    } else if (block.kind === "textBox" && measure.kind === "textBox") {
      // The unified pipeline extracts top-level text boxes inside H/F as
      // their own block. `renderTextBoxFragment` sets `position: absolute`
      // internally; we only supply top/left so it anchors at cursorY.
      // Use the *measured* width (not contentWidth): measureBlocks computed
      // `measure.width` and the cached `innerMeasures` against the authored
      // text box width, so passing contentWidth would cause the outer box
      // to be the wrong size and force inner re-wrap inconsistent with the
      // measure cache.
      const syntheticFragment: TextBoxFragment = {
        kind: "textBox",
        blockId: block.id,
        x: 0,
        y: cursorY,
        width: measure.width,
        height: measure.height,
        ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
        ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
      };
      const fragEl = renderTextBoxFragment(
        syntheticFragment,
        block,
        measure,
        hfContext,
        {
          document: doc,
          renderTable: renderNestedTable,
        },
      );
      const anchorBlockId = Reflect.get(block, TEXT_BOX_ANCHOR_BLOCK_ID);
      const paragraphY =
        block.position?.vertical?.relativeTo === "paragraph" &&
        typeof anchorBlockId === "string"
          ? (paragraphStartYByBlockId.get(anchorBlockId) ?? cursorY)
          : cursorY;
      const textBoxTop = block.position
        ? resolveHeaderFooterFloatTop(
            {
              height: measure.height,
              paragraphY,
              position: block.position,
            },
            layout,
          )
        : cursorY;
      fragEl.style.top = `${textBoxTop}px`;
      // Honor the anchor's horizontal position (e.g. centered relative to the
      // page) instead of pinning the box to the left. Vertical page/margin
      // anchors use the same resolver as floating H/F images so positioned
      // text boxes do not fall back to the H/F flow cursor.
      fragEl.style.left = resolveHeaderFooterFloatLeft(
        measure.width,
        block.position?.horizontal,
        layout,
      );
      if (block.widthMode === "intrinsic") {
        const horizontalPosition =
          resolveHeaderFooterIntrinsicFrameHorizontalPosition(
            block.position?.horizontal,
            layout,
          );
        fragEl.style.width = "max-content";
        fragEl.style.left = horizontalPosition.left;
        fragEl.style.transform = horizontalPosition.transform ?? "";
      }
      if (block.wrapType === "behind") {
        fragEl.style.zIndex = "-1";
      }
      containerEl.append(fragEl);
      if (!isPositionedHeaderFooterTextBoxBlock(block)) {
        cursorY += measure.height;
      }
    }
  }

  // Render floating images with absolute positioning
  for (const floatImg of floatingImages) {
    const img = doc.createElement("img");
    applySanitizedImageSrc(img, paintedImageSource(floatImg));
    img.width = floatImg.width;
    img.height = floatImg.height;
    if (floatImg.alt) {
      img.alt = floatImg.alt;
    }
    // Mark as a click-resolvable image fragment so the pointer pipeline's
    // `findImageElement` matches it. Without these markers an anchored HF
    // image rendered here would fall through to the generic HF text-click
    // branch and no NodeSelection could be created on the HF view
    // (Codex #487 P2 follow-up: 20:52 review).
    img.classList.add("layout-run", "layout-run-image");
    writePaintedRange(img, floatImg.pmStart, floatImg.pmEnd);

    img.style.position = "absolute";
    img.style.display = "block";
    // Header/footer images can intentionally extend beyond the text area.
    // Override global img resets (for example max-width: 100%) so the DOCX
    // anchor extent is honored instead of shrinking to the header/footer box.
    img.style.width = `${floatImg.width}px`;
    img.style.height = `${floatImg.height}px`;
    img.style.maxWidth = "none";
    img.style.maxHeight = "none";

    // behindDoc images render behind text (full-page letterhead backgrounds)
    if (floatImg.behindDoc) {
      img.style.zIndex = "-1";
    }
    // eigenpal #424 (opacity render pipeline)
    if (hasImageVisualAttrs(floatImg)) {
      applyImageVisualAttrs(img, floatImg);
    }

    applyHeaderFooterFloatHorizontalPosition(img, floatImg, layout);
    img.style.top = `${resolveHeaderFooterFloatTop(floatImg, layout)}px`;

    containerEl.append(img);
  }

  return containerEl;
}

function isPositionedHeaderFooterTextBoxBlock(block: TextBoxBlock): boolean {
  if (block.displayMode === "block" || block.displayMode === "inline") {
    return false;
  }
  return isFloatingTextBoxBlock(block);
}

/**
 * Calculate the painter's actual footnote-area height in pixels:
 * separator slot + per-footnote content (or fallback line) + per-footnote
 * `marginBottom` spacing the painter applies in `renderFootnoteArea`. Used
 * to clamp the paginator's reservation if it under-estimated, so dense
 * stacks never overflow past the page bottom. Mirrors the upstream helper
 * from eigenpal/docx-editor#485, extended for folio's fallback rendering
 * and any wrapper margin so the helper matches the painted stack.
 */
export function calculateFootnoteAreaRenderHeight(
  footnotes: FootnoteRenderItem[],
  windows?: readonly FootnoteWindow[],
  separator: FootnoteSeparatorBand = DEFAULT_FOOTNOTE_SEPARATOR_BAND,
): number {
  let height = separator.height;
  for (const fn of footnotes) {
    const noteWindow = windowOfNote(windows, fn.noteId);
    const entryHeight = noteWindow
      ? noteWindow.to - noteWindow.from
      : (fn.content?.height ?? FOOTNOTE_FALLBACK_LINE_HEIGHT);
    height += entryHeight + FOOTNOTE_ENTRY_MARGIN_BOTTOM;
  }
  return height;
}

/** A note separator rule: the canvas ink colour, `NOTE_SEPARATOR_RULE_THICKNESS` high. */
function applyNoteSeparatorRuleStyles(
  element: HTMLElement,
  width: number,
): void {
  element.style.width = `${width}px`;
  element.style.height = `${NOTE_SEPARATOR_RULE_THICKNESS}px`;
  element.style.backgroundColor = "var(--doc-canvas-text, #000)";
}

/** The separator rules of a note area that flows with the body (endnotes). */
function renderFlowedNoteSeparators(
  page: Page,
  contentEl: HTMLElement,
  doc: Document,
): void {
  for (const rule of page.noteSeparators ?? []) {
    const ruleEl = doc.createElement("div");
    ruleEl.className = "layout-note-separator";
    applyNoteSeparatorRuleStyles(ruleEl, rule.width);
    ruleEl.style.position = "absolute";
    ruleEl.style.left = `${rule.x - page.margins.left}px`;
    ruleEl.style.top = `${rule.y - page.margins.top}px`;
    ruleEl.style.pointerEvents = "none";
    contentEl.append(ruleEl);
  }
}

/**
 * How much of the column the rule over a page's footnotes spans: a third for
 * the separator, all of it for the continuation separator that opens an area
 * whose first note continues from an earlier page.
 */
export function footnoteAreaSeparatorWidthFraction(
  firstNoteId: number | undefined,
  windows: readonly FootnoteWindow[] | undefined,
): number {
  const continued = windows?.some(
    ({ noteId, from }) => noteId === firstNoteId && from > 0,
  );
  return continued ? 1 : NOTE_SEPARATOR_WIDTH_FRACTION;
}

/**
 * Render the footnote area at the bottom of a page.
 * Includes a separator line (a third of the width, the full width when the
 * area opens with a continued note) and footnote entries.
 */
export function renderFootnoteArea(
  footnotes: FootnoteRenderItem[],
  contentWidth: number,
  doc: Document,
  context?: RenderContext,
  windows?: readonly FootnoteWindow[],
  separatorBand: FootnoteSeparatorBand = DEFAULT_FOOTNOTE_SEPARATOR_BAND,
): HTMLElement {
  const container = doc.createElement("div");
  container.className = "layout-footnote-area";
  container.style.width = `${contentWidth}px`;

  // Separator line (a third of the width). Margins derive from the separator
  // band so the painted separator slot matches the paginator's reservation.
  const separator = doc.createElement("div");
  applyNoteSeparatorRuleStyles(
    separator,
    contentWidth *
      footnoteAreaSeparatorWidthFraction(footnotes[0]?.noteId, windows),
  );
  separator.style.marginTop = `${separatorBand.ruleTop}px`;
  separator.style.marginBottom = `${
    separatorBand.height - separatorBand.ruleTop - NOTE_SEPARATOR_RULE_THICKNESS
  }px`;
  container.append(separator);

  // Render each footnote
  for (const fn of footnotes) {
    const fnEl = doc.createElement("div");
    if (fn.noteId !== undefined) {
      fnEl.dataset["noteKind"] = "footnote";
      fnEl.dataset["noteId"] = String(fn.noteId);
    }
    fnEl.style.marginBottom = `${FOOTNOTE_ENTRY_MARGIN_BOTTOM}px`;
    fnEl.style.color = "var(--doc-canvas-text, #000)";

    if (fn.content) {
      const contentEl = renderFootnoteContent(
        fn,
        contentWidth,
        doc,
        context,
        windowOfNote(windows, fn.noteId),
      );
      fnEl.append(contentEl);
    } else {
      fnEl.style.fontSize = "10px";
      fnEl.style.lineHeight = `${FOOTNOTE_FALLBACK_LINE_HEIGHT / 10}`;

      const sup = doc.createElement("sup");
      sup.textContent = fn.displayNumber;
      sup.style.fontSize = "7px";
      sup.style.marginRight = "2px";
      fnEl.append(sup);

      const textNode = doc.createTextNode(` ${fn.text ?? ""}`);
      fnEl.append(textNode);
    }

    container.append(fnEl);
  }

  return container;
}

function renderFootnoteContent(
  footnote: FootnoteRenderItem,
  contentWidth: number,
  doc: Document,
  context?: RenderContext,
  noteWindow?: FootnoteWindow,
): HTMLElement {
  const content = footnote.content;
  if (!content) {
    panic("Missing structured footnote content");
  }

  const wrapper = doc.createElement("div");
  wrapper.className = "layout-footnote-content";
  wrapper.style.position = "relative";
  wrapper.style.width = `${contentWidth}px`;
  wrapper.style.height = `${content.height}px`;
  const shown = noteWindow ? doc.createElement("div") : wrapper;
  if (noteWindow) {
    // The whole note is laid out; this page shows the band between two lines.
    shown.className = "layout-footnote-window";
    shown.style.position = "relative";
    shown.style.overflow = "hidden";
    shown.style.width = `${contentWidth}px`;
    shown.style.height = `${noteWindow.to - noteWindow.from}px`;
    wrapper.style.top = `${-noteWindow.from}px`;
    shown.append(wrapper);
  }

  const renderContext: RenderContext = {
    pageNumber: context?.pageNumber ?? 0,
    ...(context?.pageNumberFormat === undefined
      ? {}
      : { pageNumberFormat: context.pageNumberFormat }),
    totalPages: context?.totalPages ?? 0,
    section: context?.section ?? "body",
    contentWidth,
    inlinePictureSizing: "textColumnFit",
    inlinePictureViewport: { left: 0, right: contentWidth },
    inlinePictureOriginX: 0,
  };

  let y = 0;
  for (let index = 0; index < content.blocks.length; index++) {
    const block = content.blocks[index];
    const measure = content.measures[index];
    if (!block || !measure) {
      continue;
    }
    const prevBlock = content.blocks[index - 1];
    const nextBlock = content.blocks[index + 1];
    const prevParagraph: ParagraphGroupNeighbor | undefined =
      prevBlock?.kind === "paragraph"
        ? { block: prevBlock, gapPx: 0 }
        : undefined;
    const nextParagraph: ParagraphGroupNeighbor | undefined =
      nextBlock?.kind === "paragraph"
        ? { block: nextBlock, gapPx: 0 }
        : undefined;

    const blockEl = renderFootnoteBlock(
      block,
      measure,
      contentWidth,
      y,
      renderContext,
      doc,
      prevParagraph,
      nextParagraph,
    );
    if (!blockEl) {
      continue;
    }
    wrapper.append(blockEl);
    y += getFootnoteMeasureHeight(measure);
  }

  return shown;
}

function renderFootnoteBlock(
  block: FlowBlock,
  measure: Measure,
  contentWidth: number,
  y: number,
  context: RenderContext,
  doc: Document,
  prevParagraph?: ParagraphGroupNeighbor,
  nextParagraph?: ParagraphGroupNeighbor,
): HTMLElement | null {
  const renderBlock = stripFlowBlockPmAnchors(block);

  if (renderBlock.kind === "paragraph" && measure.kind === "paragraph") {
    const fragment: ParagraphFragment = {
      kind: "paragraph",
      blockId: renderBlock.id,
      x: 0,
      y,
      width: contentWidth,
      height: measure.totalHeight,
      fromLine: 0,
      toLine: measure.lines.length,
    };
    const element = renderParagraphFragment(
      fragment,
      renderBlock,
      measure,
      context,
      {
        document: doc,
        ...(prevParagraph !== undefined ? { prevParagraph } : {}),
        ...(nextParagraph !== undefined ? { nextParagraph } : {}),
      },
    );
    positionFootnoteBlock(element, y, contentWidth, measure.totalHeight);
    return element;
  }

  if (renderBlock.kind === "table" && measure.kind === "table") {
    const fragment: TableFragment = {
      kind: "table",
      blockId: renderBlock.id,
      x: 0,
      y,
      width: measure.totalWidth,
      height: measure.totalHeight,
      fromRow: 0,
      toRow: renderBlock.rows.length,
    };
    const element = renderTableFragment(
      fragment,
      renderBlock,
      measure,
      context,
      {
        document: doc,
      },
    );
    positionFootnoteBlock(element, y, measure.totalWidth, measure.totalHeight);
    return element;
  }

  if (renderBlock.kind === "image" && measure.kind === "image") {
    const fragment: ImageFragment = {
      kind: "image",
      blockId: renderBlock.id,
      x: 0,
      y,
      width: measure.width,
      height: measure.height,
    };
    const element = renderImageFragment(
      fragment,
      renderBlock,
      measure,
      context,
      {
        document: doc,
      },
    );
    positionFootnoteBlock(element, y, measure.width, measure.height);
    return element;
  }

  if (renderBlock.kind === "textBox" && measure.kind === "textBox") {
    const fragment: TextBoxFragment = {
      kind: "textBox",
      blockId: renderBlock.id,
      x: 0,
      y,
      width: measure.width,
      height: measure.height,
    };
    const element = renderTextBoxFragment(
      fragment,
      renderBlock,
      measure,
      context,
      {
        document: doc,
        renderTable: renderNestedTable,
      },
    );
    positionFootnoteBlock(element, y, measure.width, measure.height);
    return element;
  }

  return null;
}

function positionFootnoteBlock(
  element: HTMLElement,
  top: number,
  width: number,
  height: number,
): void {
  element.style.position = "absolute";
  element.style.left = "0";
  element.style.top = `${top}px`;
  element.style.width = `${width}px`;
  element.style.height = `${height}px`;
}

function getFootnoteMeasureHeight(measure: Measure): number {
  if (measure.kind === "paragraph" || measure.kind === "table") {
    return measure.totalHeight;
  }
  if (measure.kind === "image" || measure.kind === "textBox") {
    return measure.height;
  }
  return 0;
}

/**
 * Render a single page to DOM
 *
 * @param page - The page to render
 * @param context - Rendering context
 * @param options - Rendering options
 * @returns The page DOM element
 */
export function renderPage(
  page: Page,
  context: RenderContext,
  options: RenderPageOptions = {},
): HTMLElement {
  const doc = options.document ?? document;

  const painted = options.paintPage?.({ page, context, options });
  if (painted) {
    return painted;
  }

  // Create page container
  const pageEl = doc.createElement("div");
  pageEl.className = options.pageClassName ?? PAGE_CLASS_NAMES.page;
  pageEl.dataset["pageNumber"] = String(page.number);

  applyPageStyles(pageEl, page.size.w, page.size.h, options);
  const pageBorderEl = renderPageBorderOverlay(page, options, doc);
  let watermarkEl: HTMLElement | null = null;
  if (options.watermark) {
    watermarkEl = renderWatermarkLayer(options.watermark, page, doc, {
      ...(options.watermarkImageSrc !== undefined
        ? { imageSrc: options.watermarkImageSrc }
        : {}),
      ...(options.embeddedFontFamilyMap
        ? { embeddedFontFamilyMap: options.embeddedFontFamilyMap }
        : {}),
      ...(options.documentFontFacts
        ? { documentFontFacts: options.documentFontFacts }
        : {}),
    });
  }

  // Create content area
  const contentEl = doc.createElement("div");
  contentEl.className = PAGE_CLASS_NAMES.content;
  applyContentAreaStyles(contentEl, page);

  // Calculate content width for justify alignment
  const contentWidth = page.size.w - page.margins.left - page.margins.right;

  // PHASE 1: Extract all floating images from paragraphs on this page
  const allFloatingImages: PageFloatingImage[] = [];
  const floatingRects: FloatingExclusionRect[] = [];
  const scopedFloatingRects: ScopedFloatingRect[] = [];
  const pageGeometry: PageGeometry = {
    pageWidth: page.size.w,
    pageHeight: page.size.h,
    marginLeft: page.margins.left,
    marginTop: page.margins.top,
    marginRight: page.margins.right,
    marginBottom: page.margins.bottom,
    ...(page.authoredMargins ? { authoredMargins: page.authoredMargins } : {}),
    contentWidth,
    contentHeight: page.size.h - page.margins.top - page.margins.bottom,
  };

  for (const fragment of page.fragments) {
    if (fragment.kind === "paragraph" && options.blockLookup) {
      const blockData = options.blockLookup.get(String(fragment.blockId));
      if (blockData?.block.kind === "paragraph") {
        const paragraphBlock = blockData.block as ParagraphBlock;
        // Fragment Y is relative to page top, we need it relative to content area
        const contentRelativeY = fragment.y - page.margins.top;
        const extracted = extractFloatingImagesFromParagraph(
          paragraphBlock,
          contentRelativeY,
          pageGeometry,
        );
        allFloatingImages.push(...extracted);

        // Note: topAndBottom images are handled by measureParagraph as block images
        // (they get their own line). No exclusion zones needed for them.
      }
    }
  }

  // Collect floating image exclusion rectangles. wrapNone images (`behind`,
  // `inFront`) and `topAndBottom` block images do NOT shrink line widths —
  // they're filtered out here so text measurement ignores them. Without this,
  // a behindDoc letterhead would carve a vertical column out of body text.
  for (const img of allFloatingImages) {
    if (!img.affectsTextWrap) {
      continue;
    }
    floatingRects.push({
      side: img.side,
      x: img.x,
      y: img.y,
      width: img.width,
      height: img.height,
      distTop: img.distTop,
      distBottom: img.distBottom,
      distLeft: img.distLeft,
      distRight: img.distRight,
      ...(img.wrapText !== undefined ? { wrapText: img.wrapText } : {}),
      ...(img.wrapType !== undefined ? { wrapType: img.wrapType } : {}),
    });
  }

  // Collect floating table exclusion rectangles
  if (options.blockLookup) {
    for (
      let fragmentIndex = 0;
      fragmentIndex < page.fragments.length;
      fragmentIndex++
    ) {
      const fragment = page.fragments[fragmentIndex]!; // SAFETY: bounded by page.fragments.length
      if (fragment.kind !== "table") {
        continue;
      }
      const blockData = options.blockLookup.get(String(fragment.blockId));
      if (blockData?.block.kind !== "table") {
        continue;
      }
      const tableBlock = blockData.block as TableBlock;
      const floating = tableBlock.floating;
      if (!floating) {
        continue;
      }

      const contentX = fragment.x - page.margins.left;
      const contentY = fragment.y - page.margins.top;

      const distTop = floating.topFromText ?? 0;
      const distBottom = floating.bottomFromText ?? 0;
      const distLeft = floating.leftFromText ?? 12;
      const distRight = floating.rightFromText ?? 12;

      const side = contentX < contentWidth / 2 ? "left" : "right";

      const rect: FloatingExclusionRect = {
        side,
        x: contentX,
        y: contentY,
        width: fragment.width,
        height: fragment.height,
        distTop,
        distBottom,
        distLeft,
        distRight,
      };
      if (
        floatingTableReservesBand({
          contentX,
          tableWidth: fragment.width,
          contentWidth,
          distLeft,
          distRight,
        })
      ) {
        rect.wrapType = "topAndBottom";
      }
      if (floating.vertAnchor === "text") {
        scopedFloatingRects.push({
          startsAtFragmentIndex: fragmentIndex,
          rect,
        });
      } else {
        floatingRects.push(rect);
      }
    }
  }

  // Collect floating text-box exclusion rectangles (eigenpal #474).
  // The text-box paint already exists; this only adds the measurement-side
  // contribution so body text wraps around anchored boxes instead of
  // running underneath them.
  if (options.blockLookup) {
    for (
      let fragmentIndex = 0;
      fragmentIndex < page.fragments.length;
      fragmentIndex++
    ) {
      const fragment = page.fragments[fragmentIndex]!; // SAFETY: fragmentIndex < page.fragments.length
      if (fragment.kind !== "textBox") {
        continue;
      }
      const blockData = options.blockLookup.get(String(fragment.blockId));
      if (blockData?.block.kind !== "textBox") {
        continue;
      }
      const textBoxBlock = blockData.block as TextBoxBlock;
      if (!isFloatingTextBoxBlock(textBoxBlock)) {
        continue;
      }
      // topAndBottom reserves a full-width band (text flows above/below);
      // side-wrap types reserve a side exclusion. Both push a rect — the band
      // is distinguished by `wrapType` in rectsToFloatingZones. eigenpal #694.
      const reservesBand = floatingTextBoxReservesBand(textBoxBlock);
      if (!reservesBand && !floatingTextBoxWrapsText(textBoxBlock)) {
        continue;
      }

      const contentX = fragment.x - page.margins.left;
      const contentY = fragment.y - page.margins.top;

      const distTop = textBoxBlock.distTop ?? 0;
      const distBottom = textBoxBlock.distBottom ?? 0;
      const distLeft = textBoxBlock.distLeft ?? 12;
      const distRight = textBoxBlock.distRight ?? 12;

      // Side hints which margin the rect blocks when `wrapText` falls back to
      // `rect.side`. Prefer the explicit cssFloat over the X heuristic so a
      // right-floated box hugging the centre still produces a right-side rect.
      let side: "left" | "right" =
        contentX < contentWidth / 2 ? "left" : "right";
      if (textBoxBlock.cssFloat === "left") {
        side = "left";
      } else if (textBoxBlock.cssFloat === "right") {
        side = "right";
      }

      const rect: FloatingExclusionRect = {
        side,
        x: contentX,
        y: contentY,
        width: fragment.width,
        height: fragment.height,
        distTop,
        distBottom,
        distLeft,
        distRight,
      };
      if (textBoxBlock.wrapText !== undefined) {
        rect.wrapText = textBoxBlock.wrapText;
      }
      if (textBoxBlock.wrapType !== undefined) {
        rect.wrapType = textBoxBlock.wrapType;
      }
      if (reservesBand) {
        scopedFloatingRects.push({
          startsAtFragmentIndex: fragmentIndex,
          rect,
        });
      } else {
        floatingRects.push(rect);
      }
    }
  }

  // PHASE 2: Convert floating rects to per-image measurement zones
  const floatingZones: FloatingImageZone[] =
    floatingRects.length > 0
      ? rectsToFloatingZones(floatingRects, contentWidth)
      : [];
  const scopedFloatingZones: ScopedFloatingZone[] = scopedFloatingRects.flatMap(
    ({ startsAtFragmentIndex, rect }) =>
      rectsToFloatingZones([rect], contentWidth).map((zone) => ({
        startsAtFragmentIndex,
        zone,
      })),
  );

  // PHASE 3a: Render behindDoc images first so they paint below body text.
  // Front-layer images (everything else) are appended after fragments below
  // so they overlay content as Word does for `inFront` and side-wrapped
  // images.
  const behindFloatingImages = allFloatingImages.filter((img) => img.behindDoc);
  const frontFloatingImages = allFloatingImages.filter((img) => !img.behindDoc);
  if (behindFloatingImages.length > 0) {
    const behindLayer = renderFloatingImagesLayer(
      behindFloatingImages,
      doc,
      "behind",
    );
    contentEl.append(behindLayer);
  }

  // PHASE 4: Render each fragment with floating image awareness
  const getFragmentBlock = (
    frag: Fragment | undefined,
  ): FlowBlock | undefined =>
    frag && options.blockLookup && frag.blockId
      ? options.blockLookup.get(String(frag.blockId))?.block
      : undefined;

  const renderedInlineImageKeysByBlock = new Map<string, Set<string>>();
  const paperPictureViewport = { left: 0, right: page.size.w };
  const pictureColumns = pageHorizontalColumns({
    layout: page.columns,
    contentLeft: page.margins.left,
    contentWidth,
  });

  for (let i = 0; i < page.fragments.length; i++) {
    const fragment = page.fragments[i]!; // SAFETY: i < page.fragments.length
    let fragmentEl: HTMLElement;
    const fragmentBlock = options.blockLookup?.get(
      String(fragment.blockId),
    )?.block;
    const inlinePictureViewport =
      fragment.kind === "paragraph" && fragmentBlock?.kind === "paragraph"
        ? paragraphInlinePictureViewport({
            block: fragmentBlock,
            fragment,
            paper: paperPictureViewport,
            columns: pictureColumns,
          })
        : undefined;
    const fragmentContext = {
      ...context,
      section: "body" as const,
      contentWidth,
      inlinePictureSizing: "authoredExtent" as const,
      ...(inlinePictureViewport === undefined ? {} : { inlinePictureViewport }),
      inlinePictureOriginX: fragment.x,
    };

    // Calculate fragment's Y position relative to content area (for per-line margin calculation)
    const fragmentContentY = fragment.y - page.margins.top;

    // If we have block lookup, try to render full content based on fragment type
    if (options.blockLookup && fragment.blockId) {
      const blockData = options.blockLookup.get(String(fragment.blockId));

      if (
        fragment.kind === "paragraph" &&
        blockData?.block.kind === "paragraph" &&
        blockData.measure.kind === "paragraph"
      ) {
        const paragraphBlock = blockData.block as ParagraphBlock;
        const prevFragment = i > 0 ? page.fragments[i - 1] : undefined;
        const nextFragment =
          i + 1 < page.fragments.length ? page.fragments[i + 1] : undefined;
        const prevParagraph = adjacentParagraphNeighbor(
          fragment,
          prevFragment,
          getFragmentBlock(prevFragment),
          "prev",
        );
        const nextParagraph = adjacentParagraphNeighbor(
          fragment,
          nextFragment,
          getFragmentBlock(nextFragment),
          "next",
        );
        const blockKey = String(fragment.blockId);
        let renderedInlineImageKeys =
          renderedInlineImageKeysByBlock.get(blockKey);
        if (!renderedInlineImageKeys) {
          renderedInlineImageKeys = new Set<string>();
          renderedInlineImageKeysByBlock.set(blockKey, renderedInlineImageKeys);
        }

        // Re-measure paragraph with floating zones for text wrapping
        let paragraphMeasure = blockData.measure as ParagraphMeasure;
        const fragmentFloatingZones = floatingZonesForFragment(
          floatingZones,
          scopedFloatingZones,
          i,
        );
        if (
          fragmentFloatingZones.length > 0 &&
          !hasSettledRaisedTableWrap(paragraphMeasure)
        ) {
          paragraphMeasure = measureParagraph(paragraphBlock, contentWidth, {
            floatingZones: fragmentFloatingZones,
            paragraphYOffset: fragmentContentY,
          });
        }

        fragmentEl = renderParagraphFragment(
          fragment as ParagraphFragment,
          paragraphBlock,
          paragraphMeasure,
          fragmentContext,
          {
            document: doc,
            fragmentContentY,
            ...(prevParagraph !== undefined ? { prevParagraph } : {}),
            ...(nextParagraph !== undefined ? { nextParagraph } : {}),
            renderedInlineImageKeys,
          },
        );
      } else if (
        fragment.kind === "table" &&
        blockData?.block.kind === "table" &&
        blockData.measure.kind === "table"
      ) {
        fragmentEl = renderTableFragment(
          fragment as TableFragment,
          blockData.block as TableBlock,
          blockData.measure as TableMeasure,
          fragmentContext,
          { document: doc, pageGeometry },
        );
      } else if (
        fragment.kind === "image" &&
        blockData?.block.kind === "image" &&
        blockData.measure.kind === "image"
      ) {
        fragmentEl = renderImageFragment(
          fragment as ImageFragment,
          blockData.block as ImageBlock,
          blockData.measure as ImageMeasure,
          fragmentContext,
          { document: doc },
        );
      } else if (
        fragment.kind === "textBox" &&
        blockData?.block.kind === "textBox" &&
        blockData.measure.kind === "textBox"
      ) {
        fragmentEl = renderTextBoxFragment(
          fragment as TextBoxFragment,
          blockData.block as TextBoxBlock,
          blockData.measure as TextBoxMeasure,
          fragmentContext,
          { document: doc, renderTable: renderNestedTable },
        );
      } else {
        // Fallback to placeholder
        fragmentEl = renderFragment(fragment, fragmentContext, {
          document: doc,
        });
      }
    } else {
      // Use placeholder when no blockLookup
      fragmentEl = renderFragment(fragment, fragmentContext, { document: doc });
    }

    applyFragmentStyles(fragmentEl, fragment, {
      left: page.margins.left,
      top: page.margins.top,
    });
    // A flowed endnote is its own story: a double-click on it edits the note.
    const noteStory = options.blockLookup?.get(
      String(fragment.blockId),
    )?.noteStory;
    if (noteStory) {
      fragmentEl.dataset["noteKind"] = noteStory.kind;
      fragmentEl.dataset["noteId"] = String(noteStory.noteId);
    }
    contentEl.append(fragmentEl);
  }

  // PHASE 3b: Render front-layer floating images after text fragments so
  // wrapNone `inFront` images and side-wrapped images paint above body text
  // — matching Word's anchor stacking semantics.
  if (frontFloatingImages.length > 0) {
    const frontLayer = renderFloatingImagesLayer(
      frontFloatingImages,
      doc,
      "front",
    );
    contentEl.append(frontLayer);
  }

  // Render column separator lines between columns (when w:sep is set)
  if (page.columns && page.columns.separator && page.columns.count > 1) {
    const colCount = page.columns.count;
    const colGap = page.columns.gap;
    const colWidth = (contentWidth - (colCount - 1) * colGap) / colCount;
    const contentHeight = page.size.h - page.margins.top - page.margins.bottom;

    for (let col = 0; col < colCount - 1; col++) {
      const lineX = (col + 1) * colWidth + col * colGap + colGap / 2;
      const line = doc.createElement("div");
      line.style.position = "absolute";
      line.style.left = `${lineX}px`;
      line.style.top = "0";
      line.style.height = `${contentHeight}px`;
      line.style.width = "0.5px";
      line.style.backgroundColor = "var(--doc-canvas-text, #000)";
      line.style.pointerEvents = "none";
      contentEl.append(line);
    }
  }

  renderFlowedNoteSeparators(page, contentEl, doc);

  // Render footnote area at the bottom of the content area (above footer)
  if (options.footnoteArea && options.footnoteArea.length > 0) {
    const fnAreaEl = renderFootnoteArea(
      options.footnoteArea,
      contentWidth,
      doc,
      context,
      page.footnoteWindows,
      footnoteSeparatorBandOf(page),
    );
    fnAreaEl.style.position = "absolute";
    // Position at page bottom minus bottom margin (bottom of content
    // area). Clamp the reservation upward to the painter's calculated
    // area height so a dense stack of footnotes that under-reserved by
    // a few pixels still ends at the page bottom rather than spilling
    // past it; clamp the resulting top to `-page.margins.top` so an
    // oversized area cannot escape above the page entirely.
    // eigenpal/docx-editor#485.
    const reservedHeight = Math.max(
      page.footnoteReservedHeight ?? 0,
      calculateFootnoteAreaRenderHeight(
        options.footnoteArea,
        page.footnoteWindows,
        footnoteSeparatorBandOf(page),
      ),
    );
    const contentAreaBottom =
      page.size.h - page.margins.bottom - page.margins.top;
    fnAreaEl.style.top = `${Math.max(-page.margins.top, contentAreaBottom - reservedHeight)}px`;
    fnAreaEl.style.left = "0";
    fnAreaEl.style.right = "0";
    contentEl.append(fnAreaEl);
  }

  // Header and footer pictures and text boxes set behind text, lifted out of
  // their clipped slots onto the page, at the bottom of the header and footer
  // layer.
  const headerFooterBehindEls: HTMLElement[] = [];
  const headerFooterSlotEls: HTMLElement[] = [];

  // Render header area (always rendered for hover hint / double-click target)
  {
    const defaultHeaderDistance = 48;
    const headerDistance =
      options.headerDistance ?? page.margins.header ?? defaultHeaderDistance;
    const headerContentWidth =
      page.size.w - page.margins.left - page.margins.right;
    const availableHeaderHeight = Math.max(
      page.margins.top - headerDistance,
      48,
    );
    const headerVisualTop = options.headerContent?.visualTop ?? 0;
    const headerVisualBottom =
      options.headerContent?.visualBottom ?? options.headerContent?.height ?? 0;
    // The interactive box height tracks the in-flow band (`height`), NOT the
    // float-inclusive `visualBottom`. A page/margin-anchored shape (e.g. a
    // full-page letterhead in a header) overflows the band visually but must
    // not inflate the box, which would then sit over the body and intercept its
    // clicks. The floating content still paints (overflow stays visible below)
    // and is made non-interactive in normal mode via CSS (eigenpal/docx-editor#869).
    // Normal headers (visualBottom === height, visualTop === 0) are unaffected.
    const headerFlowHeight = options.headerContent?.height ?? 0;
    const interactiveHeaderHeight = Math.max(
      headerFlowHeight - Math.min(0, headerVisualTop),
      24,
    );
    // Clip overflow only when the content fits both the page margin AND the
    // (shrunk) interactive box. Content that extends past the flow band — a
    // floating table, positioned text box, or image — must stay visible rather
    // than be cut off by the smaller box (eigenpal/docx-editor#869).
    const headerOverflows = headerVisualBottom > availableHeaderHeight;
    const headerContentFitsBox =
      headerVisualBottom - headerVisualTop <= interactiveHeaderHeight;

    const headerEl = doc.createElement("div");
    headerEl.className = PAGE_CLASS_NAMES.header;
    if (options.headerContent?.rId) {
      headerEl.dataset["rid"] = options.headerContent.rId;
    }
    headerEl.style.position = "absolute";
    // Keep positive z-indices inside the story, including table-cell floats.
    headerEl.style.isolation = "isolate";
    headerEl.style.top = `${headerDistance + headerVisualTop}px`;
    headerEl.style.left = `${page.margins.left}px`;
    headerEl.style.right = `${page.margins.right}px`;
    headerEl.style.width = `${headerContentWidth}px`;
    headerEl.style.height = `${interactiveHeaderHeight}px`;
    headerEl.style.minHeight = `${interactiveHeaderHeight}px`;

    let shouldClipHeader = !headerOverflows && headerContentFitsBox;
    if (options.headerContent && options.headerContent.blocks.length > 0) {
      const headerContentEl = renderHeaderFooterContent(
        options.headerContent,
        {
          ...context,
          section: "header",
          contentWidth: headerContentWidth,
          inlinePictureSizing: "authoredExtent",
          inlinePictureViewport: { left: 0, right: page.size.w },
          inlinePictureOriginX: page.margins.left,
        },
        options,
        {
          flowTop: headerDistance,
          flowLeft: page.margins.left,
          contentWidth: headerContentWidth,
          pageWidth: page.size.w,
          pageHeight: page.size.h,
          margins: page.margins,
        },
      );
      headerContentEl.style.top = `${-headerVisualTop}px`;
      // Do not clip header containers that include media. Their measured content
      // height can exclude absolutely positioned runs, which causes visible cut-off.
      if (headerContentEl.querySelector("img")) {
        shouldClipHeader = false;
      }
      headerEl.append(headerContentEl);
    }
    if (shouldClipHeader) {
      headerEl.style.maxHeight = `${availableHeaderHeight}px`;
      // The cap is vertical: a paragraph indented into the side margins
      // (a negative `w:ind`, as letterhead and form footers use) paints there.
      headerEl.style.overflowX = "visible";
      headerEl.style.overflowY = "clip";
      headerEl.style.overflowClipMargin = `${HEADER_FOOTER_RULE_CLIP_MARGIN}px`;
    }
    headerFooterBehindEls.push(
      ...liftBehindHeaderFooterElements(
        headerEl,
        headerDistance,
        page.margins.left,
      ),
    );
    headerFooterSlotEls.push(headerEl);
  }

  // Render footer area (always rendered for hover hint / double-click target)
  {
    const defaultFooterDistance = 48;
    const footerDistance =
      options.footerDistance ?? page.margins.footer ?? defaultFooterDistance;
    const footerContentWidth =
      page.size.w - page.margins.left - page.margins.right;
    const availableFooterHeight = Math.max(
      page.margins.bottom - footerDistance,
      48,
    );
    const footerFlowHeight = options.footerContent?.height ?? 0;
    const footerVisualTop = options.footerContent?.visualTop ?? 0;
    const footerVisualBottom =
      options.footerContent?.visualBottom ?? footerFlowHeight;
    const actualFooterHeight = Math.max(
      footerVisualBottom - footerVisualTop,
      24,
    );
    const footerOverflows = actualFooterHeight > availableFooterHeight;
    // Like the header, the interactive box tracks the in-flow band, not a
    // floating shape's extent — otherwise a footer object anchored above the
    // footer line would cover the body and swallow its clicks. Folio anchors
    // the footer at the flow origin (not bottom-pinned like upstream), so the
    // box covers exactly [footerNaturalTop, footerNaturalTop + flow band]; the
    // content offset is zeroed so in-flow content still paints at the flow
    // origin (a no-op for a normal footer, where visualTop === 0). Overflowing
    // content renders outside the box (visible) and is made non-interactive in
    // normal mode via CSS (eigenpal/docx-editor#869).
    const interactiveFooterHeight = Math.max(footerFlowHeight, 24);

    // Anchor the footer container at the *flow* origin. In-flow content renders
    // at the natural footer line (page.h - footerDistance - flowHeight) and the
    // resolver's `flowTop` stays consistent with where the in-flow first
    // paragraph actually paints; floating content overflows the box (visible).
    const footerNaturalTop = page.size.h - footerDistance - footerFlowHeight;
    const footerEl = doc.createElement("div");
    footerEl.className = PAGE_CLASS_NAMES.footer;
    if (options.footerContent?.rId) {
      footerEl.dataset["rid"] = options.footerContent.rId;
    }
    footerEl.style.position = "absolute";
    footerEl.style.isolation = "isolate";
    footerEl.style.top = `${footerNaturalTop}px`;
    footerEl.style.left = `${page.margins.left}px`;
    footerEl.style.right = `${page.margins.right}px`;
    footerEl.style.width = `${footerContentWidth}px`;
    footerEl.style.height = `${interactiveFooterHeight}px`;
    footerEl.style.minHeight = `${interactiveFooterHeight}px`;

    // As with the header, only clip when the content fits the shrunk box; a
    // floating object extending past the flow band must stay visible
    // (eigenpal/docx-editor#869).
    const footerContentFitsBox =
      footerVisualBottom - footerVisualTop <= interactiveFooterHeight;
    let shouldClipFooter = !footerOverflows && footerContentFitsBox;
    if (options.footerContent && options.footerContent.blocks.length > 0) {
      const footerContentEl = renderHeaderFooterContent(
        options.footerContent,
        {
          ...context,
          section: "footer",
          contentWidth: footerContentWidth,
          inlinePictureSizing: "authoredExtent",
          inlinePictureViewport: { left: 0, right: page.size.w },
          inlinePictureOriginX: page.margins.left,
        },
        options,
        {
          flowTop: footerNaturalTop,
          flowLeft: page.margins.left,
          contentWidth: footerContentWidth,
          pageWidth: page.size.w,
          pageHeight: page.size.h,
          margins: page.margins,
        },
      );
      // The box top moved from `footerNaturalTop + footerVisualTop` to
      // `footerNaturalTop`, so zero the content offset to keep in-flow content
      // painted at the flow origin (a no-op for a normal footer, where
      // visualTop === 0). Above-flow content overflows the box upward.
      footerContentEl.style.top = "0px";
      if (footerContentEl.querySelector("img")) {
        shouldClipFooter = false;
      }
      footerEl.append(footerContentEl);
    }
    if (shouldClipFooter) {
      footerEl.style.maxHeight = `${availableFooterHeight}px`;
      // The cap is vertical: a paragraph indented into the side margins
      // (a negative `w:ind`, as letterhead and form footers use) paints there.
      footerEl.style.overflowX = "visible";
      footerEl.style.overflowY = "clip";
      footerEl.style.overflowClipMargin = `${HEADER_FOOTER_RULE_CLIP_MARGIN}px`;
    }
    headerFooterBehindEls.push(
      ...liftBehindHeaderFooterElements(
        footerEl,
        footerNaturalTop,
        page.margins.left,
      ),
    );
    headerFooterSlotEls.push(footerEl);
  }

  // The header and footer, their in-front pictures included, form one layer
  // under the main document, so body text covers any part of them it overlaps.
  const pageBorderBehind = options.pageBorders?.zOrder === "back";
  appendPageLayers(pageEl, {
    ...(pageBorderEl && pageBorderBehind ? { backBorder: [pageBorderEl] } : {}),
    ...(pageBorderEl && !pageBorderBehind
      ? { frontBorder: [pageBorderEl] }
      : {}),
    ...(watermarkEl ? { watermark: [watermarkEl] } : {}),
    headerFooter: [...headerFooterBehindEls, ...headerFooterSlotEls],
    body: [contentEl],
  });
  const marginGuideEl = renderPageMarginGuideOverlay(page, options, doc);
  if (marginGuideEl) {
    pageEl.append(marginGuideEl);
  }

  return pageEl;
}

/**
 * The pictures and text boxes a header or footer slot holds behind its text,
 * placed in page coordinates for the caller to paint on the page itself.
 */
function liftBehindHeaderFooterElements(
  slotEl: HTMLElement,
  contentTop: number,
  contentLeft: number,
): HTMLElement[] {
  const slotKind = slotEl.className.split(" ").includes(PAGE_CLASS_NAMES.header)
    ? "header"
    : "footer";
  const slotRId = slotEl.dataset["rid"];

  // behindDoc images and behind text boxes (full-page letterhead backgrounds)
  // must live on the page element, not inside the clipped HF container, so
  // they aren't constrained by HF bounds/overflow and paint under the text of
  // both stories. Descendant positions are relative to the shifted content
  // wrapper, so add the natural HF flow origin rather than the outer slot top.
  const lifted: HTMLElement[] = [];
  for (const element of Array.from(
    slotEl.querySelectorAll<HTMLElement>(
      'img[style*="z-index"], .layout-textbox[style*="z-index"]',
    ),
  )) {
    if (element.style.zIndex !== "-1") {
      continue;
    }
    const currentTop = Number.parseFloat(element.style.top) || 0;
    const currentLeft = Number.parseFloat(element.style.left) || 0;
    element.style.top = `${currentTop + contentTop}px`;
    element.style.left = `${currentLeft + contentLeft}px`;
    if (slotRId) {
      element.dataset["hfSlotKind"] = slotKind;
      element.dataset["hfRid"] = slotRId;
    }
    // Use z-index 0 instead of -1 so the element sits above the page
    // background, in tree order with the rest of the page's layers.
    element.style.zIndex = "0";
    lifted.push(element);
  }
  return lifted;
}

/**
 * Full options type used by page rendering helpers.
 */
type FullPageOptions = RenderPageOptions & {
  footnotesByPage?: Map<number, FootnoteRenderItem[]>;
};

/**
 * Which header and footer part a page selects, by `w:titlePg` and
 * `w:evenAndOddHeaders`. Exported because a second consumer needs to tell "this
 * page selects no part" from "this page selects a part nobody supplied", and
 * recomputing the rule to answer that is how the two would come to disagree
 * about which header a page carries. `undefined` means the page selects none.
 */
export function selectSectionHeaderFooterRIds(page: Page): {
  headerRId: string | undefined;
  footerRId: string | undefined;
} {
  const refs = page.headerFooterRefs;
  if (!refs) {
    return { headerRId: undefined, footerRId: undefined };
  }
  const useFirst = refs.titlePg === true && page.sectionPageNumber === 1;
  const useEven =
    refs.evenAndOddHeaders === true && page.logicalNumber % 2 === 0;
  const pick = (variants: {
    first: string | undefined;
    even: string | undefined;
    fallback: string | undefined;
  }) => {
    if (useFirst) {
      return variants.first;
    }
    if (useEven) {
      return variants.even;
    }
    return variants.fallback;
  };
  return {
    headerRId: pick({
      first: refs.headerFirst,
      even: refs.headerEven,
      fallback: refs.headerDefault,
    }),
    footerRId: pick({
      first: refs.footerFirst,
      even: refs.footerEven,
      fallback: refs.footerDefault,
    }),
  };
}

export function applySectionHeaderFooterOptions(
  page: Page,
  pageOptions: RenderPageOptions,
  options: RenderPageOptions,
): boolean {
  const refs = page.headerFooterRefs;
  if (!refs) {
    return false;
  }

  const { headerRId, footerRId } = selectSectionHeaderFooterRIds(page);

  if (headerRId) {
    const content = options.headerContentByRId?.get(headerRId);
    if (content) {
      pageOptions.headerContent = content;
    } else {
      delete pageOptions.headerContent;
    }
  } else {
    delete pageOptions.headerContent;
  }

  if (footerRId) {
    const content = options.footerContentByRId?.get(footerRId);
    if (content) {
      pageOptions.footerContent = content;
    } else {
      delete pageOptions.footerContent;
    }
  } else {
    delete pageOptions.footerContent;
  }

  // Per-page watermark resolution. A document with titlePg, even/odd,
  // or section-scoped headers can carry a different watermark on each
  // header part. When a per-rId map is present, that map is
  // authoritative: a page whose active header has no watermark — or no
  // active header at all (titlePg first page without `headerFirst`) —
  // must clear the global fallback so we don't paint the default
  // header's watermark behind a page whose own header is blank.
  const watermarkByRId = options.watermarkByHeaderRId;
  if (watermarkByRId) {
    const pageWatermark = headerRId ? watermarkByRId.get(headerRId) : undefined;
    if (pageWatermark) {
      pageOptions.watermark = pageWatermark;
    } else {
      delete pageOptions.watermark;
    }
  }

  return true;
}

/** SECTIONPAGES context fragment for `page`: the page count of its section, or
 *  nothing when section counts were not supplied (field then falls back). */
function sectionPagesContext(
  page: Page,
  counts: ReadonlyMap<number, number> | undefined,
): { sectionPages?: number } {
  if (!counts) {
    return {};
  }
  const value = counts.get(page.sectionIndex ?? 0);
  return value === undefined ? {} : { sectionPages: value };
}

/**
 * Build a RenderContext and resolved page options (with footnotes) for a page.
 * Centralises logic shared by populatePageShell, repopulatePageContent, and the eager render path.
 */
function buildPageRenderArgs(
  page: Page,
  totalPages: number,
  options: FullPageOptions,
): { context: RenderContext; pageOptions: RenderPageOptions } {
  const context: RenderContext = {
    pageNumber: page.logicalNumber,
    ...(page.logicalNumberFormat === undefined
      ? {}
      : { pageNumberFormat: page.logicalNumberFormat }),
    totalPages,
    section: "body",
    ...(options.bookmarkPages ? { bookmarkPages: options.bookmarkPages } : {}),
    ...(options.bookmarkText ? { bookmarkText: options.bookmarkText } : {}),
    ...(options.seqValues ? { seqValues: options.seqValues } : {}),
    ...(options.runningStyleReferences === undefined
      ? {}
      : {
          runningStyle: {
            page: page.number,
            references: options.runningStyleReferences,
          },
        }),
    ...sectionPagesContext(page, options.sectionPageCounts),
  };
  const pageOptions: RenderPageOptions = { ...options };
  const hasSectionHeaderFooter = applySectionHeaderFooterOptions(
    page,
    pageOptions,
    options,
  );
  // Per-page header/footer selection when titlePg is enabled
  if (!hasSectionHeaderFooter && options.titlePg && page.number === 1) {
    if (options.firstPageHeaderContent !== undefined) {
      pageOptions.headerContent = options.firstPageHeaderContent;
    } else {
      delete pageOptions.headerContent;
    }
    if (options.firstPageFooterContent !== undefined) {
      pageOptions.footerContent = options.firstPageFooterContent;
    } else {
      delete pageOptions.footerContent;
    }
  }
  if (options.footnotesByPage) {
    const fns = options.footnotesByPage.get(page.number);
    if (fns && fns.length > 0) {
      (
        pageOptions as RenderPageOptions & {
          footnoteArea?: FootnoteRenderItem[];
        }
      ).footnoteArea = fns;
    }
  }
  return { context, pageOptions };
}

/**
 * State for a single page shell used in incremental rendering.
 */
type PageShellState = {
  element: HTMLElement;
  fingerprint: string | null;
  renderFingerprint: string | null;
};

/**
 * Stored state for the page container to enable incremental updates.
 */
type PageContainerState = {
  pageStates: PageShellState[];
  totalPages: number;
  optionsHash: string;
  fieldContextHash: string;
  pageDataMap: Map<
    HTMLElement,
    { page: Page; index: number; rendered: boolean }
  >;
  /** Current render options — kept up-to-date so the observer closure always reads fresh values. */
  currentOptions: FullPageOptions;
  /**
   * Shells within the retention band, as last reported by the retention
   * observer. Read instead of measuring every rendered page on each callback.
   */
  retainedShells: Set<HTMLElement>;
};

/**
 * `populate` paints shells that come near the viewport; `retain` reports the
 * wider band whose pages stay painted.
 */
type PageObservers = {
  populate: IntersectionObserver;
  retain: IntersectionObserver;
};

/**
 * Extended container type with observer and render state references.
 */
type PageContainer = {
  __pageObservers?: PageObservers;
  __pageRenderState?: PageContainerState;
} & HTMLElement;

/**
 * Compute a fingerprint string for a page that changes when its content changes.
 * Used to detect which pages need re-rendering on incremental updates.
 */
export function computePageFingerprint(
  page: Page,
  blockLookup?: BlockLookup,
  footnotes?: readonly FootnoteRenderItem[],
): string {
  return computePageFingerprintInternal(page, blockLookup, {
    includePmPositions: true,
    footnotes,
  });
}

function computePageRenderFingerprint(
  page: Page,
  blockLookup?: BlockLookup,
  footnotes?: readonly FootnoteRenderItem[],
): string {
  return computePageFingerprintInternal(page, blockLookup, {
    includePmPositions: false,
    footnotes,
  });
}

const pageMarginsFingerprint = (margins: PageMargins): string =>
  [
    margins.top,
    margins.right,
    margins.bottom,
    margins.left,
    margins.header ?? "",
    margins.footer ?? "",
  ].join(",");

function computePageFingerprintInternal(
  page: Page,
  blockLookup: BlockLookup | undefined,
  options: {
    includePmPositions: boolean;
    footnotes: readonly FootnoteRenderItem[] | undefined;
  },
): string {
  const parts: string[] = [];

  // Page-level properties
  parts.push(`s:${page.size.w},${page.size.h}`);
  parts.push(`m:${pageMarginsFingerprint(page.margins)}`);
  if (page.authoredMargins) {
    parts.push(`am:${pageMarginsFingerprint(page.authoredMargins)}`);
  }
  parts.push(`n:${page.number}`);
  parts.push(`ln:${page.logicalNumber},${page.logicalNumberFormat ?? ""}`);
  if (page.sectionIndex !== undefined) {
    parts.push(`si:${page.sectionIndex}`);
  }
  if (page.sectionPageNumber !== undefined) {
    parts.push(`sp:${page.sectionPageNumber}`);
  }
  if (page.headerFooterRefs) {
    parts.push(`hf:${JSON.stringify(page.headerFooterRefs)}`);
  }
  if (page.footnoteReservedHeight) {
    parts.push(`fn:${page.footnoteReservedHeight}`);
    if (page.footnoteWindows) {
      parts.push(`fnw:${JSON.stringify(page.footnoteWindows)}`);
    }
  }
  // A note's text can change with its height, and so its page, staying the same.
  for (const note of options.footnotes ?? []) {
    parts.push(
      `fnc:${note.noteId ?? ""},${note.displayNumber},${note.text ?? ""}`,
    );
    for (const block of note.content?.blocks ?? []) {
      parts.push(
        computeContentFingerprint(block),
        computeAnnotationFingerprint(block, false),
      );
    }
    for (const measure of note.content?.measures ?? []) {
      parts.push(measureSignature(measure));
    }
  }

  // Each fragment's stable properties
  for (const frag of page.fragments) {
    let fp = `${frag.kind}:${frag.blockId},${frag.x},${frag.y},${frag.width},${frag.height}`;
    if (options.includePmPositions && frag.pmStart !== undefined) {
      fp += `,ps:${frag.pmStart}`;
    }
    if (options.includePmPositions && frag.pmEnd !== undefined) {
      fp += `,pe:${frag.pmEnd}`;
    }

    if (frag.kind === "paragraph") {
      fp += `,fl:${frag.fromLine},tl:${frag.toLine}`;
    } else if (frag.kind === "table") {
      fp += `,fr:${frag.fromRow},tr:${frag.toRow}`;
      if (frag.headerRowCount !== undefined) {
        fp += `,hr:${frag.headerRowCount}`;
      }
      if (frag.topClip !== undefined) {
        fp += `,tc:${frag.topClip}`;
      }
      if (frag.bottomClip !== undefined) {
        fp += `,bc:${frag.bottomClip}`;
      }
      if (frag.cellLineBand !== undefined) {
        fp += `,clb:${frag.cellLineBand.shownThrough}:${frag.cellLineBand.cut}:${JSON.stringify(frag.cellLineBand.rows)}`;
      }
      if (frag.continuesFromPrev) {
        fp += ",cfp";
      }
      if (frag.continuesOnNext) {
        fp += ",con";
      }
    }
    if (blockLookup) {
      const entry = blockLookup.get(String(frag.blockId));
      const block = entry?.block;
      // The painted lines, not just the placed box: a relayout once a face
      // loads can rebreak text inside a fragment that keeps its geometry.
      if (entry) {
        fp += `,ms:${fragmentMeasureSignature(frag, entry.measure)}`;
      }
      const annotationFingerprint = block
        ? computeAnnotationFingerprint(block, options.includePmPositions)
        : "";
      if (annotationFingerprint) {
        fp += `,ann:${annotationFingerprint}`;
      }
      const contentFingerprint = block ? computeContentFingerprint(block) : "";
      if (contentFingerprint) {
        fp += `,c:${contentFingerprint}`;
      }
    }

    parts.push(fp);
  }

  return parts.join("|");
}

function computeAnnotationFingerprint(
  block: FlowBlock,
  includePmPositions: boolean,
): string {
  const parts: string[] = [];
  collectAnnotationFingerprint(block, parts, includePmPositions);
  return parts.join(";");
}

/**
 * Fingerprint of run-level content + formatting that the painter applies via
 * `applyRunStyles`. Geometry alone is insufficient: a mark-only edit (toggle
 * bold/italic/color/etc.) can leave fragment width/height/line counts
 * identical, in which case the geometry fingerprint matches and the
 * incremental render path would skip repopulating the page, leaving the new
 * formatting unpainted.
 */
function computeContentFingerprint(block: FlowBlock): string {
  const parts: string[] = [];
  collectContentFingerprint(block, parts);
  return parts.join(";");
}

function collectAnnotationFingerprint(
  block: FlowBlock,
  parts: string[],
  includePmPositions: boolean,
): void {
  if (block.kind === "paragraph") {
    for (let index = 0; index < block.runs.length; index++) {
      const run = block.runs[index];
      if (!run) {
        continue;
      }
      if (run.kind !== "text" && run.kind !== "tab" && run.kind !== "field") {
        continue;
      }
      const runParts: string[] = [];
      if (run.commentIds?.length) {
        runParts.push(`c:${run.commentIds.join(",")}`);
      }
      if (run.isInsertion) {
        runParts.push(`ins:${run.changeRevisionId ?? ""}`);
      }
      if (run.isDeletion) {
        runParts.push(`del:${run.changeRevisionId ?? ""}`);
      }
      if (runParts.length > 0) {
        parts.push(
          includePmPositions
            ? `${index}:${run.pmStart ?? ""}-${run.pmEnd ?? ""}:${runParts.join("|")}`
            : `${index}:${runParts.join("|")}`,
        );
      }
    }
    return;
  }

  if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const child of cell.blocks) {
          collectAnnotationFingerprint(child, parts, includePmPositions);
        }
      }
    }
    return;
  }

  if (block.kind === "textBox") {
    for (const child of block.content) {
      collectAnnotationFingerprint(child, parts, includePmPositions);
    }
  }
}

function collectContentFingerprint(block: FlowBlock, parts: string[]): void {
  if (block.kind === "paragraph") {
    if (block.attrs?.styleId) {
      parts.push(`p:st:${block.attrs.styleId}`);
    }
    if (block.attrs?.alignment) {
      parts.push(`p:al:${block.attrs.alignment}`);
    }
    const spacing = block.attrs?.spacing;
    if (spacing?.lineRule !== undefined || spacing?.line !== undefined) {
      // Equal-height lines can paint different character fill bands.
      parts.push(
        `p:ls:${spacing.lineRule ?? ""}:${spacing.lineUnit ?? ""}:${spacing.line ?? ""}`,
      );
    }
    if (block.reviewIndicator) {
      // Switching to or from Simple Markup can change only the change bar.
      parts.push(`p:ri:${block.reviewIndicator}`);
    }
    for (let index = 0; index < block.runs.length; index++) {
      const run = block.runs[index];
      if (!run) {
        continue;
      }
      parts.push(`${index}:${runContentKey(run)}`);
    }
    return;
  }

  if (block.kind === "table") {
    for (const [rowIndex, row] of block.rows.entries()) {
      for (const [cellIndex, cell] of row.cells.entries()) {
        if (tableCellKeepsNoWrap(block, cell)) {
          parts.push(`nowrap:${rowIndex}:${cellIndex}`);
        }
        if (cell.borders) {
          for (const side of ["top", "right", "bottom", "left"] as const) {
            const edge = cell.borders[side];
            if (edge?.authoredStyle)
              parts.push(
                `c:b:${rowIndex}:${cellIndex}:${side}:${edge.authoredStyle}:${edge.width ?? ""}:${edge.color ?? ""}`,
              );
          }
        }
        for (const child of cell.blocks) {
          collectContentFingerprint(child, parts);
        }
      }
    }
    return;
  }

  if (block.kind === "textBox") {
    for (const child of block.content) {
      collectContentFingerprint(child, parts);
    }
  }
}

function runContentKey(run: Run): string {
  if (run.kind === "lineBreak") {
    return "lb";
  }
  if (run.kind === "renderedPageBreak") {
    return "rpb";
  }
  if (run.kind === "image") {
    return `img:${paintedImageSource(run)}|${run.width}x${run.height}${run.transform ? `|tr:${run.transform}` : ""}${run.baselineOffsetPx === undefined ? "" : `|pos:${run.baselineOffsetPx}`}`;
  }

  // Remaining kinds (text, tab, field, math) all carry RunFormatting.
  const parts: string[] = [run.kind];
  if (run.kind === "text") {
    parts.push(`t:${run.text}`);
    if (run.templatePreview) {
      // Highlighted ↔ plain preview toggles change only the run's classes,
      // so the fingerprint must carry the mode for the page to repaint.
      parts.push(`tp:${run.templatePreview}`);
    }
  } else if (run.kind === "tab") {
    if (run.width !== undefined) {
      parts.push(`w:${run.width}`);
    }
  } else if (run.kind === "math") {
    // The OMML XML uniquely identifies the rendered MathML output;
    // include `display` so swapping inline ↔ block also re-fingerprints.
    parts.push(`md:${run.display}`);
    parts.push(`mx:${run.ommlXml}`);
  } else {
    parts.push(`ft:${run.fieldType}`);
    if (run.instruction !== undefined) {
      parts.push(`fi:${run.instruction}`);
    }
    if (run.fallback !== undefined) {
      parts.push(`fb:${run.fallback}`);
    }
    if (run.fldLock) {
      parts.push("fl");
    }
  }

  // Marks/format attrs the painter consumes via applyRunStyles. Keep in sync
  // with renderParagraph.ts so toggling any of these triggers a re-paint.
  if (run.bold) {
    parts.push("b");
  }
  if (run.italic) {
    parts.push("i");
  }
  if (run.underline) {
    parts.push(
      typeof run.underline === "boolean"
        ? "u"
        : `u:${run.underline.style ?? ""}:${run.underline.color ?? ""}`,
    );
  }
  if (run.strike) {
    parts.push("s");
  }
  if (run.color) {
    parts.push(`c:${run.color}`);
  }
  if (run.highlight) {
    parts.push(`hi:${run.highlight}`);
  }
  if (run.fontFamily) {
    parts.push(`ff:${run.fontFamily}`);
  }
  if (run.alternateFontFamily) {
    parts.push(`ff-alt:${run.alternateFontFamily}`);
  }
  if (run.hAnsiFontFamily) {
    parts.push(`hAnsi:${run.hAnsiFontFamily}`);
  }
  if (run.hAnsiAlternateFontFamily) {
    parts.push(`hAnsi-alt:${run.hAnsiAlternateFontFamily}`);
  }
  if (run.complexScriptFontFamily) {
    parts.push(`cs:${run.complexScriptFontFamily}`);
  }
  if (run.complexScriptAlternateFontFamily) {
    parts.push(`cs-alt:${run.complexScriptAlternateFontFamily}`);
  }
  if (run.complexScriptFontSize !== undefined) {
    parts.push(`cs-size:${run.complexScriptFontSize}`);
  }
  if (run.complexScriptBold !== undefined) {
    parts.push(`cs-bold:${run.complexScriptBold}`);
  }
  if (run.complexScriptItalic !== undefined) {
    parts.push(`cs-italic:${run.complexScriptItalic}`);
  }
  if (run.forceComplexScript !== undefined) {
    parts.push(`cs-force:${run.forceComplexScript}`);
  }
  if (run.eastAsiaFontFamily) {
    parts.push(`ea:${run.eastAsiaFontFamily}`);
  }
  if (run.eastAsiaAlternateFontFamily) {
    parts.push(`ea-alt:${run.eastAsiaAlternateFontFamily}`);
  }
  if (run.eastAsiaHint !== undefined) {
    parts.push(`ea-hint:${run.eastAsiaHint}`);
  }
  if (run.fontSize !== undefined) {
    parts.push(`fs:${run.fontSize}`);
  }
  if (run.letterSpacing !== undefined) {
    parts.push(`ls:${run.letterSpacing}`);
  }
  if (run.superscript) {
    parts.push("sup");
  }
  if (run.subscript) {
    parts.push("sub");
  }
  if (run.allCaps) {
    parts.push("ac");
  }
  if (run.smallCaps) {
    parts.push("sc");
  }
  if (run.positionPx !== undefined) {
    parts.push(`pp:${run.positionPx}`);
  }
  const horizontalScale = normalizeHorizontalScalePercent(run.horizontalScale);
  if (horizontalScale !== undefined && horizontalScale !== 100) {
    parts.push(`hs:${horizontalScale}`);
  }
  if (run.imprint) {
    parts.push("imp");
  }
  if (run.emboss) {
    parts.push("emb");
  }
  if (run.textShadow) {
    parts.push("sh");
  }
  if (run.textOutline) {
    parts.push("ol");
  }
  if (run.emphasisMark) {
    parts.push(`emk:${run.emphasisMark}`);
  }
  if (run.hyperlink) {
    parts.push(`hl:${run.hyperlink.href}`);
  }
  return parts.join("|");
}

function headerFooterContentFingerprint(
  prefix: string,
  entries: ReadonlyMap<string, HeaderFooterContent> | undefined,
): string[] {
  if (!entries) {
    return [];
  }
  return Array.from(entries.entries())
    .toSorted(([left], [right]) => left.localeCompare(right))
    .map(
      ([rId, content]) =>
        `${prefix}:${rId},${content.blocks.length},${content.height},${
          content.visualTop ?? 0
        },${content.visualBottom ?? content.height},${content.textSig ?? ""}`,
    );
}

/**
 * Compute a hash for render options that affect all pages globally.
 * When this changes, all pages need a full re-render.
 */
function computeOptionsHash(options: RenderPageOptions): string {
  const parts: string[] = [];
  if (options.embeddedFontFamilyMap) {
    parts.push(
      `embedded-fonts:${embeddedFontFingerprint(options.embeddedFontFamilyMap)}`,
    );
  }
  const documentFactsIdentity = documentFontFactsCacheIdentity(
    options.documentFontFacts,
  );
  if (documentFactsIdentity !== undefined) {
    parts.push(`document-font-facts:${documentFactsIdentity}`);
  }

  // Header/footer content changes affect all pages. Include `textSig` so
  // same-height in-place edits (typing a replacement char, bold toggle, etc.)
  // invalidate the hash and force the per-page shells to re-render — block
  // count / height / visualBounds alone miss those (Codex #487 P1: 21:02
  // review). Include `rId` so switching to a different HF part with
  // identical content invalidates the hash too — otherwise the painted
  // `data-rid` would stay stale (Codex #487 P2: 22:48 review).
  if (options.headerContent) {
    parts.push(
      `hdr:${options.headerContent.blocks.length},${options.headerContent.height},${
        options.headerContent.visualTop ?? 0
      },${options.headerContent.visualBottom ?? options.headerContent.height},${
        options.headerContent.rId ?? ""
      },${options.headerContent.textSig ?? ""}`,
    );
  }
  if (options.footerContent) {
    parts.push(
      `ftr:${options.footerContent.blocks.length},${options.footerContent.height},${
        options.footerContent.visualTop ?? 0
      },${options.footerContent.visualBottom ?? options.footerContent.height},${
        options.footerContent.rId ?? ""
      },${options.footerContent.textSig ?? ""}`,
    );
  }
  parts.push(
    ...headerFooterContentFingerprint("hdr-map", options.headerContentByRId),
  );
  parts.push(
    ...headerFooterContentFingerprint("ftr-map", options.footerContentByRId),
  );

  if (options.firstPageHeaderContent) {
    parts.push(
      `fp-hdr:${options.firstPageHeaderContent.blocks.length},${options.firstPageHeaderContent.height},${
        options.firstPageHeaderContent.rId ?? ""
      },${options.firstPageHeaderContent.textSig ?? ""}`,
    );
  }
  if (options.firstPageFooterContent) {
    parts.push(
      `fp-ftr:${options.firstPageFooterContent.blocks.length},${options.firstPageFooterContent.height},${
        options.firstPageFooterContent.rId ?? ""
      },${options.firstPageFooterContent.textSig ?? ""}`,
    );
  }
  if (options.titlePg) {
    parts.push("titlePg");
  }

  // Theme changes
  if (options.theme) {
    parts.push(`thm:${options.theme.name ?? "default"}`);
  }

  // Page border changes
  if (options.pageBorders) {
    parts.push(`pb:${JSON.stringify(options.pageBorders)}`);
  }
  if (options.showMarginGuides === true) {
    parts.push(`mg:${options.marginGuideColor ?? DEFAULT_MARGIN_GUIDE_COLOR}`);
  }

  // Header/footer distances
  if (options.headerDistance !== undefined) {
    parts.push(`hd:${options.headerDistance}`);
  }
  if (options.footerDistance !== undefined) {
    parts.push(`fd:${options.footerDistance}`);
  }

  // Watermark identity. Without this, virtualized large documents
  // (8+ pages) keep already-rendered page shells when a watermark is
  // added, removed, or mutated — `repopulatePageContent` only refreshes
  // the content area and leaves the old watermark sibling behind. The
  // image src is fingerprinted too so swapping pictures invalidates.
  if (options.watermark) {
    parts.push(`wm:${JSON.stringify(options.watermark)}`);
  }
  if (options.watermarkImageSrc !== undefined) {
    parts.push(`wmsrc:${options.watermarkImageSrc}`);
  }
  if (options.watermarkByHeaderRId) {
    const entries: [string, Watermark][] = [];
    for (const [rId, wm] of options.watermarkByHeaderRId) {
      entries.push([rId, wm]);
    }
    entries.sort(([a], [b]) => a.localeCompare(b));
    parts.push(`wm-map:${JSON.stringify(entries)}`);
  }

  return parts.join("|");
}

function sortedMapFingerprint<K, V>(
  prefix: string,
  map: ReadonlyMap<K, V> | undefined,
): string[] {
  if (!map || map.size === 0) {
    return [];
  }

  const entries: string[] = [];
  for (const [key, value] of map) {
    entries.push(`${String(key)}=${String(value)}`);
  }
  entries.sort();
  return [`${prefix}:${entries.join(",")}`];
}

function computeFieldContextHash(options: RenderPageOptions): string {
  const parts: string[] = [];
  parts.push(...sortedMapFingerprint("bm-page", options.bookmarkPages));
  parts.push(...sortedMapFingerprint("bm-text", options.bookmarkText));
  parts.push(...sortedMapFingerprint("seq", options.seqValues));
  parts.push(
    ...sortedMapFingerprint("section-pages", options.sectionPageCounts),
  );
  if (options.runningStyleReferences?.size) {
    parts.push(JSON.stringify([...options.runningStyleReferences]));
  }
  return parts.join("|");
}

/**
 * Apply standard container styles for the pages wrapper.
 */
function applyContainerStyles(container: HTMLElement, pageGap: number): void {
  container.style.display = "flex";
  container.style.flexDirection = "column";
  container.style.alignItems = "center";
  container.style.gap = `${pageGap}px`;
  container.style.padding = "0";
  container.style.backgroundColor = "transparent";
}

/**
 * Number of pages to render above and below the visible area.
 * Keeps nearby pages ready for smooth scrolling.
 */
const VIRTUALIZATION_BUFFER = 1;
const VIRTUALIZATION_ROOT_MARGIN_PX = 1000;
/** Painted pages stay painted within three viewport heights of the viewport. */
const VIRTUALIZATION_RETAIN_MARGIN_PERCENT = 300;
const INITIAL_EAGER_RENDER_PAGES = 3;

/**
 * Minimum page count before virtualization kicks in.
 * Small documents render all pages eagerly for simplicity.
 */
const VIRTUALIZATION_THRESHOLD = 8;

/**
 * Render multiple pages to a container with virtualization for large documents.
 *
 * For documents with fewer than VIRTUALIZATION_THRESHOLD pages, all pages
 * are rendered eagerly. For larger documents, only pages near the visible
 * viewport are fully rendered — off-screen pages are lightweight shells
 * with correct dimensions to preserve scroll position.
 *
 * An IntersectionObserver watches page elements and populates/clears
 * content as pages scroll into and out of view.
 */
export function renderPages(
  pages: Page[],
  container: HTMLElement,
  options: RenderPageOptions & {
    pageGap?: number;
    footnotesByPage?: Map<number, FootnoteRenderItem[]>;
  } = {},
): void {
  const totalPages = pages.length;
  const pageGap = options.pageGap ?? 24;
  const pc = container as PageContainer;
  const prevState = pc.__pageRenderState;
  const currentOptionsHash = computeOptionsHash(options);
  const currentFieldContextHash = computeFieldContextHash(options);
  const useVirtualization = totalPages >= VIRTUALIZATION_THRESHOLD;

  // Determine if we can do an incremental update
  const canIncremental =
    prevState &&
    prevState.optionsHash === currentOptionsHash &&
    useVirtualization;

  if (canIncremental) {
    // --- INCREMENTAL UPDATE PATH ---
    const prevShells = prevState.pageStates;
    const prevDataMap = prevState.pageDataMap;
    const observers = pc.__pageObservers;

    // If total page count changed, NUMPAGES fields in headers/footers are stale.
    // Force re-render of all currently-rendered pages.
    const totalPagesChanged = prevState.totalPages !== totalPages;
    const fieldContextChanged =
      prevState.fieldContextHash !== currentFieldContextHash;

    // Update existing pages
    const commonCount = Math.min(prevShells.length, pages.length);
    for (let i = 0; i < commonCount; i++) {
      const prev = prevShells[i]!; // SAFETY: i < commonCount <= prevShells.length
      const page = pages[i]!; // SAFETY: i < commonCount <= pages.length
      const data = prevDataMap.get(prev.element);
      if (!data) {
        continue;
      }

      const oldPage = data.page;
      data.page = page;

      if (!data.rendered) {
        prev.fingerprint = null;
        prev.renderFingerprint = null;
        applyPageStyles(prev.element, page.size.w, page.size.h, options);
        syncPageBorderOverlay(
          prev.element,
          page,
          options,
          options.document ?? document,
        );
        syncPageMarginGuideOverlay(
          prev.element,
          page,
          options,
          options.document ?? document,
        );
        prev.element.dataset["pageNumber"] = String(page.number);
        continue;
      }

      const pageFootnotes = options.footnotesByPage?.get(page.number);
      const newFp = computePageFingerprint(
        page,
        options.blockLookup,
        pageFootnotes,
      );

      if (
        prev.fingerprint === newFp &&
        !totalPagesChanged &&
        !fieldContextChanged
      ) {
        // Page unchanged — data map already points at the fresh page object.
        continue;
      }

      // Page changed — update the shell
      const shell = prev.element;
      const pageContextChanged = totalPagesChanged || fieldContextChanged;
      if (pageContextChanged) {
        clearRenderedPage(shell);
        data.rendered = false;
        populatePageShell(shell, prevDataMap, totalPages, options);
        applyPageStyles(shell, page.size.w, page.size.h, options);
        syncPageBorderOverlay(
          shell,
          page,
          options,
          options.document ?? document,
        );
        syncPageMarginGuideOverlay(
          shell,
          page,
          options,
          options.document ?? document,
        );
        shell.dataset["pageNumber"] = String(page.number);
        continue;
      }

      const newRenderFp = computePageRenderFingerprint(
        page,
        options.blockLookup,
        pageFootnotes,
      );

      const renderChanged = prev.renderFingerprint !== newRenderFp;
      const positionsSynced =
        !renderChanged && syncRenderedPmPositionData(shell, oldPage, data.page);

      if (!positionsSynced) {
        // Surgically replace only the content area, preserving header/footer
        repopulatePageContent(shell, prevDataMap, totalPages, options);
      }

      // Update fingerprint
      prev.fingerprint = newFp;
      prev.renderFingerprint = newRenderFp;

      // Update page styles in case size changed
      applyPageStyles(shell, page.size.w, page.size.h, options);
      syncPageBorderOverlay(shell, page, options, options.document ?? document);
      syncPageMarginGuideOverlay(
        shell,
        page,
        options,
        options.document ?? document,
      );
      shell.dataset["pageNumber"] = String(page.number);
    }

    // Handle new pages (document grew)
    if (pages.length > prevShells.length) {
      const doc = options.document ?? document;
      for (let i = prevShells.length; i < pages.length; i++) {
        const page = pages[i]!; // SAFETY: i < pages.length
        const pageEl = doc.createElement("div");
        pageEl.className = options.pageClassName ?? PAGE_CLASS_NAMES.page;
        pageEl.dataset["pageNumber"] = String(page.number);
        pageEl.dataset["pageIndex"] = String(i);
        applyPageStyles(pageEl, page.size.w, page.size.h, options);
        syncPageBorderOverlay(pageEl, page, options, doc);
        syncPageMarginGuideOverlay(pageEl, page, options, doc);
        container.append(pageEl);

        prevShells.push({
          element: pageEl,
          fingerprint: null,
          renderFingerprint: null,
        });
        prevDataMap.set(pageEl, { page, index: i, rendered: false });

        observers?.populate.observe(pageEl);
        observers?.retain.observe(pageEl);
      }
    }

    // Handle removed pages (document shrank)
    if (pages.length < prevShells.length) {
      for (let i = prevShells.length - 1; i >= pages.length; i--) {
        const shell = prevShells[i]!.element; // SAFETY: i >= pages.length and i < prevShells.length
        observers?.populate.unobserve(shell);
        observers?.retain.unobserve(shell);
        prevState.retainedShells.delete(shell);
        prevDataMap.delete(shell);
        removeRenderedPage(shell);
      }
      prevShells.length = pages.length;
    }

    // Update indices in data map (they may have shifted)
    for (let i = 0; i < prevShells.length; i++) {
      const data = prevDataMap.get(prevShells[i]!.element); // SAFETY: i < prevShells.length
      if (data) {
        data.index = i;
      }
    }

    // Update stored state with fresh options (blockLookup, footnotes, etc.)
    prevState.totalPages = totalPages;
    prevState.fieldContextHash = currentFieldContextHash;
    prevState.currentOptions = options;

    // Incremental path: existing shells were repopulated in place; fire
    // painter:painted so caret/selection overlays recompute against the
    // freshly written DOM (Codex #487 P2: 22:09 review).
    emitPainterPainted(container);
    return;
  }

  // --- FULL REBUILD PATH ---

  // Disconnect any previous observer
  const prevObservers = pc.__pageObservers;
  if (prevObservers) {
    prevObservers.populate.disconnect();
    prevObservers.retain.disconnect();
    delete pc.__pageObservers;
  }

  // Remove only the page shells this painter owns (identified by the page
  // class). A host may portal an overlay layer (e.g. the HF caret/selection)
  // into this same container; `innerHTML = ""` would yank those nodes out
  // from under their React owner and throw `removeChild: not a child` on the
  // next reconcile. Preserve foreign children, and insert the rebuilt shells
  // before the first one so the overlay stays above the repainted pages
  // (unchanged z-order).
  const pageShellClass = options.pageClassName ?? PAGE_CLASS_NAMES.page;
  const isPageShell = (el: Element): boolean =>
    el.className.split(/\s+/u).includes(pageShellClass);
  const existingChildren = Array.from(container.children);
  const overlayBefore = existingChildren.find((el) => !isPageShell(el)) ?? null;
  for (const el of existingChildren) {
    if (isPageShell(el)) {
      removeRenderedPage(el);
    }
  }
  delete pc.__pageRenderState;

  applyContainerStyles(container, pageGap);

  // Build all page shells
  const pageShells: HTMLElement[] = [];

  for (let i = 0; i < pages.length; i++) {
    const page = pages[i]!; // SAFETY: i < pages.length
    let pageEl: HTMLElement;

    if (!useVirtualization) {
      // Small document: render all pages eagerly
      const { context, pageOptions } = buildPageRenderArgs(
        page,
        totalPages,
        options,
      );
      pageEl = renderPage(page, context, pageOptions);
    } else {
      // Large document: create lightweight shell with correct dimensions
      const doc = options.document ?? document;
      pageEl = doc.createElement("div");
      pageEl.className = options.pageClassName ?? PAGE_CLASS_NAMES.page;
      pageEl.dataset["pageNumber"] = String(page.number);
      pageEl.dataset["pageIndex"] = String(i);
      applyPageStyles(pageEl, page.size.w, page.size.h, options);
      syncPageBorderOverlay(pageEl, page, options, doc);
      syncPageMarginGuideOverlay(pageEl, page, options, doc);
    }
    container.insertBefore(pageEl, overlayBefore);
    pageShells.push(pageEl);
  }

  if (!useVirtualization) {
    // Store state for potential future incremental updates (won't be used
    // since small docs skip the incremental path, but keeps data consistent).
    // Fire painter:painted before returning so consumers — notably
    // HfCaretOverlay, which recomputes after the painter writes new HF
    // DOM — see the event in the common small-document path too
    // (Codex #487 P2: 22:09 review).
    emitPainterPainted(container);
    return;
  }

  // --- Virtualization via IntersectionObserver ---

  // Store page data for lazy rendering
  const pageDataMap = new Map<
    HTMLElement,
    { page: Page; index: number; rendered: boolean }
  >();
  for (let i = 0; i < pages.length; i++) {
    pageDataMap.set(pageShells[i]!, {
      // SAFETY: pageShells built with same indices
      page: pages[i]!, // SAFETY: i < pages.length
      index: i,
      rendered: false,
    });
  }

  // Both observers intersect against the editor's scroll root: inside an
  // overflow container the viewport root would see pages clipped to the
  // container before the margins extend it, so the retention band would
  // shrink to the visible pages. The viewport stays the root for a container
  // outside any editor scroll root. Both read pc.__pageRenderState, so they
  // always see the latest options/totalPages (updated by the incremental path).
  const observerRoot = getEditorScrollRoot(container);
  const populate = new IntersectionObserver(
    (entries) => {
      const renderState = pc.__pageRenderState;
      if (!renderState) {
        return;
      }
      for (const entry of entries) {
        if (!(entry.target instanceof HTMLElement) || !entry.isIntersecting) {
          continue;
        }
        const data = renderState.pageDataMap.get(entry.target);
        if (data) {
          populatePageRange(renderState, data.index);
        }
      }
      // No sweep here: this callback can run before the retention observer's
      // for the same frame, and a sweep against last frame's band would
      // discard the pages just painted. Pages painted here lie inside the
      // retention band, so its own callback sweeps whenever the band moves.
    },
    {
      root: observerRoot,
      rootMargin: `${VIRTUALIZATION_ROOT_MARGIN_PX}px 0px ${VIRTUALIZATION_ROOT_MARGIN_PX}px 0px`,
    },
  );
  const retain = new IntersectionObserver(
    (entries) => {
      const renderState = pc.__pageRenderState;
      if (!renderState) {
        return;
      }
      for (const entry of entries) {
        if (!(entry.target instanceof HTMLElement)) {
          continue;
        }
        if (entry.isIntersecting) {
          renderState.retainedShells.add(entry.target);
        } else {
          renderState.retainedShells.delete(entry.target);
        }
      }
      sweepUnretainedPages(container, renderState);
    },
    {
      root: observerRoot,
      rootMargin: `${VIRTUALIZATION_RETAIN_MARGIN_PERCENT}% 0px ${VIRTUALIZATION_RETAIN_MARGIN_PERCENT}% 0px`,
    },
  );

  for (const shell of pageShells) {
    populate.observe(shell);
    retain.observe(shell);
  }

  // Store observers and render state on the container BEFORE eager rendering,
  // so the populatePageShell calls below can find state if needed.
  pc.__pageObservers = { populate, retain };
  pc.__pageRenderState = {
    retainedShells: new Set(),
    pageStates: pageShells.map((el) => ({
      element: el,
      fingerprint: null,
      renderFingerprint: null,
    })),
    totalPages,
    optionsHash: currentOptionsHash,
    fieldContextHash: currentFieldContextHash,
    pageDataMap,
    currentOptions: options,
  };

  // Eagerly render the first few pages so the initial view isn't blank
  const initialRenderCount = Math.min(pages.length, INITIAL_EAGER_RENDER_PAGES);
  for (let i = 0; i < initialRenderCount; i++) {
    populatePageShell(pageShells[i]!, pageDataMap, totalPages, options); // SAFETY: i < initialRenderCount <= pages.length
  }

  emitPainterPainted(container);
}

// =============================================================================
// painter:painted event bus
// =============================================================================
//
// Subscribers (e.g. SelectionOverlay's HF caret cache, hidden HF PMs) need a
// single signal that the painter has finished writing children for the current
// layout pass. The body's hidden-PM + painter pipeline already exposes this
// implicitly via `syncCoordinator.onLayoutComplete`; for HF caret math the
// snapshot needs to invalidate the moment the painted DOM changes. A bubbling
// CustomEvent on the container element keeps the API ergonomic
// (`container.addEventListener("painter:painted", ...)`) without introducing a
// global EventTarget that would leak across multiple editor mounts.

export const PAINTER_PAINTED_EVENT = "painter:painted" as const;

export type PainterPaintedDetail = {
  container: HTMLElement;
  pageCount: number;
};

function emitPainterPainted(container: HTMLElement): void {
  const pageCount = container.querySelectorAll(
    `.${PAGE_CLASS_NAMES.page}`,
  ).length;
  const event = new CustomEvent<PainterPaintedDetail>(PAINTER_PAINTED_EVENT, {
    detail: { container, pageCount },
    bubbles: true,
    cancelable: false,
  });
  container.dispatchEvent(event);
}

/**
 * Populate a page shell with full rendered content.
 */
function populatePageShell(
  shell: HTMLElement,
  pageDataMap: Map<
    HTMLElement,
    { page: Page; index: number; rendered: boolean }
  >,
  totalPages: number,
  options: FullPageOptions,
): void {
  const data = pageDataMap.get(shell);
  if (!data || data.rendered) {
    return;
  }

  const { context, pageOptions } = buildPageRenderArgs(
    data.page,
    totalPages,
    options,
  );
  const fullPageEl = renderPage(data.page, context, pageOptions);

  // Strip any overlay left behind by the lightweight virtualized shell setup,
  // otherwise the overlay carried over from renderPage() stacks on top of it
  // and the border paints twice (darker/thicker than intended).
  for (const stale of Array.from(
    shell.querySelectorAll<HTMLElement>(":scope > .layout-page-border"),
  )) {
    releaseDisplayPageResources(stale);
    stale.remove();
  }

  while (fullPageEl.firstChild) {
    shell.append(fullPageEl.firstChild);
  }

  data.rendered = true;
  syncPageShellFingerprints(shell, data, options);

  // Fire painter:painted on the pages container so HfCaretOverlay
  // recomputes against the now-populated shell. Without this, an HF
  // edit on a later page in a virtualized doc would emit
  // painter:painted while only the first three shells were populated
  // (full-rebuild path), the overlay would clear, and the caret would
  // not return until another transaction (Codex #487 P2: 22:27
  // review).
  const container = shell.parentElement;
  if (container instanceof HTMLElement) {
    emitPainterPainted(container);
  }
}

/** Paint the page at `index` and its buffer neighbours. */
function populatePageRange(state: PageContainerState, index: number): void {
  const first = Math.max(0, index - VIRTUALIZATION_BUFFER);
  const last = Math.min(
    state.pageStates.length - 1,
    index + VIRTUALIZATION_BUFFER,
  );
  for (let i = first; i <= last; i++) {
    populatePageShell(
      state.pageStates[i]!.element, // SAFETY: first..last is clamped to pageStates
      state.pageDataMap,
      state.totalPages,
      state.currentOptions,
    );
  }
}

/**
 * Depopulate painted pages more than one page beyond the buffer of every
 * retained shell. Reads the retention observer's last report, so it forces no
 * layout.
 */
function sweepUnretainedPages(
  container: HTMLElement,
  state: PageContainerState,
): void {
  const retainedIndices: number[] = [];
  for (const shell of state.retainedShells) {
    const data = state.pageDataMap.get(shell);
    if (data) {
      retainedIndices.push(data.index);
    }
  }
  if (retainedIndices.length === 0) {
    return;
  }
  let depopulated = false;
  for (const [el, data] of state.pageDataMap) {
    if (!data.rendered) {
      continue;
    }
    const keepRendered = retainedIndices.some(
      (retainedIndex) =>
        Math.abs(data.index - retainedIndex) <= VIRTUALIZATION_BUFFER + 1,
    );
    if (!keepRendered) {
      depopulatePageShell(el, state.pageDataMap);
      depopulated = true;
    }
  }
  if (depopulated) {
    emitPainterPainted(container);
  }
}

/**
 * Paint `shell` and its buffer neighbours now, ahead of the observer, so a
 * navigation can scroll straight onto painted content instead of passing blank
 * shells. No-op for containers `renderPages` did not virtualize.
 */
export function renderPagesAround(
  container: HTMLElement,
  shell: HTMLElement,
): void {
  const state = (container as PageContainer).__pageRenderState;
  const data = state?.pageDataMap.get(shell);
  if (!state || !data) {
    return;
  }
  populatePageRange(state, data.index);
}

/**
 * Force every virtualized page shell in `container` to be fully rendered.
 *
 * Virtualization keeps off-screen pages as empty shells, so cloning the pages
 * container for print (or any DOM snapshot) yields blank pages past the visible
 * band. Callers that need every page populated — print, export-to-HTML, pdf
 * snapshot — should call this first.
 *
 * No-op for small documents (rendered eagerly) or containers that were never
 * managed by `renderPages`. Returns the number of shells populated by this
 * call (useful for tests).
 *
 * Ported from eigenpal/docx-editor `layout-painter/renderPage/virtualization.ts`.
 */
export function renderAllPagesNow(container: HTMLElement): number {
  const pc = container as PageContainer;
  const state = pc.__pageRenderState;
  if (!state) {
    return 0;
  }

  const { pageStates, totalPages, currentOptions, pageDataMap } = state;
  let populated = 0;
  for (const { element } of pageStates) {
    const data = pageDataMap.get(element);
    if (!data || data.rendered) {
      continue;
    }
    populatePageShell(element, pageDataMap, totalPages, currentOptions);
    populated++;
  }
  return populated;
}

/**
 * Surgically replace only the content area of a rendered page shell.
 * Preserves header/footer elements to avoid blinking.
 */
function clearRenderedPage(shell: HTMLElement): void {
  releaseDisplayPageResources(shell);
  shell.innerHTML = "";
}

function removeRenderedPage(element: Element): void {
  releaseDisplayPageResources(element);
  element.remove();
}

function replaceRenderedPageElement(
  oldElement: Element,
  newElement: Element,
): void {
  releaseDisplayPageResources(oldElement);
  oldElement.replaceWith(newElement);
}

function repopulatePageContent(
  shell: HTMLElement,
  pageDataMap: Map<
    HTMLElement,
    { page: Page; index: number; rendered: boolean }
  >,
  totalPages: number,
  options: FullPageOptions,
): void {
  const data = pageDataMap.get(shell);
  if (!data) {
    return;
  }

  const { context, pageOptions } = buildPageRenderArgs(
    data.page,
    totalPages,
    options,
  );

  // Render a full page off-screen
  const fullPageEl = renderPage(data.page, context, pageOptions);

  // Extract the new content area from the rendered page
  const newContentEl = fullPageEl.querySelector(`.${PAGE_CLASS_NAMES.content}`);
  const oldContentEl = shell.querySelector(`.${PAGE_CLASS_NAMES.content}`);
  const newFontStyle = fullPageEl.querySelector(":scope > style");
  const oldFontStyle = shell.querySelector(":scope > style");

  if (newContentEl && oldContentEl) {
    if (newFontStyle && oldFontStyle) {
      replaceRenderedPageElement(oldFontStyle, newFontStyle);
    } else if (newFontStyle) {
      shell.prepend(newFontStyle);
    } else if (oldFontStyle) {
      removeRenderedPage(oldFontStyle);
    }
    // Update only the content area — header/footer stay untouched — and in
    // it only the nodes the fresh rendering shows differently.
    if (!reconcileRenderedContent(oldContentEl, newContentEl))
      replaceRenderedPageElement(oldContentEl, newContentEl);
    syncPageWatermarkOverlay(
      shell,
      data.page,
      pageOptions,
      options.document ?? document,
    );
    releaseDisplayPageResources(fullPageEl);
    return;
  }

  // Fallback: full replace if structure doesn't match
  releaseDisplayPageResources(fullPageEl);
  clearRenderedPage(shell);
  data.rendered = false;
  populatePageShell(shell, pageDataMap, totalPages, options);
}

function syncRenderedPmPositionData(
  shell: HTMLElement,
  oldPage: Page,
  newPage: Page,
): boolean {
  const delta = getUniformPagePositionDelta(oldPage, newPage);
  if (delta === null) {
    return false;
  }
  if (delta === 0) {
    return true;
  }

  shiftPaintedPositions(shell, delta);
  return true;
}

function getUniformPagePositionDelta(
  oldPage: Page,
  newPage: Page,
): number | null {
  if (oldPage.fragments.length !== newPage.fragments.length) {
    return null;
  }

  let delta: number | null = null;
  for (let i = 0; i < oldPage.fragments.length; i++) {
    const oldFragment = oldPage.fragments[i];
    const newFragment = newPage.fragments[i];
    if (!oldFragment || !newFragment) {
      return null;
    }
    if (
      oldFragment.kind !== newFragment.kind ||
      oldFragment.blockId !== newFragment.blockId
    ) {
      return null;
    }

    const startDelta = readPositionDelta(
      oldFragment.pmStart,
      newFragment.pmStart,
    );
    if (startDelta !== null) {
      if (delta !== null && delta !== startDelta) {
        return null;
      }
      delta = startDelta;
    }

    const endDelta = readPositionDelta(oldFragment.pmEnd, newFragment.pmEnd);
    if (endDelta !== null) {
      if (delta !== null && delta !== endDelta) {
        return null;
      }
      delta = endDelta;
    }
  }

  return delta;
}

function readPositionDelta(
  previous: number | undefined,
  next: number | undefined,
): number | null {
  if (previous === undefined && next === undefined) {
    return null;
  }
  if (previous === undefined || next === undefined) {
    return null;
  }
  return next - previous;
}

function syncPageShellFingerprints(
  shell: HTMLElement,
  data: { page: Page; index: number },
  options: FullPageOptions,
): void {
  const container = shell.parentElement as PageContainer | null;
  const pageState = container?.__pageRenderState?.pageStates[data.index];
  if (!pageState || pageState.element !== shell) {
    return;
  }

  const pageFootnotes = options.footnotesByPage?.get(data.page.number);
  pageState.fingerprint = computePageFingerprint(
    data.page,
    options.blockLookup,
    pageFootnotes,
  );
  pageState.renderFingerprint = computePageRenderFingerprint(
    data.page,
    options.blockLookup,
    pageFootnotes,
  );
}

/**
 * Find the page shell whose layout fragments cover (or are nearest
 * before) a given ProseMirror position. Returns null if the
 * container has no virtualization state — callers should fall back
 * to the cheaper run-level DOM query in that case.
 *
 * Uses the layout-side Page records (always present even when a
 * page's content hasn't rendered yet under virtualization), so the
 * caller can scroll to the correct page shell and let the
 * IntersectionObserver populate it on demand. This avoids the
 * "many clicks to arrive" failure mode where a per-run DOM query
 * only finds runs in the currently-rendered buffer and steps the
 * viewport one buffer at a time.
 */
export function findPageShellForPmPos(
  container: HTMLElement,
  pmPos: number,
): { element: HTMLElement; isExact: boolean } | null {
  const pc = container as PageContainer;
  const dataMap = pc.__pageRenderState?.pageDataMap;
  if (!dataMap || dataMap.size === 0) {
    return null;
  }
  let bestStartShell: HTMLElement | null = null;
  let bestStart = Number.NEGATIVE_INFINITY;
  for (const [shell, entry] of dataMap) {
    let pageStart = Number.POSITIVE_INFINITY;
    let pageEnd = Number.NEGATIVE_INFINITY;
    for (const fragment of entry.page.fragments) {
      if (fragment.pmStart !== undefined && fragment.pmStart < pageStart) {
        pageStart = fragment.pmStart;
      }
      if (fragment.pmEnd !== undefined && fragment.pmEnd > pageEnd) {
        pageEnd = fragment.pmEnd;
      }
    }
    if (pageStart === Number.POSITIVE_INFINITY) {
      continue;
    }
    // Half-open, like `pmEnd`: the position where a page's last block ends is
    // where the next page's first block starts, and belongs to the next page.
    if (pageStart <= pmPos && pmPos < pageEnd) {
      return { element: shell, isExact: true };
    }
    if (pageStart <= pmPos && pageStart > bestStart) {
      bestStart = pageStart;
      bestStartShell = shell;
    }
  }
  return bestStartShell ? { element: bestStartShell, isExact: false } : null;
}

/**
 * Clear a page shell's content (keep shell dimensions for scroll).
 */
function depopulatePageShell(
  shell: HTMLElement,
  pageDataMap: Map<
    HTMLElement,
    { page: Page; index: number; rendered: boolean }
  >,
): void {
  const data = pageDataMap.get(shell);
  if (!data || !data.rendered) {
    return;
  }

  clearRenderedPage(shell);
  data.rendered = false;

  const container = shell.parentElement as PageContainer | null;
  const pageState = container?.__pageRenderState?.pageStates[data.index];
  if (pageState?.element === shell) {
    pageState.fingerprint = null;
    pageState.renderFingerprint = null;
  }
}
