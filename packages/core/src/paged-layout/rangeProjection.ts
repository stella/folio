/**
 * Shared range → paged-canvas rectangle projection.
 *
 * Folio's editor lives off-screen, so features that paint over the
 * document (anonymization highlights, template-directive widgets)
 * must project their `{ from, to }` PM ranges onto container-space
 * rectangles. This mirrors the SelectionOverlay flow: prefer real
 * painted-DOM rects (correct for indents, tabs, justified text, line
 * wraps) and fall back to the layout-coordinate `selectionToRects`
 * projection only for ranges whose DOM spans aren't mounted yet
 * (initial paint, off-screen pages).
 */

import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";

import { findBodyPmSpans } from "../layout-bridge/dom/findBodyPmSpans";
import { findHfPmSpans } from "../layout-bridge/dom/findHfPmSpans";
import { measurePaintedSpanRange } from "../layout-bridge/dom/textStreamDom";
import type { SelectionRect } from "../layout-bridge/engine/selectionRects";
import type { FlowBlock, Layout, Measure } from "../layout-engine/types";
import {
  createPaintedClipReader,
  type PaintedClipReader,
  shownPart,
} from "../utils/paintedCellClip";
import {
  PAINTED_RANGE_SELECTOR,
  readPaintedEnd,
  readPaintedStart,
} from "../utils/paintedPositions";
import { paintedScale, paintedTextScale } from "../utils/paintedScale";

/**
 * An editor range to paint. `story` names the editor document `from` and `to`
 * count in; the body when absent. Only body ranges fall back to the layout
 * where their spans are not painted yet.
 */
export type ProjectableRange = { from: number; to: number; story?: OpStory };

export type ProjectedRange<T extends ProjectableRange> = {
  range: T;
  rects: SelectionRect[];
};

export type RangeProjectionContext = {
  pagesContainer: HTMLElement;
  layout: Layout | null;
  blocks: FlowBlock[];
  measures: Measure[];
};

/** The painted spans of one story, whose positions count in its editor document. */
const storyPmSpans = (
  container: HTMLElement,
  story: OpStory,
): HTMLElement[] => {
  if (story === OP_STORIES.MAIN) return findBodyPmSpans(container);
  if ("rId" in story) return findHfPmSpans(container, story.kind, story.rId);
  return Array.from(
    container.querySelectorAll<HTMLElement>(
      `[data-note-kind="${story.kind}"][data-note-id="${String(story.id)}"] span${PAINTED_RANGE_SELECTOR}`,
    ),
  );
};

const pageIndexOf = (el: Element): number => {
  const page = el.closest(".layout-page");
  const raw =
    page instanceof HTMLElement ? page.dataset["pageNumber"] : undefined;
  return raw ? Number(raw) - 1 : 0;
};

type DomRectsForRangeOptions = {
  pmSpans: readonly HTMLElement[];
  overlayRect: DOMRect;
  scale: number;
  clipOf: PaintedClipReader;
  from: number;
  to: number;
};

/** Real painted-DOM rects for a PM range via `Range.getClientRects`. */
const domRectsForRange = ({
  pmSpans,
  overlayRect,
  scale,
  clipOf,
  from,
  to,
}: DomRectsForRangeOptions): SelectionRect[] => {
  const rects: SelectionRect[] = [];
  const addShown = (spanEl: HTMLElement, rect: DOMRect): void => {
    const part = shownPart(rect, clipOf(spanEl));
    if (!part) {
      return;
    }
    rects.push({
      x: (part.left - overlayRect.left) / scale,
      y: (part.top - overlayRect.top) / scale,
      width: (part.right - part.left) / scale,
      height: (part.bottom - part.top) / scale,
      pageIndex: pageIndexOf(spanEl),
    });
  };
  for (const spanEl of pmSpans) {
    const measured = measurePaintedSpanRange(spanEl, from, to);
    if (measured.type === "outside") continue;
    const parts =
      measured.type === "element" ? [measured.rect] : measured.rects;
    for (const rect of parts) addShown(spanEl, rect);
  }
  return rects;
};

/** The painted elements of `selector` on the given pages, in container space. */
export const measurePaintedBoxes = (
  pagesContainer: HTMLElement,
  selector: string,
  pages: ReadonlySet<number>,
): SelectionRect[] => {
  const scale = paintedScale(pagesContainer);
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  if (!overlay || scale === undefined) {
    return [];
  }
  const overlayRect = overlay.getBoundingClientRect();
  const boxes: SelectionRect[] = [];
  for (const element of pagesContainer.querySelectorAll(selector)) {
    const pageIndex = pageIndexOf(element);
    if (!pages.has(pageIndex)) continue;
    const rect = element.getBoundingClientRect();
    boxes.push({
      x: (rect.left - overlayRect.left) / scale,
      y: (rect.top - overlayRect.top) / scale,
      width: rect.width / scale,
      height: rect.height / scale,
      pageIndex,
    });
  }
  return boxes;
};

/**
 * Stable text-column left edge in container space: the minimum painted run-span
 * left on the first page. Gutter widgets (e.g. the block-directive rail) anchor
 * to this instead of a single re-projected range's `rects[0].x`, which can flip
 * horizontally between paint passes while content above reflows. The page's
 * left margin is fixed, so this value holds steady as text is edited.
 */
export const measureContentLeft = (
  pagesContainer: HTMLElement,
): number | null => {
  const scale = paintedScale(pagesContainer);
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  const firstPage = pagesContainer.querySelector(".layout-page");
  if (!overlay || !firstPage || scale === undefined) {
    return null;
  }
  const spans = findBodyPmSpans(firstPage);
  if (spans.length === 0) {
    return null;
  }
  const overlayLeft = overlay.getBoundingClientRect().left;
  let min = Number.POSITIVE_INFINITY;
  for (const span of spans) {
    const left = span.getBoundingClientRect().left;
    if (left < min) {
      min = left;
    }
  }
  return Number.isFinite(min) ? (min - overlayLeft) / scale : null;
};

/**
 * One page's body-content vertical extent in container space. `.layout-page-content`
 * is inset by the page margins, so its box excludes the header/footer and the
 * inter-page gap — exactly the region a gutter rail is allowed to paint over.
 */
export type PageContentBand = {
  /** 0-based page index (from `data-page-number` minus one). */
  pageIndex: number;
  /** Top of the body content area, container space. */
  top: number;
  /** Bottom of the body content area, container space. */
  bottom: number;
};

/**
 * Left-margin geometry the block-directive rails need in one measurement pass:
 * the text-column left edge (rail anchor), the usable left-margin width (gutter
 * budget), and each page's body-content band (so a rail can be clipped per page
 * instead of running across page breaks). Measured O(pages), never per-range.
 */
export type DirectiveGutterGeometry = {
  /** Text-column left edge, container space. Rails anchor here. */
  contentLeft: number;
  /** Usable left-margin width: `contentLeft - pageLeftEdge`. Drives the budget. */
  marginWidth: number;
  /** Per-page body-content vertical bands, in document order. */
  pageBands: PageContentBand[];
};

export const measureDirectiveGutter = (
  pagesContainer: HTMLElement,
): DirectiveGutterGeometry | null => {
  // No rails until the pages have a box to measure them in.
  const scale = paintedScale(pagesContainer);
  if (scale === undefined) {
    return null;
  }
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  const pages = pagesContainer.querySelectorAll<HTMLElement>(".layout-page");
  if (!overlay || pages.length === 0) {
    return null;
  }
  const overlayRect = overlay.getBoundingClientRect();
  const pageBands: PageContentBand[] = [];
  let contentLeft: number | null = null;
  let marginWidth: number | null = null;
  for (const [domIndex, page] of pages.entries()) {
    const contentEl = page.querySelector<HTMLElement>(".layout-page-content");
    if (!contentEl) {
      continue;
    }
    const pageNumberRaw = page.dataset["pageNumber"];
    const pageIndex = pageNumberRaw ? Number(pageNumberRaw) - 1 : domIndex;
    const contentRect = contentEl.getBoundingClientRect();
    pageBands.push({
      pageIndex,
      top: (contentRect.top - overlayRect.top) / scale,
      bottom: (contentRect.bottom - overlayRect.top) / scale,
    });
    if (contentLeft === null) {
      const pageRect = page.getBoundingClientRect();
      contentLeft = (contentRect.left - overlayRect.left) / scale;
      marginWidth = Math.max(0, (contentRect.left - pageRect.left) / scale);
    }
  }
  if (contentLeft === null || marginWidth === null) {
    return null;
  }
  return { contentLeft, marginWidth, pageBands };
};

/**
 * Computed text style of the painted run at a PM position. Overlays
 * that paint substituted text over the pages (template fill preview,
 * AI suggestion replacement) copy these so the injected text matches
 * the surrounding run instead of the overlay container's base font.
 */
export type ProjectedRunFont = {
  fontFamily: string;
  fontSize: string;
  fontWeight: string;
  fontStyle: string;
  letterSpacing: string;
  color: string;
};

/** A computed length of a run in page pixels; `normal` stays as it is. */
const atPageScale = (length: string, scale: number): string =>
  scale === 1 || !length.endsWith("px")
    ? length
    : `${Number.parseFloat(length) / scale}px`;

/**
 * Sample the painted-run text style at each position in a single walk
 * over the rendered run spans. Positions outside the rendered buffer
 * (virtualized pages) simply stay absent from the result; callers fall
 * back to the overlay's inherited font.
 */
export const collectRunFontsAtPmPositions = (
  pagesContainer: HTMLElement,
  positions: readonly number[],
): Map<number, ProjectedRunFont> => {
  const fonts = new Map<number, ProjectedRunFont>();
  if (positions.length === 0) {
    return fonts;
  }
  const remaining = new Set(positions);
  for (const spanEl of findBodyPmSpans(pagesContainer)) {
    if (remaining.size === 0) {
      break;
    }
    const pmStart = readPaintedStart(spanEl) ?? Number.NaN;
    const pmEnd = readPaintedEnd(spanEl) ?? Number.NaN;
    if (Number.isNaN(pmStart) || Number.isNaN(pmEnd)) {
      continue;
    }
    for (const pos of remaining) {
      if (!(pmStart <= pos && pos < pmEnd)) {
        continue;
      }
      const win = spanEl.ownerDocument.defaultView;
      if (!win) {
        continue;
      }
      const style = win.getComputedStyle(spanEl);
      const scale = paintedTextScale(spanEl);
      fonts.set(pos, {
        fontFamily: style.fontFamily,
        fontSize: atPageScale(style.fontSize, scale),
        fontWeight: style.fontWeight,
        fontStyle: style.fontStyle,
        letterSpacing: atPageScale(style.letterSpacing, scale),
        color: style.color,
      });
      remaining.delete(pos);
    }
  }
  return fonts;
};

export const projectRangesToRects = async <T extends ProjectableRange>(
  ranges: readonly T[],
  ctx: RangeProjectionContext,
): Promise<ProjectedRange<T>[]> => {
  const { pagesContainer, layout, blocks, measures } = ctx;
  const scale = paintedScale(pagesContainer);
  if (ranges.length === 0) {
    return [];
  }
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  const firstPage = pagesContainer.querySelector(".layout-page");
  if (!overlay || !firstPage || scale === undefined) {
    return [];
  }
  const overlayRect = overlay.getBoundingClientRect();
  const pageRect = firstPage.getBoundingClientRect();
  const pageOffsetX = (pageRect.left - overlayRect.left) / scale;
  const pageOffsetY = (pageRect.top - overlayRect.top) / scale;
  const spansByStory = new Map<string, HTMLElement[]>();
  const spansOf = (story: OpStory): HTMLElement[] => {
    const key = JSON.stringify(story);
    let spans = spansByStory.get(key);
    if (spans === undefined) {
      spans = storyPmSpans(pagesContainer, story);
      spansByStory.set(key, spans);
    }
    return spans;
  };

  const clipOf = createPaintedClipReader();
  const result: ProjectedRange<T>[] = [];
  const fallback: T[] = [];
  for (const range of ranges) {
    const story = range.story ?? OP_STORIES.MAIN;
    const rects = domRectsForRange({
      pmSpans: spansOf(story),
      overlayRect,
      scale,
      clipOf,
      from: range.from,
      to: range.to,
    });
    if (rects.length > 0) {
      result.push({ range, rects });
    } else if (story === OP_STORIES.MAIN) {
      fallback.push(range);
    }
  }

  if (fallback.length > 0 && layout && blocks.length > 0) {
    const { readLayoutPositions } =
      await import("../layout-bridge/engine/selectionRects");
    const positions = readLayoutPositions(layout, blocks, measures);
    for (const range of fallback) {
      const rects = positions
        .selectionRects(range.from, range.to)
        .map((rect) => ({
          height: rect.height,
          pageIndex: rect.pageIndex,
          width: rect.width,
          x: rect.x + pageOffsetX,
          y: rect.y + pageOffsetY,
        }));
      if (rects.length > 0) {
        result.push({ range, rects });
      }
    }
  }

  return result;
};
