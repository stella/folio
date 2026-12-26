/**
 * Framework-neutral mapping from ProseMirror positions to the DOM emitted by
 * the layout painter. Framework adapters use this for decorations, anchored
 * chrome, and plugin surfaces without duplicating range geometry.
 */

import { spanHoldsCaret, spanTextOffset } from "../internal/paintedSpan";
import {
  collapsedCarets,
  gapCarets,
  type PaintedCaret,
  resolvePaintedCaret,
} from "../layout-bridge/dom/clickToPositionDom";
import {
  findBodyEmptyRuns,
  findBodyPmSpans,
} from "../layout-bridge/dom/findBodyPmSpans";
import {
  createTextStreamRange,
  descendantTextNodes,
  measurePaintedSpanRange,
  totalTextLength,
} from "../layout-bridge/dom/textStreamDom";
import type { CaretLookup } from "../layout-bridge/engine/selectionRects";
import { closestHtmlElement } from "../utils/domGuards";
import { createPaintedClipReader, shownPart } from "../utils/paintedCellClip";
import { readPaintedEnd, readPaintedStart } from "../utils/paintedPositions";
import { paintedScale } from "../utils/paintedScale";

const DEFAULT_LINE_HEIGHT_PX = 16;

export type RenderedDomPoint = {
  x: number;
  y: number;
  height: number;
};

export type RenderedDomPointResult = CaretLookup<
  { readonly caret: RenderedDomPoint },
  {
    /** The nearest visible edge, for placing what only sits beside the line. */
    readonly x: number;
    readonly y: number;
  }
>;

export type RenderedDomRect = {
  x: number;
  y: number;
  width: number;
  height: number;
};

/** Places are in page coordinates, whatever scale the pages are painted at. */
export type RenderedDomContext = {
  getCoordinatesForPosition(pmPos: number): RenderedDomPointResult;
  findElementsForRange(from: number, to: number): Element[];
  getRectsForRange(from: number, to: number): RenderedDomRect[];
  /** Zero while the pages have no box; no position resolves then either. */
  getContainerOffset(): { x: number; y: number };
};

const lineHeightAt = (element: Element, scale: number): number =>
  closestHtmlElement(element, ".layout-line")?.getBoundingClientRect().height ??
  DEFAULT_LINE_HEIGHT_PX * scale;

const lineEdgeCarets = function* (
  spans: readonly HTMLElement[],
  pmPos: number,
  scale: number,
): Generator<PaintedCaret> {
  for (const { element, left, top } of collapsedCarets(spans, pmPos)) {
    yield { element, left, top, height: lineHeightAt(element, scale) };
  }
};

const textCarets = function* (
  spans: readonly HTMLElement[],
  pmPos: number,
  scale: number,
): Generator<PaintedCaret> {
  for (const element of spans) {
    const pmStart = readPaintedStart(element) ?? Number.NaN;
    const pmEnd = readPaintedEnd(element) ?? Number.NaN;
    const isTab = element.classList.contains("layout-run-tab");
    if (
      isTab
        ? !(pmPos >= pmStart && pmPos < pmEnd)
        : !spanHoldsCaret(element, pmPos)
    ) {
      continue;
    }
    const textNodes = isTab ? [] : descendantTextNodes(element);
    const charIndex = spanTextOffset(
      element,
      pmPos,
      totalTextLength(textNodes),
    );
    const anchor =
      textNodes.length === 0
        ? element
        : createTextStreamRange(element, charIndex, charIndex);
    if (!anchor) {
      continue;
    }
    const { left, top } = anchor.getBoundingClientRect();
    yield { element, left, top, height: lineHeightAt(element, scale) };
  }
};

const emptyRunCarets = function* (
  container: HTMLElement,
  pmPos: number,
  scale: number,
): Generator<PaintedCaret> {
  for (const element of findBodyEmptyRuns(container)) {
    const paragraph = closestHtmlElement(element, ".layout-paragraph");
    if (!paragraph) {
      continue;
    }
    const pmStart = readPaintedStart(paragraph) ?? Number.NaN;
    const pmEnd = readPaintedEnd(paragraph) ?? Number.NaN;
    if (pmPos < pmStart || pmPos > pmEnd) {
      continue;
    }
    const { left, top } = element.getBoundingClientRect();
    yield { element, left, top, height: lineHeightAt(element, scale) };
  }
};

export class RenderedDomContextImpl implements RenderedDomContext {
  readonly #pagesContainer: HTMLElement;

  constructor(pagesContainer: HTMLElement) {
    this.#pagesContainer = pagesContainer;
  }

  getCoordinatesForPosition(pmPos: number): RenderedDomPointResult {
    const pages = this.#pagesContainer;
    const scale = paintedScale(pages);
    if (scale === undefined) {
      return { type: "notFound" };
    }
    const containerRect = pages.getBoundingClientRect();
    const spans = findBodyPmSpans(pages);
    const painted = resolvePaintedCaret([
      () => lineEdgeCarets(spans, pmPos, scale),
      () => textCarets(spans, pmPos, scale),
      () => gapCarets(pages, pmPos),
      () => emptyRunCarets(pages, pmPos, scale),
    ]);
    if (!painted) {
      return { type: "notFound" };
    }
    const place = {
      x: (painted.left - containerRect.left) / scale,
      y: (painted.top - containerRect.top) / scale,
    };
    return painted.type === "shown"
      ? { type: "shown", caret: { ...place, height: painted.height / scale } }
      : { type: "hidden", ...place };
  }

  findElementsForRange(from: number, to: number): Element[] {
    return findBodyPmSpans(this.#pagesContainer).filter((span) => {
      const pmStart = readPaintedStart(span) ?? Number.NaN;
      const pmEnd = readPaintedEnd(span) ?? Number.NaN;
      return pmEnd > from && pmStart < to;
    });
  }

  getRectsForRange(from: number, to: number): RenderedDomRect[] {
    const scale = paintedScale(this.#pagesContainer);
    if (scale === undefined) {
      return [];
    }
    const containerRect = this.#pagesContainer.getBoundingClientRect();
    const rects: RenderedDomRect[] = [];
    const clipOf = createPaintedClipReader();
    for (const element of this.findElementsForRange(from, to)) {
      if (!(element instanceof HTMLElement)) {
        continue;
      }
      const measurement = measurePaintedSpanRange(element, from, to);
      if (measurement.type === "outside") continue;
      const measuredRects =
        measurement.type === "element" ? [measurement.rect] : measurement.rects;
      const clip = clipOf(element);
      for (const rect of measuredRects) {
        const part = shownPart(rect, clip);
        if (!part) continue;
        rects.push({
          x: (part.left - containerRect.left) / scale,
          y: (part.top - containerRect.top) / scale,
          width: (part.right - part.left) / scale,
          height: (part.bottom - part.top) / scale,
        });
      }
    }
    return rects;
  }

  getContainerOffset(): { x: number; y: number } {
    const parent = this.#pagesContainer.parentElement;
    const scale = paintedScale(this.#pagesContainer);
    if (!parent || scale === undefined) {
      return { x: 0, y: 0 };
    }
    const containerRect = this.#pagesContainer.getBoundingClientRect();
    const parentRect = parent.getBoundingClientRect();
    return {
      x: (containerRect.left - parentRect.left) / scale,
      y: (containerRect.top - parentRect.top) / scale,
    };
  }
}

export const createRenderedDomContext = (
  pagesContainer: HTMLElement,
): RenderedDomContext => new RenderedDomContextImpl(pagesContainer);
