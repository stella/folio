/**
 * Framework-neutral mapping from ProseMirror positions to the DOM emitted by
 * the layout painter. Framework adapters use this for decorations, anchored
 * chrome, and plugin surfaces without duplicating range geometry.
 */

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

export type RenderedDomContext = {
  getCoordinatesForPosition(pmPos: number): RenderedDomPointResult;
  findElementsForRange(from: number, to: number): Element[];
  getRectsForRange(from: number, to: number): RenderedDomRect[];
  getContainerOffset(): { x: number; y: number };
};

const lineHeightAt = (element: Element, zoom: number): number =>
  closestHtmlElement(element, ".layout-line")?.getBoundingClientRect().height ??
  DEFAULT_LINE_HEIGHT_PX * zoom;

const lineEdgeCarets = function* (
  spans: readonly HTMLElement[],
  pmPos: number,
  zoom: number,
): Generator<PaintedCaret> {
  for (const { element, left, top } of collapsedCarets(spans, pmPos)) {
    yield { element, left, top, height: lineHeightAt(element, zoom) };
  }
};

const textCarets = function* (
  spans: readonly HTMLElement[],
  pmPos: number,
  zoom: number,
): Generator<PaintedCaret> {
  for (const element of spans) {
    const pmStart = readPaintedStart(element) ?? Number.NaN;
    const pmEnd = readPaintedEnd(element) ?? Number.NaN;
    const isTab = element.classList.contains("layout-run-tab");
    if (!(pmPos >= pmStart && (isTab ? pmPos < pmEnd : pmPos <= pmEnd))) {
      continue;
    }
    const textNodes = isTab ? [] : descendantTextNodes(element);
    const charIndex = Math.min(
      Math.max(0, pmPos - pmStart),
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
    yield { element, left, top, height: lineHeightAt(element, zoom) };
  }
};

const emptyRunCarets = function* (
  container: HTMLElement,
  pmPos: number,
  zoom: number,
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
    yield { element, left, top, height: lineHeightAt(element, zoom) };
  }
};

export class RenderedDomContextImpl implements RenderedDomContext {
  readonly #pagesContainer: HTMLElement;
  readonly #zoom: number;

  constructor(pagesContainer: HTMLElement, zoom = 1) {
    this.#pagesContainer = pagesContainer;
    this.#zoom = zoom > 0 ? zoom : 1;
  }

  getCoordinatesForPosition(pmPos: number): RenderedDomPointResult {
    const pages = this.#pagesContainer;
    const zoom = this.#zoom;
    const containerRect = pages.getBoundingClientRect();
    const spans = findBodyPmSpans(pages);
    const painted = resolvePaintedCaret([
      () => lineEdgeCarets(spans, pmPos, zoom),
      () => textCarets(spans, pmPos, zoom),
      () => gapCarets(pages, pmPos),
      () => emptyRunCarets(pages, pmPos, zoom),
    ]);
    if (!painted) {
      return { type: "notFound" };
    }
    const place = {
      x: (painted.left - containerRect.left) / zoom,
      y: (painted.top - containerRect.top) / zoom,
    };
    return painted.type === "shown"
      ? { type: "shown", caret: { ...place, height: painted.height / zoom } }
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
          x: (part.left - containerRect.left) / this.#zoom,
          y: (part.top - containerRect.top) / this.#zoom,
          width: (part.right - part.left) / this.#zoom,
          height: (part.bottom - part.top) / this.#zoom,
        });
      }
    }
    return rects;
  }

  getContainerOffset(): { x: number; y: number } {
    const parent = this.#pagesContainer.parentElement;
    if (!parent) {
      return { x: 0, y: 0 };
    }
    const containerRect = this.#pagesContainer.getBoundingClientRect();
    const parentRect = parent.getBoundingClientRect();
    return {
      x: (containerRect.left - parentRect.left) / this.#zoom,
      y: (containerRect.top - parentRect.top) / this.#zoom,
    };
  }
}

export const createRenderedDomContext = (
  pagesContainer: HTMLElement,
  zoom = 1,
): RenderedDomContext => new RenderedDomContextImpl(pagesContainer, zoom);
