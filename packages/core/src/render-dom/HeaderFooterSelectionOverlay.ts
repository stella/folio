import type { EditorView } from "prosemirror-view";

import {
  type CollapsedLineEdgeCaretGeometry,
  findCollapsedLineEdgeCaretTarget,
  paragraphGapCarets,
} from "../layout-bridge/dom/clickToPositionDom";
import {
  findHfCaretSpan,
  findHfParagraphs,
  findHfPmSpans,
  type HfSlotKind,
  visibleHfPage,
} from "../layout-bridge/dom/findHfPmSpans";
import {
  createTextStreamRange,
  descendantTextNodes,
  totalTextLength,
} from "../layout-bridge/dom/textStreamDom";
import type { DisplayMode } from "../managers/EditorModeManager";
import { getEditorScrollRoot } from "../paged-layout/editorScrollRoot";
import {
  projectMarkupView,
  visibleCaretPosition,
} from "../prosemirror/markupViewProjection";
import { readPaintedEnd, readPaintedStart } from "../utils/paintedPositions";
import { paintedScale } from "../utils/paintedScale";

const CARET_CLASS = "folio-hf-selection-caret";
const RANGE_CLASS = "folio-hf-selection-rect";
const OWNED_SELECTOR = `.${CARET_CLASS}, .${RANGE_CLASS}`;

export type HeaderFooterSelection = {
  from: number;
  kind: HfSlotKind;
  pageNumber?: number;
  rId: string;
  to: number;
};

export type HeaderFooterSelectionRect = {
  height: number;
  width: number;
  x: number;
  y: number;
};

export type HeaderFooterSelectionGeometry = {
  caret: Omit<HeaderFooterSelectionRect, "width"> | null;
  ranges: HeaderFooterSelectionRect[];
};

const relativeRect = (
  rect: Pick<DOMRect, "height" | "left" | "top" | "width">,
  containerRect: DOMRect,
  scale: number,
): HeaderFooterSelectionRect => ({
  x: (rect.left - containerRect.left) / scale,
  y: (rect.top - containerRect.top) / scale,
  width: rect.width / scale,
  height: rect.height / scale,
});

/**
 * The selection as the markup view paints it. A range can remain highlighted
 * while a toolbar owns focus. A caret cannot, and one in text the view hides
 * shows at the nearest visible position, as in the body.
 */
export function headerFooterSelectionForPaint(
  selection: HeaderFooterSelection | null,
  view: Pick<EditorView, "editable" | "hasFocus" | "state"> | null,
  markupView: DisplayMode,
): HeaderFooterSelection | null {
  if (!selection || selection.from !== selection.to) return selection;
  if (!view?.editable || !view.hasFocus()) return null;
  const position = visibleCaretPosition(
    projectMarkupView(view.state, markupView),
    selection.from,
  );
  return position === selection.from
    ? selection
    : { ...selection, from: position, to: position };
}

/** Resolve a persistent header/footer PM selection against its painted DOM. */
export const resolveHeaderFooterSelectionGeometry = (
  pagesContainer: HTMLElement,
  selection: HeaderFooterSelection,
): HeaderFooterSelectionGeometry => {
  const scale = paintedScale(pagesContainer);
  if (scale === undefined) return { caret: null, ranges: [] };
  const containerRect = pagesContainer.getBoundingClientRect();
  const pageScope = (() => {
    if (selection.pageNumber !== undefined)
      return pagesContainer.querySelector<HTMLElement>(
        `.layout-page[data-page-number="${selection.pageNumber}"]`,
      );
    const root = getEditorScrollRoot(pagesContainer);
    if (!root || root.clientHeight === 0) return pagesContainer;
    return visibleHfPage(
      pagesContainer,
      selection.kind,
      selection.rId,
      root.getBoundingClientRect(),
    );
  })();
  if (!pageScope) return { caret: null, ranges: [] };

  if (selection.from === selection.to) {
    // A zero-size run shares its boundaries with visible text. Resolve it
    // before exact anchors so its adjacent glyph box owns the caret and IME.
    const spans = findHfPmSpans(pageScope, selection.kind, selection.rId);
    const caretAt = ({
      left,
      top,
      height,
    }: CollapsedLineEdgeCaretGeometry): HeaderFooterSelectionGeometry => ({
      caret: {
        x: (left - containerRect.left) / scale,
        y: (top - containerRect.top) / scale,
        height: height / scale,
      },
      ranges: [],
    });
    const edge = findCollapsedLineEdgeCaretTarget(spans, selection.from);
    if (edge) return caretAt(edge.geometry);
    const hit = findHfCaretSpan(
      pageScope,
      selection.kind,
      selection.rId,
      selection.from,
      spans,
    );
    if (!hit) {
      const [gap] = paragraphGapCarets(
        findHfParagraphs(pageScope, selection.kind, selection.rId),
        selection.from,
      );
      return gap ? caretAt(gap) : { caret: null, ranges: [] };
    }
    const anchorRect = hit.element.getBoundingClientRect();
    let left = hit.edge === "right" ? anchorRect.right : anchorRect.left;
    let top = anchorRect.top;
    let height = anchorRect.height || 16;
    const pmStart = readPaintedStart(hit.element) ?? Number.NaN;
    const pmEnd = readPaintedEnd(hit.element) ?? Number.NaN;
    const textNodes = descendantTextNodes(hit.element);
    if (
      textNodes.length > 0 &&
      Number.isFinite(pmStart) &&
      Number.isFinite(pmEnd)
    ) {
      const offset = Math.min(
        Math.max(0, selection.from - pmStart),
        totalTextLength(textNodes),
      );
      const range = createTextStreamRange(hit.element, offset, offset);
      if (range) {
        const rangeRect = range.getBoundingClientRect();
        if (rangeRect.height > 0 || rangeRect.width > 0 || rangeRect.left > 0) {
          left = rangeRect.left;
          top = rangeRect.top;
          height = rangeRect.height || height;
        }
      }
    }
    return caretAt({ left, top, height });
  }

  const from = Math.min(selection.from, selection.to);
  const to = Math.max(selection.from, selection.to);
  const ranges: HeaderFooterSelectionRect[] = [];
  for (const span of findHfPmSpans(pageScope, selection.kind, selection.rId)) {
    const spanStart = readPaintedStart(span) ?? Number.NaN;
    const spanEnd = readPaintedEnd(span) ?? Number.NaN;
    if (!Number.isFinite(spanStart) || !Number.isFinite(spanEnd)) continue;
    if (spanEnd <= from || spanStart >= to) continue;

    const textNodes = descendantTextNodes(span);
    if (textNodes.length > 0) {
      const length = totalTextLength(textNodes);
      const startOffset = Math.max(0, from - spanStart);
      const endOffset = Math.min(length, to - spanStart);
      if (startOffset < endOffset) {
        const range = createTextStreamRange(span, startOffset, endOffset);
        if (range) {
          for (const rect of Array.from(range.getClientRects())) {
            ranges.push(relativeRect(rect, containerRect, scale));
          }
          continue;
        }
      }
    }
    ranges.push(
      relativeRect(span.getBoundingClientRect(), containerRect, scale),
    );
  }
  return { caret: null, ranges };
};

const createOverlayElement = (
  pagesContainer: HTMLElement,
  className: string,
): HTMLDivElement => {
  const element = pagesContainer.ownerDocument.createElement("div");
  element.className = className;
  element.style.position = "absolute";
  element.style.pointerEvents = "none";
  return element;
};

export class HeaderFooterSelectionOverlay {
  clear(pagesContainer: HTMLElement): void {
    for (const element of pagesContainer.querySelectorAll(OWNED_SELECTOR)) {
      element.remove();
    }
  }

  sync(
    pagesContainer: HTMLElement,
    selection: HeaderFooterSelection | null,
  ): void {
    this.clear(pagesContainer);
    if (!selection) return;
    const geometry = resolveHeaderFooterSelectionGeometry(
      pagesContainer,
      selection,
    );
    for (const rect of geometry.ranges) {
      const element = createOverlayElement(pagesContainer, RANGE_CLASS);
      element.dataset["testid"] = "hf-selection-rect";
      element.style.left = `${rect.x}px`;
      element.style.top = `${rect.y}px`;
      element.style.width = `${rect.width}px`;
      element.style.height = `${rect.height}px`;
      element.style.background =
        "var(--doc-selection, rgba(66, 133, 244, 0.3))";
      element.style.opacity = "0.35";
      element.style.zIndex = "10";
      pagesContainer.append(element);
    }
    if (!geometry.caret) return;
    const caret = createOverlayElement(pagesContainer, CARET_CLASS);
    caret.dataset["testid"] = "hf-caret";
    caret.style.left = `${geometry.caret.x}px`;
    caret.style.top = `${geometry.caret.y}px`;
    caret.style.width = "2px";
    caret.style.height = `${geometry.caret.height}px`;
    caret.style.background = "var(--doc-canvas-text, #000)";
    caret.style.zIndex = "11";
    caret.style.animation = "folio-caret-blink 1060ms steps(1, end) infinite";
    pagesContainer.append(caret);
  }
}
