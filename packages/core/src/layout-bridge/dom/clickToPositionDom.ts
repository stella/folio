import { getEditorScrollRoot } from "../../paged-layout/editorScrollRoot";
/**
 * DOM-based Click-to-Position Mapping
 *
 * Uses the browser's actual rendered DOM to find ProseMirror positions.
 * This is more accurate than geometry-based calculation because it uses
 * the browser's own text rendering with document.elementsFromPoint().
 *
 * DOM elements are tagged with data-pm-start and data-pm-end attributes,
 * enabling binary search to find exact character positions.
 */
import {
  closestHtmlElement,
  findHtmlElement,
  htmlQueryAll,
  queryHtmlElement,
} from "../../utils/domGuards";
import {
  hasPaintedRange,
  hasPaintedStart,
  PAINTED_RANGE_SELECTOR,
  PAINTED_START_SELECTOR,
  readPaintedEnd,
  readPaintedStart,
} from "../../utils/paintedPositions";
import { nearestLine } from "./nearestLine";
import {
  descendantTextNodes,
  logicalTextOffset,
  measurePaintedSpanRange,
  paintedTextOffset,
  textBoundaryAt,
  totalTextLength,
} from "./textStreamDom";

/**
 * Find ProseMirror position from a click using DOM-based detection.
 *
 * @param container - The pages container element
 * @param clientX - Client X coordinate from mouse event
 * @param clientY - Client Y coordinate from mouse event
 * @param zoom - Current zoom level (default 1)
 * @returns ProseMirror position, or null if not found
 */
export function clickToPositionDom(
  container: HTMLElement,
  clientX: number,
  clientY: number,
  zoom: number = 1,
): number | null {
  // Get all elements at the click point
  const elements = document.elementsFromPoint(clientX, clientY);

  // Find the page element
  const pageEl = findHtmlElement(elements, (el) =>
    el.classList.contains("layout-page"),
  );
  if (!pageEl) {
    return null;
  }

  // Glyphs can overhang the line above or below. When a line box is
  // under the pointer, an overhanging glyph cannot claim that line's space.
  const hitLine = findHtmlElement(elements, (el) =>
    el.classList.contains("layout-line"),
  );
  const spanEl = findHtmlElement(elements, (el) => {
    if (el.tagName !== "SPAN" || !hasPaintedRange(el)) return false;
    if (!hitLine) return true;
    const owner = closestHtmlElement(el, ".layout-line");
    return !owner || owner === hitLine;
  });

  if (spanEl) {
    return findPositionInSpan(spanEl, clientX, clientY);
  }

  // Check for empty paragraphs (including inside table cells)
  const emptyRun = findHtmlElement(elements, (el) =>
    el.classList.contains("layout-empty-run"),
  );
  if (emptyRun) {
    const paragraph = closestHtmlElement(emptyRun, ".layout-paragraph");
    if (paragraph && hasPaintedStart(paragraph)) {
      return readPaintedStart(paragraph) ?? Number.NaN;
    }
  }

  // Check for paragraph elements directly (handles clicks in whitespace
  // to the right of text, or table cells where the narrow empty-run span
  // isn't hit but the parent paragraph div is)
  const paragraphEl = findHtmlElement(
    elements,
    (el) => el.classList.contains("layout-paragraph") && hasPaintedStart(el),
  );
  if (paragraphEl && hasPaintedStart(paragraphEl)) {
    // Try to find the nearest span within this paragraph so clicks to the
    // right of text land at the end of the line, not the paragraph start.
    const nearestPos = findNearestSpanInElement(paragraphEl, clientX, clientY);
    if (nearestPos !== null) {
      return nearestPos;
    }
    return readPaintedStart(paragraphEl) ?? Number.NaN;
  }

  // Check if click is within a table cell. When clicking in empty space below
  // text in a cell, restrict the search to spans within that cell to avoid
  // the cursor jumping to a different cell (fixes #54).
  const cellEl = findHtmlElement(elements, (el) =>
    el.classList.contains("layout-table-cell"),
  );
  if (cellEl) {
    return findNearestSpanInElement(cellEl, clientX, clientY);
  }

  // Fallback: Find nearest text span on the page
  return findNearestSpan(container, pageEl, clientX, clientY, zoom);
}

/** Keeps a queried height clear of the pixel a run's box shares with its edge. */
const GLYPH_BOX_INSET_PX = 1;

/**
 * Find exact position within a text span. Defers to the
 * browser's own hit-tester (`caretPositionFromPoint` /
 * `caretRangeFromPoint`) — that's what every native text
 * editor uses, and it correctly handles bidi runs, kerning,
 * variable fonts, sub-pixel rendering, and line wrap. Falls
 * back to a per-glyph rect scan when the browser API is
 * unavailable or returns a point outside this span (e.g. the
 * caret API resolved to a sibling text node at the same y).
 */
export function findPositionInSpan(
  spanEl: HTMLElement,
  clientX: number,
  clientY: number,
): number | null {
  const pmStart = readPaintedStart(spanEl) ?? Number.NaN;
  const pmEnd = readPaintedEnd(spanEl) ?? Number.NaN;

  // Special handling for tab spans - they have a visual width but only contain NBSP
  // Clicking anywhere on a tab should position cursor at start or end based on click position
  if (spanEl.classList.contains("layout-run-tab")) {
    const rect = spanEl.getBoundingClientRect();
    const midpoint = (rect.left + rect.right) / 2;
    // Click in left half -> start of tab, right half -> end of tab
    return clientX < midpoint ? pmStart : pmEnd;
  }

  const textNodes = descendantTextNodes(spanEl);
  if (textNodes.length === 0) {
    // No text content - return start position
    return pmStart;
  }

  const textLength = totalTextLength(textNodes);

  if (textLength === 0) {
    return pmStart;
  }

  if (pmEnd - pmStart === 1 && textLength > 1) {
    const ownerDoc = spanEl.ownerDocument;
    const range = ownerDoc.createRange();
    const distanceToBoundary = (offset: number): number => {
      const boundary = textBoundaryAt(textNodes, offset, "start");
      if (!boundary) return Number.POSITIVE_INFINITY;
      range.setStart(boundary.node, boundary.offset);
      range.setEnd(boundary.node, boundary.offset);
      const rect = range.getBoundingClientRect();
      const nearestY = Math.max(rect.top, Math.min(rect.bottom, clientY));
      return Math.hypot(clientX - rect.left, clientY - nearestY);
    };
    return distanceToBoundary(0) < distanceToBoundary(textLength)
      ? pmStart
      : pmEnd;
  }

  const ownerDoc = spanEl.ownerDocument;
  // A line is taller than its glyphs. Above or below them the browser answers
  // with an end of the text, so ask at the nearest height on the glyphs.
  const { top, bottom } = spanEl.getBoundingClientRect();
  const inset = Math.min(GLYPH_BOX_INSET_PX, (bottom - top) / 2);
  const glyphY = Math.max(top + inset, Math.min(bottom - inset, clientY));
  const native = caretOffsetFromPoint(ownerDoc, textNodes, clientX, glyphY);
  if (native !== null) {
    return pmStart + Math.min(native, pmEnd - pmStart);
  }

  // Fallback: per-glyph rect scan. Pick the glyph whose
  // visual midpoint is closest to `clientX` rather than
  // walking forward and breaking on the first midpoint
  // past the cursor — that shortcut assumes monotonic
  // increasing X, which is only true for LTR runs and
  // would resolve to the wrong glyph in a bidi/RTL
  // section. Distance-minimisation is direction-agnostic.
  // The earlier binary search compared `clientX` against
  // the `getBoundingClientRect().left` of a collapsed
  // range at offset `mid`, but that's the *caret* X
  // (boundary between glyphs N-1 and N), not any glyph's
  // centre, and the tie-break preferred the caret to the
  // right of the click on every exact midpoint, which
  // shifted drag selections one PM position left.
  // Reuse a single `Range` across the whole loop —
  // `createRange()` per iteration leaks DOM allocations
  // on long spans, and each `getBoundingClientRect()`
  // already forces a layout reflow we can't avoid.
  const range = ownerDoc.createRange();
  let bestOffset = 0;
  let bestDistance = Number.POSITIVE_INFINITY;
  let charsProcessed = 0;
  for (const text of textNodes) {
    for (let i = 0; i < text.length; i++) {
      range.setStart(text, i);
      range.setEnd(text, i + 1);
      const rect = range.getBoundingClientRect();
      if (rect.width === 0 && rect.height === 0) {
        continue;
      }
      const midpoint = rect.left + rect.width / 2;
      const distance = Math.abs(clientX - midpoint);
      if (distance < bestDistance) {
        bestDistance = distance;
        // Click lands in the right half of glyph `i` →
        // caret should sit AFTER the glyph (offset i+1);
        // left half → caret BEFORE (offset i).
        bestOffset = charsProcessed + (clientX < midpoint ? i : i + 1);
      }
    }
    charsProcessed += text.length;
  }
  return pmStart + Math.min(bestOffset, pmEnd - pmStart);
}

/**
 * Resolve `(clientX, clientY)` to a character offset
 * inside `text` using the browser's caret hit-tester.
 * Returns `null` if the API is unavailable or resolved to
 * a different node — callers fall back to a glyph-by-glyph
 * scan in that case.
 */
function caretOffsetFromPoint(
  ownerDoc: Document,
  textNodes: readonly Text[],
  clientX: number,
  clientY: number,
): number | null {
  // `caretPositionFromPoint` is the spec'd successor;
  // `caretRangeFromPoint` is the older WebKit-rooted API
  // still shipped by Chromium and Safari. Try both.
  type LegacyDocument = Document & {
    caretPositionFromPoint?: (
      x: number,
      y: number,
    ) => { offsetNode: Node; offset: number } | null;
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
  };
  const doc: LegacyDocument = ownerDoc;
  if (typeof doc.caretPositionFromPoint === "function") {
    const pos = doc.caretPositionFromPoint(clientX, clientY);
    if (pos) {
      const offset = logicalTextOffset(textNodes, pos.offsetNode, pos.offset);
      if (offset !== null) return offset;
    }
  }
  if (typeof doc.caretRangeFromPoint === "function") {
    const range = doc.caretRangeFromPoint(clientX, clientY);
    if (range) {
      const offset = logicalTextOffset(
        textNodes,
        range.startContainer,
        range.startOffset,
      );
      if (offset !== null) return offset;
    }
  }
  return null;
}

/**
 * Find the nearest text span within a specific element (e.g. a table cell).
 * Used when a click lands in empty space within a cell to keep the cursor
 * inside that cell rather than jumping to a different one.
 */
function findNearestSpanInElement(
  element: HTMLElement,
  clientX: number,
  clientY: number,
): number | null {
  // Check for empty paragraphs within this element
  const emptyRun = queryHtmlElement(element, ".layout-empty-run");
  if (emptyRun) {
    // Prefer the empty-run's own PM position — the renderer sets it to the
    // hard-break position for a paragraph ending in `<w:br/>`, so a click on
    // that trailing blank row lands after the break rather than at the
    // paragraph start. Fall back to the paragraph start. (eigenpal/docx-editor#752.)
    if (hasPaintedStart(emptyRun)) {
      return readPaintedStart(emptyRun) ?? Number.NaN;
    }
    const paragraph = closestHtmlElement(emptyRun, ".layout-paragraph");
    if (paragraph && hasPaintedStart(paragraph)) {
      return readPaintedStart(paragraph) ?? Number.NaN;
    }
  }

  // Find the closest line within this element
  const lines = htmlQueryAll(element, ".layout-line");
  const closestLine = nearestLine(lines, clientY);
  if (!closestLine) {
    // No lines - try paragraph directly
    const paragraph = queryHtmlElement(
      element,
      `.layout-paragraph${PAINTED_START_SELECTOR}`,
    );
    if (paragraph !== null && hasPaintedStart(paragraph)) {
      return readPaintedStart(paragraph) ?? Number.NaN;
    }
    // Last resort: use the cell's own PM position
    if (hasPaintedStart(element)) {
      return readPaintedStart(element) ?? Number.NaN;
    }
    return null;
  }

  // Find closest span in that line
  const lineSpans = htmlQueryAll(closestLine, `span${PAINTED_RANGE_SELECTOR}`);
  if (lineSpans.length === 0) {
    const paragraph = closestHtmlElement(closestLine, ".layout-paragraph");
    if (paragraph !== null && hasPaintedStart(paragraph)) {
      return readPaintedStart(paragraph) ?? Number.NaN;
    }
    return null;
  }

  let closestSpan: HTMLElement | null = null;
  let closestSpanDistance = Infinity;

  for (const spanEl of lineSpans) {
    const rect = spanEl.getBoundingClientRect();

    if (clientX >= rect.left && clientX <= rect.right) {
      return findPositionInSpan(spanEl, clientX, clientY);
    }

    const distance =
      clientX < rect.left ? rect.left - clientX : clientX - rect.right;
    if (distance < closestSpanDistance) {
      closestSpanDistance = distance;
      closestSpan = spanEl;
    }
  }

  if (!closestSpan) {
    return null;
  }

  const rect = closestSpan.getBoundingClientRect();
  if (clientX < rect.left) {
    return readPaintedStart(closestSpan) ?? Number.NaN;
  }
  return readPaintedEnd(closestSpan) ?? Number.NaN;
}

/**
 * Find the nearest text span when click is not directly on text.
 * This handles clicks in margins, between lines, etc.
 */
function findNearestSpan(
  _container: HTMLElement,
  pageEl: HTMLElement,
  clientX: number,
  clientY: number,
  _zoom: number,
): number | null {
  // Get all text spans on this page
  // Scope to body content — `pageEl` is the whole `.layout-page` and
  // includes header/footer subtrees whose `data-pm-start` collides with body
  // PM positions (HF content is a separate ProseMirror doc). Without scoping,
  // a click outside any body span could resolve to an HF position.
  const spans = htmlQueryAll(
    pageEl,
    `.layout-page-content span${PAINTED_RANGE_SELECTOR}`,
  );
  if (spans.length === 0) {
    const firstP = htmlQueryAll(
      pageEl,
      ".layout-page-content .layout-paragraph",
    ).at(0);
    if (firstP) {
      return readPaintedStart(firstP) || 0;
    }
    return null;
  }

  // Find the closest line to the click Y
  const lines = htmlQueryAll(pageEl, ".layout-page-content .layout-line");
  const closestLine = nearestLine(lines, clientY);
  if (!closestLine) {
    return null;
  }

  // Get spans in this line
  const lineSpans = htmlQueryAll(closestLine, `span${PAINTED_RANGE_SELECTOR}`);
  if (lineSpans.length === 0) {
    // Empty line - find PM position from paragraph
    const paragraph = closestHtmlElement(closestLine, ".layout-paragraph");
    if (paragraph !== null && hasPaintedStart(paragraph)) {
      return readPaintedStart(paragraph) ?? Number.NaN;
    }
    return null;
  }

  // Find closest span in the line
  let closestSpan: HTMLElement | null = null;
  let closestSpanDistance = Infinity;

  for (const spanEl of lineSpans) {
    const rect = spanEl.getBoundingClientRect();

    // Check if click is within span bounds
    if (clientX >= rect.left && clientX <= rect.right) {
      return findPositionInSpan(spanEl, clientX, clientY);
    }

    // Calculate distance to span
    const distance =
      clientX < rect.left ? rect.left - clientX : clientX - rect.right;

    if (distance < closestSpanDistance) {
      closestSpanDistance = distance;
      closestSpan = spanEl;
    }
  }

  if (!closestSpan) {
    return null;
  }

  const rect = closestSpan.getBoundingClientRect();

  // If click is to the left, return start; if right, return end
  if (clientX < rect.left) {
    return readPaintedStart(closestSpan) ?? Number.NaN;
  }
  return readPaintedEnd(closestSpan) ?? Number.NaN;
}

/**
 * Get selection rectangles for a PM range using DOM-based detection.
 *
 * @param container - The pages container element
 * @param from - Start PM position
 * @param to - End PM position
 * @param overlayRect - Bounding rect of the selection overlay
 * @returns Array of selection rectangles in overlay coordinates
 */
export type DomSelectionRect = {
  x: number;
  y: number;
  width: number;
  height: number;
  pageIndex: number;
};

/** Page shells survive virtualization. Search their vertical order before
 * touching any text, including when a large selection starts off screen. */
export function visibleSelectionPages(container: HTMLElement) {
  const root = getEditorScrollRoot(container);
  if (!root) return undefined;
  const viewport = root.getBoundingClientRect();
  const pages = container.getElementsByClassName("layout-page");
  let low = 0;
  let high = pages.length;
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    const page = pages.item(mid);
    if (!page) break;
    if (page.getBoundingClientRect().bottom <= viewport.top) low = mid + 1;
    else high = mid;
  }

  const visible = new Map<number, HTMLElement>();
  for (let index = low; index < pages.length; index++) {
    const page = pages.item(index);
    if (!(page instanceof HTMLElement)) continue;
    const rect = page.getBoundingClientRect();
    if (rect.top >= viewport.bottom) break;
    if (rect.right > viewport.left && rect.left < viewport.right) {
      visible.set(index, page);
    }
  }
  return visible;
}

export function getSelectionRectsFromDom(
  container: HTMLElement,
  from: number,
  to: number,
  overlayRect: DOMRect,
  pages = visibleSelectionPages(container),
): DomSelectionRect[] {
  const rects: DomSelectionRect[] = [];

  // Find all spans that intersect with the selection
  // Scope the query to body content. Headers and footers go through a
  // separate ProseMirror document whose positions also start at 1, so an
  // HF span can carry the same `data-pm-start` as a body run — without the
  // scope, body selections paint phantom rects on HF text and clicks in
  // body coords could resolve to HF positions.
  const selector = `.layout-page-content span${PAINTED_RANGE_SELECTOR}`;
  const spans = pages
    ? Array.from(pages.values()).flatMap((page) => htmlQueryAll(page, selector))
    : htmlQueryAll(container, selector);

  for (const spanEl of spans) {
    const measurement = measurePaintedSpanRange(spanEl, from, to);
    if (measurement.type === "outside") continue;
    const pageEl = closestHtmlElement(spanEl, ".layout-page");
    const pageIndex = pageEl
      ? Number(pageEl.dataset["pageNumber"] || 1) - 1
      : 0;
    const clientRects =
      measurement.type === "element" ? [measurement.rect] : measurement.rects;
    for (const clientRect of clientRects) {
      rects.push({
        x: clientRect.left - overlayRect.left,
        y: clientRect.top - overlayRect.top,
        width: clientRect.width,
        height: clientRect.height,
        pageIndex,
      });
    }
  }

  return rects;
}

/**
 * Get caret position from DOM for a PM position.
 *
 * @param container - The pages container element
 * @param pmPos - ProseMirror position
 * @param overlayRect - Bounding rect of the selection overlay
 * @returns Caret position in overlay coordinates, or null
 */
export type DomCaretPosition = {
  x: number;
  y: number;
  height: number;
  pageIndex: number;
};

export type CollapsedLineEdgeCaretGeometry = {
  left: number;
  top: number;
  /** Viewport height of the visual anchor. Full-line caret painters retain
   * their own line-height policy instead of using this glyph-box height. */
  height: number;
};

const trailingSpaceAdvance = (span: HTMLElement, pmPos: number) => {
  const start = readPaintedStart(span) ?? Number.NaN;
  const end = readPaintedEnd(span) ?? Number.NaN;
  const advance = Number(span.dataset["collapsedSpaceAdvance"]);
  if (
    !Number.isFinite(start) ||
    !Number.isFinite(end) ||
    !Number.isFinite(advance)
  )
    return 0;
  return Math.max(0, Math.min(pmPos, end) - start) * advance;
};

/**
 * Resolve viewport geometry for a line-edge space span that the painter keeps
 * addressable but collapses to zero font size. Browser ranges inside those
 * spans report their zero-height baseline as `top`, which makes a caret appear
 * below the line until visible text is typed. Anchor the caret to the nearest
 * painted sibling instead; an all-whitespace line falls back to its line box.
 */
export function getCollapsedLineEdgeCaretGeometry(
  spanEl: HTMLElement,
  pmPos?: number,
): CollapsedLineEdgeCaretGeometry | null {
  const isLeading = spanEl.dataset["collapsedLeadingSpaces"] === "true";
  const isTrailing = spanEl.dataset["collapsedTrailingSpaces"] === "true";
  if (!isLeading && !isTrailing) {
    return null;
  }

  let advance =
    isTrailing && pmPos !== undefined ? trailingSpaceAdvance(spanEl, pmPos) : 0;
  let sibling: Element | null = isTrailing
    ? spanEl.previousElementSibling
    : spanEl.nextElementSibling;
  while (
    sibling &&
    (sibling.getAttribute("data-collapsed-leading-spaces") === "true" ||
      sibling.getAttribute("data-collapsed-trailing-spaces") === "true")
  ) {
    // Formatting may split trailing spaces into several zero-width runs
    // with the same origin. Each keeps its own measured space width.
    if (
      isTrailing &&
      pmPos !== undefined &&
      sibling instanceof HTMLElement &&
      sibling.dataset["collapsedTrailingSpaces"] === "true"
    )
      advance += trailingSpaceAdvance(sibling, pmPos);
    sibling = isTrailing
      ? sibling.previousElementSibling
      : sibling.nextElementSibling;
  }

  const spanRect = spanEl.getBoundingClientRect();
  const line = closestHtmlElement(spanEl, ".layout-line");
  const anchorRect =
    sibling?.getBoundingClientRect() ??
    line?.getBoundingClientRect() ??
    spanRect;
  const lineRect = line?.getBoundingClientRect();
  const lineScale =
    line && line.offsetWidth > 0 && lineRect
      ? lineRect.width / line.offsetWidth
      : 1;
  const inlineDirection = spanRect.left <= anchorRect.left ? -1 : 1;
  const trailingAdvance =
    lineScale > 0 ? advance * lineScale * inlineDirection : 0;

  return {
    left: spanRect.left + trailingAdvance,
    top: anchorRect.top,
    height: anchorRect.height || lineRect?.height || 16,
  };
}

export type CollapsedLineEdgeCaretTarget = {
  span: HTMLElement;
  geometry: CollapsedLineEdgeCaretGeometry;
};

/**
 * Prefer a collapsed line-edge span when multiple painted spans share the PM
 * position. Generic text runs use inclusive endpoints, so DOM order alone
 * cannot decide which span owns a boundary.
 */
export function findCollapsedLineEdgeCaretTarget(
  spans: readonly HTMLElement[],
  pmPos: number,
): CollapsedLineEdgeCaretTarget | null {
  for (const span of spans) {
    const pmStart = readPaintedStart(span) ?? Number.NaN;
    const pmEnd = readPaintedEnd(span) ?? Number.NaN;
    if (pmPos < pmStart || pmPos > pmEnd) {
      continue;
    }

    const geometry = getCollapsedLineEdgeCaretGeometry(span, pmPos);
    if (geometry) {
      return { span, geometry };
    }
  }
  return null;
}

const getPaintedSpanCaretGeometry = (
  span: HTMLElement,
  pmPos: number,
): CollapsedLineEdgeCaretGeometry => {
  const collapsed = getCollapsedLineEdgeCaretGeometry(span, pmPos);
  if (collapsed) return collapsed;

  const spanRect = span.getBoundingClientRect();
  const line = closestHtmlElement(span, ".layout-line");
  const lineHeight =
    line?.getBoundingClientRect().height || spanRect.height || 16;
  if (span.classList.contains("layout-run-tab")) {
    const pmEnd = readPaintedEnd(span) ?? Number.NaN;
    return {
      left: pmPos >= pmEnd ? spanRect.right : spanRect.left,
      top: spanRect.top,
      height: lineHeight,
    };
  }

  const textNodes = descendantTextNodes(span);
  if (textNodes.length === 0) {
    return { left: spanRect.left, top: spanRect.top, height: lineHeight };
  }

  const pmStart = readPaintedStart(span) ?? Number.NaN;
  const charIndex = paintedTextOffset({
    pmStart,
    pmEnd: readPaintedEnd(span) ?? Number.NaN,
    pmPosition: pmPos,
    textLength: totalTextLength(textNodes),
  });
  const boundary = textBoundaryAt(textNodes, charIndex, "start");
  if (!boundary) {
    return { left: spanRect.left, top: spanRect.top, height: lineHeight };
  }
  const range = span.ownerDocument.createRange();
  range.setStart(boundary.node, boundary.offset);
  range.setEnd(boundary.node, boundary.offset);
  const rangeRect = range.getBoundingClientRect();
  return {
    left: rangeRect.left,
    top: rangeRect.top,
    height: rangeRect.height || lineHeight,
  };
};

/**
 * Map an unpainted inline position inside a paragraph to the nearest painted
 * span boundary. Inline metadata and folded fields occupy ProseMirror
 * positions without emitting glyphs; their carets belong at the adjacent text
 * slot, not at the paragraph box's physical edge.
 */
export function findParagraphGapCaretTarget(
  container: ParentNode,
  pmPos: number,
): CollapsedLineEdgeCaretTarget | null {
  let best:
    { span: HTMLElement; boundaryPos: number; distance: number } | undefined;
  for (const paragraph of htmlQueryAll(
    container,
    ".layout-page-content .layout-paragraph",
  )) {
    const paragraphStart = readPaintedStart(paragraph) ?? Number.NaN;
    const paragraphEnd = readPaintedEnd(paragraph) ?? Number.NaN;
    if (!(pmPos > paragraphStart && pmPos < paragraphEnd)) continue;

    for (const span of htmlQueryAll(
      paragraph,
      `span${PAINTED_RANGE_SELECTOR}`,
    )) {
      const spanStart = readPaintedStart(span) ?? Number.NaN;
      const spanEnd = readPaintedEnd(span) ?? Number.NaN;
      if (!Number.isFinite(spanStart) || !Number.isFinite(spanEnd)) continue;
      const boundaryPos = pmPos < spanStart ? spanStart : spanEnd;
      const distance = Math.abs(boundaryPos - pmPos);
      if (!best || distance < best.distance) {
        best = { span, boundaryPos, distance };
      }
    }
  }
  if (!best) return null;
  return {
    span: best.span,
    geometry: getPaintedSpanCaretGeometry(best.span, best.boundaryPos),
  };
}

export function getCaretPositionFromDom(
  container: HTMLElement,
  pmPos: number,
  overlayRect: DOMRect,
): DomCaretPosition | null {
  // Find span containing this position
  // Scope the query to body content. Headers and footers go through a
  // separate ProseMirror document whose positions also start at 1, so an
  // HF span can carry the same `data-pm-start` as a body run — without the
  // scope, body selections paint phantom rects on HF text and clicks in
  // body coords could resolve to HF positions.
  const spans = htmlQueryAll(
    container,
    `.layout-page-content span${PAINTED_RANGE_SELECTOR}`,
  );

  const collapsedTarget = findCollapsedLineEdgeCaretTarget(spans, pmPos);
  if (collapsedTarget) {
    const pageEl = closestHtmlElement(collapsedTarget.span, ".layout-page");
    const pageIndex = pageEl
      ? Number(pageEl.dataset["pageNumber"] || 1) - 1
      : 0;
    return {
      x: collapsedTarget.geometry.left - overlayRect.left,
      y: collapsedTarget.geometry.top - overlayRect.top,
      height: collapsedTarget.geometry.height,
      pageIndex,
    };
  }

  for (const spanEl of spans) {
    const pmStart = readPaintedStart(spanEl) ?? Number.NaN;
    const pmEnd = readPaintedEnd(spanEl) ?? Number.NaN;

    // Special handling for tab spans - use exclusive end to avoid boundary conflicts
    // Tab at [5,6) means position 6 belongs to the next run, not the tab
    if (spanEl.classList.contains("layout-run-tab")) {
      if (pmPos >= pmStart && pmPos < pmEnd) {
        const spanRect = spanEl.getBoundingClientRect();
        const pageEl = closestHtmlElement(spanEl, ".layout-page");
        const pageIndex = pageEl
          ? Number(pageEl.dataset["pageNumber"] || 1) - 1
          : 0;
        const lineEl = closestHtmlElement(spanEl, ".layout-line");
        const lineHeight = lineEl ? lineEl.offsetHeight : 16;

        // Position caret at start of tab (only position within tab)
        return {
          x: spanRect.left - overlayRect.left,
          y: spanRect.top - overlayRect.top,
          height: lineHeight,
          pageIndex,
        };
      }
      continue; // Skip to next span
    }

    // For text runs, use inclusive range
    if (pmPos >= pmStart && pmPos <= pmEnd) {
      const textNodes = descendantTextNodes(spanEl);
      if (textNodes.length === 0) {
        // No text - use span bounds
        const spanRect = spanEl.getBoundingClientRect();
        const pageEl = closestHtmlElement(spanEl, ".layout-page");
        const pageIndex = pageEl
          ? Number(pageEl.dataset["pageNumber"] || 1) - 1
          : 0;
        const lineEl = closestHtmlElement(spanEl, ".layout-line");
        const lineHeight = lineEl ? lineEl.offsetHeight : 16;

        return {
          x: spanRect.left - overlayRect.left,
          y: spanRect.top - overlayRect.top,
          height: lineHeight,
          pageIndex,
        };
      }

      const charIndex = paintedTextOffset({
        pmStart,
        pmEnd,
        pmPosition: pmPos,
        textLength: totalTextLength(textNodes),
      });
      const boundary = textBoundaryAt(textNodes, charIndex, "start");
      if (!boundary) {
        continue;
      }

      const ownerDoc = spanEl.ownerDocument;

      const range = ownerDoc.createRange();
      range.setStart(boundary.node, boundary.offset);
      range.setEnd(boundary.node, boundary.offset);

      const rangeRect = range.getBoundingClientRect();
      const pageEl = closestHtmlElement(spanEl, ".layout-page");
      const pageIndex = pageEl
        ? Number(pageEl.dataset["pageNumber"] || 1) - 1
        : 0;
      const lineEl = closestHtmlElement(spanEl, ".layout-line");
      const lineHeight = lineEl ? lineEl.offsetHeight : 16;

      return {
        x: rangeRect.left - overlayRect.left,
        y: rangeRect.top - overlayRect.top,
        height: rangeRect.height || lineHeight,
        pageIndex,
      };
    }
  }

  const gapTarget = findParagraphGapCaretTarget(container, pmPos);
  if (gapTarget) {
    const pageEl = closestHtmlElement(gapTarget.span, ".layout-page");
    const pageIndex = pageEl
      ? Number(pageEl.dataset["pageNumber"] || 1) - 1
      : 0;
    return {
      x: gapTarget.geometry.left - overlayRect.left,
      y: gapTarget.geometry.top - overlayRect.top,
      height: gapTarget.geometry.height,
      pageIndex,
    };
  }

  // Check empty paragraphs
  const paragraphs = htmlQueryAll(container, ".layout-paragraph");
  for (const pEl of paragraphs) {
    const pStart = readPaintedStart(pEl) ?? Number.NaN;
    const pEnd = readPaintedEnd(pEl) ?? Number.NaN;

    if (pmPos >= pStart && pmPos <= pEnd) {
      const emptyRun = pEl.querySelector(".layout-empty-run");
      const targetEl = emptyRun || pEl;
      const rect = targetEl.getBoundingClientRect();

      const pageEl = closestHtmlElement(pEl, ".layout-page");
      const pageIndex = pageEl
        ? Number(pageEl.dataset["pageNumber"] || 1) - 1
        : 0;
      const lineCandidate = targetEl.closest(".layout-line") ?? targetEl;
      const lineHeight =
        lineCandidate instanceof HTMLElement ? lineCandidate.offsetHeight : 16;

      return {
        x: rect.left - overlayRect.left,
        y: rect.top - overlayRect.top,
        height: lineHeight,
        pageIndex,
      };
    }
  }

  return null;
}
