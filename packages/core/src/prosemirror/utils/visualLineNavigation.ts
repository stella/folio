/**
 * Visual line navigation helpers — implements Word/Google-Docs-style
 * ArrowUp / ArrowDown with sticky X across visual lines (not just
 * paragraphs). Lifted from packages/react/src/paged-editor/
 * useVisualLineNavigation.ts so both adapters share the algorithm.
 *
 * Frontend-agnostic: takes a `getContainer: () => HTMLElement | null`
 * callback and a mutable sticky-state object, returns the same
 * function quartet React's hook returns.
 *
 * @packageDocumentation
 * @internal
 */
import type { Node as PmNode } from "prosemirror-model";
import { type Plugin, Selection, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import {
  isPaintedAsOnePiece,
  positionBesideSpan,
  spanEdges,
  spanHoldsCaret,
  spanTextOffset,
} from "../../internal/paintedSpan";
import {
  findCollapsedLineEdgeCaretTarget,
  findPositionInSpan,
} from "../../layout-bridge/dom/clickToPositionDom";
import {
  findBodyEmptyRuns,
  findBodyPmSpans,
} from "../../layout-bridge/dom/findBodyPmSpans";
import {
  createTextStreamRange,
  descendantTextNodes,
  totalTextLength,
} from "../../layout-bridge/dom/textStreamDom";
import {
  getEditorScrollInset,
  getEditorScrollRoot,
  getEditorViewport,
  scrollEditorBy,
  scrollEditorElementIntoView,
} from "../../paged-layout/editorScrollRoot";
import {
  hasPaintedStart,
  PAINTED_RANGE_SELECTOR,
  readPaintedEnd,
  readPaintedStart,
} from "../../utils/paintedPositions";
import { isNavigationKey } from "../nativeSelection";
import { getTemplateSlashMenu } from "../plugins/templateSlashMenu";

const CONTENT_LINE_SELECTOR = ".layout-page-content .layout-line";
const PM_SPAN_SELECTOR = `span${PAINTED_RANGE_SELECTOR}`;

/**
 * Where the previous vertical step left the caret: the column later steps keep
 * (`stickyX`), the visual line it settled on, and the caret position both
 * describe. The line index is not redundant with the position — a soft-wrap
 * boundary position belongs to two visual lines (the end of the wrapped line
 * and the start of the next), so the painted DOM alone cannot say which one the
 * caret sits on.
 *
 * @internal
 */
type VisualLineStep = {
  stickyX: number;
  lineIndex: number;
  pmPos: number;
  /**
   * The plugin list of the editor state the step was taken in. A transaction
   * keeps it; a new state (another document loaded, the editor reconfigured)
   * has its own, and a step from another document's pages must not steer it.
   */
  setup: readonly Plugin[];
};

/** @internal */
export type VisualLineState = {
  /**
   * Only describes the caret while it is still at `step.pmPos`. Any other move
   * (a click, a find result, an agent edit, typing) leaves the caret elsewhere,
   * and the next vertical step re-resolves both column and line from the DOM
   * instead of continuing from a line the caret has left.
   */
  step: VisualLineStep | null;
};

/** @internal */
export function createVisualLineState(): VisualLineState {
  return { step: null };
}

function scrollIntoViewIfNeeded(el: HTMLElement): void {
  scrollEditorElementIntoView(el, {
    block: "nearest",
    margin: 40,
    behavior: "instant",
  });
}

/** @internal */
export function getCaretClientX(
  container: HTMLElement,
  pmPos: number,
): number | null {
  const spans = findBodyPmSpans(container);
  // A line-edge space is painted at zero font size, so a range inside it
  // reports the column *before* the space while the caret is painted after it.
  // Share the painted caret's geometry so a vertical step keeps the column the
  // user sees. (Same resolver order as `getCaretPositionFromDom`.)
  const collapsedTarget = findCollapsedLineEdgeCaretTarget(spans, pmPos);
  if (collapsedTarget) return collapsedTarget.geometry.left;
  for (const spanEl of spans) {
    const pmStart = readPaintedStart(spanEl) ?? Number.NaN;
    const pmEnd = readPaintedEnd(spanEl) ?? Number.NaN;
    if (spanEl.classList.contains("layout-run-tab")) {
      if (pmPos >= pmStart && pmPos < pmEnd)
        return spanEl.getBoundingClientRect().left;
      continue;
    }
    if (spanHoldsCaret(spanEl, pmPos)) {
      const textNodes = descendantTextNodes(spanEl);
      const charIndex = spanTextOffset(
        spanEl,
        pmPos,
        totalTextLength(textNodes),
      );
      const range = createTextStreamRange(spanEl, charIndex, charIndex);
      if (range) return range.getBoundingClientRect().left;
    }
  }
  for (const emptyRun of findBodyEmptyRuns(container)) {
    const paragraph = emptyRun.closest(".layout-paragraph") as HTMLElement;
    if (!paragraph) continue;
    const pmStart = readPaintedStart(paragraph) ?? Number.NaN;
    const pmEnd = readPaintedEnd(paragraph) ?? Number.NaN;
    if (pmPos >= pmStart && pmPos <= pmEnd)
      return emptyRun.getBoundingClientRect().left;
  }
  return null;
}

/**
 * Whether one painted line carries `pmPos`. Span endpoints are inclusive, so a
 * soft-wrap boundary answers true for both the line it ends and the line it
 * starts.
 */
const lineCarriesPosition = (lineEl: HTMLElement, pmPos: number): boolean => {
  for (const span of Array.from(
    lineEl.querySelectorAll<HTMLElement>(PM_SPAN_SELECTOR),
  )) {
    const start = readPaintedStart(span) ?? Number.NaN;
    const end = readPaintedEnd(span) ?? Number.NaN;
    if (pmPos >= start && pmPos <= end) return true;
  }
  return false;
};

/** @internal */
export function findLineElementAtPosition(
  container: HTMLElement,
  pmPos: number,
): HTMLElement | null {
  const allLines = container.querySelectorAll<HTMLElement>(
    CONTENT_LINE_SELECTOR,
  );
  for (const lineEl of Array.from(allLines)) {
    const spans = lineEl.querySelectorAll<HTMLElement>(PM_SPAN_SELECTOR);
    if (Array.from(spans).some((span) => spanHoldsCaret(span, pmPos)))
      return lineEl;
  }
  for (const lineEl of Array.from(allLines)) {
    const paragraph = lineEl.closest(".layout-paragraph") as HTMLElement;
    if (!paragraph) continue;
    const pStart = readPaintedStart(paragraph) ?? Number.NaN;
    const pEnd = readPaintedEnd(paragraph) ?? Number.NaN;
    if (pmPos >= pStart && pmPos <= pEnd) {
      const firstLineOfParagraph = paragraph.querySelector(".layout-line");
      if (firstLineOfParagraph === lineEl) return lineEl;
    }
  }
  return null;
}

/** @internal */
export function findPositionOnLineAtClientX(
  lineEl: HTMLElement,
  clientX: number,
): number | null {
  const spans = lineEl.querySelectorAll(`span${PAINTED_RANGE_SELECTOR}`);
  const emptyRun = lineEl.querySelector<HTMLElement>(".layout-empty-run");
  if (emptyRun) {
    const emptyRunStart = readPaintedStart(emptyRun);
    if (emptyRunStart !== undefined) return emptyRunStart;

    const paragraph = emptyRun.closest<HTMLElement>(".layout-paragraph");
    const paragraphStart =
      paragraph === null ? undefined : readPaintedStart(paragraph);
    return paragraphStart === undefined ? null : paragraphStart + 1;
  }
  if (spans.length === 0) {
    const paragraph = lineEl.closest(".layout-paragraph") as HTMLElement;
    if (paragraph !== null && hasPaintedStart(paragraph))
      return (readPaintedStart(paragraph) ?? Number.NaN) + 1;
    return null;
  }
  for (const span of Array.from(spans)) {
    const spanEl = span as HTMLElement;
    const rect = spanEl.getBoundingClientRect();
    const pmStart = readPaintedStart(spanEl) ?? Number.NaN;
    const pmEnd = readPaintedEnd(spanEl) ?? Number.NaN;
    if (spanEl.classList.contains("layout-run-tab")) {
      if (clientX >= rect.left && clientX <= rect.right) {
        const mid = (rect.left + rect.right) / 2;
        return clientX < mid ? pmStart : pmEnd;
      }
      continue;
    }
    if (clientX >= rect.left && clientX <= rect.right) {
      const textNodes = descendantTextNodes(spanEl);
      const textLength = totalTextLength(textNodes);
      if (textLength === 0) return pmStart;
      if (isPaintedAsOnePiece(spanEl, textLength))
        return findPositionInSpan(
          spanEl,
          clientX,
          (rect.top + rect.bottom) / 2,
        );
      let lo = 0;
      let hi = textLength;
      while (lo < hi) {
        const mid = Math.floor((lo + hi) / 2);
        const r = createTextStreamRange(spanEl, mid, mid);
        if (!r) return pmStart;
        if (clientX < r.getBoundingClientRect().left) hi = mid;
        else lo = mid + 1;
      }
      if (lo > 0 && lo <= textLength) {
        const left = createTextStreamRange(spanEl, lo - 1, lo - 1);
        const right = createTextStreamRange(
          spanEl,
          Math.min(lo, textLength),
          Math.min(lo, textLength),
        );
        if (!left || !right) return pmStart;
        const leftX = left.getBoundingClientRect().left;
        const rightX = right.getBoundingClientRect().left;
        if (Math.abs(clientX - leftX) < Math.abs(clientX - rightX)) {
          return pmStart + (lo - 1);
        }
      }
      return pmStart + Math.min(lo, pmEnd - pmStart);
    }
  }
  let closestSpan: HTMLElement | null = null;
  let closestDist = Infinity;
  for (const span of Array.from(spans)) {
    const spanEl = span as HTMLElement;
    const rect = spanEl.getBoundingClientRect();
    const dist =
      clientX < rect.left ? rect.left - clientX : clientX - rect.right;
    if (dist < closestDist) {
      closestDist = dist;
      closestSpan = spanEl;
    }
  }
  if (!closestSpan) return null;
  return positionBesideSpan(closestSpan, clientX);
}

type ResolveStepOptions = {
  state: VisualLineState;
  view: EditorView;
  container: HTMLElement;
  allLines: readonly HTMLElement[];
};

/**
 * The step the next vertical move continues from: the remembered one while the
 * caret is still where that move left it, the caret's own painted geometry
 * otherwise.
 */
const resolveVisualLineStep = ({
  state,
  view,
  container,
  allLines,
}: ResolveStepOptions): VisualLineStep | null => {
  // The head is where the caret is painted: for a shift-extended selection
  // `from` is the fixed end, which would step down from the wrong line.
  const pmPos = view.state.selection.head;
  const setup = view.state.plugins;
  const remembered = state.step;
  if (remembered?.pmPos === pmPos && remembered.setup === setup) {
    const rememberedLine = allLines[remembered.lineIndex];
    if (rememberedLine && lineCarriesPosition(rememberedLine, pmPos))
      return remembered;
  }

  const currentLine = findLineElementAtPosition(container, pmPos);
  if (!currentLine) return null;
  const lineIndex = allLines.indexOf(currentLine);
  if (lineIndex === -1) return null;
  const stickyX = getCaretClientX(container, pmPos);
  return stickyX === null ? null : { stickyX, lineIndex, pmPos, setup };
};

type VerticalSelectionOptions = {
  doc: PmNode;
  anchor: number;
  head: number;
  extend: boolean;
};

const createVerticalSelection = ({
  doc,
  anchor,
  head,
  extend,
}: VerticalSelectionOptions): Selection => {
  try {
    return extend
      ? TextSelection.create(doc, anchor, head)
      : TextSelection.create(doc, head);
  } catch {
    const $head = doc.resolve(head);
    return extend
      ? TextSelection.between(doc.resolve(anchor), $head)
      : Selection.near($head);
  }
};

/** The first and last positions painted on `lineEl`, from its text runs. */
const paintedLineEdges = (
  lineEl: HTMLElement,
): { start: number; end: number } | null => {
  let start = Number.POSITIVE_INFINITY;
  let end = Number.NEGATIVE_INFINITY;
  for (const span of Array.from(
    lineEl.querySelectorAll<HTMLElement>(PM_SPAN_SELECTOR),
  )) {
    const edges = spanEdges(span);
    if (edges === undefined) continue;
    start = Math.min(start, edges.start);
    end = Math.max(end, edges.end);
  }
  return Number.isFinite(start) && Number.isFinite(end) ? { start, end } : null;
};

/**
 * Home / End: the start or end of the visual line the caret is painted on,
 * set in the editor state as the key is handled. The hidden editor's own DOM
 * wraps differently from the painted pages, and a native caret move there is
 * read back only on a later `selectionchange`, so any write of the state's
 * selection in between (a refocus, a re-render) would put the caret back
 * where it was before the key.
 */
const handleLineEdgeKey = ({
  state,
  view,
  event,
  container,
  allLines,
}: {
  state: VisualLineState;
  view: EditorView;
  event: KeyboardEvent;
  container: HTMLElement;
  allLines: HTMLElement[];
}): boolean => {
  const { anchor } = view.state.selection;
  const step = resolveVisualLineStep({ state, view, container, allLines });
  if (!step) return false;
  const line = allLines[step.lineIndex];
  if (!line) return false;
  const edges = paintedLineEdges(line);
  let target: number | null;
  if (edges === null) target = findPositionOnLineAtClientX(line, 0);
  else target = event.key === "End" ? edges.end : edges.start;
  if (target === null) return false;
  const { state: pmState, dispatch } = view;
  const selection = createVerticalSelection({
    doc: pmState.doc,
    anchor,
    head: Math.max(0, Math.min(target, pmState.doc.content.size)),
    extend: event.shiftKey,
  });
  dispatch(pmState.tr.setSelection(selection));
  // A line's start can be the position that ends the line above, which
  // measures there; the column after Home is this line's own left edge.
  const stickyX =
    event.key === "Home"
      ? line.getBoundingClientRect().left
      : getCaretClientX(container, selection.head);
  state.step =
    stickyX === null
      ? null
      : {
          stickyX,
          lineIndex: step.lineIndex,
          pmPos: selection.head,
          setup: step.setup,
        };
  const root = getEditorScrollRoot(container);
  if (root && getEditorScrollInset(root) > 0) {
    scrollIntoViewIfNeeded(line);
  }
  return true;
};

/** The pages a key is resolved against. */
export type NavigablePages = {
  container: HTMLElement | null;
  /**
   * Runs a pending layout. A key can follow a typed letter before its redraw,
   * and the painted lines then still carry the positions from before it.
   */
  finishLayout: () => void;
};

/**
 * Handle PM ArrowUp / ArrowDown with visual-line awareness + sticky
 * X, and Home / End against the painted line. Returns true if the event
 * was handled and PM should not run its default behaviour. Mutates
 * `state` so consecutive presses keep the same sticky X. A key that belongs
 * to an input method or to the open slash menu is left alone.
 *
 * @internal
 */
export function handleVisualLineKeyDown(
  state: VisualLineState,
  view: EditorView,
  event: KeyboardEvent,
  { container, finishLayout }: NavigablePages,
): boolean {
  const lineEdge = event.key === "Home" || event.key === "End";
  const pageKey = event.key === "PageUp" || event.key === "PageDown";
  if (
    event.key !== "ArrowUp" &&
    event.key !== "ArrowDown" &&
    !lineEdge &&
    !pageKey
  )
    return false;
  if (event.ctrlKey || event.metaKey || ((lineEdge || pageKey) && event.altKey))
    return false;
  if (!isNavigationKey(event)) return false;
  if (getTemplateSlashMenu(view.state).active) return false;
  if (!container) return false;
  if (pageKey) {
    const root = getEditorScrollRoot(container);
    if (!root || getEditorScrollInset(root) <= 0) return false;
  }
  finishLayout();

  const allLines = Array.from(
    container.querySelectorAll<HTMLElement>(CONTENT_LINE_SELECTOR),
  );
  if (allLines.length === 0) return false;
  if (lineEdge)
    return handleLineEdgeKey({ state, view, event, container, allLines });

  const { anchor } = view.state.selection;
  const step = resolveVisualLineStep({ state, view, container, allLines });
  if (!step) return false;

  let targetIndex =
    event.key === "ArrowUp" ? step.lineIndex - 1 : step.lineIndex + 1;
  let pageDelta = 0;
  if (pageKey) {
    const root = getEditorScrollRoot(container);
    const currentLine = allLines[step.lineIndex];
    if (!root || !currentLine) return false;
    const { height: visibleHeight } = getEditorViewport(root);
    if (visibleHeight <= 0) return false;
    const currentRect = currentLine.getBoundingClientRect();
    const stepPx = Math.max(
      1,
      visibleHeight - Math.max(currentRect.height, 16),
    );
    pageDelta = event.key === "PageDown" ? stepPx : -stepPx;
    const targetY = currentRect.top + pageDelta;
    let lo = 0;
    let hi = allLines.length - 1;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (allLines[mid]!.getBoundingClientRect().top < targetY) lo = mid + 1;
      else hi = mid;
    }
    const prevTop =
      lo > 0 ? allLines[lo - 1]!.getBoundingClientRect().top : null;
    const currTop = allLines[lo]!.getBoundingClientRect().top;
    targetIndex =
      prevTop !== null &&
      Math.abs(prevTop - targetY) < Math.abs(currTop - targetY)
        ? lo - 1
        : lo;
  }
  const targetLine = allLines[targetIndex];
  if (!targetLine) {
    state.step = null;
    return false;
  }

  const newPos = findPositionOnLineAtClientX(targetLine, step.stickyX);
  if (newPos === null) return false;

  const { state: pmState, dispatch } = view;
  const clampedPos = Math.max(0, Math.min(newPos, pmState.doc.content.size));
  const selection = createVerticalSelection({
    doc: pmState.doc,
    anchor,
    head: clampedPos,
    extend: event.shiftKey,
  });
  dispatch(pmState.tr.setSelection(selection));
  state.step = {
    stickyX: step.stickyX,
    lineIndex: targetIndex,
    pmPos: selection.head,
    setup: step.setup,
  };

  if (pageDelta !== 0) scrollEditorBy(container, pageDelta);
  scrollIntoViewIfNeeded(targetLine);
  return true;
}
