/**
 * Scroll the visible paged layout to a ProseMirror position.
 *
 * The paged editor's editing PM view is hidden off-screen
 * (HiddenProseMirror); only the painted pages are visible. Scrolling
 * therefore cannot use `view.coordsAtPos` — those coordinates belong
 * to the hidden, unpaginated mirror, not the pages the user sees.
 * This module owns the painted-DOM scroll path: per-run anchors when
 * the target is in the rendered buffer, page shells (always present
 * under virtualization) when it is not.
 *
 * `PagedEditor` delegates its `scrollToPosition` ref method here;
 * external hosts that only hold the hidden `EditorView` (e.g. the AI
 * suggestion thread) use {@link scrollFolioPositionIntoView}.
 */

import type { EditorView } from "prosemirror-view";

import { getCollapsedLineEdgeCaretGeometry } from "../layout-bridge/dom/clickToPositionDom";
import {
  findBodyPmAnchor,
  findBodyPmAnchors,
} from "../layout-bridge/dom/findBodyPmSpans";
import {
  findPageShellForPmPos,
  renderPagesAround,
} from "../layout-painter/renderPage";
import {
  clipCaret,
  createPaintedClipReader,
  nearestShownBox,
  shownPart,
} from "../utils/paintedCellClip";
import { readPaintedEnd, readPaintedStart } from "../utils/paintedPositions";
import {
  getEditorScrollRoot,
  scrollEditorElementIntoView,
} from "./editorScrollRoot";
import { isValidPmScrollPosition } from "./scrollNavigation";

/** Class on the pages container `PagedEditor` paints into. */
export const PAGES_CONTAINER_CLASS = "paged-editor__pages";

/**
 * Scroll to the text at an anchor. A cell can cut it off: a row split across
 * pages then shows it in another painted copy, and any other row leaves the
 * view at the nearest visible edge.
 */
const scrollToShownText = (
  pageContainer: HTMLElement,
  anchor: HTMLElement,
): void => {
  const clipOf = createPaintedClipReader();
  const clip = clipOf(anchor);
  if (!clip) {
    scrollEditorElementIntoView(anchor);
    return;
  }
  const isShown = (element: HTMLElement): boolean => {
    const rect = element.getBoundingClientRect();
    const cut = clipOf(element);
    if (rect.width > 0 && rect.height > 0) {
      return shownPart(rect, cut) !== undefined;
    }
    // A line break or collapsed space has no area; its caret has a height.
    const caret = getCollapsedLineEdgeCaretGeometry(element) ?? rect;
    return clipCaret(caret, cut).type === "shown";
  };
  const start = readPaintedStart(anchor);
  const shownCopy = isShown(anchor)
    ? anchor
    : findBodyPmAnchors(pageContainer).find(
        (copy) => readPaintedStart(copy) === start && isShown(copy),
      );
  const target = shownCopy ?? anchor;
  scrollEditorElementIntoView(target, {
    rect: nearestShownBox(target.getBoundingClientRect(), clipOf(target)),
  });
};

/** Scroll visible pages to a ProseMirror position. */
export const scrollPagesToPmPosition = (
  pageContainer: HTMLElement,
  pmPos: number,
): void => {
  if (!isValidPmScrollPosition(pmPos)) {
    return;
  }

  // A per-run query on a virtualized doc only sees the rendered buffer, so a
  // target outside it is located through its page shell (always present, with
  // correct dimensions). That page and its neighbours are painted before the
  // scroll, so the viewport lands on content in one move and the pages in
  // between are never painted; the distance-aware default behavior makes a
  // far jump instant.
  const rendered =
    findBodyPmAnchor(pageContainer, pmPos) ??
    findAnchorContaining(pageContainer, pmPos);
  if (rendered) {
    scrollToShownText(pageContainer, rendered);
    return;
  }

  const shellHit = findPageShellForPmPos(pageContainer, pmPos);
  if (!shellHit) {
    return;
  }
  const { element: shell } = shellHit;
  renderPagesAround(pageContainer, shell);
  scrollToShownText(
    pageContainer,
    findBodyPmAnchor(shell, pmPos) ??
      findAnchorContaining(shell, pmPos) ??
      findAnchorBefore(shell, pmPos) ??
      shell,
  );
};

type AnchorRange = { element: HTMLElement; start: number; end: number };

const anchorRanges = (root: ParentNode): AnchorRange[] => {
  const ranges: AnchorRange[] = [];
  for (const element of findBodyPmAnchors(root)) {
    const start = readPaintedStart(element) ?? Number.NaN;
    if (Number.isNaN(start)) {
      continue;
    }
    ranges.push({
      element,
      start,
      end: readPaintedEnd(element) ?? start,
    });
  }
  return ranges;
};

/**
 * First painted run whose range holds `pmPos` (block positions rarely match a
 * run start). Ranges are half-open, as page lookups are: a run ending where a
 * block starts belongs before it, so the end of a painted page never stands in
 * for the unpainted page that block opens. A run without an end holds only its
 * start.
 */
const findAnchorContaining = (
  root: ParentNode,
  pmPos: number,
): HTMLElement | null => {
  for (const { element, start, end } of anchorRanges(root)) {
    if (start <= pmPos && (pmPos < end || pmPos === start)) {
      return element;
    }
  }
  return null;
};

/** The painted run starting closest before `pmPos`. */
const findAnchorBefore = (
  root: ParentNode,
  pmPos: number,
): HTMLElement | null => {
  let best: HTMLElement | null = null;
  let bestStart = Number.NEGATIVE_INFINITY;
  for (const { element, start } of anchorRanges(root)) {
    if (start <= pmPos && start > bestStart) {
      bestStart = start;
      best = element;
    }
  }
  return best;
};

/**
 * Scroll the paged layout that mirrors `view` so `pmPos` is centered
 * in the viewport. The hidden editing view sits inside the editor's
 * scroll container, so the painted pages are reachable from its DOM.
 * Returns false when no paged layout is found (non-paged host) so
 * callers can fall back to coordinate-based scrolling.
 */
export const scrollFolioPositionIntoView = (
  view: EditorView,
  pmPos: number,
): boolean => {
  const scrollContainer = getEditorScrollRoot(view.dom);
  const pageContainer =
    scrollContainer?.querySelector<HTMLElement>(`.${PAGES_CONTAINER_CLASS}`) ??
    null;
  if (!pageContainer) {
    return false;
  }
  scrollPagesToPmPosition(pageContainer, pmPos);
  return true;
};
