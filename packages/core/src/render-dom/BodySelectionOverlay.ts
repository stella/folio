/**
 * Imperative body-selection painter shared by framework adapters. The editable
 * ProseMirror view is hidden, so its caret, range selection, and table-cell
 * selection must be projected onto the paginated DOM.
 */

import { type EditorState, NodeSelection } from "prosemirror-state";

import { applyCellSelectionHighlight } from "../layout-bridge/cellSelectionHighlight";
import {
  getCaretPositionFromDom,
  getSelectionRectsFromDom,
} from "../layout-bridge/dom/clickToPositionDom";
import { findBodyPmAnchor } from "../layout-bridge/dom/findBodyPmSpans";
import { findImageElement } from "../layout-painter/imageLayout";
import type { DisplayMode } from "../managers/EditorModeManager";
import {
  projectMarkupView,
  visibleCaretPosition,
} from "../prosemirror/markupViewProjection";
import { paintedScale } from "../utils/paintedScale";

const CARET_CLASS = "folio-body-selection-caret";
const RANGE_CLASS = "folio-body-selection-rect";
const OWNED_OVERLAY_SELECTOR = `.${CARET_CLASS}, .${RANGE_CLASS}`;

export type BodySelectionOverlayResult =
  { type: "text" } | { type: "image"; element: HTMLElement; pmPos: number };

export type SyncBodySelectionOverlayOptions = {
  pagesContainer: HTMLElement;
  state: EditorState;
  /** The review view the pages were laid out for; a caret in text it hides paints at its edge. */
  markupView: DisplayMode;
  zIndex?: number;
  caretColor?: string;
  selectionColor?: string;
};

const setOverlayBox = (
  element: HTMLElement,
  rect: { x: number; y: number; width: number; height: number },
  pagesContainer: HTMLElement,
  scale: number,
): void => {
  element.style.left = `${rect.x / scale + pagesContainer.scrollLeft}px`;
  element.style.top = `${rect.y / scale + pagesContainer.scrollTop}px`;
  element.style.width = `${rect.width / scale}px`;
  element.style.height = `${rect.height / scale}px`;
};

export class BodySelectionOverlay {
  clear(pagesContainer: HTMLElement): void {
    for (const element of pagesContainer.querySelectorAll(
      OWNED_OVERLAY_SELECTOR,
    )) {
      element.remove();
    }
  }

  sync({
    pagesContainer,
    state,
    markupView,
    zIndex = 10,
    caretColor = "var(--doc-caret, #000)",
    selectionColor = "var(--doc-selection, rgba(66, 133, 244, 0.3))",
  }: SyncBodySelectionOverlayOptions): BodySelectionOverlayResult {
    this.clear(pagesContainer);
    applyCellSelectionHighlight(pagesContainer, state);

    const { selection } = state;
    if (
      selection instanceof NodeSelection &&
      selection.node.type.name === "image"
    ) {
      const anchor = findBodyPmAnchor(pagesContainer, selection.from);
      const element = anchor ? findImageElement(anchor) : null;
      if (element) {
        return { type: "image", element, pmPos: selection.from };
      }
    }

    const scale = paintedScale(pagesContainer);
    if (scale === undefined) {
      return { type: "text" };
    }

    if (selection.empty) {
      const result = getCaretPositionFromDom(
        pagesContainer,
        visibleCaretPosition(
          projectMarkupView(state, markupView),
          selection.from,
        ),
        pagesContainer.getBoundingClientRect(),
      );
      if (result.type !== "shown") {
        return { type: "text" };
      }
      const { caret } = result;
      const element = pagesContainer.ownerDocument.createElement("div");
      element.className = CARET_CLASS;
      element.dataset["folioCaretRect"] = "";
      element.style.position = "absolute";
      element.style.background = caretColor;
      element.style.pointerEvents = "none";
      element.style.zIndex = String(zIndex);
      element.style.animation =
        "folio-caret-blink 1060ms steps(1, end) infinite";
      setOverlayBox(
        element,
        {
          x: caret.x,
          y: caret.y,
          width: 2 * scale,
          height: caret.height,
        },
        pagesContainer,
        scale,
      );
      pagesContainer.appendChild(element);
      return { type: "text" };
    }

    const rects = getSelectionRectsFromDom(
      pagesContainer,
      selection.from,
      selection.to,
      pagesContainer.getBoundingClientRect(),
    );
    for (const rect of rects) {
      const element = pagesContainer.ownerDocument.createElement("div");
      element.className = RANGE_CLASS;
      element.dataset["folioSelectionRect"] = "";
      element.dataset["pageIndex"] = String(rect.pageIndex);
      element.style.position = "absolute";
      element.style.background = selectionColor;
      element.style.pointerEvents = "none";
      element.style.zIndex = String(zIndex);
      setOverlayBox(element, rect, pagesContainer, scale);
      pagesContainer.appendChild(element);
    }
    return { type: "text" };
  }
}
