import type { RemoteSelection } from "../types/remote-selection";
import { createRenderedDomContext } from "./RenderedDomContext";
import type {
  RenderedDomContext,
  RenderedDomPoint,
  RenderedDomRect,
} from "./RenderedDomContext";

const CARET_CLASS = "folio-remote-selection-caret";
const LABEL_CLASS = "folio-remote-selection-label";
const RANGE_CLASS = "folio-remote-selection-rect";
const OWNED_OVERLAY_SELECTOR = `.${CARET_CLASS}, .${LABEL_CLASS}, .${RANGE_CLASS}`;

export type SyncRemoteSelectionOverlayOptions = {
  pagesContainer: HTMLElement;
  selections: readonly RemoteSelection[];
  zoom: number;
  zIndex?: number;
  renderedDomContext?: RenderedDomContext;
};

export type RemoteSelectionOverlayGeometry = {
  caret: RenderedDomPoint | null;
  rects: RenderedDomRect[];
  selection: RemoteSelection;
};

export const resolveRemoteSelectionOverlayGeometry = (
  renderedDomContext: RenderedDomContext,
  selections: readonly RemoteSelection[],
): RemoteSelectionOverlayGeometry[] =>
  selections.map((selection) => {
    const result = renderedDomContext.getCoordinatesForPosition(selection.head);
    return {
      caret: result.type === "shown" ? result.caret : null,
      rects: renderedDomContext.getRectsForRange(
        Math.min(selection.anchor, selection.head),
        Math.max(selection.anchor, selection.head),
      ),
      selection,
    };
  });

const setBox = (element: HTMLElement, rect: RenderedDomRect): void => {
  element.style.left = `${rect.x}px`;
  element.style.top = `${rect.y}px`;
  element.style.width = `${rect.width}px`;
  element.style.height = `${rect.height}px`;
};

const createOverlayElement = (
  pagesContainer: HTMLElement,
  className: string,
  zIndex: number,
): HTMLDivElement => {
  const element = pagesContainer.ownerDocument.createElement("div");
  element.className = className;
  element.style.position = "absolute";
  element.style.pointerEvents = "none";
  element.style.zIndex = String(zIndex);
  return element;
};

/** Paint collaborative cursors and selections over the rendered page DOM. */
export class RemoteSelectionOverlay {
  clear(pagesContainer: HTMLElement): void {
    for (const element of pagesContainer.querySelectorAll(
      OWNED_OVERLAY_SELECTOR,
    )) {
      element.remove();
    }
  }

  sync({
    pagesContainer,
    selections,
    zoom,
    zIndex = 20,
    renderedDomContext = createRenderedDomContext(pagesContainer, zoom),
  }: SyncRemoteSelectionOverlayOptions): void {
    this.clear(pagesContainer);

    for (const {
      caret,
      rects,
      selection,
    } of resolveRemoteSelectionOverlayGeometry(
      renderedDomContext,
      selections,
    )) {
      for (const rect of rects) {
        const element = createOverlayElement(
          pagesContainer,
          RANGE_CLASS,
          zIndex,
        );
        element.dataset["peer"] = selection.peer;
        element.style.background = `color-mix(in srgb, ${selection.color} 24%, transparent)`;
        setBox(element, rect);
        pagesContainer.appendChild(element);
      }

      if (!caret) {
        continue;
      }

      const caretElement = createOverlayElement(
        pagesContainer,
        CARET_CLASS,
        zIndex + 1,
      );
      caretElement.dataset["peer"] = selection.peer;
      // `backgroundColor` (unlike the `background` shorthand) only accepts a
      // <color> value, so a collaborator color that somehow carries a CSS
      // `url(...)` payload can't be turned into a background-image beacon.
      caretElement.style.backgroundColor = selection.color;
      setBox(caretElement, { ...caret, width: 2 });
      pagesContainer.appendChild(caretElement);

      const label = createOverlayElement(
        pagesContainer,
        LABEL_CLASS,
        zIndex + 2,
      );
      label.dataset["peer"] = selection.peer;
      label.textContent = selection.name;
      label.style.backgroundColor = selection.color;
      label.style.color = "var(--background, #fff)";
      label.style.fontSize = "10px";
      label.style.lineHeight = "1";
      label.style.padding = "2px 4px";
      label.style.borderRadius = "2px";
      label.style.left = `${caret.x}px`;
      label.style.top = `${Math.max(0, caret.y - 18)}px`;
      label.style.whiteSpace = "nowrap";
      pagesContainer.appendChild(label);
    }
  }
}
