import type { EditorView } from "prosemirror-view";
import { onScopeDispose, type Ref, type ShallowRef, watch } from "vue";

import {
  domCaretPlace,
  getCaretPositionFromDom,
} from "@stll/folio-core/layout-bridge/dom/clickToPositionDom";
import {
  resetImeCaretAnchor,
  syncImeCaretAnchor,
} from "@stll/folio-core/layout-bridge/dom/imeCaretAnchor";
import type { DisplayMode } from "@stll/folio-core/managers/EditorModeManager";
import {
  getEditorScrollRoot,
  revealCaretBelowOverlay,
} from "@stll/folio-core/paged-layout/editorScrollRoot";
import type { LayoutSelectionGate } from "@stll/folio-core/paged-layout/LayoutSelectionGate";
import {
  projectMarkupView,
  visibleCaretPosition,
} from "@stll/folio-core/prosemirror/markupViewProjection";
import { BodySelectionOverlay } from "@stll/folio-core/render-dom/BodySelectionOverlay";

import {
  type ImageSelectionInfo,
  imageSelectionInfo,
  sameImageSelection,
} from "../components/imageSelectionTypes";
import { Z_INDEX } from "../styles/zIndex";

export type UseSelectionSyncOptions = {
  editorView: Ref<EditorView | null>;
  hiddenContainer: Ref<HTMLElement | null>;
  pagesRef: Ref<HTMLElement | null>;
  zoom: Ref<number>;
  /** The review view the pages are laid out for. */
  markupView: Ref<DisplayMode>;
  selectedImage: ShallowRef<ImageSelectionInfo | null>;
  syncCoordinator: LayoutSelectionGate;
  imageInteracting?: Ref<boolean>;
};

export type UseSelectionSyncReturn = {
  clearOverlay: () => void;
  updateSelectionOverlay: () => void;
};

export const useSelectionSync = (
  opts: UseSelectionSyncOptions,
): UseSelectionSyncReturn => {
  const overlay = new BodySelectionOverlay();
  let animationFrame: number | null = null;

  const clearOverlay = (): void => {
    if (animationFrame !== null) {
      cancelAnimationFrame(animationFrame);
      animationFrame = null;
    }
    const pagesContainer = opts.pagesRef.value;
    if (pagesContainer) {
      overlay.clear(pagesContainer);
    }
  };

  const updateSelectionOverlay = (): void => {
    if (animationFrame !== null) {
      cancelAnimationFrame(animationFrame);
    }
    animationFrame = requestAnimationFrame(() => {
      animationFrame = null;
      if (!opts.syncCoordinator.isSafeToRender()) {
        return;
      }
      const pagesContainer = opts.pagesRef.value;
      const view = opts.editorView.value;
      if (!pagesContainer || !view) {
        return;
      }

      const result = overlay.sync({
        pagesContainer,
        state: view.state,
        markupView: opts.markupView.value,
        zIndex: Z_INDEX.selectionOverlay,
      });

      const { selection } = view.state;
      const pagesRect = pagesContainer.getBoundingClientRect();
      const caret = selection.empty
        ? getCaretPositionFromDom(
            pagesContainer,
            visibleCaretPosition(
              projectMarkupView(view.state, opts.markupView.value),
              selection.head,
            ),
            pagesRect,
          )
        : null;
      const place = caret ? domCaretPlace(caret) : null;
      syncImeCaretAnchor({
        hiddenHost: opts.hiddenContainer.value,
        editorView: view,
        visibleCaret: place
          ? { left: pagesRect.left + place.x, top: pagesRect.top + place.y }
          : null,
      });
      if (place) {
        revealCaretBelowOverlay(pagesContainer, {
          doc: view.state.doc,
          head: selection.head,
          left: pagesRect.left + place.x,
          top: pagesRect.top + place.y,
          height: caret?.type === "shown" ? caret.caret.height : 16,
        });
      }

      if (result.type === "image") {
        const current = opts.selectedImage.value;
        const next = imageSelectionInfo(view, result);
        // An edit can change whether the image takes direct edits while it
        // stays selected, so the comparison covers every field.
        if (current === null || !sameImageSelection(current, next)) {
          opts.selectedImage.value = next;
        }
        return;
      }
      if (!opts.imageInteracting?.value) {
        opts.selectedImage.value = null;
      }
    });
  };

  const unsubscribeRender = opts.syncCoordinator.onRender(
    updateSelectionOverlay,
  );
  watch([opts.zoom, opts.editorView, opts.pagesRef], updateSelectionOverlay, {
    flush: "post",
  });
  watch(
    opts.pagesRef,
    (pages, _previous, onCleanup) => {
      const root = getEditorScrollRoot(pages);
      if (!root) return;
      const observer = new ResizeObserver(updateSelectionOverlay);
      observer.observe(root);
      onCleanup(() => observer.disconnect());
    },
    { immediate: true },
  );
  watch(
    opts.hiddenContainer,
    (hiddenContainer, _previous, onCleanup) => {
      if (!hiddenContainer) {
        return;
      }
      hiddenContainer.addEventListener("focusin", updateSelectionOverlay);
      hiddenContainer.addEventListener(
        "compositionend",
        updateSelectionOverlay,
      );
      onCleanup(() => {
        hiddenContainer.removeEventListener("focusin", updateSelectionOverlay);
        hiddenContainer.removeEventListener(
          "compositionend",
          updateSelectionOverlay,
        );
      });
    },
    { immediate: true },
  );
  const browserWindow = typeof window === "undefined" ? null : window;
  browserWindow?.addEventListener("scroll", updateSelectionOverlay, true);
  onScopeDispose(() => {
    unsubscribeRender();
    clearOverlay();
    browserWindow?.removeEventListener("scroll", updateSelectionOverlay, true);
    resetImeCaretAnchor(opts.hiddenContainer.value);
  });

  return { clearOverlay, updateSelectionOverlay };
};
