/**
 * Image-actions composable — owns the `selectedImage` /
 * `imageInteracting` refs plus the toolbar/menu handlers that mutate a
 * selected image's wrap type or transform. (Inserting a fresh image is the
 * shared core `insertImageFromFile` flow, wired in `DocxEditor.vue`.)
 * Consumed downstream by `useContextMenus`, `usePagesPointer`,
 * and the selection-overlay update in the parent (which writes back
 * into `selectedImage` when the PM doc holds a NodeSelection on an
 * image). Does NOT own the right-click menus — those live in
 * `useContextMenus`.
 */

import type { EditorView } from "prosemirror-view";
import {
  computed,
  type ComputedRef,
  type Ref,
  ref,
  type ShallowRef,
  shallowRef,
} from "vue";

import {
  applyImageTransform,
  applyImageWrapType,
  type ImageTransformAction,
} from "@stll/folio-core/prosemirror/commands/image";

import type { ImageSelectionInfo } from "../components/imageSelectionTypes";

export type UseImageActionsOptions = {
  editorView: Ref<EditorView | null>;
  stateTick: Ref<number>;
};

export type ImageToolbarContext = {
  wrapType: string;
  displayMode: string;
  cssFloat: string | null;
};

export type UseImageActionsReturn = {
  selectedImage: ShallowRef<ImageSelectionInfo | null>;
  imageInteracting: Ref<boolean>;
  imageToolbarContext: ComputedRef<ImageToolbarContext | null>;
  handleToolbarImageWrap: (value: string) => void;
  handleImageTransform: (action: ImageTransformAction) => void;
};

export function useImageActions(
  opts: UseImageActionsOptions,
): UseImageActionsReturn {
  // shallowRef so the wrapped HTMLElement isn't proxied — identity comparisons
  // downstream (ImageSelectionOverlay) rely on raw element references.
  const selectedImage: ShallowRef<ImageSelectionInfo | null> = shallowRef(null);

  // True while the overlay is mid-resize / move / rotate — gates the pages
  // mousedown handler so an in-flight image gesture isn't clobbered by a stray
  // click (mirrors React's PagedEditor.isImageInteractingRef).
  const imageInteracting = ref(false);

  // Toolbar image group: read the live image attrs from the PM doc at the
  // selected image's position so the wrap dropdown highlights the correct
  // active option. Only the three fields the toolbar dropdown reads — wrap
  // dropdown is the only UI element wired to this context in v1.
  const imageToolbarContext = computed<ImageToolbarContext | null>(() => {
    void opts.stateTick.value;
    const view = opts.editorView.value;
    const sel = selectedImage.value;
    if (!view || !sel) return null;
    const node = view.state.doc.nodeAt(sel.pmPos);
    if (!node || node.type.name !== "image") return null;
    const wrapRaw: unknown = node.attrs["wrapType"];
    const displayRaw: unknown = node.attrs["displayMode"];
    const cssFloatRaw: unknown = node.attrs["cssFloat"];
    return {
      wrapType: typeof wrapRaw === "string" ? wrapRaw : "inline",
      displayMode: typeof displayRaw === "string" ? displayRaw : "inline",
      cssFloat: typeof cssFloatRaw === "string" ? cssFloatRaw : null,
    };
  });

  // Both run the core image commands React runs, which refuse a drawing whose
  // raw XML says more than the model.
  function handleToolbarImageWrap(value: string) {
    const view = opts.editorView.value;
    const sel = selectedImage.value;
    if (!view || !sel) return;
    if (applyImageWrapType(view, sel.pmPos, value).type === "applied")
      view.focus();
  }

  function handleImageTransform(action: ImageTransformAction) {
    const view = opts.editorView.value;
    const sel = selectedImage.value;
    if (!view || !sel) return;
    if (applyImageTransform(view, sel.pmPos, action).type === "applied")
      view.focus();
  }

  return {
    selectedImage,
    imageInteracting,
    imageToolbarContext,
    handleToolbarImageWrap,
    handleImageTransform,
  };
}
