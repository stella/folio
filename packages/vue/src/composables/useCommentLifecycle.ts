/**
 * useCommentLifecycle — the interactive "add comment" flow for the Vue adapter:
 * the floating add-comment button that tracks a non-empty selection, the range
 * held while the input is open, and submit / cancel through the canonical
 * session. Mirrors the React adapter's floatingCommentBtn + onAddComment /
 * onCancelAddComment.
 */

import type { EditorView } from "prosemirror-view";
import { type Ref, ref } from "vue";

import {
  type CommentMarkRange,
  commentTextSelection,
  resolveCommentCreationRange,
} from "@stll/folio-core/prosemirror/commentSelection";
import { paintedScale } from "@stll/folio-core/utils/paintedScale";

/** Right edge fallback offset when no page element is measurable. */
const PAGE_RIGHT_FALLBACK_OFFSET = 408;
const FAB_GAP = 12;

export type FloatingCommentButton = {
  top: number;
  left: number;
  from: number;
  to: number;
};

export type UseCommentLifecycleOptions = {
  editorView: Ref<EditorView | null>;
  /** The absolute-positioned viewport the FAB is rendered into. */
  pagesViewport: Ref<HTMLElement | null>;
  /** The painted `.paged-editor__pages` container (anchor coordinate space). */
  pagesContainer: Ref<HTMLElement | null>;
  readOnly: Ref<boolean>;
  /** The new comment's id; false when the session refuses, null without one. */
  createCanonicalComment: (
    text: string,
    range: CommentMarkRange,
  ) => number | false | null;
  reLayout: () => void;
  showSidebar: Ref<boolean>;
  /** Highlight the freshly-added comment card in the sidebar. */
  setActiveSidebarItem: (id: string | null) => void;
};

export type UseCommentLifecycleReturn = {
  isAddingComment: Ref<boolean>;
  addCommentYPosition: Ref<number | null>;
  floatingCommentButton: Ref<FloatingCommentButton | null>;
  /** Recompute the floating button from the current selection (call on select). */
  updateFloatingButton: () => void;
  /** Enter the add-comment flow for the captured / current selection. */
  startAddComment: (range?: CommentMarkRange) => boolean;
  /** Submit the typed comment text; returns false when it could not be applied. */
  handleAddComment: (text: string) => boolean;
  /** Abandon the in-progress comment and clear the pending highlight. */
  handleCancelAddComment: () => void;
};

export function useCommentLifecycle(
  options: UseCommentLifecycleOptions,
): UseCommentLifecycleReturn {
  const isAddingComment = ref(false);
  const addCommentYPosition = ref<number | null>(null);
  const floatingCommentButton = ref<FloatingCommentButton | null>(null);
  const commentSelectionRange = ref<CommentMarkRange | null>(null);
  /** Y of a PM position in page coordinates, as the comment cards take it. */
  function anchorYInPages(pos: number): number | null {
    const view = options.editorView.value;
    const pages = options.pagesContainer.value;
    const scale = pages ? paintedScale(pages) : undefined;
    if (!view || !pages || scale === undefined) return null;
    try {
      const { top } = view.coordsAtPos(pos);
      return (top - pages.getBoundingClientRect().top) / scale;
    } catch {
      return null;
    }
  }

  function updateFloatingButton(): void {
    const view = options.editorView.value;
    const viewport = options.pagesViewport.value;
    if (!view || !viewport || isAddingComment.value || options.readOnly.value) {
      floatingCommentButton.value = null;
      return;
    }
    const selection = commentTextSelection(view.state.selection);
    if (!selection) {
      floatingCommentButton.value = null;
      return;
    }
    const { from, to } = selection;

    let coords: { top: number };
    try {
      coords = view.coordsAtPos(from);
    } catch {
      floatingCommentButton.value = null;
      return;
    }
    const viewportRect = viewport.getBoundingClientRect();
    const pageRect = options.pagesContainer.value?.getBoundingClientRect();
    const rawLeft = pageRect
      ? pageRect.right - viewportRect.left + FAB_GAP
      : viewportRect.width / 2 + PAGE_RIGHT_FALLBACK_OFFSET;
    floatingCommentButton.value = {
      top: coords.top - viewportRect.top,
      left: Math.max(16, Math.min(rawLeft, viewportRect.width - 16)),
      from,
      to,
    };
  }

  function startAddComment(range?: CommentMarkRange): boolean {
    const view = options.editorView.value;
    if (!view || isAddingComment.value || options.readOnly.value) return false;
    const button = floatingCommentButton.value;
    const safeRange =
      range ??
      (button
        ? resolveCommentCreationRange(view.state.selection, button)
        : null);
    if (!safeRange) {
      floatingCommentButton.value = null;
      return false;
    }
    commentSelectionRange.value = safeRange;
    addCommentYPosition.value = anchorYInPages(safeRange.from);
    options.showSidebar.value = true;
    isAddingComment.value = true;
    floatingCommentButton.value = null;
    return true;
  }

  function resetAddCommentState(): void {
    isAddingComment.value = false;
    commentSelectionRange.value = null;
    addCommentYPosition.value = null;
  }

  function handleAddComment(text: string): boolean {
    const view = options.editorView.value;
    const range = commentSelectionRange.value;
    if (!view || !range) return false;

    const created = options.createCanonicalComment(text, range);
    if (created === null || created === false) return false;
    options.reLayout();
    options.setActiveSidebarItem(`comment-${created}`);
    resetAddCommentState();
    return true;
  }

  function handleCancelAddComment(): void {
    resetAddCommentState();
  }

  return {
    isAddingComment,
    addCommentYPosition,
    floatingCommentButton,
    updateFloatingButton,
    startAddComment,
    handleAddComment,
    handleCancelAddComment,
  };
}
