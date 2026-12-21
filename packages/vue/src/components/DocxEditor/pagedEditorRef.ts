import type { EditorState, Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { FolioEditor } from "@stll/folio-core/controller/folioEditor";
import type { HeaderFooterEditorManager } from "@stll/folio-core/controller/headerFooterEditorManager";
import type { Layout } from "@stll/folio-core/layout-engine";
import type { BlockRect } from "@stll/folio-core/paged-layout/blockGeometry";
import type { ScrollToParaIdOptions } from "@stll/folio-core/paged-layout/paragraphFlash";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import type { ReadonlyDocument } from "@stll/folio-core/types/documentModel";

/**
 * Imperative handle exposed by `DocxEditorRef.getEditorRef()`.
 *
 * Structurally mirrors the React package's `PagedEditorRef`
 * (`packages/react/src/paged-editor/PagedEditor.tsx`). The Vue package has no
 * ported `PagedEditor` sub-component to source a handle from, so
 * `useDocxEditorRefApi.ts` synthesizes one from the primitives it already
 * holds (the headless `FolioEditor` controller, `editorView`, `layout`, and
 * the pages-scroll helpers) rather than tearing a component ref off a
 * component that does not exist. `getHfView` delegates to the shared
 * persistent header/footer editor manager.
 *
 * TODO(vue): re-home to the Vue PagedEditor component when it lands.
 */
export type PagedEditorRef = {
  /** The headless editor controller (imperative API + events; Seam 6). */
  getEditor: () => FolioEditor;
  /**
   * The current document, built over the editor's model and sharing its
   * parts: read it, never write it (`DocxEditorRef.getDocument` hands a copy).
   */
  getDocument: () => ReadonlyDocument | null;
  /**
   * The editor's document model, without a copy: in a canonical session the
   * session's own document (read it, never write it); otherwise null.
   */
  readDocumentModel: () => ReadonlyDocument | null;
  /** Get the ProseMirror EditorState. */
  getState: () => EditorState | null;
  /** Get the ProseMirror EditorView. */
  getView: () => EditorView | null;
  /** Get the currently active body, header/footer, or note-story view. */
  getActiveView: () => EditorView | null;
  /** Close the visible note story, if one is active. */
  closeNoteStory: () => void;
  /**
   * Look up the persistent hidden HF EditorView by `rId`. Returns null when the
   * slot isn't mounted (no HF for that rId, or the hidden host hasn't mounted).
   */
  getHfView: (rId: string) => EditorView | null;
  insertHeaderFooterPageField: HeaderFooterEditorManager["insertPageField"];
  /**
   * Force-create the hidden editor view if it has been deferred. Use from
   * surfaces that need a live view before any user interaction.
   */
  ensureView: (options?: { focus?: boolean }) => void;
  /** Focus the editor. */
  focus: () => void;
  /** Blur the editor. */
  blur: () => void;
  /** Check if focused. */
  isFocused: () => boolean;
  /**
   * Dispatch a host's own transaction, and say what became of it. A document
   * change outside the session's operations is refused, and reported.
   */
  dispatch: (tr: Transaction) => DocumentEditOutcome;
  /** Undo. */
  undo: () => boolean;
  /** Redo. */
  redo: () => boolean;
  /** Check whether undo is available. */
  canUndo: () => boolean;
  /** Check whether redo is available. */
  canRedo: () => boolean;
  /** Set selection by PM position. */
  setSelection: (anchor: number, head?: number) => void;
  /** Get current layout. */
  getLayout: () => Layout | null;
  /** Force re-layout. */
  relayout: () => void;
  /** Scroll the visible pages to bring a PM position into view. */
  scrollToPosition: (pmPos: number) => void;
  /** Scroll the visible pages to bring a page into view. */
  scrollToPage: (pageNumber: number) => void;
  /**
   * Scroll the paginated view to the paragraph with the given Word `w14:paraId`.
   * Returns whether a matching paragraph exists in the ProseMirror document.
   */
  scrollToParaId: (paraId: string, options?: ScrollToParaIdOptions) => boolean;
  /**
   * Set (or clear, with `null`) the persistent passage highlight overlay. The
   * range is projected onto the painted pages and painted with a translucent
   * wash; it does not move the PM selection. Replaces any previous highlight.
   * The overlay is cleared automatically on the next doc-changing transaction.
   */
  setPassageHighlight: (range: { from: number; to: number } | null) => void;
  /** Painted geometry for one AI-snapshot block. */
  getBlockRect: (blockId: string) => BlockRect | null;
  /** Painted geometry for many AI-snapshot blocks in one layout read. */
  getBlockRects: (
    blockIds: readonly string[],
  ) => ReadonlyMap<string, BlockRect>;
  /** The scroll root that owns the painted pages. */
  getScrollRoot: () => HTMLElement | null;
  /** Subscribe to changes in the set or contents of painted pages. */
  onLayoutChange: (listener: () => void) => () => void;
};
