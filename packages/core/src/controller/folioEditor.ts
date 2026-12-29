// The composition half of the headless editor controller (seam-architecture
// Seam 6: `FolioEditor`). Unifies the hidden-editor imperative API, layout
// access, and the event emitter into one framework-agnostic object that
// framework adapters and desktop/headless hosts drive. Kept in `core/` with no
// React or `paged-editor/*` dependency so it stays portable across hosts.

import { panic } from "better-result";
import type { EditorState } from "prosemirror-state";

import type { TextPosition } from "@stll/docx-core/ops";

import { isProtectedDocument } from "../docx/protectedDocument";
import { findPageNumberAtEditorPosition } from "../layout-engine/pmPageIndex";
import type { Layout } from "../layout-engine/types";
import type { FolioAutocompleteApi } from "../types/autocomplete";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { Document } from "../types/document";
import type { FolioGetDocxOptions } from "../types/docxSerialization";
import type { DocxInput } from "../utils/docxInput";
import { NO_ANONYMIZATION_HIGHLIGHTS } from "./anonymizationHighlights";
import type { FolioEditorEmitter } from "./folioEditorEvents";
import {
  delegateAutocomplete,
  type HiddenEditorApi,
  NO_AUTOCOMPLETE,
} from "./hiddenEditorApi";
import type { LayoutRunOptions } from "./layoutRunOptions";
import {
  bindRefWithViewPolicy,
  FOLIO_EDITOR_NO_VIEW_KEYS,
} from "./refViewPolicy";

export type FolioEditorDeps = {
  // The live hidden-editor API; null until the view exists (the adapter holds
  // it in a ref), so it's read fresh on every call.
  getEditorApi: () => HiddenEditorApi | null;
  getLayout: () => Layout | null;
  runLayout: (state: EditorState, options: LayoutRunOptions) => void;
  /** Required only when the document I/O methods are used. */
  getDocumentIO?: () => FolioEditorDocumentIO;
  emitter: FolioEditorEmitter;
};

export { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
/** The public text position: story, paragraph id and offset. */
export {
  OP_STORIES,
  type OpStory,
  type TextPosition,
} from "@stll/docx-core/ops";
export type {
  FolioDocxSerializationMode,
  FolioDocxSerializationPath,
  FolioGetDocxOptions,
  FolioSaveOptions,
} from "../types/docxSerialization";

/**
 * Document lifecycle operations supplied by a host integration.
 *
 * The controller owns the stable contract while each adapter supplies its
 * current persistence implementation. This lets document I/O migrate without
 * coupling core to React, Vue, or host callbacks.
 */
export type FolioEditorDocumentIO = {
  getDocx: (options?: FolioGetDocxOptions) => Promise<ArrayBuffer | null>;
  loadDocument: (document: Document) => void;
  loadDocx: (input: DocxInput) => Promise<void>;
};

// The headless controller surface (Seam 6). The HiddenEditorApi methods plus
// layout access and event subscription.
export type FolioEditor = Omit<
  HiddenEditorApi,
  "autocomplete" | "readCurrentState" | "isCanonicalComposing" | "mountedBy"
> & {
  autocomplete: FolioAutocompleteApi;
  getDocx: FolioEditorDocumentIO["getDocx"];
  loadDocument: FolioEditorDocumentIO["loadDocument"];
  loadDocx: FolioEditorDocumentIO["loadDocx"];
  getLayout: () => Layout | null;
  /**
   * The 1-based rendered page that shows a text position, in the current
   * layout; null before layout or when the position names no paragraph.
   */
  getPositionPage: (position: TextPosition) => number | null;
  /** Re-run layout for the current editor state (no-op if there is no view). */
  relayout: () => void;
  on: FolioEditorEmitter["on"];
};

/**
 * Non-ensuring internal accessor for package-internal readers (React/Vue
 * chrome, tracked changes, outline, comments, anonymization). Intentionally
 * omits ensuring getters (`getView`, `getState`): internal code reads the
 * mounted or prepared state via `readCurrentState()` and never triggers a
 * deferred `EditorView` mount.
 */
export type InternalFolioEditor = {
  readCurrentState: () => EditorState | null;
  readLiveView: () => ReturnType<HiddenEditorApi["getView"]>;
  getLayout: () => Layout | null;
  on: FolioEditorEmitter["on"];
  isViewRequested: () => boolean;
  mountedBy: (event: Event) => boolean;
  hasCanonicalPendingChanges: () => boolean | null;
  getCanonicalComments: HiddenEditorApi["getCanonicalComments"];
  getCanonicalCommittedVersion: HiddenEditorApi["getCanonicalCommittedVersion"];
  getCanonicalDocument: HiddenEditorApi["getCanonicalDocument"];
  getDocument: HiddenEditorApi["getDocument"];
  getCanonicalStoryProjection: HiddenEditorApi["getCanonicalStoryProjection"];
  setCanonicalMode: HiddenEditorApi["setCanonicalMode"];
  getAnonymizationHighlights: HiddenEditorApi["getAnonymizationHighlights"];
  editorPositionAt: HiddenEditorApi["editorPositionAt"];
  canUndo: () => boolean;
  canRedo: () => boolean;
};

const internalFolioEditors = new WeakMap<FolioEditor, InternalFolioEditor>();

/**
 * Retrieve the non-ensuring internal accessor associated with a host
 * `FolioEditor` created by `createFolioEditor`.
 */
export const readInternalFolioEditor = (
  host: FolioEditor | null | undefined,
): InternalFolioEditor | null =>
  host ? (internalFolioEditors.get(host) ?? null) : null;

export const createFolioEditor = (deps: FolioEditorDeps): FolioEditor => {
  const getDocumentIO = () =>
    deps.getDocumentIO?.() ??
    panic("FolioEditor document I/O requires a getDocumentIO dependency");

  const raw: FolioEditor = {
    getDocx: (options) => {
      const api = deps.getEditorApi();
      const document = api?.isCanonicalComposing() ? null : api?.getDocument();
      if (document && isProtectedDocument(document))
        return Promise.resolve(null);
      return getDocumentIO().getDocx(options);
    },

    loadDocument: (document) => getDocumentIO().loadDocument(document),

    loadDocx: (input) => getDocumentIO().loadDocx(input),

    ensureView: () => deps.getEditorApi()?.ensureView(),

    ensureViewIfLoaded: () => deps.getEditorApi()?.ensureViewIfLoaded(),

    isViewRequested: () => deps.getEditorApi()?.isViewRequested() ?? false,

    getState: () => deps.getEditorApi()?.getState() ?? null,

    getView: () => deps.getEditorApi()?.getView() ?? null,

    getDocument: () => deps.getEditorApi()?.getDocument() ?? null,

    updateCanonicalInputLifecycle: (action) =>
      deps.getEditorApi()?.updateCanonicalInputLifecycle(action) ?? false,
    applyCanonicalStoryHistory: (options) =>
      deps.getEditorApi()?.applyCanonicalStoryHistory(options) ?? false,
    applyCanonicalComment: (request) =>
      deps.getEditorApi()?.applyCanonicalComment(request) ?? null,
    applyCanonicalSectionProperties: (patch, target) => {
      const api = deps.getEditorApi();
      if (!api)
        return {
          status: "refused",
          ground: { condition: CANONICAL_CONDITION.notReady },
          message: "The editor is not ready for section changes.",
        };
      return api.applyCanonicalSectionProperties(patch, target);
    },
    applyCanonicalOperations: (ops) =>
      deps.getEditorApi()?.applyCanonicalOperations(ops) ?? false,
    getCanonicalStorySelection: (story) =>
      deps.getEditorApi()?.getCanonicalStorySelection(story) ?? null,
    getCanonicalStoryProjection: (story) =>
      deps.getEditorApi()?.getCanonicalStoryProjection(story) ?? null,
    replaceCanonicalStoryText: (options) =>
      deps.getEditorApi()?.replaceCanonicalStoryText(options) ?? false,
    applyCanonicalStoryStructure: (options) =>
      deps.getEditorApi()?.applyCanonicalStoryStructure(options) ?? false,
    cutCanonicalStory: (options) =>
      deps.getEditorApi()?.cutCanonicalStory(options) ?? false,
    pasteCanonicalStory: (options) =>
      deps.getEditorApi()?.pasteCanonicalStory(options) ?? false,
    decideCanonicalStoryCommand: (options) =>
      deps.getEditorApi()?.decideCanonicalStoryCommand(options),
    decideCanonicalStoryPaste: (options) =>
      deps.getEditorApi()?.decideCanonicalStoryPaste(options),
    noteCanonicalStoryView: (options) => {
      deps.getEditorApi()?.noteCanonicalStoryView(options);
    },
    isCanonicalSaveCurrent: (version) =>
      deps.getEditorApi()?.isCanonicalSaveCurrent(version) ?? false,
    markCanonicalSaved: (version, saved) => {
      deps.getEditorApi()?.markCanonicalSaved(version, saved);
    },
    hasCanonicalPendingChanges: () =>
      deps.getEditorApi()?.hasCanonicalPendingChanges() ?? null,
    observeCanonicalSaves: (mirror, onAcknowledged) =>
      deps.getEditorApi()?.observeCanonicalSaves(mirror, onAcknowledged) ??
      null,
    captureCanonicalSave: () =>
      deps.getEditorApi()?.captureCanonicalSave() ?? null,
    applyCanonicalDocumentOperations: (options) =>
      deps.getEditorApi()?.applyCanonicalDocumentOperations(options) ?? null,
    undoCanonicalDocumentOperations: (handle) =>
      deps.getEditorApi()?.undoCanonicalDocumentOperations(handle) ?? null,
    getCanonicalComments: () =>
      deps.getEditorApi()?.getCanonicalComments() ?? null,
    getCanonicalCommittedVersion: () =>
      deps.getEditorApi()?.getCanonicalCommittedVersion() ?? null,
    getCanonicalDocument: () =>
      deps.getEditorApi()?.getCanonicalDocument() ?? null,

    setCanonicalMode: (mode) =>
      deps.getEditorApi()?.setCanonicalMode(mode) ?? false,

    resolveCanonicalRevisions: (revisionIds, resolution) =>
      deps.getEditorApi()?.resolveCanonicalRevisions(revisionIds, resolution) ??
      false,

    resolveCanonicalSuggestion: (suggestionId, resolution, author) =>
      deps
        .getEditorApi()
        ?.resolveCanonicalSuggestion(suggestionId, resolution, author) ?? false,

    focus: () => deps.getEditorApi()?.focus(),

    blur: () => deps.getEditorApi()?.blur(),

    isFocused: () => deps.getEditorApi()?.isFocused() ?? false,

    executeCommand: (command) =>
      deps.getEditorApi()?.executeCommand(command) ?? false,

    undo: () => deps.getEditorApi()?.undo() ?? false,

    redo: () => deps.getEditorApi()?.redo() ?? false,

    canUndo: () => deps.getEditorApi()?.canUndo() ?? false,

    canRedo: () => deps.getEditorApi()?.canRedo() ?? false,

    setSelection: (anchor, head) =>
      deps.getEditorApi()?.setSelection(anchor, head),

    setNodeSelection: (pos) => deps.getEditorApi()?.setNodeSelection(pos),

    setCellSelection: (anchorCellPos, headCellPos) =>
      deps.getEditorApi()?.setCellSelection(anchorCellPos, headCellPos),

    scrollToSelection: () => deps.getEditorApi()?.scrollToSelection(),

    editorPositionAt: (position) =>
      deps.getEditorApi()?.editorPositionAt(position) ?? null,
    getAnonymizationHighlights: () =>
      deps.getEditorApi()?.getAnonymizationHighlights() ??
      NO_ANONYMIZATION_HIGHLIGHTS,
    insertField: (field, target) =>
      deps.getEditorApi()?.insertField(field, target) ?? false,
    updateFields: () =>
      deps.getEditorApi()?.updateFields() ?? Promise.resolve(false),

    // The editor API is read on every call: it can be replaced.
    autocomplete: delegateAutocomplete(
      () => deps.getEditorApi()?.autocomplete ?? NO_AUTOCOMPLETE,
    ),

    getLayout: () => deps.getLayout(),

    getPositionPage: (position) => {
      const layout = deps.getLayout();
      const at = deps.getEditorApi()?.editorPositionAt(position) ?? null;
      if (layout === null || at === null) return null;
      return findPageNumberAtEditorPosition(layout, at);
    },

    relayout: () => {
      const state = deps.getEditorApi()?.readCurrentState() ?? null;
      if (state) {
        deps.runLayout(state, { reason: "manual" });
      }
    },

    // Wrap rather than tear off the method, so the contract holds for any emitter
    // implementation (e.g. a class-based one whose `on` relies on `this`).
    on: (event, listener) => deps.emitter.on(event, listener),
  };

  const internal: InternalFolioEditor = {
    readCurrentState: () => deps.getEditorApi()?.readCurrentState() ?? null,
    readLiveView: () => raw.getView(),
    getLayout: () => raw.getLayout(),
    on: (event, listener) => raw.on(event, listener),
    isViewRequested: () => raw.isViewRequested(),
    mountedBy: (event) => deps.getEditorApi()?.mountedBy(event) ?? false,
    hasCanonicalPendingChanges: () => raw.hasCanonicalPendingChanges(),
    getCanonicalComments: () => raw.getCanonicalComments(),
    getCanonicalCommittedVersion: () => raw.getCanonicalCommittedVersion(),
    getCanonicalDocument: () => raw.getCanonicalDocument(),
    getDocument: () => raw.getDocument(),
    getCanonicalStoryProjection: (story) =>
      raw.getCanonicalStoryProjection(story),
    setCanonicalMode: (mode) => raw.setCanonicalMode(mode),
    getAnonymizationHighlights: () => raw.getAnonymizationHighlights(),
    editorPositionAt: (position) => raw.editorPositionAt(position),
    canUndo: () => raw.canUndo(),
    canRedo: () => raw.canRedo(),
  };

  const host = bindRefWithViewPolicy(raw, FOLIO_EDITOR_NO_VIEW_KEYS, () =>
    deps.getEditorApi()?.ensureViewIfLoaded(),
  );
  internalFolioEditors.set(host, internal);
  return host;
};
