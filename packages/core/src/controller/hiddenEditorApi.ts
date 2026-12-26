import { redo, undo } from "prosemirror-history";
/**
 * Hidden-editor imperative API
 *
 * Framework-agnostic method surface for the off-screen ProseMirror editor.
 * Operates on an injected view accessor plus the document context and
 * destruction guard, so the same imperative handle can be driven from the
 * React component or a headless controller without depending on React.
 */
import type { Node as PMNode, Slice } from "prosemirror-model";
import type { Command, EditorState, Transaction } from "prosemirror-state";
import { NodeSelection, Selection, TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";

import type {
  DocumentOp,
  FormattingPatch,
  OpStory,
  TextPosition,
} from "@stll/docx-core/ops";

import type { CanonicalPublicOperationOptions } from "../canonical/canonicalPublicOperations";
import type { CanonicalSessionMode } from "../canonical/canonicalSession";
import type {
  FolioDocumentOperationResult,
  FolioDocumentOperationUndoHandle,
  FolioDocumentOperationUndoResult,
} from "../document-operations";
import { cloneDocumentWithParagraphPropertySources } from "../docx/documentClone";
import type { PasteEdit } from "../prosemirror/clipboardIntent";
import type { DocumentEditOutcome } from "../prosemirror/documentEdit";
import type { EditorCommandDecision } from "../prosemirror/executeEditorCommand";
import type {
  FolioAutocompleteApi,
  FolioAutocompleteState,
} from "../types/autocomplete";
import type {
  CanonicalCommentRequest,
  CanonicalCommentResult,
} from "../types/canonicalComments";
import type { CanonicalSaveSnapshot } from "../types/canonicalSave";
import type { CanonicalSectionPropertiesResult } from "../types/canonicalSections";
import type { Comment } from "../types/content";
import type { Document, SectionProperties } from "../types/document";
import type { ReadonlyDocument } from "../types/documentModel";
import type { FolioDocxSerializationPath } from "../types/docxSerialization";
import type { FolioFieldInsertion } from "../types/fields";
import {
  type AnonymizationHighlightsView,
  NO_ANONYMIZATION_HIGHLIGHTS,
} from "./anonymizationHighlights";
import { IDLE_AUTOCOMPLETE } from "./autocompleteSuggestion";
import type {
  CanonicalStructureInput,
  createCanonicalInputBoundary,
} from "./canonicalInput";
import type { observeSessionSaves, SaveMirror } from "./canonicalSaveObserver";
import { legacyEditorPositionAt } from "./textPositionLookup";

/** The inline suggestion, and what painting it needs. */
export type HiddenEditorAutocomplete = FolioAutocompleteApi & {
  /** Where the anchor shows in the body's editor document, if it does. */
  editorAnchor: () => number | null;
  /** Called after every change of the suggestion; returns the unsubscribe. */
  subscribe: (listener: (state: FolioAutocompleteState) => void) => () => void;
};

/** No editor: nothing to suggest in. */
export const NO_AUTOCOMPLETE: HiddenEditorAutocomplete = Object.freeze({
  start: () => null,
  append: () => false,
  finish: () => false,
  clear: () => {},
  accept: () => false,
  get: () => IDLE_AUTOCOMPLETE,
  canTrigger: () => false,
  editorAnchor: () => null,
  subscribe: () => () => {},
});

/** An autocomplete that reads the one `current` gives on every call. */
export const delegateAutocomplete = (
  current: () => FolioAutocompleteApi,
): FolioAutocompleteApi => ({
  start: (options) => current().start(options),
  append: (requestId, delta) => current().append(requestId, delta),
  finish: (requestId) => current().finish(requestId),
  clear: () => current().clear(),
  accept: (scope) => current().accept(scope),
  get: () => current().get(),
  canTrigger: () => current().canTrigger(),
});

type CanonicalStoryHistoryOptions = {
  view: EditorView;
  story: OpStory;
  direction: "undo" | "redo";
  /** The undo keys in the story's view asked; ignored when the host owns them. */
  shortcut?: true;
};
type CanonicalStoryTextOptions = {
  view: EditorView;
  story: OpStory;
  intent: Parameters<
    Parameters<typeof createCanonicalInputBoundary>[0]["replace"]
  >[0];
};
type CanonicalStoryStructureOptions = {
  view: EditorView;
  story: OpStory;
  type: CanonicalStructureInput;
};
type CanonicalStoryCutOptions = {
  view: EditorView;
  story: OpStory;
  event: ClipboardEvent;
};

type CanonicalStoryPasteOptions = CanonicalStoryCutOptions & {
  /** The content the editor read from the clipboard. */
  slice: Slice;
};

/** The package a canonical save wrote, and whether it patched its baseline. */
export type CanonicalSavedPackage = {
  buffer: ArrayBuffer;
  path: FolioDocxSerializationPath;
};

export type HiddenEditorApi = {
  /** Request the off-screen EditorView (idempotent; creates it when possible). */
  ensureView: () => void;
  ensureViewIfLoaded: () => void;
  /** Whether view creation has been requested. */
  isViewRequested: () => boolean;
  /** Whether a canonical IME composition is currently in progress. */
  isCanonicalComposing: () => boolean;
  /** Whether `event` is the capture event that synchronously mounted the deferred view. */
  mountedBy: (event: Event) => boolean;
  /**
   * Read the current body EditorState without forcing a deferred EditorView
   * mount: returns the mounted view's state, or the prepared session's state
   * during the gap before mount, or null when no document is loaded.
   */
  readCurrentState: () => EditorState | null;
  /** Get the ProseMirror EditorState */
  getState: () => EditorState | null;
  /** Get the ProseMirror EditorView */
  getView: () => EditorView | null;
  /**
   * The current document, never copied: in a canonical session the session's
   * own document, otherwise the document built from the editor state over the
   * model, which shares every part no edit reached with the model. Read it;
   * a writer copies it first (`cloneDocumentWithParagraphPropertySources`).
   */
  getDocument: () => ReadonlyDocument | null;
  /** Canonical snapshot, or null in the legacy session. */
  getCanonicalComments: () => Comment[] | null;
  /** Committed session/version identity; safe during provisional composition. */
  getCanonicalCommittedVersion: () => string | null;
  getCanonicalDocument: () => Document | null;
  captureCanonicalSave: () => CanonicalSaveSnapshot | null;
  /** Detached starting snapshot and committed changes. Dispose when the mirror stops. */
  observeCanonicalSaves: (
    mirror: SaveMirror,
    onAcknowledged?: () => void,
  ) => ReturnType<typeof observeSessionSaves> | null;
  /** A save cannot acknowledge newer edits or an unfinished composition. */
  isCanonicalSaveCurrent: (version: number) => boolean;
  /**
   * Record that the host saved the canonical session at `version`. Given the
   * saved package, later saves patch that package instead of the opened one.
   */
  markCanonicalSaved: (version: number, saved?: CanonicalSavedPackage) => void;
  /**
   * Whether the canonical session holds edits since it opened or was last
   * saved, from its own journal; null in the default session.
   */
  hasCanonicalPendingChanges: () => boolean | null;
  /** Set the explicit mode for an active canonical session. */
  setCanonicalMode: (mode: CanonicalSessionMode) => boolean;
  /** Resolve canonical revisions as one batch and journal its exact inverse. */
  resolveCanonicalRevisions: (
    revisionIds: readonly number[],
    resolution: "accept" | "reject",
  ) => boolean;
  /**
   * Accept a pending suggestion as ordinary tracked changes by `author`, or
   * reject it, as one journalled change.
   */
  resolveCanonicalSuggestion: (
    suggestionId: string,
    resolution: "accept" | "reject",
    author: string,
  ) => boolean;
  updateCanonicalInputLifecycle: (
    action:
      | "beginComposition"
      | "endComposition"
      | "settleComposition"
      | "breakUndoGroup",
  ) => boolean;
  applyCanonicalStoryHistory: (
    options: CanonicalStoryHistoryOptions,
  ) => boolean;
  applyCanonicalOperations: (ops: readonly DocumentOp[]) => boolean;
  applyCanonicalComment: (
    request: CanonicalCommentRequest,
  ) => CanonicalCommentResult | null;
  /** Defaults to the final section. An explicit target belongs to the committed revision it was read from. */
  applyCanonicalSectionProperties: (
    patch: FormattingPatch<SectionProperties>,
    target?: { section: number | "all"; revision: string },
  ) => CanonicalSectionPropertiesResult | null;
  /**
   * Where the editor of a header, footer or note shows its text selection in
   * the story's current projection: the selection it last reported or
   * committed, moved over every peer's edit since. Null for the body, before
   * the editor reported one, and for any other kind of selection.
   */
  getCanonicalStorySelection: (
    story: OpStory,
  ) => { anchor: number; head: number } | null;
  getCanonicalStoryProjection: (story: OpStory) => PMNode | null;
  replaceCanonicalStoryText: (options: CanonicalStoryTextOptions) => boolean;
  /**
   * Make the structure edit a key asks for in the editor of a header, footer
   * or note, as the body's editor makes it: one journalled change.
   */
  applyCanonicalStoryStructure: (
    options: CanonicalStoryStructureOptions,
  ) => boolean;
  /**
   * Cut the selection of a header, footer or note editor: the clipboard takes
   * it and the story loses it, as one journalled change. True when the editor
   * handled the event.
   */
  cutCanonicalStory: (options: CanonicalStoryCutOptions) => boolean;
  /**
   * Paste into a header, footer or note editor as the body's editor pastes:
   * one journalled change, carrying the package parts the pasted markup
   * names into the story's own part. True when the editor handled the event.
   */
  pasteCanonicalStory: (options: CanonicalStoryPasteOptions) => boolean;
  /**
   * The session's decision on a command run in a story's editor, as the body
   * owner decides one in the body; undefined when no session takes it.
   */
  decideCanonicalStoryCommand: (options: {
    view: EditorView;
    story: OpStory;
    command: Command;
  }) => EditorCommandDecision | undefined;
  /** The session's decision on a slice pasted into a story's editor. */
  decideCanonicalStoryPaste: (options: {
    view: EditorView;
    story: OpStory;
    slice: Slice;
    edit: PasteEdit;
  }) => DocumentEditOutcome | undefined;
  /**
   * The editor a person is working in for `story`: public operations on that
   * story read its state, so its selection maps through them, and publish to
   * it. A later view for the story replaces it; a destroyed one is ignored.
   * The session records the selection it shows, which peers' edits move.
   */
  noteCanonicalStoryView: (options: {
    story: OpStory;
    view: EditorView;
  }) => void;
  applyCanonicalDocumentOperations: (
    options: CanonicalPublicOperationOptions,
  ) => FolioDocumentOperationResult | null;
  undoCanonicalDocumentOperations: (
    handle: FolioDocumentOperationUndoHandle,
  ) => FolioDocumentOperationUndoResult | null;
  /** Focus the hidden editor */
  focus: () => void;
  /** Blur the hidden editor */
  blur: () => void;
  /** Check if focused */
  isFocused: () => boolean;
  /** Execute a ProseMirror command */
  executeCommand: (command: Command) => boolean;
  /** Undo */
  undo: () => boolean;
  /** Redo */
  redo: () => boolean;
  /** Check if undo is available */
  canUndo: () => boolean;
  /** Check if redo is available */
  canRedo: () => boolean;
  /** Set selection by PM position */
  setSelection: (anchor: number, head?: number) => void;
  /** Set node selection at a PM position (for images, etc.) */
  setNodeSelection: (pos: number) => void;
  /** Set cell selection between two positions inside table cells */
  setCellSelection: (anchorCellPos: number, headCellPos: number) => void;
  /** Scroll the PM view to selection (no-op since hidden) */
  scrollToSelection: () => void;
  /**
   * Where a body text position shows in the editor's current document, or
   * null when the editor has no view or the position names no paragraph
   * there. Layout and painted pages are addressed by this position.
   */
  editorPositionAt: (position: TextPosition) => number | null;
  /**
   * Insert a field in place of the selection: one undo step, a tracked
   * insertion when suggesting. False when nothing was inserted.
   */
  insertField: (
    field: FolioFieldInsertion,
    target?: { story: Exclude<OpStory, "main">; view: EditorView },
  ) => boolean;
  /**
   * Recompute unlocked main-story fields on demand and write their results as
   * one undo step, tracked when suggesting. Resolves to false if no edit was made.
   */
  updateFields: () => Promise<boolean>;
  /**
   * Where the host's anonymization terms occur in every story the editor
   * shows, read from the current text; nothing before the editor exists.
   */
  getAnonymizationHighlights: () => AnonymizationHighlightsView;
  /** The inline autocomplete suggestion. */
  autocomplete: HiddenEditorAutocomplete;
};

export type HiddenEditorApiDeps = {
  getView: () => EditorView | null;
  getDocumentContext: () => ReadonlyDocument | null;
  getCanonicalComments?: () => Comment[] | null;
  getCanonicalCommittedVersion?: HiddenEditorApi["getCanonicalCommittedVersion"];
  getCanonicalDocument?: () => ReadonlyDocument | null;
  /**
   * The editor position of `position` in the canonical session's projection;
   * undefined outside a canonical session.
   */
  canonicalEditorPositionAt?: (
    position: TextPosition,
  ) => number | null | undefined;
  getAnonymizationHighlights?: () => AnonymizationHighlightsView;
  insertField?: HiddenEditorApi["insertField"];
  updateFields?: HiddenEditorApi["updateFields"];
  autocomplete?: HiddenEditorAutocomplete;
  observeCanonicalSaves?: HiddenEditorApi["observeCanonicalSaves"];
  captureCanonicalSave?: HiddenEditorApi["captureCanonicalSave"];
  isCanonicalSaveCurrent?: HiddenEditorApi["isCanonicalSaveCurrent"];
  markCanonicalSaved?: HiddenEditorApi["markCanonicalSaved"];
  hasCanonicalPendingChanges?: HiddenEditorApi["hasCanonicalPendingChanges"];
  setCanonicalMode?: HiddenEditorApi["setCanonicalMode"];
  resolveCanonicalRevisions?: HiddenEditorApi["resolveCanonicalRevisions"];
  resolveCanonicalSuggestion?: HiddenEditorApi["resolveCanonicalSuggestion"];
  executeCanonicalCommand?: (
    command: Command,
  ) => EditorCommandDecision | undefined;
  getCanonicalHistory?: () => Pick<
    HiddenEditorApi,
    "undo" | "redo" | "canUndo" | "canRedo"
  > | null;
  canonicalOperations?: Pick<
    HiddenEditorApi,
    | "updateCanonicalInputLifecycle"
    | "applyCanonicalOperations"
    | "applyCanonicalComment"
    | "applyCanonicalSectionProperties"
    | "getCanonicalStoryProjection"
    | "replaceCanonicalStoryText"
    | "applyCanonicalStoryStructure"
    | "cutCanonicalStory"
    | "pasteCanonicalStory"
    | "decideCanonicalStoryCommand"
    | "decideCanonicalStoryPaste"
    | "noteCanonicalStoryView"
    | "applyCanonicalStoryHistory"
    | "getCanonicalStorySelection"
    | "applyCanonicalDocumentOperations"
    | "undoCanonicalDocumentOperations"
  >;
  isDestroying: () => boolean;
  ensureView: () => void;
  ensureViewIfLoaded: () => void;
  isViewRequested: () => boolean;
  isCanonicalComposing: () => boolean;
  mountedBy: (event: Event) => boolean;
  readCurrentState?: () => EditorState | null;
};

export const createHiddenEditorApi = (
  deps: HiddenEditorApiDeps,
): HiddenEditorApi => {
  // Skip dispatching while the view is being destroyed. Every dispatching
  // method routes through this so the framework-agnostic API is self-sufficient
  // rather than relying on the host view's dispatchTransaction backstop.
  const dispatchTr = (view: EditorView, tr: Transaction): void => {
    if (!deps.isDestroying()) {
      view.dispatch(tr);
    }
  };

  const setSelection = (anchor: number, head?: number): void => {
    const view = deps.getView();
    if (!view) {
      return;
    }
    const { state } = view;
    const docEnd = state.doc.content.size;
    const clampedAnchor = Math.max(0, Math.min(anchor, docEnd));
    const clampedHead =
      head === undefined ? clampedAnchor : Math.max(0, Math.min(head, docEnd));
    const $anchor = state.doc.resolve(clampedAnchor);
    const $head = state.doc.resolve(clampedHead);
    const selection =
      head === undefined
        ? Selection.near($anchor)
        : TextSelection.between($anchor, $head);
    dispatchTr(view, state.tr.setSelection(selection));
  };

  return {
    ensureView: deps.ensureView,
    ensureViewIfLoaded: deps.ensureViewIfLoaded,

    isViewRequested: deps.isViewRequested,

    isCanonicalComposing: deps.isCanonicalComposing,

    mountedBy: deps.mountedBy,

    readCurrentState: () =>
      deps.readCurrentState?.() ?? deps.getView()?.state ?? null,

    getState: () => deps.getView()?.state ?? null,

    getView: () => deps.getView() ?? null,

    setCanonicalMode: (mode) =>
      !deps.isDestroying() && (deps.setCanonicalMode?.(mode) ?? false),

    resolveCanonicalRevisions: (revisionIds, resolution) =>
      !deps.isDestroying() &&
      (deps.resolveCanonicalRevisions?.(revisionIds, resolution) ?? false),

    resolveCanonicalSuggestion: (suggestionId, resolution, author) =>
      !deps.isDestroying() &&
      (deps.resolveCanonicalSuggestion?.(suggestionId, resolution, author) ??
        false),

    getCanonicalComments: () => deps.getCanonicalComments?.() ?? null,
    getCanonicalCommittedVersion: () =>
      deps.getCanonicalCommittedVersion?.() ?? null,
    observeCanonicalSaves: (mirror, onAcknowledged) =>
      deps.observeCanonicalSaves?.(mirror, onAcknowledged) ?? null,
    captureCanonicalSave: () => deps.captureCanonicalSave?.() ?? null,
    isCanonicalSaveCurrent: (version) =>
      deps.isCanonicalSaveCurrent?.(version) ?? false,
    markCanonicalSaved: (version, saved) => {
      deps.markCanonicalSaved?.(version, saved);
    },
    hasCanonicalPendingChanges: () =>
      deps.hasCanonicalPendingChanges?.() ?? null,

    getCanonicalDocument: () => {
      const canonical = deps.getCanonicalDocument?.();
      return canonical
        ? cloneDocumentWithParagraphPropertySources(canonical)
        : null;
    },

    editorPositionAt: (position) => {
      const view = deps.getView();
      if (!view) return null;
      const canonical = deps.canonicalEditorPositionAt?.(position);
      return canonical === undefined
        ? legacyEditorPositionAt(view.state.doc, position)
        : canonical;
    },

    getAnonymizationHighlights: () =>
      deps.getAnonymizationHighlights?.() ?? NO_ANONYMIZATION_HIGHLIGHTS,

    insertField: (field, target) => deps.insertField?.(field, target) ?? false,
    updateFields: () => deps.updateFields?.() ?? Promise.resolve(false),

    autocomplete: deps.autocomplete ?? NO_AUTOCOMPLETE,

    getDocument: () =>
      deps.getCanonicalDocument?.() ?? deps.getDocumentContext(),

    updateCanonicalInputLifecycle: (action) =>
      deps.canonicalOperations?.updateCanonicalInputLifecycle(action) ?? false,
    applyCanonicalStoryHistory: (options) =>
      deps.canonicalOperations?.applyCanonicalStoryHistory(options) ?? false,
    applyCanonicalComment: (request) =>
      deps.canonicalOperations?.applyCanonicalComment(request) ?? null,
    applyCanonicalSectionProperties: (patch, target) =>
      deps.canonicalOperations?.applyCanonicalSectionProperties(
        patch,
        target,
      ) ?? null,
    applyCanonicalOperations: (ops) =>
      deps.canonicalOperations?.applyCanonicalOperations(ops) ?? false,
    getCanonicalStorySelection: (story) =>
      deps.canonicalOperations?.getCanonicalStorySelection(story) ?? null,
    getCanonicalStoryProjection: (story) =>
      deps.canonicalOperations?.getCanonicalStoryProjection(story) ?? null,
    replaceCanonicalStoryText: (options) =>
      deps.canonicalOperations?.replaceCanonicalStoryText(options) ?? false,
    applyCanonicalStoryStructure: (options) =>
      deps.canonicalOperations?.applyCanonicalStoryStructure(options) ?? false,
    cutCanonicalStory: (options) =>
      deps.canonicalOperations?.cutCanonicalStory(options) ?? false,
    pasteCanonicalStory: (options) =>
      deps.canonicalOperations?.pasteCanonicalStory(options) ?? false,
    decideCanonicalStoryCommand: (options) =>
      deps.canonicalOperations?.decideCanonicalStoryCommand(options),
    decideCanonicalStoryPaste: (options) =>
      deps.canonicalOperations?.decideCanonicalStoryPaste(options),
    noteCanonicalStoryView: (options) => {
      deps.canonicalOperations?.noteCanonicalStoryView(options);
    },

    applyCanonicalDocumentOperations: (options) =>
      deps.canonicalOperations?.applyCanonicalDocumentOperations(options) ??
      null,
    undoCanonicalDocumentOperations: (handle) =>
      deps.canonicalOperations?.undoCanonicalDocumentOperations(handle) ?? null,

    focus: () => {
      const view = deps.getView();
      if (!view || view.hasFocus()) {
        return;
      }
      view.focus();
    },

    blur: () => {
      const view = deps.getView();
      const dom = view?.dom;
      if (view?.hasFocus() && dom instanceof HTMLElement) {
        dom.blur();
      }
    },

    isFocused: () => deps.getView()?.hasFocus() ?? false,

    executeCommand: (command: Command) => {
      const view = deps.getView();
      if (!view) {
        return false;
      }
      const canonical = deps.executeCanonicalCommand?.(command);
      if (canonical !== undefined)
        return canonical.type === "ran" && canonical.result;
      return command(view.state, (tr) => dispatchTr(view, tr), view);
    },

    undo: () => {
      const canonical = deps.getCanonicalHistory?.();
      if (canonical) return canonical.undo();
      const view = deps.getView();
      if (!view) {
        return false;
      }
      return undo(view.state, (tr) => dispatchTr(view, tr));
    },

    redo: () => {
      const canonical = deps.getCanonicalHistory?.();
      if (canonical) return canonical.redo();
      const view = deps.getView();
      if (!view) {
        return false;
      }
      return redo(view.state, (tr) => dispatchTr(view, tr));
    },

    canUndo: () => {
      const canonical = deps.getCanonicalHistory?.();
      if (canonical) return canonical.canUndo();
      const view = deps.getView();
      if (!view) {
        return false;
      }
      return undo(view.state);
    },

    canRedo: () => {
      const canonical = deps.getCanonicalHistory?.();
      if (canonical) return canonical.canRedo();
      const view = deps.getView();
      if (!view) {
        return false;
      }
      return redo(view.state);
    },

    setSelection,

    setNodeSelection: (pos: number) => {
      const view = deps.getView();
      if (!view) {
        return;
      }
      const { state } = view;
      try {
        const selection = NodeSelection.create(state.doc, pos);
        dispatchTr(view, state.tr.setSelection(selection));
      } catch {
        // Fallback to text selection if NodeSelection fails
        setSelection(pos);
      }
    },

    setCellSelection: (anchorCellPos: number, headCellPos: number) => {
      const view = deps.getView();
      if (!view) {
        return;
      }
      const { state } = view;
      try {
        const cellSel = CellSelection.create(
          state.doc,
          anchorCellPos,
          headCellPos,
        );
        dispatchTr(view, state.tr.setSelection(cellSel));
      } catch {
        // Fallback to text selection if positions aren't valid for CellSelection
        setSelection(anchorCellPos, headCellPos);
      }
    },

    scrollToSelection: () => {
      // No-op for hidden editor - visual scrolling handled by PagedEditor
    },
  };
};
