import { panic, Result } from "better-result";
import {
  DOMParser as PMDOMParser,
  DOMSerializer,
  type Mark,
  type ResolvedPos,
  Slice,
} from "prosemirror-model";
import type {
  Command,
  EditorState,
  Plugin,
  Transaction,
} from "prosemirror-state";
import {
  EditorState as PMEditorState,
  Plugin as PMPlugin,
  Selection as PMSelection,
  TextSelection,
} from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { DirectEditorProps, MarkViewConstructor } from "prosemirror-view";
import { EditorView } from "prosemirror-view";

import {
  type CreateCommentOp,
  documentStories,
  freshCommentId,
  OP_STORIES,
  type OpStory,
  sameStory,
  type TextPosition,
} from "@stll/docx-core/ops";

import { armOverlayCaretReveal } from "../paged-layout/editorScrollRoot";
/**
 * Hidden-editor view lifecycle manager
 *
 * Framework-agnostic owner of the off-screen ProseMirror EditorView. Holds the
 * view plus the bookkeeping that decides when an incoming document is a truly
 * external change (vs. an internal edit echoed back through props), builds the
 * editor state and `editorProps`, and composes the slice-2a imperative API so
 * the API and the lifecycle share one view owner. The React adapter
 * (`HiddenProseMirror`) keeps the input refs and its effects (which decide
 * *when* to act) and drives this manager through the methods below.
 */

import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import {
  canonicalCommentBody,
  type CanonicalCommentCommand,
  compileCanonicalComments,
} from "../canonical/canonicalComments";
import { createCanonicalSectionPropertiesOperation } from "../canonical/canonicalOperations";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import { restoreCanonicalSelection } from "../canonical/canonicalSelection";
import {
  type CanonicalCommit,
  type CanonicalHistoryDrop,
  type CanonicalHistoryEffect,
  type CanonicalSession,
  CanonicalSessionError,
  type CanonicalSessionMode,
  createCanonicalSession,
  createCanonicalSessionTaking,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import {
  derivedFieldOps,
  fieldInsertionParagraph,
} from "../canonical/derivedFields";
import { takeOwnedDocument } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { environmentFieldClock, type FieldClock } from "../fields/fieldClock";
import type { LaidOutFlow } from "../fields/flowPlaces";
import { HOLD_SELECTION_META } from "../internal/atomicRanges";
import { clipboardTransformPlugin } from "../internal/clipboardTransformPlugin";
import {
  isViewStatePlugin,
  withOnePluginPerFamily,
} from "../internal/viewStatePlugins";
import {
  type EditingFontContext,
  editingFontContextOf,
  editingFontFamily,
} from "../layout-bridge/convert/editingFont";
import {
  type HiddenEditorStateReason,
  recordHiddenEditorPhase,
  recordHiddenEditorStateCreate,
} from "../layout-engine/layoutInstrumentation";
import type { EditorMode } from "../managers/EditorModeManager";
import { suppressHiddenEditorScrollToSelection } from "../paged-layout/hiddenEditorScroll";
import {
  isReadOnlyEditKey,
  refuseReadOnlyKey,
} from "../paged-layout/readOnlyEditAttempt";
import {
  getCanonicalCommandIntents,
  getCanonicalHistoryDirection,
} from "../prosemirror/canonicalCommands";
import { canonicalSelectionRange } from "../prosemirror/canonicalSelectionRange";
import { caretWordAt } from "../prosemirror/caretWord";
import {
  PASTE_READS_PLAIN,
  type PasteEdit,
} from "../prosemirror/clipboardIntent";
import { insertPicture, readPictureFile } from "../prosemirror/commands/image";
import { pasteWithoutFormatting } from "../prosemirror/commands/pastePlainText";
import {
  createCommentRecordsPlugin,
  isCommentRecordsSync,
} from "../prosemirror/commentRecords";
import { createEmptyDoc, toProseDoc } from "../prosemirror/conversion";
import { retainMarkupViewSource } from "../prosemirror/conversion/markupViewSource";
import {
  decideDocumentEdit,
  documentEditOf,
  type DocumentEditOutcome,
  documentEditRefusalMessage,
  sessionRefusalGround,
} from "../prosemirror/documentEdit";
import type { EditorCommandDecision } from "../prosemirror/executeEditorCommand";
import type { HistoryShortcutOwner } from "../prosemirror/extensions/core/historyCommands";
import type { ExtensionManager } from "../prosemirror/extensions/ExtensionManager";
import { ensureBaseDirectionInState } from "../prosemirror/extensions/features/AutoBidiDetectionExtension";
import {
  toggleMarkForAllScripts,
  toggleUnderlineMark,
} from "../prosemirror/extensions/marks/markUtils";
import { REVISION_MARK_NAMES } from "../prosemirror/keptRangeBoundaries";
import {
  adoptNativeSelection,
  createNativeNavigationPlugin,
  createNativeSelectionRefreshPlugin,
  isCompositionKeyDown,
} from "../prosemirror/nativeSelection";
import {
  NoteReferenceReplayDefect,
  noteReferenceTransactionIssue,
} from "../prosemirror/noteReferenceOccurrences";
import { fieldsByParagraph } from "../prosemirror/numberedRefFields";
import { ensureParaIdsInDoc } from "../prosemirror/paraIds";
import { createDocumentNumberingPlugin } from "../prosemirror/plugins/documentNumbering";
import {
  createDocumentStyleContextPlugin,
  createDocumentStylesPlugin,
} from "../prosemirror/plugins/documentStyles";
import { createHiddenEditorLayoutWindowPlugin } from "../prosemirror/plugins/hiddenEditorLayoutWindow";
import {
  getTemplateSlashMenu,
  markTemplateSlashInput,
  templateSlashMenuKey,
} from "../prosemirror/plugins/templateSlashMenu";
import { schema } from "../prosemirror/schema";
import { registerViewOwners } from "../prosemirror/viewOwners";
import {
  CANONICAL_CONDITION,
  CANONICAL_RULE,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { Document, StyleDefinitions } from "../types/document";
import type { DocumentEditKind } from "../types/documentEditKind";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "../types/documentModel";
import type { FolioDerivedFields } from "../types/fields";
import type { RemoteSelection } from "../types/remote-selection";
import {
  getStandaloneClipboardImageFiles,
  INTERNAL_CLIPBOARD_TYPE,
} from "../utils/clipboardFiles";
import { runEveryStep } from "../utils/runEveryStep";
import {
  type AfterFirstPaintOptions,
  DEFAULT_AFTER_FIRST_PAINT_FALLBACK_MS,
  type FirstPaintStage,
  scheduleAfterFirstPaint,
} from "./afterFirstPaint";
import {
  type AnonymizationStorySource,
  createAnonymizationHighlights,
  type FolioAnonymizationTerm,
  NO_ANONYMIZATION_TERMS,
} from "./anonymizationHighlights";
import {
  canTriggerAutocomplete,
  classifyAutocompleteEdit,
  createAutocompleteSuggestion,
  nextAutocompleteWord,
} from "./autocompleteSuggestion";
import {
  type CanonicalCopy,
  canonicalCopy,
  canonicalCopyContent,
  type CanonicalPasteCommit,
  type CanonicalPasteError,
  type CanonicalPasteWarning,
  draggedSelection,
  prepareCanonicalDrop,
  prepareCanonicalPaste,
} from "./canonicalClipboard";
import {
  type ClipboardPackageParts,
  readClipboardPackageParts,
  sliceAnnotationMarkup,
  sliceKeptMarkup,
} from "./canonicalClipboardParts";
import {
  createCanonicalInputBoundary,
  unclassifiedMutationMessage,
} from "./canonicalInput";
import { setCanonicalInputTimer } from "./canonicalInputTimer";
import {
  type CanonicalRoomCollaboration,
  type CanonicalRoomEditor,
  openCanonicalRoomEditor,
} from "./canonicalRoomEditor";
import { observeSessionSaves } from "./canonicalSaveObserver";
import {
  CanonicalSessionRefusalError,
  refuseGatedEdit,
} from "./canonicalSessionRefusalError";
import {
  prepareCanonicalAutoformat,
  prepareCanonicalCommands,
  prepareCanonicalStructure,
} from "./canonicalStructure";
import { withStatedDrawingPaint } from "./clipboardDrawings";
import { forwardMountPaste } from "./forwardMountKeyDown";
import {
  createHiddenEditorApi,
  type HiddenEditorApi,
  type HiddenEditorAutocomplete,
} from "./hiddenEditorApi";
import {
  createHiddenEditorViewPhase,
  type HiddenEditorViewPhase,
} from "./hiddenEditorViewPhase";
import { handleReadOnlySelectionKeyDown } from "./readOnlySelection";

/** A view an edit is made in, and the story it shows. */
type EditTarget = { view: EditorView; story: OpStory };

type ActiveEditorSession =
  | { type: "unopened" }
  | { type: "canonical"; session: CanonicalSession }
  | { type: "refused"; reason: string; documentIdentity: string | null };

// Initial-load normalization. `appendTransaction` does not fire for the seed
// document, so the paraId allocator and RTL base-direction detection are
// applied imperatively to freshly created states.
/**
 * Clipboard text takes the caret's formatting, never its revision: text
 * pasted inside struck or inserted text is new input, which the session marks
 * for its own mode. It carries no comment either: a range around the caret
 * holds it. Otherwise the text reads as ProseMirror's own parse.
 */
const parseCanonicalClipboardText = (
  text: string,
  $context: ResolvedPos,
  _plain: boolean,
  view: EditorView,
): Slice => {
  const { schema: viewSchema } = view.state;
  const marks = $context
    .marks()
    .filter(
      ({ type }) =>
        !REVISION_MARK_NAMES.has(type.name) && type.name !== "comment",
    );
  const serializer = DOMSerializer.fromSchema(viewSchema);
  const owner = view.dom.ownerDocument;
  const dom = owner.createElement("div");
  for (const block of text.split(/(?:\r\n?|\n)+/u)) {
    const paragraph = dom.appendChild(owner.createElement("p"));
    if (block)
      paragraph.append(
        serializer.serializeNode(viewSchema.text(block, marks), {
          document: owner,
        }),
      );
  }
  const parser =
    view.someProp("clipboardParser") ??
    view.someProp("domParser") ??
    PMDOMParser.fromSchema(viewSchema);
  return parser.parseSlice(dom, {
    preserveWhitespace: true,
    context: $context,
  });
};

const normalizeLocalSeedState = (state: EditorState): EditorState =>
  ensureBaseDirectionInState(state);

export type HiddenProseMirrorRemoteSelection = RemoteSelection;

const HIDDEN_EDITOR_ATTRIBUTES = {
  "aria-label": "Document content",
  "aria-multiline": "true",
  autocapitalize: "off",
  autocomplete: "off",
  autocorrect: "off",
  role: "textbox",
  spellcheck: "false",
  translate: "no",
};

/**
 * Create ProseMirror state from document
 *
 * When an ExtensionManager is provided, it supplies the schema. The state
 * paints the document before the canonical session's state replaces it, so it
 * carries none of the extensions' editing plugins.
 */
export type CreateHiddenEditorStateOptions = {
  /** The model; the editor state is built from it through `readModel`. */
  document: ReadonlyDocument | null;
  styles?: DeepReadonly<StyleDefinitions> | null | undefined;
  manager?: ExtensionManager | undefined;
  externalPlugins?: Plugin[] | undefined;
  reason?: HiddenEditorStateReason | undefined;
};

export function createHiddenEditorState(
  options: CreateHiddenEditorStateOptions,
): EditorState {
  const {
    document: model,
    styles,
    manager,
    externalPlugins = [],
    reason = "mount",
  } = options;
  recordHiddenEditorStateCreate(reason);
  const document = model && readModel(model);

  const activeSchema = manager?.getSchema() ?? schema;
  let localDoc = createEmptyDoc();
  if (document) {
    const startedAt = performance.now();
    localDoc =
      styles === undefined || styles === null
        ? toProseDoc(document)
        : toProseDoc(document, { styles });
    localDoc = ensureParaIdsInDoc(localDoc);
    recordHiddenEditorPhase(
      reason,
      "to-prose-doc",
      performance.now() - startedAt,
    );
  } else {
    localDoc = ensureParaIdsInDoc(localDoc);
  }

  // Expose the document's styles to style-aware commands (e.g. the Enter
  // handler's `w:next` switch from heading to body text).
  const styleResolverPlugin = createDocumentStylesPlugin(
    styles ?? document?.package.styles,
  );
  const numberingPlugin = createDocumentNumberingPlugin(
    document?.package.numbering,
  );
  // Numbering comes first: other plugins read it while they apply a
  // transaction, which only sees the states of the plugins before them. The
  // state only paints the document until the canonical session's state
  // replaces it, so no editing plugin of the extensions is installed.
  const plugins: Plugin[] = [
    numberingPlugin,
    createCommentRecordsPlugin(document?.package.document.comments ?? []),
    ...withOnePluginPerFamily(externalPlugins),
    styleResolverPlugin,
    createHiddenEditorLayoutWindowPlugin(),
  ];

  const startedAt = performance.now();
  const state = normalizeLocalSeedState(
    PMEditorState.create({
      doc: localDoc,
      schema: activeSchema,
      plugins,
    }),
  );
  recordHiddenEditorPhase(
    reason,
    "editor-state",
    performance.now() - startedAt,
  );
  return state;
}

function syncHiddenEditorAccessibility(
  view: EditorView,
  readOnly: boolean,
): void {
  const { dom } = view;
  if (!dom.hasAttribute("tabindex")) {
    dom.tabIndex = 0;
  }
  // Even an identical write wakes the DOM observer to reread the selection.
  const value = String(readOnly);
  if (dom.getAttribute("aria-readonly") !== value)
    dom.setAttribute("aria-readonly", value);
}

export type HiddenEditorManagerDeps = {
  getHost: () => HTMLElement | null;
  getDocument: () => ReadonlyDocument | null;
  getStyles: () => DeepReadonly<StyleDefinitions> | null | undefined;
  getExtensionManager: () => ExtensionManager | undefined;
  getExternalPlugins: () => Plugin[];
  /** The room the session joins. */
  getCanonicalRoom?: () => CanonicalRoomCollaboration | undefined;
  getReadOnly: () => boolean;
  /** The terms the host wants highlighted; none when unset. */
  getAnonymizationTerms?: () => readonly FolioAnonymizationTerm[];
  /** The fields whose display text the host derives; none when unset. */
  getDerivedFields?: () => FolioDerivedFields | undefined;
  /**
   * Who answers the undo and redo keys in a canonical session; the editor's
   * when unset. With `"host"`, the keys change nothing in any story's view and
   * the host undoes through the API.
   */
  getHistoryShortcuts?: () => HistoryShortcutOwner;
  /**
   * A canonical commit was published in any story, with what it did to the
   * session's undo history; for a host that mirrors the steps in its own
   * undo stack.
   */
  onCanonicalHistory?: (effect: CanonicalHistoryEffect) => void;
  /**
   * A peer's edit left local history steps unusable; for a host that
   * mirrors the steps, how many it dropped from the bottom of each stack.
   */
  onCanonicalHistoryDrop?: (drop: CanonicalHistoryDrop) => void;
  getEditingMode?: () => EditorMode;
  getSuggestionAuthor?: () => string;
  onSessionRefusal?: (
    reason: string,
    ground: CanonicalRefusalGround,
    error?: Error,
  ) => void;
  /**
   * Identity of the loaded document as tracked by the adapter's loader: the
   * same value across internal edits (so typing does not trigger an external
   * re-sync) and a distinct value per load.
   */
  getDocumentIdentity: () => string;
  /** Document context for the API's `getDocument` (PM state -> Document). */
  getDocumentContext: () => ReadonlyDocument | null;
  /** Latest paginated layout for page-dependent field updates (PAGEREF, PAGE, STYLEREF). */
  getLaidOutFlow?: () => LaidOutFlow | null;
  /** Clock for DATE/TIME field updates; defaults to the environment. */
  getFieldClock?: () => FieldClock;
  onTransaction: (update: HiddenEditorTransactionUpdate) => void;
  /**
   * A canonical composition changed what the view shows without a document
   * change: its provisional text grew or shrank, or it ended. A layout pass
   * reads the live view, so the painted text and caret follow the composition
   * as it grows, and the pass after it ends replaces the provisional text.
   * Nothing reaches the host's change callbacks, the history or a room until
   * the composition commits.
   */
  onCanonicalCompositionLayout: () => void;
  /**
   * The embedded-font families the painter resolves runs with, so the view
   * draws text with the faces painted text uses.
   */
  getEmbeddedFontFamilyMap: () => ReadonlyMap<string, string> | undefined;
  onSelectionChange: (state: EditorState) => void;
  onKeyDown: (view: EditorView, event: KeyboardEvent) => boolean;
  onCopy?: () => void;
  onCut?: () => void;
  onPaste?: () => void;
  /**
   * A paste in any story put something else in place of kept markup whose
   * package parts could not come with it: its preview picture, the text it
   * holds, or nothing.
   */
  onCanonicalPasteWarnings?: (
    warnings: readonly CanonicalPasteWarning[],
  ) => void;
  onReadOnlyEditAttempt: () => void;
  onEditorViewReady: (view: EditorView) => void;
  onEditorViewDestroy: () => void;
  onRemoteSelectionsChange: (
    selections: HiddenProseMirrorRemoteSelection[],
  ) => void;
  /**
   * When true (and no canonicalRoom is active), external document syncs defer
   * `new EditorView` until `ensureView()` is called; pre-paint layout calls
   * `prepareSession()` and `ensureView()` reuses that seeded session and state.
   */
  deferView?: () => boolean;
  /**
   * Outer editor container enclosing body, header, footer, note, and comment
   * surfaces. Capture listeners attached here mount a deferred view before any
   * user event reaches its target handler.
   */
  getInteractionContainer?: () => EventTarget | null;
  /** Optional clock, frame, and visibility overrides for deferred-mount tests. */
  afterFirstPaintOptions?: AfterFirstPaintOptions;
};

export type HiddenEditorTransactionUpdate = {
  transactions: readonly Transaction[];
  newState: EditorState;
  docChanged: boolean;
};

type PreventableDomEvent = { preventDefault: () => void };

export const createHiddenEditorClipboardHandlers = (
  deps: Pick<
    HiddenEditorManagerDeps,
    "getReadOnly" | "onCopy" | "onCut" | "onPaste" | "onReadOnlyEditAttempt"
  >,
) => ({
  copy: () => {
    deps.onCopy?.();
    return false;
  },
  cut: (_view: unknown, event: PreventableDomEvent): boolean => {
    if (!deps.getReadOnly()) {
      deps.onCut?.();
      return false;
    }
    deps.onReadOnlyEditAttempt();
    event.preventDefault();
    return true;
  },
  paste: (_view: unknown, event: PreventableDomEvent): boolean => {
    if (!deps.getReadOnly()) {
      deps.onPaste?.();
      return false;
    }
    deps.onReadOnlyEditAttempt();
    event.preventDefault();
    return true;
  },
});

export type HiddenEditorManager = {
  /** Whether the canonical owner still holds a provisional composition. */
  isCanonicalComposing: () => boolean;
  /** Draw the view's text again with the painter's current font context. */
  refreshFonts: () => void;
  /** Request the view (sets the requested flag, then attempts creation). */
  ensureView: () => void;
  /**
   * Seed the canonical session and build its initial EditorState without
   * mounting an EditorView yet. Arms the deferred mount (capture listeners +
   * bounded fallback timer). A subsequent `ensureView()` with unchanged inputs
   * reuses this session and state verbatim.
   */
  prepareSession: () => EditorState | null;
  /** Signal that the first painted page is committed so the deferred mount runs after paint. */
  notifyFirstPaint: (stage: FirstPaintStage) => void;
  /** Signal that initial layout failed so the deferred view mounts immediately on the next tick. */
  notifyLayoutFailed: () => void;
  /** Re-attempt a previously-requested-but-deferred creation (no-op otherwise). */
  retryViewCreation: () => void;
  isViewRequested: () => boolean;
  readCurrentState: () => EditorState | null;
  destroyView: () => void;
  /**
   * Drop the view once a new document replaced the one it shows, so that no
   * input or call reaches the old document. `syncExternalDocument()` includes
   * it; an adapter that syncs after its commit calls it with the commit.
   */
  retireReplacedView: () => void;
  syncExternalDocument: () => void;
  syncEditable: () => void;
  getView: () => EditorView | null;
  isInitialized: () => boolean;
  api: HiddenEditorApi;
  /**
   * The canonical session's own document, or null outside one, without the
   * copy `api.getCanonicalDocument` makes for hosts. Each edit replaces it, so
   * it stays as read; the editor's own story managers read it and never
   * change it.
   */
  readCanonicalDocument: () => ReadonlyDocument | null;
  /** The same without a word still being composed, which the other refuses. */
  readCommittedDocument: () => ReadonlyDocument | null;
};

/** User events whose capture phase mounts a deferred EditorView synchronously. */
export const DEFERRED_VIEW_CAPTURE_EVENTS: readonly string[] = [
  "pointerdown",
  "mousedown",
  "touchstart",
  "keydown",
  "beforeinput",
  "paste",
  "drop",
  "dragover",
  "contextmenu",
  "focusin",
  "compositionstart",
];

type PreparedSessionInputs = {
  document: ReadonlyDocument | null;
  documentIdentity: string;
  canonicalRoom: CanonicalRoomCollaboration | null;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  extensionManager: ExtensionManager | undefined;
  externalPlugins: readonly Plugin[];
};

const samePluginList = (
  left: readonly Plugin[],
  right: readonly Plugin[],
): boolean =>
  left.length === right.length &&
  left.every((plugin, index) => plugin === right[index]);

const samePreparedSessionInputs = (
  left: PreparedSessionInputs,
  right: PreparedSessionInputs,
): boolean =>
  left.document === right.document &&
  left.documentIdentity === right.documentIdentity &&
  left.canonicalRoom === right.canonicalRoom &&
  left.styles === right.styles &&
  left.extensionManager === right.extensionManager &&
  samePluginList(left.externalPlugins, right.externalPlugins);

/** What mounts a deferred view when no input or call needs it first. */
type DeferredMountTrigger =
  | { type: "unset" }
  /** No page is painted yet; bounds the wait for one. */
  | { type: "prePaintFallback"; timer: ReturnType<typeof setTimeout> }
  /** Layout painted, or failed: the mount is scheduled. */
  | { type: "scheduled"; cancel: () => void };

type ShownDocument = {
  documentIdentity: string;
  canonicalRoom: CanonicalRoomCollaboration | null;
  /**
   * `running`: the view is taking the document on, and a sync from the host's
   * callbacks leaves it to that. `interrupted`: the host or a plugin threw
   * before the view had all its plugin views and its room, which the next sync
   * completes.
   */
  adoption: "running" | "settled" | "interrupted";
};

/** The views `mountEditorView` opened that still hold plugin views. */
const holdsPluginViews = new WeakSet<EditorView>();

/** Bounds the calls to a `destroy` that throws before it closes anything. */
const MAX_DESTROY_ATTEMPTS = 1000;

/**
 * Destroy `view` whole, whichever of its plugins throw as they go.
 *
 * A plugin view that throws stops `destroy`, but is off the view's list by
 * then, so the next call goes on with the rest. That list can be longer than
 * the state's plugins: a state whose update threw may have left the views of
 * the one before it. With every plugin view closed only node views can still
 * throw, and those would again: such a call is the last one.
 */
const destroyEditorView = (view: EditorView): void => {
  let failure: { error: unknown } | undefined;
  for (
    let attempt = 0;
    attempt < MAX_DESTROY_ATTEMPTS && !view.isDestroyed;
    attempt += 1
  ) {
    const heldPluginViews = holdsPluginViews.has(view);
    try {
      view.destroy();
    } catch (error) {
      failure ??= { error };
      if (!heldPluginViews) break;
    }
  }
  view.dom.remove();
  if (failure !== undefined) throw failure.error;
};

/** Mount a view in `host`. One whose plugin throws as it opens leaves nothing there. */
const mountEditorView = (
  host: HTMLElement,
  props: DirectEditorProps,
): EditorView => {
  let dom: HTMLElement | undefined;
  let opened: EditorView | undefined;
  // The view's own plugins open first and close last: this one hands over the
  // view that a throwing constructor never returns, and is the last to go.
  const capture = new PMPlugin({
    view: (opening) => {
      opened = opening;
      holdsPluginViews.add(opening);
      return { destroy: () => holdsPluginViews.delete(opening) };
    },
  });
  try {
    return new EditorView(
      (element) => {
        dom = element;
        host.append(element);
      },
      { ...props, plugins: [capture] },
    );
  } catch (error) {
    runEveryStep([
      () => {
        throw error;
      },
      () => {
        if (opened !== undefined) destroyEditorView(opened);
      },
      () => dom?.remove(),
    ]);
    throw error;
  }
};

export const createHiddenEditorManager = (
  hostDeps: HiddenEditorManagerDeps,
): HiddenEditorManager => {
  /** The session's place in the canonical room the host named, if any. */
  let room: CanonicalRoomEditor | undefined;
  // A session in a room takes local edits only once the room granted its id
  // lease, and none once it stopped following the room. Its peers' edits
  // publish regardless (`publishRemote`).
  const deps: HiddenEditorManagerDeps = {
    ...hostDeps,
    getExternalPlugins: () =>
      withOnePluginPerFamily(hostDeps.getExternalPlugins()),
    getReadOnly: () =>
      hostDeps.getReadOnly() ||
      (editorSession.type === "canonical" &&
        editorSession.session.isProtected) ||
      (hostDeps.getCanonicalRoom?.() !== undefined &&
        !(room?.editable ?? false)),
    onSelectionChange: (state) => {
      hostDeps.onSelectionChange(state);
      room?.selectionChanged();
    },
    onTransaction: (update) => {
      hostDeps.onTransaction(update);
      if (update.docChanged) room?.documentChanged();
    },
  };
  let view: EditorView | null = null;
  const viewPhase = createHiddenEditorViewPhase();
  /** The font context the view's font runs resolve with; see `refreshFonts`. */
  let editingFonts: EditingFontContext = {};
  // Adjacent runs often share font slots across paragraph boundaries. Keep
  // only the resolved stack, never a DOM node a composition might mutate.
  let lastFont: { mark: Mark; family: string | null } | undefined;
  const editingMarkViews = (
    document: ReadonlyDocument | null,
  ): Record<string, MarkViewConstructor> => {
    lastFont = undefined;
    editingFonts = editingFontContextOf(
      document,
      deps.getEmbeddedFontFamilyMap(),
    );
    return {
      fontFamily: (mark, editorView) => {
        const dom = editorView.dom.ownerDocument.createElement("span");
        if (!lastFont || !lastFont.mark.eq(mark)) {
          lastFont = { mark, family: editingFontFamily(mark, editingFonts) };
        }
        if (lastFont.family !== null) dom.style.fontFamily = lastFont.family;
        return { dom };
      },
    };
  };
  let releaseViewOwners: (() => void) | undefined;
  let editorSession: ActiveEditorSession = { type: "unopened" };
  let canonicalSessionEpoch = 0;
  let modeOverride: CanonicalSessionMode | null = null;
  const canonicalMode = (): CanonicalSessionMode =>
    modeOverride ??
    (deps.getEditingMode?.() === "suggesting"
      ? { type: "suggesting", author: deps.getSuggestionAuthor?.() ?? "User" }
      : { type: "editing" });
  const syncCanonicalMode = (): void => {
    if (editorSession.type !== "canonical") return;
    editorSession.session.setMode(canonicalMode());
  };
  const refuse = (reason: string, ground: CanonicalRefusalGround): void => {
    const message = reason;
    if (deps.onSessionRefusal) deps.onSessionRefusal(message, ground);
    else throw new CanonicalSessionRefusalError({ ground, message });
  };
  /** Refuse an edit made outside the session's operations, and tell its owner. */
  const refuseEdit = (
    transaction: Transaction,
    edit: DocumentEditKind,
    ground: CanonicalRefusalGround,
  ): void =>
    refuseGatedEdit({
      transaction,
      edit,
      ground,
      report: deps.onSessionRefusal,
    });
  // The committed version the host last saved, or the one the session opened at.
  let canonicalSaved:
    { session: CanonicalSession; version: number } | undefined;
  let offHistoryDrop = (): void => {};
  // The inline suggestion follows every committed edit of the session.
  const autocomplete = createAutocompleteSuggestion();
  let offAutocompleteEdits = (): void => {};
  const dropAutocomplete = (): void => {
    offAutocompleteEdits();
    offAutocompleteEdits = () => {};
    // Tells the host's subscribers.
    autocomplete.clear();
  };
  const leaveRoom = (): void => {
    const leaving = room;
    room = undefined;
    leaving?.leave();
  };
  const openRoomForView = (
    mountedView: EditorView,
    session: CanonicalSession,
    collaboration: CanonicalRoomCollaboration | undefined,
  ): void => {
    leaveRoom();
    if (collaboration === undefined || session.isProtected) return;
    const opened = openCanonicalRoomEditor({
      collaboration,
      session,
      getState: () => (view === mountedView ? mountedView.state : null),
      publish: (commit) => publishRemote(session, commit),
      takesLocalEdits: () => !deps.getReadOnly(),
      onEditableChange: () => syncEditable(),
      onRemoteSelections: (selections) =>
        deps.onRemoteSelectionsChange(selections),
    });
    // Connecting runs host code, which can close the view or load a document.
    if (
      view !== mountedView ||
      editorSession.type !== "canonical" ||
      editorSession.session !== session
    ) {
      opened.leave();
      return;
    }
    room = opened;
  };
  const seedSession = (
    document: ReadonlyDocument | null,
    options?: { preserveModeOverride?: boolean },
  ): boolean => {
    dropAutocomplete();
    leaveRoom();
    const documentIdentity = deps.getDocumentIdentity();
    if (
      editorSession.type === "refused" &&
      editorSession.documentIdentity === documentIdentity
    ) {
      return false;
    }
    if (!document) {
      const reason = "Canonical sessions require a loaded Document.";
      editorSession = { type: "refused", reason, documentIdentity };
      refuse(reason, { condition: CANONICAL_CONDITION.notReady });
      return false;
    }
    // A document the editor opened for itself goes to its first session
    // without a copy; any other, and a second session, take a copy.
    const result = takeOwnedDocument(document)
      ? createCanonicalSessionTaking(document, deps.getStyles())
      : createCanonicalSession(document, deps.getStyles());
    if (result.isErr()) {
      editorSession = {
        type: "refused",
        reason: result.error.message,
        documentIdentity,
      };
      refuse(result.error.message, result.error.ground);
      return false;
    }
    editorSession = { type: "canonical", session: result.value };
    canonicalSaved = { session: result.value, version: result.value.version };
    offHistoryDrop();
    offHistoryDrop = result.value.onHistoryDrop((drop) =>
      deps.onCanonicalHistoryDrop?.(drop),
    );
    offAutocompleteEdits = result.value.onCommitted((batch) =>
      autocomplete.noteEdit(classifyAutocompleteEdit(batch)),
    );
    canonicalSessionEpoch += 1;
    if (!options?.preserveModeOverride) {
      modeOverride = null;
    }
    syncCanonicalMode();
    return true;
  };
  const canonicalState = (session: CanonicalSession) => {
    const document = readModel(session.document);
    return PMEditorState.create({
      doc: session.projection.doc,
      plugins: [
        createDocumentNumberingPlugin(document.package.numbering),
        createNativeSelectionRefreshPlugin(),
        createNativeNavigationPlugin(),
        createHiddenEditorLayoutWindowPlugin(),
        createDocumentStyleContextPlugin(
          deps.getStyles() ?? document.package.styles,
        ),
        new PMPlugin({
          props: { clipboardTextParser: parseCanonicalClipboardText },
        }),
        ...[
          ...(deps.getExtensionManager()?.getPlugins() ?? []),
          ...deps.getExternalPlugins(),
        ].flatMap(({ props }) => clipboardTransformPlugin(props)),
        // Other host plugins remain observers and cannot append edits.
        ...deps.getExternalPlugins().flatMap((plugin) => {
          if (isViewStatePlugin(plugin)) return [plugin];
          const { view: observe } = plugin.spec;
          return observe === undefined ? [] : [new PMPlugin({ view: observe })];
        }),
      ],
    });
  };
  /** Publish an edit, then bring the host's derived fields in line with it. */
  const publishCommit = (
    commit: CanonicalCommit,
    reportRefusal: typeof refuse = refuse,
  ): boolean => {
    if (!publishCanonical(commit, reportRefusal)) return false;
    // An undo or redo restores fields as they stood with that document.
    if (commit.history === "opened" || commit.history === "joined")
      deriveFields();
    return true;
  };
  const publishCanonical = (
    commit: CanonicalCommit,
    reportRefusal: typeof refuse,
  ): boolean => {
    if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
      return false;
    const session = editorSession.session;
    const result = publishCanonicalProjection({
      state: view.state,
      commit,
      session,
    });
    if (result.isErr()) {
      reportRefusal(result.error.message, result.error.ground);
      return false;
    }
    const staged = result.value;
    view.updateState(staged.state);
    deps.onTransaction({
      transactions: staged.transactions,
      newState: staged.state,
      docChanged: true,
    });
    deps.onSelectionChange(staged.state);
    deps.onCanonicalHistory?.(commit.history);
    return true;
  };
  /** An edit published during a pass asks for another once that pass returns. */
  let derivation: "idle" | "running" | "requested" = "idle";
  // Read after a pass, which can set it through a nested publication.
  const derivationRequested = (): boolean => derivation === "requested";
  const deriveFields = (): void => {
    if (derivation !== "idle") {
      derivation = "requested";
      return;
    }
    // A throwing provider must not leave later edits waiting on this pass.
    try {
      do {
        derivation = "running";
        deriveFieldsOnce();
      } while (derivationRequested());
    } finally {
      derivation = "idle";
    }
  };
  const deriveFieldsOnce = (): void => {
    const derived = deps.getDerivedFields?.();
    if (derived === undefined || !view || editorSession.type !== "canonical")
      return;
    const { session } = editorSession;
    const prepared = session.prepareDerivedUpdate(
      view.state,
      derivedFieldOps(readModel(session.document), derived),
    );
    if (prepared.isErr()) {
      if (prepared.error.reason !== "noChange")
        refuse(prepared.error.message, prepared.error.ground);
      return;
    }
    publishCanonical(prepared.value, refuse);
  };
  /** Insert a field in place of the selection. */
  const insertField: HiddenEditorApi["insertField"] = (field, target) => {
    if (
      !view ||
      viewPhase.isHeld() ||
      deps.getReadOnly() ||
      editorSession.type !== "canonical"
    )
      return false;
    if (target && (target.view === view || target.view.isDestroyed))
      return false;
    const { state } = target?.view ?? view;
    const { session } = editorSession;
    if (state.selection instanceof CellSelection) {
      refuse("A field goes in at a text selection, not over cells.", {
        condition: CANONICAL_CONDITION.invalidRequest,
      });
      return false;
    }
    const projection = session.projectStory(target?.story ?? OP_STORIES.MAIN);
    if (projection.isErr()) {
      refuse(projection.error.message, projection.error.ground);
      return false;
    }
    if (target && !state.doc.eq(projection.value.doc)) return false;
    const range = canonicalSelectionRange(state);
    const from = projection.value.addressAt(range.from);
    if (from.isErr()) {
      refuse(from.error.message, from.error.ground);
      return false;
    }
    const to = projection.value.addressAt(range.to);
    if (to.isErr()) {
      refuse(to.error.message, to.error.ground);
      return false;
    }
    syncCanonicalMode();
    const prepared = session.prepareIntents(state, {
      intents: [
        {
          type: "replaceFragment",
          from: from.value,
          to: to.value,
          paragraphs: [fieldInsertionParagraph(field)],
          openStart: 1,
          openEnd: 1,
        },
      ],
      semantic: "paste",
    });
    if (prepared.isErr()) {
      refuse(prepared.error.message, prepared.error.ground);
      return false;
    }
    return target
      ? publishStoryCommit(target.view, prepared.value)
      : publishCommit(prepared.value);
  };
  /** Load the field evaluator only for an explicit update. */
  const updateFields = async (): Promise<boolean> => {
    if (!view || viewPhase.isHeld() || editorSession.type !== "canonical") {
      return false;
    }
    if (deps.getReadOnly()) {
      deps.onReadOnlyEditAttempt();
      return false;
    }
    const opened = editorSession;
    const { session } = opened;
    const version = session.version;
    const active = view;
    const loaded = await Result.tryPromise(
      () => import("../canonical/updateFields"),
    );
    if (active.isDestroyed || view !== active || editorSession !== opened)
      return false;
    if (loaded.isErr()) {
      refuse("The field evaluator could not be loaded.", {
        condition: CANONICAL_CONDITION.notReady,
      });
      return false;
    }
    if (session.version !== version) {
      refuse("The document changed while loading the field evaluator.", {
        condition: CANONICAL_CONDITION.stale,
      });
      return false;
    }
    if (deps.getReadOnly()) {
      deps.onReadOnlyEditAttempt();
      return false;
    }
    const { isFieldUpdateBlocked, updateFieldOps } = loaded.value;
    const document = readModel(session.document);
    if (isFieldUpdateBlocked(document)) {
      refuse("Document protection prevents updating fields.", {
        condition: CANONICAL_CONDITION.invalidRequest,
      });
      return false;
    }
    const mode = canonicalMode();
    const ops = updateFieldOps({
      document,
      lease: session.idLease,
      laidOutFlow: deps.getLaidOutFlow?.() ?? null,
      getParagraphPmStart: (paraId) =>
        session.projection.paragraph(paraId)?.start,
      fieldsByParagraph: fieldsByParagraph(view.state.doc),
      clock: deps.getFieldClock?.() ?? environmentFieldClock(),
      editingMode: mode.type,
      author:
        mode.type === "suggesting"
          ? mode.author
          : (deps.getSuggestionAuthor?.() ?? "User"),
    });
    if (ops === undefined) {
      refuse("Not enough revision IDs for the field update.", {
        condition: CANONICAL_CONDITION.idSpace,
      });
      return false;
    }
    if (ops.length === 0) return false;
    syncCanonicalMode();
    const selection = session.projection.selectionAt(view.state);
    if (selection.isErr()) {
      refuse(selection.error.message, selection.error.ground);
      return false;
    }
    const prepared = session.prepareOps(view.state, ops, selection.value);
    if (prepared.isErr()) {
      if (prepared.error.reason !== "noChange") {
        refuse(prepared.error.message, prepared.error.ground);
      }
      return false;
    }
    return publishCommit(prepared.value);
  };
  /**
   * Show a peer's edit the room sequenced: the same publication as a local
   * commit, whether or not the editor takes local edits.
   */
  const publishRemote = (
    session: CanonicalSession,
    commit: CanonicalCommit,
  ): Result<void, CanonicalSessionError> => {
    if (
      !view ||
      viewPhase.isHeld() ||
      editorSession.type !== "canonical" ||
      editorSession.session !== session
    )
      return Result.err(
        new CanonicalSessionError({
          ground: { condition: CANONICAL_CONDITION.notReady },
          message: "The editor showing the room is closed.",
          reason: "refused",
        }),
      );
    const published = publishCanonicalProjection({
      state: view.state,
      commit,
      session,
    });
    if (published.isErr()) return Result.err(published.error);
    const staged = published.value;
    view.updateState(staged.state);
    deps.onTransaction({
      transactions: staged.transactions,
      newState: staged.state,
      docChanged: true,
    });
    deps.onSelectionChange(staged.state);
    deps.onCanonicalHistory?.(commit.history);
    return Result.ok(undefined);
  };

  const autocompletePositionAt = (position: TextPosition): number | null => {
    if (!view || viewPhase.isHeld() || editorSession.type !== "canonical")
      return null;
    return editorSession.session.projection.positionAt(position).unwrapOr(null);
  };
  /** Where the suggestion's anchor shows in the body's editor document. */
  const autocompleteEditorAnchor = (): number | null => {
    const current = autocomplete.get();
    return current.status === "idle"
      ? null
      : autocompletePositionAt(current.anchor);
  };
  /** The caret as a body text position. */
  const caretTextPosition = (): TextPosition | null => {
    if (!view || editorSession.type !== "canonical") return null;
    const { head } = view.state.selection;
    return editorSession.session.projection.addressAt(head).unwrapOr(null);
  };
  /**
   * Insert the suggestion, or its next word, at its anchor as the person's
   * own typing would: one undo step of its own, tracked when suggesting. The
   * committed insertion consumes the text it inserted from the suggestion.
   */
  const acceptAutocomplete = (scope: "all" | "word"): boolean => {
    const current = autocomplete.get();
    if (current.status === "idle" || current.text.length === 0) return false;
    if (
      !view ||
      deps.getReadOnly() ||
      viewPhase.isHeld() ||
      editorSession.type !== "canonical"
    )
      return false;
    const at = autocompleteEditorAnchor();
    if (at === null) return false;
    const text =
      scope === "word" ? nextAutocompleteWord(current.text) : current.text;
    syncCanonicalMode();
    const session = editorSession.session;
    session.breakUndoGroup();
    const prepared = session.prepareReplace(view.state, {
      from: at,
      to: at,
      text,
      semantic: "typing",
    });
    if (prepared.isErr()) {
      if (prepared.error.reason !== "noChange")
        refuse(prepared.error.message, prepared.error.ground);
      return false;
    }
    const published = publishCommit(prepared.value);
    session.breakUndoGroup();
    return published;
  };
  let autocompleteRequests = 0;
  const autocompleteApi: HiddenEditorAutocomplete = {
    start: (options) => {
      const anchor = options?.at ?? caretTextPosition();
      if (anchor === null || !view || editorSession.type !== "canonical")
        return null;
      const position = autocompletePositionAt(anchor);
      if (position === null) return null;
      const resolved = editorSession.session.projection
        .addressAt(position)
        .unwrapOr(null);
      if (resolved === null) return null;
      autocompleteRequests += 1;
      const requestId =
        options?.requestId ?? `autocomplete-${String(autocompleteRequests)}`;
      autocomplete.start(resolved, requestId);
      return requestId;
    },
    append: (requestId, delta) => autocomplete.append(requestId, delta),
    finish: (requestId) => autocomplete.finish(requestId),
    clear: () => autocomplete.clear(),
    accept: (scope = "all") => acceptAutocomplete(scope),
    get: () => autocomplete.get(),
    canTrigger: () =>
      view !== null &&
      caretTextPosition() !== null &&
      canTriggerAutocomplete(view.state).ok,
    editorAnchor: autocompleteEditorAnchor,
    subscribe: (listener) => autocomplete.subscribe(listener),
  };
  /** Tab accepts, Mod-ArrowRight accepts a word, Escape dismisses. */
  const handleAutocompleteKeyDown = (event: KeyboardEvent): boolean => {
    if (autocomplete.get().status === "idle") return false;
    const mod = event.metaKey || event.ctrlKey;
    let handled = false;
    if (event.key === "Tab" && !event.shiftKey && !mod && !event.altKey)
      handled = acceptAutocomplete("all");
    else if (event.key === "ArrowRight" && mod && !event.shiftKey)
      handled = acceptAutocomplete("word");
    else if (event.key === "Escape" && !mod && !event.shiftKey) {
      autocomplete.clear();
      handled = true;
    }
    if (handled) event.preventDefault();
    return handled;
  };
  const editorOwnsHistoryShortcuts = (): boolean =>
    (deps.getHistoryShortcuts?.() ?? "editor") === "editor";
  /** Publish a commit in the target's story, reporting a refusal to `report`. */
  const publishIn = (
    { view: target, story }: EditTarget,
    commit: CanonicalCommit,
    report: typeof refuse,
  ): boolean =>
    story === OP_STORIES.MAIN
      ? publishCommit(commit, report)
      : publishStoryCommit(target, commit, report);
  /** Report a command's refusal and decide it refused, with the same ground. */
  const refuseCommand = (
    message: string,
    reason: CanonicalRefusalGround,
  ): EditorCommandDecision => {
    refuse(message, reason);
    return { type: "refused", reason };
  };
  /**
   * Publish a prepared commit in the target's story, refused with the ground
   * its publication reported.
   */
  const decideCommit = (
    target: EditTarget,
    commit: CanonicalCommit,
  ): EditorCommandDecision => {
    let refusal: CanonicalRefusalGround | undefined;
    const report = (message: string, ground: CanonicalRefusalGround) => {
      refusal = ground;
      refuse(message, ground);
    };
    const published = publishIn(target, commit, report);
    return refusal === undefined
      ? { type: "ran", result: published }
      : { type: "refused", reason: refusal };
  };
  const decideHistory = (
    target: EditTarget,
    direction: "undo" | "redo",
  ): EditorCommandDecision => {
    if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
      return { type: "ran", result: false };
    const session = editorSession.session;
    if (direction === "undo" ? !session.canUndo : !session.canRedo)
      return { type: "ran", result: false };
    // A story's history reads the session's mode, as its edits do.
    if (target.story !== OP_STORIES.MAIN) syncCanonicalMode();
    const prepared =
      direction === "undo"
        ? session.prepareUndo(target.view.state, target.story)
        : session.prepareRedo(target.view.state, target.story);
    if (prepared.isErr()) {
      if (prepared.error.reason === "noChange")
        return { type: "ran", result: false };
      return refuseCommand(prepared.error.message, prepared.error.ground);
    }
    return decideCommit(target, prepared.value);
  };
  const decidedTrue = (decision: EditorCommandDecision): boolean =>
    decision.type === "ran" && decision.result;
  const history = (direction: "undo" | "redo"): boolean =>
    view !== null &&
    decidedTrue(decideHistory({ view, story: OP_STORIES.MAIN }, direction));
  /** Whether the target still shows its story after a publication callback ran. */
  const stillShown = ({ view: target, story }: EditTarget): boolean =>
    story === OP_STORIES.MAIN ? view === target : !target.isDestroyed;
  /**
   * The session's decision on a command run in the body or a story's view:
   * its intents become the session's commit in that story.
   */
  const decideCommand = (
    target: EditTarget,
    command: Command,
  ): EditorCommandDecision | undefined => {
    if (!view || editorSession.type !== "canonical") return undefined;
    const { view: executing, story } = target;
    if (deps.getReadOnly()) {
      // Moving the selection is no edit, and tells the user nothing.
      const intents = getCanonicalCommandIntents(command, executing.state);
      if (!intents?.every((intent) => intent.type === "selection"))
        deps.onReadOnlyEditAttempt();
      return {
        type: "refused",
        reason: { condition: CANONICAL_CONDITION.notEditable },
      };
    }
    const ran = (result: boolean): EditorCommandDecision => ({
      type: "ran",
      result,
    });
    const runAsIs = (): EditorCommandDecision =>
      ran(
        command(
          executing.state,
          (transaction) => executing.dispatch(transaction),
          executing,
        ),
      );
    if (command === pasteWithoutFormatting) return runAsIs();
    // The registry's undo and redo step the session's journal, as the keys do.
    const direction = getCanonicalHistoryDirection(command);
    if (direction !== undefined) return decideHistory(target, direction);
    if (editorSession.session.isComposing)
      return refuseCommand("Composition must finish before formatting.", {
        condition: CANONICAL_CONDITION.composing,
      });
    const intents = getCanonicalCommandIntents(command, executing.state);
    // A command with no descriptor is a host command: it runs against the
    // projection, so a selection change applies and a document change meets
    // the dispatch boundary, which refuses it.
    if (intents === undefined) return undefined;
    // A selection change touches no content: the command runs as it is.
    if (
      intents.length > 0 &&
      intents.every((intent) => intent.type === "selection")
    )
      return runAsIs();
    syncCanonicalMode();
    editorSession.session.breakUndoGroup();
    const caretFormats =
      intents.length > 0 &&
      intents.every(
        (intent) => intent.type === "formatRun" && intent.from === intent.to,
      );
    // A run format picked at a caret strictly inside a word formats the
    // whole word as one change, from the formatting at the caret; the caret
    // stays. A highlight is a pen for the text typed next, and an armed
    // format waiting at the caret keeps arming.
    const word =
      caretFormats && executing.state.storedMarks === null
        ? caretWordAt(executing.state)
        : null;
    const formatsWord =
      word !== null &&
      intents.every(
        (intent) =>
          intent.type === "formatRun" && !("highlight" in intent.patch),
      );
    if (caretFormats && !formatsWord)
      return ran(
        command(
          executing.state,
          (transaction) => {
            if (!executing.isDestroyed)
              executing.dispatch(
                executing.state.tr.setStoredMarks(transaction.storedMarks),
              );
          },
          executing,
        ),
      );
    // A format from a collapsed caret, such as one that reaches the word
    // around it, leaves the caret where it was.
    const caret = executing.state.selection.empty
      ? executing.state.selection.from
      : undefined;
    const prepared = prepareCanonicalCommands(
      editorSession.session,
      executing.state,
      formatsWord && word !== null
        ? intents.map((intent) => ({ ...intent, ...word }))
        : intents,
      story,
    );
    if (prepared.isErr()) {
      if (prepared.error.reason === "noChange")
        return { type: "ran", result: false };
      return refuseCommand(prepared.error.message, prepared.error.ground);
    }
    const decided = decideCommit(target, prepared.value);
    // A publication callback may have torn the view down or replaced it.
    if (
      !decidedTrue(decided) ||
      caret === undefined ||
      !stillShown(target) ||
      !intents.every((intent) => intent.type === "formatRun")
    )
      return decided;
    const after = executing.state.selection;
    if (!(after.empty && after.from === caret))
      executing.dispatch(
        executing.state.tr.setSelection(
          TextSelection.create(executing.state.doc, caret),
        ),
      );
    return decided;
  };
  const executeCanonicalCommand = (
    command: Command,
  ): EditorCommandDecision | undefined =>
    view ? decideCommand({ view, story: OP_STORIES.MAIN }, command) : undefined;
  /** The session's decision on a slice pasted into the body or a story's view. */
  const decidePaste = (
    target: EditTarget,
    slice: Slice,
    edit: PasteEdit,
  ): DocumentEditOutcome | undefined => {
    if (!view || editorSession.type !== "canonical") return undefined;
    if (deps.getReadOnly()) {
      deps.onReadOnlyEditAttempt();
      return {
        type: "refused",
        edit,
        reason: { condition: CANONICAL_CONDITION.notEditable },
      };
    }
    syncCanonicalMode();
    const prepared = prepareCanonicalPaste({
      session: editorSession.session,
      state: target.view.state,
      slice,
      plain: PASTE_READS_PLAIN[edit],
      story: target.story,
    });
    if (prepared.isErr() && prepared.error.reason === "noChange")
      return { type: "unchanged" };
    // The session reports its own refusal; the paste learns its reason.
    let refusal: CanonicalRefusalGround | undefined;
    const report = (message: string, ground: CanonicalRefusalGround) => {
      refusal = ground;
      refuse(message, ground);
    };
    if (prepared.isErr()) {
      report(prepared.error.message, prepared.error.ground);
    } else if (
      publishPaste(prepared, (commit) => publishIn(target, commit, report))
    ) {
      return { type: "applied" };
    }
    if (refusal === undefined) {
      refusal = { condition: CANONICAL_CONDITION.notReady };
      refuse(documentEditRefusalMessage(edit), refusal);
    }
    return { type: "refused", edit, reason: refusal };
  };
  let clipboardDrag:
    | { type: "idle" }
    | {
        type: "dragging";
        session: CanonicalSession;
        version: number;
        selection: PMSelection;
      } = {
    type: "idle",
  };
  /**
   * What the editor last wrote to the clipboard, with the document it came
   * from: a paste whose clipboard carries that copy's token and markup reads
   * its notes and comments from that document, and any other paste does not.
   */
  type ClipboardCopy =
    | { type: "none" }
    | {
        type: "copied";
        document: Document;
        /** The copied content, with what its HTML does not carry. */
        content: CanonicalCopy;
        /** The story the copy was taken from. */
        story: OpStory;
        html: string;
        token: string;
        /** The package parts the copied markup names, once they are read. */
        parts?: ClipboardPackageParts;
        /** The read of those parts while it runs; a paste waits for it. */
        reading?: Promise<void>;
      };
  let clipboardCopy: ClipboardCopy = { type: "none" };
  /** What a copy wrote to the clipboard, and the content it wrote. */
  type WrittenCopy = { content: CanonicalCopy; html: string; token: string };
  /**
   * Keep what the editor wrote with the document it came from, and read the
   * package parts the copied markup names, so a paste into another package
   * can copy them.
   */
  const rememberCopy = (
    document: Document,
    { content, html, token }: WrittenCopy,
    story: OpStory = OP_STORIES.MAIN,
  ) => {
    // The text boxes the copy takes along name parts as its content does.
    const held = new Slice(canonicalCopyContent(content), 0, 0);
    const copy: Extract<ClipboardCopy, { type: "copied" }> = {
      type: "copied",
      document,
      content,
      story,
      html,
      token,
    };
    clipboardCopy = copy;
    const markup = sliceKeptMarkup(held);
    const annotationMarkup = sliceAnnotationMarkup(held, document);
    if (markup.length === 0 && annotationMarkup.size === 0) return;
    copy.reading = readClipboardPackageParts({
      document,
      markup,
      annotationMarkup,
      story,
    })
      .then(
        (parts) => {
          if (parts !== undefined) copy.parts = parts;
          return undefined;
        },
        // An unreadable package leaves the copy without parts to copy.
        () => undefined,
      )
      .then(() => {
        delete copy.reading;
        return undefined;
      });
  };
  /**
   * Write the selection to the clipboard once, under a token minted for this
   * copy alone, and return what was written.
   */
  const writeClipboard = (
    pmView: EditorView,
    data: DataTransfer,
    source: Document,
  ): WrittenCopy => {
    const content = canonicalCopy(pmView.state);
    const serialized = pmView.serializeForClipboard(
      withStatedDrawingPaint(content.slice, source),
    );
    const html = serialized.dom.innerHTML;
    const token = crypto.randomUUID();
    data.setData("text/html", html);
    data.setData("text/plain", serialized.text);
    data.setData(INTERNAL_CLIPBOARD_TYPE, token);
    return { content, html, token };
  };
  /**
   * Cut the selection of the editor showing `story`: the clipboard takes it
   * first, and the story loses it only once the clipboard holds it.
   */
  const cutCanonical = (
    pmView: EditorView,
    event: ClipboardEvent,
    story: OpStory,
  ): boolean => {
    event.preventDefault();
    if (deps.getReadOnly()) {
      deps.onReadOnlyEditAttempt();
      return true;
    }
    // The host hears of a cut the editor takes, as on the legacy engine.
    deps.onCut?.();
    if (editorSession.type !== "canonical" || pmView.state.selection.empty)
      return true;
    if (event.clipboardData === null) {
      refuse("The clipboard cannot receive the cut content.", {
        condition: CANONICAL_CONDITION.invalidRequest,
      });
      return true;
    }
    syncCanonicalMode();
    // Read before the cut deletes it; kept only once the clipboard holds it.
    const source = readModel(editorSession.session.document);
    const session = editorSession.session;
    const { from, to } = pmView.state.selection;
    const prepared = session.prepareReplace(pmView.state, {
      from,
      to,
      text: "",
      semantic: "replacement",
      story,
    });
    if (prepared.isErr()) {
      refuse(prepared.error.message, prepared.error.ground);
      return true;
    }
    const data = event.clipboardData;
    const copied = Result.try({
      try: () => writeClipboard(pmView, data, source),
      catch: () =>
        new CanonicalSessionRefusalError({
          ground: { condition: CANONICAL_CONDITION.invalidRequest },
          message: "The clipboard could not receive the cut content.",
        }),
    });
    if (copied.isErr()) {
      refuse(copied.error.message, copied.error.ground);
      return true;
    }
    rememberCopy(source, copied.value, story);
    if (story === OP_STORIES.MAIN) publishCommit(prepared.value);
    else publishStoryCommit(pmView, prepared.value);
    return true;
  };
  /** The editor's own copy, when the pasted clipboard is it. */
  const copiedSource = (event: ClipboardEvent) => {
    const data = event.clipboardData;
    if (clipboardCopy.type !== "copied" || data === null) return undefined;
    // The token binds the paste to the one item this editor wrote; the
    // markup check refuses an item rewritten around that token.
    return data.getData(INTERNAL_CLIPBOARD_TYPE) === clipboardCopy.token &&
      data.getData("text/html").includes(clipboardCopy.html)
      ? clipboardCopy
      : undefined;
  };
  /** What a prepared paste left out, whether or not it changes anything. */
  const pasteWarningsOf = (
    prepared: Result<CanonicalPasteCommit, CanonicalPasteError>,
  ): readonly CanonicalPasteWarning[] =>
    prepared.isOk() ? prepared.value.warnings : (prepared.error.warnings ?? []);
  /**
   * Publish a prepared paste through `publishPrepared`, and tell the host
   * what it left out: a paste that left out every piece it held changes
   * nothing, and still reports each one.
   */
  const publishPaste = (
    prepared: Result<CanonicalPasteCommit, CanonicalPasteError>,
    publishPrepared: (commit: CanonicalPasteCommit) => boolean,
  ): boolean => {
    if (prepared.isErr() && prepared.error.reason !== "noChange") {
      refuse(prepared.error.message, prepared.error.ground);
      return false;
    }
    const published = prepared.isOk() && publishPrepared(prepared.value);
    const warnings = pasteWarningsOf(prepared);
    if ((published || prepared.isErr()) && warnings.length > 0)
      deps.onCanonicalPasteWarnings?.(warnings);
    return published;
  };
  /**
   * Paste a clipboard slice into the editor showing `story`, as one
   * journalled change. A paste of the editor's own copy that needs the
   * package parts its markup names while they are still being read waits for
   * them, and pastes once they are in, while the document and the editor
   * still show what they showed.
   */
  const pasteClipboard = (
    pmView: EditorView,
    event: ClipboardEvent,
    slice: Slice,
    story: OpStory,
  ): boolean => {
    if (editorSession.type !== "canonical") return false;
    const session = editorSession.session;
    const copy = copiedSource(event);
    const prepare = () => {
      syncCanonicalMode();
      return prepareCanonicalPaste({
        session,
        state: pmView.state,
        slice,
        story,
        ...(copy === undefined
          ? {}
          : {
              sourceDocument: copy.document,
              sourceCopy: copy.content,
              sourceStory: copy.story,
              ...(copy.parts === undefined ? {} : { sourceParts: copy.parts }),
            }),
      });
    };
    const publish = (prepared: ReturnType<typeof prepare>): boolean =>
      publishPaste(prepared, (commit) =>
        story === OP_STORIES.MAIN
          ? publishCommit(commit)
          : publishStoryCommit(pmView, commit),
      );
    const prepared = prepare();
    const reading = copy?.reading;
    // A paste that keeps all its markup without the parts pastes now.
    if (
      reading === undefined ||
      (prepared.isErr() && prepared.error.reason !== "noChange") ||
      pasteWarningsOf(prepared).length === 0
    ) {
      publish(prepared);
      return true;
    }
    const version = session.version;
    const state = pmView.state;
    void reading.then(() => {
      if (
        pmView.isDestroyed ||
        editorSession.type !== "canonical" ||
        editorSession.session !== session ||
        session.version !== version ||
        pmView.state !== state
      )
        refuse(
          "The document changed while the copied content was being read.",
          { condition: CANONICAL_CONDITION.stale },
        );
      else if (deps.getReadOnly()) deps.onReadOnlyEditAttempt();
      else publish(prepare());
      return undefined;
    });
    return true;
  };
  /**
   * Each file goes in, in order, as the session's picture paste, into the
   * document it was pasted in.
   */
  const pastePictures = async (
    pmView: EditorView,
    files: readonly File[],
  ): Promise<void> => {
    // Every session change assigns a new session record, so the record the
    // paste started in tells whether its document is still open.
    const pastedIn = editorSession;
    if (pastedIn.type !== "canonical") return;
    for (const file of files) {
      // oxlint-disable-next-line no-await-in-loop -- each picture follows the one before it
      const read = await readPictureFile(file);
      if (pmView.isDestroyed || editorSession !== pastedIn) {
        refuse(
          "The document changed while the pasted picture was being read.",
          { condition: CANONICAL_CONDITION.stale },
        );
        return;
      }
      if (read.isErr()) refuse(read.error.message, read.error.ground);
      else if (insertPicture(pmView, read.value).type === "refused") return;
    }
  };
  let lastInputRule:
    { session: CanonicalSession; version: number; caret: number } | undefined;
  const canonicalStructuralInput = {
    command: (name) => {
      if (!view) return;
      let command = deps.getExtensionManager()?.getCommand(name)?.();
      if (command === undefined) {
        const markName = {
          toggleBold: "bold",
          toggleItalic: "italic",
          toggleUnderline: "underline",
        } as const;
        const mark = view.state.schema.marks[markName[name]];
        if (mark !== undefined) {
          command =
            name === "toggleUnderline"
              ? toggleUnderlineMark(mark)
              : toggleMarkForAllScripts(
                  mark,
                  name === "toggleBold" ? "bold" : "italic",
                );
        }
      }
      // A host schema without the mark has nothing to toggle.
      if (command === undefined) {
        refuse("The formatting command is unavailable.", {
          condition: CANONICAL_CONDITION.invalidRequest,
        });
        return;
      }
      const handled = executeCanonicalCommand(command);
      if (handled === undefined)
        command(view.state, (transaction) => view?.dispatch(transaction), view);
    },
    structure: (type) => {
      if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
        return;
      syncCanonicalMode();
      if (type === "deleteTable" || type === "addRowBelow") {
        const command = deps.getExtensionManager()?.getCommand(type)?.();
        // A host without the table extension has no table command.
        if (command === undefined)
          refuse(
            type === "deleteTable"
              ? "Deleting the table is unavailable."
              : "Adding a table row is unavailable.",
            {
              condition: CANONICAL_CONDITION.invalidRequest,
            },
          );
        else executeCanonicalCommand(command);
        return;
      }
      const session = editorSession.session;
      const state = view.state;
      // Backspace straight after an autoformat rule gives back what was typed.
      if (
        type === "joinBackward" &&
        lastInputRule?.session === session &&
        lastInputRule.version === session.version &&
        lastInputRule.caret === state.selection.head
      ) {
        lastInputRule = undefined;
        history("undo");
        return;
      }
      const prepared = prepareCanonicalStructure(
        session,
        state,
        OP_STORIES.MAIN,
        type,
      );
      if (prepared.isErr()) {
        if (prepared.error.reason !== "noChange")
          refuse(prepared.error.message, prepared.error.ground);
        return;
      }
      publishCommit(prepared.value);
    },
  } satisfies Pick<
    Parameters<typeof createCanonicalInputBoundary>[0],
    "command" | "structure"
  >;
  const canonicalInputLifecycle = {
    compositionShown: () => {
      if (editorSession.type === "canonical")
        deps.onCanonicalCompositionLayout();
    },
    breakUndoGroup: () => {
      if (editorSession.type === "canonical")
        editorSession.session.breakUndoGroup();
    },
    beginComposition: () => {
      if (deps.getReadOnly() || editorSession.type !== "canonical")
        return false;
      const begun = editorSession.session.beginComposition();
      if (begun.isErr()) {
        refuse(begun.error.message, begun.error.ground);
        return false;
      }
      return true;
    },
    endComposition: () => {
      if (editorSession.type !== "canonical") return;
      editorSession.session.endComposition();
      // A view on its way out has nothing left to lay out.
      if (viewPhase.isHeld()) return;
      deps.onCanonicalCompositionLayout();
    },
    // Peers' edits waited for the composition. They follow its text, which is
    // addressed in the document it was composed in.
    settleComposition: () => {
      // A view on its way out takes no peer's edit: refusing one would stop
      // the session following its room.
      if (editorSession.type !== "canonical" || viewPhase.isHeld()) return;
      room?.flush();
    },
  };
  const input = createCanonicalInputBoundary({
    pastePlainText: (pmView) => {
      if (deps.getReadOnly()) {
        deps.onReadOnlyEditAttempt();
        return;
      }
      pasteWithoutFormatting(
        pmView.state,
        (transaction) => pmView.dispatch(transaction),
        pmView,
      );
    },
    cut: (pmView, event) => cutCanonical(pmView, event, OP_STORIES.MAIN),
    updateFields: () => {
      void updateFields().catch((error: unknown) => {
        refuse(
          error instanceof Error ? error.message : "The field update failed.",
          { condition: CANONICAL_CONDITION.invalidRequest },
        );
      });
    },
    ...canonicalInputLifecycle,
    ...canonicalStructuralInput,
    replace: (intent) => {
      if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
        return;
      syncCanonicalMode();
      const session = editorSession.session;
      const typed = session.prepareReplace(view.state, intent);
      if (typed.isErr()) {
        if (typed.error.reason !== "noChange")
          refuse(typed.error.message, typed.error.ground);
        return;
      }
      if (
        intent.semantic === "typing" &&
        intent.text === "/" &&
        intent.from === intent.to
      )
        markTemplateSlashInput(
          view.state,
          intent.from,
          typed.value.transaction,
        );
      if (!publishCommit(typed.value) || view === null) return;
      // The rule the typed text completes is a history step of its own, so
      // undoing it gives back exactly what was typed.
      const rule = prepareCanonicalAutoformat(session, view.state, intent);
      if (rule === undefined) return;
      if (rule.isErr()) {
        if (rule.error.reason !== "noChange")
          refuse(rule.error.message, rule.error.ground);
        return;
      }
      if (publishCommit(rule.value) && view !== null)
        lastInputRule = {
          session,
          version: session.version,
          caret: view.state.selection.head,
        };
    },
    // Only the undo keys reach these; the host's own undo goes through the API.
    undo: () => editorOwnsHistoryShortcuts() && history("undo"),
    redo: () => editorOwnsHistoryShortcuts() && history("redo"),
    refuse,
  });
  const readSession = () => {
    if (editorSession.type !== "canonical") return null;
    const phase = viewPhase.read();
    return phase.type === "destroying" && phase.cause === "replaced"
      ? null
      : editorSession.session;
  };
  const readCanonicalDocument = (): ReadonlyDocument | null =>
    readSession()?.document ?? null;
  // The React adapter requests the view explicitly (first interaction) or
  // eagerly (collaboration); creation only proceeds once requested.
  let requested = false;
  // What a view last showed, null until the first one. Its identity tells
  // truly external changes from changes that originated from editing (which
  // get passed back through props).
  let lastShown: ShownDocument | null = null;
  let pendingInitialState: {
    state: EditorState;
    inputs: PreparedSessionInputs;
  } | null = null;
  let mountTrigger: DeferredMountTrigger = { type: "unset" };
  let captureAttachment: {
    target: EventTarget;
    listener: (event: Event) => void;
  } | null = null;
  const mountEvents = new WeakSet<Event>();
  // The next view stands in for one a new document retired.
  let replacesView = false;

  const readPreparedSessionInputs = (): PreparedSessionInputs => ({
    document: deps.getDocument(),
    documentIdentity: deps.getDocumentIdentity(),
    canonicalRoom: deps.getCanonicalRoom?.() ?? null,
    styles: deps.getStyles(),
    extensionManager: deps.getExtensionManager(),
    externalPlugins: [...deps.getExternalPlugins()],
  });

  const resetSession = (options?: { preserveModeOverride?: boolean }): void =>
    runEveryStep([
      dropAutocomplete,
      () => {
        offHistoryDrop();
        offHistoryDrop = () => {};
      },
      leaveRoom,
      () => {
        pendingInitialState = null;
        canonicalSaved = undefined;
        editorSession = { type: "unopened" };
        if (!options?.preserveModeOverride) modeOverride = null;
      },
      input.reset,
    ]);

  const detachCaptureListeners = (): void => {
    if (captureAttachment === null) return;
    const { target, listener } = captureAttachment;
    captureAttachment = null;
    for (const type of DEFERRED_VIEW_CAPTURE_EVENTS) {
      target.removeEventListener(type, listener, true);
    }
  };

  const cancelMountTrigger = (): void => {
    const trigger = mountTrigger;
    mountTrigger = { type: "unset" };
    switch (trigger.type) {
      case "unset":
        return;
      case "prePaintFallback": {
        const clearTimer =
          deps.afterFirstPaintOptions?.clearTimer ?? clearTimeout;
        clearTimer(trigger.timer);
        return;
      }
      case "scheduled":
        trigger.cancel();
        return;
      default:
        trigger satisfies never;
        panic("Unknown deferred mount trigger");
    }
  };

  const disarmDeferredMount = (): void => {
    cancelMountTrigger();
    detachCaptureListeners();
  };

  const ensureViewIfLoaded = (): void => {
    if (deps.getDocument() !== null) ensureView();
  };

  const attachCaptureListeners = (): void => {
    const target = deps.getInteractionContainer?.() ?? null;
    if (target === null || captureAttachment?.target === target) return;
    detachCaptureListeners();
    const listener = (event: Event): void => {
      const hadView = view !== null;
      disarmDeferredMount();
      ensureViewIfLoaded();
      if (!hadView && view !== null) {
        mountEvents.add(event);
        forwardMountPaste(view, event);
      }
    };
    for (const type of DEFERRED_VIEW_CAPTURE_EVENTS) {
      target.addEventListener(type, listener, true);
    }
    captureAttachment = { target, listener };
  };

  const mountTriggered = (): void => {
    mountTrigger = { type: "unset" };
    if (view === null && !viewPhase.isHeld()) ensureViewIfLoaded();
  };

  const armDeferredMount = (): void => {
    attachCaptureListeners();
    if (mountTrigger.type !== "unset") return;
    const setTimer =
      deps.afterFirstPaintOptions?.setTimer ?? setCanonicalInputTimer;
    const fallbackMs =
      deps.afterFirstPaintOptions?.fallbackMs ??
      DEFAULT_AFTER_FIRST_PAINT_FALLBACK_MS;
    mountTrigger = {
      type: "prePaintFallback",
      timer: setTimer(mountTriggered, fallbackMs),
    };
  };

  const notifyFirstPaint = (stage: FirstPaintStage): void => {
    if (view !== null || viewPhase.isHeld() || pendingInitialState === null)
      return;
    if (mountTrigger.type === "scheduled") return;
    cancelMountTrigger();
    attachCaptureListeners();
    mountTrigger = {
      type: "scheduled",
      cancel: scheduleAfterFirstPaint(
        mountTriggered,
        stage,
        deps.afterFirstPaintOptions,
      ),
    };
  };

  const notifyLayoutFailed = (): void => {
    if (view !== null || viewPhase.isHeld() || pendingInitialState === null)
      return;
    cancelMountTrigger();
    mountTrigger = {
      type: "scheduled",
      cancel: scheduleAfterFirstPaint(mountTriggered, "firstPaint", {
        ...deps.afterFirstPaintOptions,
        requestFrame: null,
      }),
    };
  };

  const prepareSession = (): EditorState | null => {
    if (view !== null) return view.state;
    if (viewPhase.isHeld()) return null;
    const currentInputs = readPreparedSessionInputs();
    if (!currentInputs.document) {
      disarmDeferredMount();
      if (deps.deferView?.()) requested = false;
      resetSession();
      return null;
    }
    if (
      editorSession.type === "refused" &&
      editorSession.documentIdentity === currentInputs.documentIdentity
    ) {
      disarmDeferredMount();
      if (deps.deferView?.()) requested = false;
      pendingInitialState = null;
      return null;
    }
    if (
      pendingInitialState !== null &&
      editorSession.type === "canonical" &&
      samePreparedSessionInputs(pendingInitialState.inputs, currentInputs)
    ) {
      syncCanonicalMode();
      armDeferredMount();
      return pendingInitialState.state;
    }
    const sameIdentity =
      pendingInitialState !== null &&
      pendingInitialState.inputs.document === currentInputs.document &&
      pendingInitialState.inputs.documentIdentity ===
        currentInputs.documentIdentity;
    if (!sameIdentity && deps.deferView?.()) {
      requested = false;
    }
    disarmDeferredMount();
    resetSession({ preserveModeOverride: sameIdentity });
    if (
      !seedSession(currentInputs.document, {
        preserveModeOverride: sameIdentity,
      }) ||
      editorSession.type !== "canonical"
    ) {
      if (deps.deferView?.()) requested = false;
      return null;
    }
    const state = canonicalState(editorSession.session);
    pendingInitialState = { state, inputs: currentInputs };
    armDeferredMount();
    return state;
  };

  const tryCreate = (): void => {
    if (!requested || view !== null || viewPhase.isHeld()) {
      return;
    }
    const host = deps.getHost();
    if (!host) {
      return;
    }
    const currentInputs = readPreparedSessionInputs();
    const document = currentInputs.document;
    if (
      editorSession.type === "refused" &&
      editorSession.documentIdentity === currentInputs.documentIdentity
    ) {
      disarmDeferredMount();
      if (deps.deferView?.()) requested = false;
      pendingInitialState = null;
      return;
    }

    let initialState: EditorState;
    if (
      pendingInitialState !== null &&
      editorSession.type === "canonical" &&
      samePreparedSessionInputs(pendingInitialState.inputs, currentInputs)
    ) {
      syncCanonicalMode();
      initialState = pendingInitialState.state;
      pendingInitialState = null;
    } else {
      const preserveModeOverride =
        pendingInitialState !== null &&
        pendingInitialState.inputs.document === document &&
        pendingInitialState.inputs.documentIdentity ===
          currentInputs.documentIdentity;
      disarmDeferredMount();
      resetSession({ preserveModeOverride });
      if (
        !seedSession(document, { preserveModeOverride }) ||
        editorSession.type !== "canonical"
      ) {
        if (deps.deferView?.()) requested = false;
        return;
      }
      initialState = canonicalState(editorSession.session);
    }
    disarmDeferredMount();

    const editorProps: DirectEditorProps = {
      state: initialState,
      attributes: HIDDEN_EDITOR_ATTRIBUTES,
      // Text the browser draws itself, such as an IME composition, takes the
      // faces the painter draws the run with.
      markViews: editingMarkViews(document),
      editable: () => !deps.getReadOnly() && editorSession.type !== "refused",
      dispatchTransaction: (transaction: Transaction) => {
        // Every edit an owner hands the gate is decided here, and a refused
        // one reported once; only native input is silenced per gesture.
        const request = documentEditOf(transaction);
        if (request?.refusal) {
          refuseEdit(transaction, request.edit, request.refusal);
          return;
        }
        const edit = transaction.docChanged ? request?.edit : undefined;
        if (!view || viewPhase.isHeld()) {
          if (edit !== undefined)
            refuseEdit(transaction, edit, {
              condition: CANONICAL_CONDITION.notReady,
            });
          return;
        }

        // A host writing its comment list in changes no document content.
        if (
          deps.getReadOnly() &&
          transaction.docChanged &&
          !isCommentRecordsSync(transaction)
        ) {
          decideDocumentEdit(transaction, {
            type: "refused",
            reason: { condition: CANONICAL_CONDITION.notEditable },
          });
          deps.onReadOnlyEditAttempt();
          return;
        }

        if (editorSession.type !== "canonical") {
          if (edit !== undefined)
            refuseEdit(transaction, edit, {
              condition: CANONICAL_CONDITION.notReady,
            });
          return;
        }
        if (transaction.docChanged) {
          if (edit !== undefined) {
            refuseEdit(transaction, edit, sessionRefusalGround(edit));
            return;
          }
          if (input.acceptComposition(view, transaction)) return;
          if (!input.commitNativeProposal(view, transaction)) {
            input.refuseNativeMutation(view, transaction);
          }
          // PM's DOM observer dirties the view before dispatching a native
          // proposal. Repaint from the committed state even on refusal.
          view.updateState(view.state);
          return;
        }
        if (transaction.selectionSet && !input.isComposing) {
          lastInputRule = undefined;
          editorSession.session.breakUndoGroup();
        }
        const { state: before } = view;
        if (input.isComposing && !transaction.selectionSet)
          transaction.setMeta(HOLD_SELECTION_META, true);
        const applied = before.applyTransaction(transaction);
        const noteIssue = noteReferenceTransactionIssue(transaction);
        if (noteIssue)
          deps.onSessionRefusal?.(
            noteIssue.message,
            {
              condition:
                noteIssue instanceof NoteReferenceReplayDefect
                  ? CANONICAL_CONDITION.internal
                  : CANONICAL_CONDITION.invalidRequest,
            },
            noteIssue,
          );
        if (!applied.state.doc.eq(view.state.doc)) {
          const ground = { condition: CANONICAL_CONDITION.hostTransaction };
          // An edit whose own steps changed nothing still owns the change
          // a plugin appended to it, and learns it was refused.
          if (request !== undefined)
            refuseEdit(transaction, request.edit, ground);
          else
            refuse(
              unclassifiedMutationMessage(
                applied.transactions,
                "A plugin attempted an unclassified canonical document mutation.",
              ),
              ground,
            );
          return;
        }
        const documentEdits = applied.transactions.filter(
          (appliedTransaction) =>
            appliedTransaction.docChanged &&
            !isCommentRecordsSync(appliedTransaction),
        );
        retainMarkupViewSource(view.state, applied.state);
        // Before the view tells anyone, who may answer with a message of their
        // own. A message a plugin turned down was never told.
        if (applied.transactions.includes(transaction))
          input.hostChanged({
            before,
            after: applied.state,
            change: { type: "message", transaction },
          });
        view.updateState(applied.state);

        const docChanged = documentEdits.length > 0;
        const selectionChanged = applied.transactions.some(
          (appliedTransaction) =>
            appliedTransaction.selectionSet ||
            (appliedTransaction.docChanged &&
              !isCommentRecordsSync(appliedTransaction)),
        );

        // Notify about transaction.
        deps.onTransaction({
          transactions: applied.transactions,
          newState: applied.state,
          docChanged,
        });

        // Notify about selection changes.
        if (selectionChanged) {
          deps.onSelectionChange(applied.state);
        }
      },
      // Intercept key events before ProseMirror processes them
      handleKeyDown: (pmView: EditorView, event: KeyboardEvent): boolean => {
        if (
          !event.ctrlKey &&
          !event.metaKey &&
          event.key.length > 0 &&
          event.key !== "Escape" &&
          event.key !== "Tab" &&
          event.key !== "Shift" &&
          event.key !== "Alt" &&
          event.key !== "Control" &&
          event.key !== "Meta"
        ) {
          armOverlayCaretReveal(pmView.dom);
        }
        // Menu navigation must precede Enter's canonical paragraph split.
        if (
          !deps.getReadOnly() &&
          !input.isComposing &&
          !isCompositionKeyDown(event) &&
          getTemplateSlashMenu(pmView.state).active
        ) {
          const menu = templateSlashMenuKey.get(pmView.state);
          if (menu?.props.handleKeyDown?.call(menu, pmView, event)) return true;
        }
        if (handleAutocompleteKeyDown(event)) return true;
        if (deps.getReadOnly() && handleReadOnlySelectionKeyDown(pmView, event))
          return true;

        if (deps.getReadOnly() && isReadOnlyEditKey(event)) {
          refuseReadOnlyKey(event, () => deps.onReadOnlyEditAttempt());
          return true;
        }

        if (
          editorSession.type === "canonical" &&
          input.handleKeyDown(pmView, event)
        )
          return true;
        return deps.onKeyDown(pmView, event);
      },
      handleTextInput: (pmView, from, to, text) => {
        armOverlayCaretReveal(pmView.dom);
        return editorSession.type === "canonical"
          ? input.handleTextInput(pmView, from, to, text)
          : false;
      },
      handleKeyPress: (pmView, event) =>
        editorSession.type === "canonical" &&
        !deps.getReadOnly() &&
        input.handleKeyPress(pmView, event),
      handlePaste: (pmView, event, slice) => {
        if (editorSession.type !== "canonical") return false;
        if (deps.getReadOnly()) {
          deps.onReadOnlyEditAttempt();
          return true;
        }
        const pictures = getStandaloneClipboardImageFiles(event.clipboardData);
        if (pictures.length > 0) {
          void pastePictures(pmView, pictures);
          return true;
        }
        return pasteClipboard(pmView, event, slice, OP_STORIES.MAIN);
      },
      handleDrop: (pmView, event, slice, moved) => {
        if (editorSession.type !== "canonical") return false;
        if (deps.getReadOnly()) {
          deps.onReadOnlyEditAttempt();
          return true;
        }
        const target = pmView.posAtCoords({
          left: event.clientX,
          top: event.clientY,
        })?.pos;
        if (target === undefined) {
          refuse("The drop has no document destination.", {
            condition: CANONICAL_CONDITION.invalidRequest,
          });
          return true;
        }
        const captured = clipboardDrag;
        clipboardDrag = { type: "idle" };
        // A drag this editor took from the document it still shows.
        const own =
          captured.type === "dragging" &&
          captured.session === editorSession.session &&
          captured.version === editorSession.session.version
            ? draggedSelection(pmView.dragging, captured.selection)
            : undefined;
        if (moved && own === undefined) {
          refuse("The dragged content changed or has no captured source.", {
            condition: CANONICAL_CONDITION.stale,
          });
          return true;
        }
        syncCanonicalMode();
        const prepared = prepareCanonicalDrop({
          session: editorSession.session,
          state: pmView.state,
          slice,
          target,
          ...(own === undefined
            ? {}
            : {
                drag: {
                  type: moved ? "move" : "copy",
                  selection: own,
                  transform: (dragged) => {
                    // As the view did to the slice it dropped.
                    let transformed =
                      pmView.serializeForClipboard(dragged).slice;
                    pmView.someProp("transformPasted", (transform) => {
                      transformed = transform(transformed, pmView, false);
                    });
                    return transformed;
                  },
                },
              }),
        });
        publishPaste(prepared, publishCommit);
        return true;
      },
      handleScrollToSelection: suppressHiddenEditorScrollToSelection,
      // Prevent focus handling from interfering with visual layer
      handleDOMEvents: {
        // Handlers here run before any plugin's, so the key or text input
        // takes the caret the browser shows before either engine reads it.
        keydown: (pmView, event) => {
          if (!input.isComposing && !isCompositionKeyDown(event))
            adoptNativeSelection(pmView);
          return editorSession.type === "canonical"
            ? input.handleDOMEvents.keydown(pmView, event)
            : false;
        },
        focus: () => false,
        blur: (pmView) =>
          editorSession.type === "canonical"
            ? input.handleDOMEvents.blur(pmView)
            : false,
        ...createHiddenEditorClipboardHandlers(deps),
        copy: (pmView, event) => {
          const data = event.clipboardData;
          if (
            editorSession.type !== "canonical" ||
            data === null ||
            pmView.state.selection.empty
          ) {
            clipboardCopy = { type: "none" };
            return createHiddenEditorClipboardHandlers(deps).copy();
          }
          // The editor writes the copy itself, as it does a cut, and keeps
          // the markup it wrote with the document it came from.
          const source = readModel(editorSession.session.document);
          const written = Result.try(() =>
            writeClipboard(pmView, data, source),
          );
          if (written.isErr()) {
            clipboardCopy = { type: "none" };
            return createHiddenEditorClipboardHandlers(deps).copy();
          }
          event.preventDefault();
          rememberCopy(source, written.value);
          deps.onCopy?.();
          return true;
        },
        compositionstart: (pmView) =>
          editorSession.type === "canonical"
            ? input.handleDOMEvents.compositionstart(pmView)
            : false,
        compositionend: (pmView, event) =>
          editorSession.type === "canonical"
            ? input.handleDOMEvents.compositionend(pmView, event)
            : false,
        input: (pmView) =>
          editorSession.type === "canonical"
            ? input.handleDOMEvents.input(pmView)
            : false,
        paste: (pmView, event) => {
          if (editorSession.type !== "canonical" || deps.getReadOnly())
            return createHiddenEditorClipboardHandlers(deps).paste(
              pmView,
              event,
            );
          const refused = input.handleDOMEvents.paste(pmView, event);
          // The host hears of a paste the editor takes, as on the legacy engine.
          if (!refused) deps.onPaste?.();
          return refused;
        },
        cut: (pmView, event) =>
          editorSession.type === "canonical"
            ? input.handleDOMEvents.cut(pmView, event)
            : createHiddenEditorClipboardHandlers(deps).cut(pmView, event),
        beforeinput: (_view, event) => {
          if (!input.isComposing && !event.isComposing)
            adoptNativeSelection(_view);
          if (editorSession.type === "canonical" && !deps.getReadOnly())
            return input.handleDOMEvents.beforeinput(_view, event);
          if (!deps.getReadOnly()) {
            return false;
          }
          deps.onReadOnlyEditAttempt();
          event.preventDefault();
          return true;
        },
        dragstart: (pmView) => {
          if (editorSession.type === "canonical")
            clipboardDrag = {
              type: "dragging",
              session: editorSession.session,
              version: editorSession.session.version,
              selection: pmView.state.selection,
            };
          return false;
        },
        dragend: () => {
          clipboardDrag = { type: "idle" };
          return false;
        },
        drop: (_view, event) => {
          if (editorSession.type === "canonical" && !deps.getReadOnly())
            return input.handleDOMEvents.drop(_view, event);
          if (!deps.getReadOnly()) {
            return false;
          }
          deps.onReadOnlyEditAttempt();
          event.preventDefault();
          return true;
        },
      },
    };

    const viewStartedAt = performance.now();
    const mounting: HiddenEditorViewPhase & { type: "mounting" } = {
      type: "mounting",
      request: "none",
    };
    let mounted: EditorView;
    try {
      mounted = viewPhase.during(mounting, () =>
        mountEditorView(host, editorProps),
      );
    } catch (error) {
      runEveryStep([
        () => {
          throw error;
        },
        () => {
          if (mounting.request === "close") resetSession();
        },
      ]);
      throw error;
    }
    if (mounting.request === "close") {
      // The host never heard of this view, so it hears nothing of its end.
      runEveryStep([
        () =>
          viewPhase.during({ type: "destroying", cause: "closed" }, () =>
            destroyEditorView(mounted),
          ),
        resetSession,
      ]);
      return;
    }
    view = mounted;
    releaseViewOwners = registerViewOwners(mounted, {
      command: executeCanonicalCommand,
      clipboard: (slice, edit) =>
        decidePaste({ view: mounted, story: OP_STORIES.MAIN }, slice, edit),
    });
    recordHiddenEditorPhase(
      "mount",
      "editor-view",
      performance.now() - viewStartedAt,
    );
    syncHiddenEditorAccessibility(view, deps.getReadOnly());
    const { session } = editorSession;
    runEveryStep([
      () =>
        adoptSession({
          adopting: mounted,
          session,
          documentIdentity: currentInputs.documentIdentity,
          canonicalRoom: currentInputs.canonicalRoom,
          announce: [
            () => {
              if (view === mounted) deps.onEditorViewReady(mounted);
            },
            () => {
              if (!replacesView || view !== mounted) return;
              replacesView = false;
              if (host.ownerDocument.activeElement === host) {
                // A view that is not editable leaves the focus where it is, on
                // a host that cannot hold it any longer.
                if (mounted.editable) mounted.focus();
                else mounted.dom.focus({ preventScroll: true });
              }
              host.removeAttribute("tabindex");
              deps.onSelectionChange(mounted.state);
            },
          ],
        }),
      () => {
        if (mounting.request === "sync") syncExternalDocument();
      },
    ]);
  };

  type AdoptSessionOptions = {
    adopting: EditorView;
    session: CanonicalSession;
    documentIdentity: string;
    canonicalRoom: CanonicalRoomCollaboration | null;
    /** The state the view takes; left out when it shows it already. */
    state?: EditorState;
    /** Tell the host of the view, once it is adopted or interrupted. */
    announce: readonly (() => void)[];
  };

  /**
   * Make `adopting` the view of `session`: it takes `state` and joins the room
   * the host names unless it is in one.
   *
   * Each step runs whether or not the one before it threw. The adoption runs
   * until the last callback of the host returned, so a callback that syncs
   * never starts another; only then can a later sync finish an interrupted one.
   */
  const adoptSession = ({
    adopting,
    session,
    documentIdentity,
    canonicalRoom,
    state,
    announce,
  }: AdoptSessionOptions): void => {
    const shown: ShownDocument = {
      documentIdentity,
      canonicalRoom,
      adoption: "running",
    };
    lastShown = shown;
    let outcome: "settled" | "interrupted" = "interrupted";
    // A nested call can close the view or have it adopt another document.
    const isCurrent = (): boolean => view === adopting && lastShown === shown;
    runEveryStep([
      () => {
        runEveryStep([
          () => {
            if (state === undefined) return;
            const updateStartedAt = performance.now();
            adopting.updateState(state);
            recordHiddenEditorPhase(
              "external-document",
              "update-state",
              performance.now() - updateStartedAt,
            );
          },
          () => {
            if (isCurrent() && room === undefined)
              openRoomForView(adopting, session, canonicalRoom ?? undefined);
          },
        ]);
        outcome = "settled";
      },
      () => {
        if (isCurrent()) syncEditable();
      },
      ...announce,
      () => {
        shown.adoption = outcome;
      },
    ]);
  };

  const ensureView = (): void => {
    retireReplacedView();
    requested = true;
    tryCreate();
  };

  // Completes a previously-requested creation once a gate clears (e.g. the
  // async collaboration modules finish loading); a no-op until requested.
  const retryViewCreation = (): void => {
    tryCreate();
  };

  const isViewRequested = (): boolean => requested;

  const readCurrentState = (): EditorState | null =>
    view?.state ?? pendingInitialState?.state ?? null;

  /** Leave neither a prepared state nor a trigger that would mount a view. */
  const cancelMount = (): void => {
    disarmDeferredMount();
    pendingInitialState = null;
    if (deps.deferView?.()) requested = false;
  };

  /**
   * Release the view and all it owns. What the host or a plugin throws on the
   * way reaches the caller once nothing of the view is left.
   */
  const releaseView = (): void =>
    runEveryStep([
      dropAutocomplete,
      () => deps.onEditorViewDestroy(),
      leaveRoom,
      () => {
        releaseViewOwners?.();
        releaseViewOwners = undefined;
      },
      () => {
        if (view !== null) destroyEditorView(view);
      },
      () => {
        view = null;
        lastFont = undefined;
      },
      input.reset,
    ]);

  const destroyView = (): void => {
    cancelMount();
    if (viewPhase.isHeld()) {
      const phase = viewPhase.read();
      if (phase.type === "mounting") phase.request = "close";
      return;
    }
    if (view === null) {
      resetSession();
      return;
    }
    viewPhase.during({ type: "destroying", cause: "closed" }, releaseView);
  };

  /**
   * End an open composition without its text: nothing later commits it, and
   * the session's document can be read again.
   */
  const abandonComposition = (): void =>
    runEveryStep([
      // Restores the view's state, which a host's plugin sees and may throw on.
      () => viewPhase.during({ type: "droppingComposition" }, input.reset),
      // A header, footer or note composes in its own view.
      () => {
        if (
          editorSession.type === "canonical" &&
          editorSession.session.isComposing
        )
          editorSession.session.endComposition();
      },
    ]);

  /**
   * Drops the view of a document another one replaced, so the new document
   * opens as a first one does: laid out from its prepared session, its view
   * mounted after the first paint or by the first input or call that needs
   * it. Runs as soon as the replacement is committed; until the session is
   * prepared, the armed listeners already hold input for the new document.
   *
   * The adapter's callbacks speak for the new document by now, so nothing the
   * old view still does may reach them.
   */
  const retireReplacedView = (): void => {
    if (
      view === null ||
      viewPhase.isHeld() ||
      deps.getDocument() === null ||
      deps.getDocumentIdentity() === lastShown?.documentIdentity
    ) {
      return;
    }
    // An open composition goes with its document; a blur, or the timer that
    // awaits its final input, would commit it.
    abandonComposition();
    if (
      (deps.getCanonicalRoom?.() ?? null) !== null ||
      !(deps.deferView?.() ?? false)
    ) {
      return;
    }
    // Keys go to the focused element: while no view exists the host holds the
    // focus, inside the container whose listeners mount the next view.
    const host = deps.getHost();
    if (host !== null && view.hasFocus()) {
      host.tabIndex = -1;
      viewPhase.during({ type: "movingFocus" }, () =>
        host.focus({ preventScroll: true }),
      );
    }
    cancelMount();
    runEveryStep([
      // The host hears that the view is gone before the session is.
      () =>
        viewPhase.during({ type: "destroying", cause: "replaced" }, () =>
          runEveryStep([releaseView, resetSession]),
        ),
      () => {
        replacesView = true;
        armDeferredMount();
      },
    ]);
  };

  /** Give the open view, if any, the host's current view-state plugins. */
  const refreshViewStatePlugins = (): void => {
    if (view === null) return;
    const { state } = view;
    const wanted = deps.getExternalPlugins().filter(isViewStatePlugin);
    const held = state.plugins.filter(isViewStatePlugin);
    if (
      wanted.length === held.length &&
      wanted.every((plugin) => held.includes(plugin))
    )
      return;
    const plugins = state.plugins
      .filter((plugin) => !isViewStatePlugin(plugin))
      .concat(wanted);
    view.updateState(state.reconfigure({ plugins }));
    input.hostChanged({
      before: state,
      after: view.state,
      change: { type: "plugins", plugins },
    });
    // The pages follow what these plugins hold through the state's updates.
    deps.onTransaction({
      transactions: [],
      newState: view.state,
      docChanged: false,
    });
  };

  // Update state when document changes externally (e.g., loading a new file).
  // This should NOT run when the document prop changes due to internal edits
  // being passed back through the parent component's state.
  const syncExternalDocument = (): void => {
    if (viewPhase.isHeld()) {
      const phase = viewPhase.read();
      if (phase.type === "mounting" && phase.request === "none")
        phase.request = "sync";
      return;
    }
    retireReplacedView();
    if (!view) {
      const currentInputs = readPreparedSessionInputs();
      if (currentInputs.document === null) {
        disarmDeferredMount();
        if (deps.deferView?.()) requested = false;
        resetSession();
        return;
      }
      // Defer `new EditorView` when opted in and not joining a live room;
      // pre-paint layout calls `prepareSession()` and `ensureView()` reuses it.
      if (
        currentInputs.canonicalRoom !== null ||
        !(deps.deferView?.() ?? false)
      ) {
        ensureView();
        return;
      }
      // Mode/author changes do not invalidate `pendingInitialState`; any other
      // input change re-prepares in place and keeps the deferred mount armed.
      const previous = pendingInitialState?.state;
      const state = prepareSession();
      if (replacesView && state !== null && state !== previous)
        deps.onSelectionChange(state);
      return;
    }

    const document = deps.getDocument();
    if (document === null) {
      runEveryStep([destroyView, resetSession]);
      return;
    }
    const currentDocId = deps.getDocumentIdentity();
    const currentCanonicalRoom = deps.getCanonicalRoom?.() ?? null;

    // Skip if this is the same document (likely passed back after internal edit)
    // Only reset state if:
    // 1. Document identity changed (truly external change like loading a new file)
    // 2. The editor joins, leaves or switches rooms
    if (
      currentDocId === lastShown?.documentIdentity &&
      currentCanonicalRoom === lastShown.canonicalRoom
    ) {
      if (lastShown.adoption === "running") return;
      if (
        lastShown.adoption === "interrupted" &&
        editorSession.type === "canonical"
      ) {
        // The session stays: it may hold edits made since. A new plugin list
        // has the view open every plugin view again.
        adoptState({
          adopting: view,
          session: editorSession.session,
          documentIdentity: currentDocId,
          canonicalRoom: currentCanonicalRoom,
          state: view.state.reconfigure({ plugins: [...view.state.plugins] }),
        });
      }
      refreshViewStatePlugins();
      return;
    }

    // Finish the previous input owner before adopting the new session.
    input.reset();
    if (!seedSession(document) || editorSession.type !== "canonical") {
      destroyView();
      return;
    }

    adoptState({
      adopting: view,
      session: editorSession.session,
      documentIdentity: currentDocId,
      canonicalRoom: currentCanonicalRoom,
      state: canonicalState(editorSession.session),
    });
  };

  const adoptState = (options: Omit<AdoptSessionOptions, "announce">): void =>
    adoptSession({
      ...options,
      announce: [
        () => {
          if (view === options.adopting)
            deps.onSelectionChange(options.adopting.state);
        },
      ],
    });

  const syncEditable = (): void => {
    if (!view) {
      return;
    }
    const readOnly = deps.getReadOnly();
    if (view.editable !== !readOnly) {
      view.setProps({ editable: () => !deps.getReadOnly() });
    }
    syncHiddenEditorAccessibility(view, readOnly);
  };

  /**
   * Publishes a commit to a secondary story: the body view takes the body
   * projection the commit carries, and the story's open editor, if one is
   * open, takes the story projection. With no story editor open, the commit
   * is staged against the story's projection as it stood before the edit.
   * Every path that edits a secondary story, editor or API, publishes here.
   */
  const publishStoryCommit = (
    storyView: EditorView | null,
    commit: CanonicalCommit,
    reportRefusal: typeof refuse = refuse,
  ): boolean => {
    if (!view || editorSession.type !== "canonical") return false;
    const session = editorSession.session;
    const bodyTransaction = view.state.tr;
    if (!bodyTransaction.doc.eq(commit.bodyProjection.doc))
      bodyTransaction.replaceWith(
        0,
        bodyTransaction.doc.content.size,
        commit.bodyProjection.doc.content,
      );
    if (
      commit.selection.anchor.story === OP_STORIES.MAIN &&
      commit.selection.head.story === OP_STORIES.MAIN
    ) {
      if (
        !restoreCanonicalSelection({
          transaction: bodyTransaction,
          projection: commit.bodyProjection,
          selection: commit.selection,
          unavailable: { type: "refuse" },
        })
      ) {
        reportRefusal("The canonical body history selection is unavailable.", {
          condition: CANONICAL_CONDITION.internal,
        });
        return false;
      }
    }
    bodyTransaction.setMeta("addToHistory", false);
    const bodyStaged = Result.try(() =>
      view?.state.applyTransaction(bodyTransaction),
    );
    if (
      bodyStaged.isErr() ||
      !bodyStaged.value ||
      !bodyStaged.value.transactions.includes(bodyTransaction) ||
      !bodyStaged.value.state.doc.eq(commit.bodyProjection.doc) ||
      bodyStaged.value.transactions.some(
        (transaction) =>
          transaction !== bodyTransaction && transaction.docChanged,
      )
    ) {
      reportRefusal(
        "A plugin refused or changed the canonical body projection.",
        {
          condition: CANONICAL_CONDITION.hostTransaction,
        },
      );
      return false;
    }
    const staged = publishCanonicalProjection({
      state:
        storyView?.state ??
        PMEditorState.create({
          schema: view.state.schema,
          doc: commit.transaction.before,
        }),
      commit,
      session,
    });
    if (staged.isErr()) {
      reportRefusal(staged.error.message, staged.error.ground);
      return false;
    }
    storyView?.updateState(staged.value.state);
    view.updateState(bodyStaged.value.state);
    deps.onTransaction({
      transactions: staged.value.transactions,
      newState: view.state,
      docChanged: true,
    });
    deps.onSelectionChange(view.state);
    deps.onCanonicalHistory?.(commit.history);
    return true;
  };

  let publicOperations: {
    session: CanonicalSession;
    executor: CanonicalPublicOperations;
  } | null = null;
  /** The editor last in use for each secondary story, as its editors report it. */
  const storyViews: { story: OpStory; view: EditorView }[] = [];
  /** The open editor of `story` showing its committed projection, if any. */
  const openStoryView = (
    session: CanonicalSession,
    story: OpStory,
  ): EditorView | null => {
    const entry = storyViews.find((candidate) =>
      sameStory(candidate.story, story),
    );
    if (!entry || entry.view.isDestroyed) return null;
    const projected = session.projectStory(story);
    return projected.isOk() && entry.view.state.doc.eq(projected.value.doc)
      ? entry.view
      : null;
  };
  const getPublicOperations = () => {
    if (editorSession.type !== "canonical") return null;
    const session = editorSession.session;
    if (publicOperations?.session === session) return publicOperations.executor;
    const executor = new CanonicalPublicOperations({
      session,
      // The editor's own history bounds its undo; every batch handle stays.
      undoLimit: Number.POSITIVE_INFINITY,
      snapshotState: (state) => createFolioAIEditSnapshot(state.doc),
      getState: (story) => {
        if (!view || deps.getReadOnly() || viewPhase.isHeld()) return null;
        if (story === OP_STORIES.MAIN) return view.state;
        // The editor open on the story, so its selection maps through the
        // batch; with none, the story's projection.
        const open = openStoryView(session, story);
        if (open) return open.state;
        const projected = session.projectStory(story);
        return projected.isErr()
          ? null
          : PMEditorState.create({
              schema: view.state.schema,
              doc: projected.value.doc,
            });
      },
      publish: (commit) => {
        const story = commit.selection.anchor.story;
        if (story === OP_STORIES.MAIN) return publishCommit(commit);
        const open = storyViews.find((candidate) =>
          sameStory(candidate.story, story),
        )?.view;
        return publishStoryCommit(
          open &&
            !open.isDestroyed &&
            open.state.doc.eq(commit.transaction.before)
            ? open
            : null,
          commit,
        );
      },
    });
    publicOperations = { session, executor };
    return executor;
  };

  // Highlights read the stories as the editor shows them: a canonical
  // session's projection of each story, otherwise the body's editor document.
  const anonymization = createAnonymizationHighlights();
  const anonymizationSources = (): AnonymizationStorySource[] => {
    if (editorSession.type !== "canonical") return [];
    const session = editorSession.session;
    return documentStories(readModel(session.document)).flatMap((story) => {
      const projected =
        story === OP_STORIES.MAIN
          ? session.projection
          : session.projectStory(story).unwrapOr(null);
      if (projected === null) return [];
      return [
        {
          story,
          doc: projected.doc,
          addressAt: (position: number) =>
            projected.addressAt(position).unwrapOr(null),
        },
      ];
    });
  };

  const api = createHiddenEditorApi({
    getView: () => view,
    getDocumentContext: () =>
      editorSession.type === "refused" ? null : deps.getDocumentContext(),
    getCanonicalComments: () =>
      editorSession.type === "canonical"
        ? editorSession.session.getCommittedComments()
        : null,
    getCanonicalCommittedVersion: () =>
      editorSession.type === "canonical"
        ? `${canonicalSessionEpoch}:${editorSession.session.version}`
        : null,
    isCanonicalSaveCurrent: (version) =>
      editorSession.type === "canonical" &&
      !editorSession.session.isProtected &&
      !editorSession.session.isComposing &&
      editorSession.session.version === version,
    markCanonicalSaved: (version, saved) => {
      if (
        editorSession.type !== "canonical" ||
        editorSession.session.isProtected
      )
        return;
      const { session } = editorSession;
      canonicalSaved = { session, version };
      // A patched package becomes the baseline later saves patch, read from a
      // copy: the host owns the saved bytes and may hand them on. A full
      // repack, or a package that does not read back, keeps the previous
      // baseline, whose untouched bytes the repack replayed.
      if (saved?.path !== "selective" || !session.beginSaveBaseline(version))
        return;
      void parseDocx(saved.buffer.slice(0), { preloadFonts: false }).then(
        (reopened) => session.completeSaveBaseline(version, reopened),
        () => false,
      );
    },
    // The session's journal is the one source: any committed version other
    // than the one last saved (or opened) is a pending change, in any story.
    hasCanonicalPendingChanges: () => {
      if (editorSession.type !== "canonical") return null;
      const { session } = editorSession;
      return (
        canonicalSaved?.session !== session ||
        session.version !== canonicalSaved.version
      );
    },
    observeCanonicalSaves: (mirror, onAcknowledged) => {
      if (
        !view ||
        viewPhase.isHeld() ||
        editorSession.type !== "canonical" ||
        editorSession.session.isComposing ||
        editorSession.session.isProtected
      )
        return null;
      const { session } = editorSession;
      const owner = view;
      return observeSessionSaves({
        session,
        onCommit: mirror.onCommit,
        onError: mirror.onError,
        isActive: () =>
          !viewPhase.isHeld() &&
          view === owner &&
          editorSession.type === "canonical" &&
          editorSession.session === session,
        markSaved: (version) => {
          api.markCanonicalSaved(version);
          onAcknowledged?.();
        },
      });
    },
    captureCanonicalSave: () =>
      editorSession.type === "canonical" && !editorSession.session.isProtected
        ? editorSession.session.captureSaveSnapshot()
        : null,
    getCanonicalDocument: readCanonicalDocument,
    autocomplete: autocompleteApi,
    insertField,
    updateFields,
    getAnonymizationHighlights: () =>
      anonymization.read(
        deps.getAnonymizationTerms?.() ?? NO_ANONYMIZATION_TERMS,
        anonymizationSources,
      ),
    canonicalEditorPositionAt: (position) => {
      if (editorSession.type !== "canonical") return undefined;
      // Pending composition text is painted but not yet in the projection.
      if (editorSession.session.isComposing) return null;
      const shown = editorSession.session.projection.positionAt(position);
      return shown.isOk() ? shown.value : null;
    },
    setCanonicalMode: (mode) => {
      if (
        editorSession.type !== "canonical" ||
        editorSession.session.isProtected
      )
        return false;
      modeOverride = mode;
      syncCanonicalMode();
      return true;
    },
    resolveCanonicalRevisions: (revisionIds, resolution) => {
      if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
        return false;
      const prepared = editorSession.session.prepareResolve(view.state, {
        revisionIds,
        resolution,
      });
      if (prepared.isErr()) {
        if (prepared.error.reason !== "noChange")
          refuse(prepared.error.message, prepared.error.ground);
        return false;
      }
      const published = publishCommit(prepared.value);
      // The rest resolved; those a lock held stay pending, and the user hears why.
      if (prepared.value.lockHeld !== undefined)
        refuse(
          `Revisions ${prepared.value.lockHeld.join(", ")} stay pending: resolving them changes a locked content control.`,
          { rule: CANONICAL_RULE.contentControlLock },
        );
      return published;
    },
    resolveCanonicalSuggestion: (suggestionId, resolution, author) => {
      if (!view || deps.getReadOnly() || editorSession.type !== "canonical")
        return false;
      const prepared = editorSession.session.prepareSuggestion(view.state, {
        suggestionId,
        resolution,
        author,
        date: new Date().toISOString(),
      });
      if (prepared.isErr()) {
        if (prepared.error.reason !== "noChange")
          refuse(prepared.error.message, prepared.error.ground);
        return false;
      }
      return publishCommit(prepared.value);
    },
    executeCanonicalCommand,
    getCanonicalHistory: () =>
      editorSession.type === "canonical"
        ? {
            undo: () => history("undo"),
            redo: () => history("redo"),
            canUndo: () =>
              editorSession.type === "canonical" &&
              editorSession.session.canUndo,
            canRedo: () =>
              editorSession.type === "canonical" &&
              editorSession.session.canRedo,
          }
        : null,
    canonicalOperations: {
      applyCanonicalSectionProperties: (patch, target) => {
        ensureView();
        const fail = (message: string, ground: CanonicalRefusalGround) => {
          refuse(message, ground);
          return { status: "refused", ground, message } as const;
        };
        if (editorSession.type !== "canonical")
          return fail(
            editorSession.type === "refused"
              ? editorSession.reason
              : "The document is not ready for section changes.",
            { condition: CANONICAL_CONDITION.notReady },
          );
        if (!view || deps.getReadOnly() || viewPhase.isHeld())
          return fail("The document is not editable.", {
            condition: CANONICAL_CONDITION.notEditable,
          });
        const session = editorSession.session;
        if (session.isComposing)
          return fail("Section properties cannot change during composition.", {
            condition: CANONICAL_CONDITION.composing,
          });
        if (target && target.revision !== api.getCanonicalCommittedVersion()) {
          return fail("The selected section is no longer current.", {
            condition: CANONICAL_CONDITION.stale,
          });
        }
        const final = createCanonicalSectionPropertiesOperation(
          readModel(session.document),
          patch,
        );
        const section =
          target === undefined ? final.sectionIndex : target.section;
        if (
          section !== "all" &&
          (!Number.isInteger(section) ||
            section < 0 ||
            section > final.sectionIndex)
        ) {
          return fail("The section index is outside the document.", {
            condition: CANONICAL_CONDITION.invalidRequest,
          });
        }
        const operations =
          section === "all"
            ? Array.from(
                { length: final.sectionIndex + 1 },
                (_, sectionIndex) => ({ ...final, sectionIndex }),
              )
            : [{ ...final, sectionIndex: section }];
        const prepared = session.prepareOperations(view.state, operations);
        if (prepared.isErr())
          return fail(prepared.error.message, prepared.error.ground);
        let failure: { message: string; ground: CanonicalRefusalGround } = {
          message: "The section projection could not publish.",
          ground: { condition: CANONICAL_CONDITION.notReady },
        };
        if (
          !publishCommit(prepared.value, (message, ground) => {
            failure = { message, ground: ground ?? failure.ground };
          })
        )
          return fail(failure.message, failure.ground);
        return { status: "applied", version: session.version };
      },
      applyCanonicalComment: (request) => {
        ensureView();
        const fail = (
          message: string,
          ground: CanonicalRefusalGround,
          retry: "afterComposition" | "never" = "never",
        ) => {
          // A deferral the adapters retry after composition is not a user-facing refusal.
          if (retry === "never") refuse(message, ground);
          return { status: "refused", ground, message, retry } as const;
        };
        if (editorSession.type !== "canonical")
          return fail(
            editorSession.type === "refused"
              ? editorSession.reason
              : "The document is not ready for comment changes.",
            { condition: CANONICAL_CONDITION.notReady },
          );
        if (!view || deps.getReadOnly())
          return fail("The document is not editable.", {
            condition: CANONICAL_CONDITION.notEditable,
          });
        const session = editorSession.session;
        if (session.isComposing)
          return fail(
            "Comments cannot change during composition.",
            { condition: CANONICAL_CONDITION.composing },
            "afterComposition",
          );
        let command: CanonicalCommentCommand;
        if (request.type === "create") {
          const id = freshCommentId(
            readModel(session.document),
            session.idLease,
          );
          if (id.isErr())
            return fail("No comment id is free.", {
              condition: CANONICAL_CONDITION.idSpace,
            });
          let anchor: CreateCommentOp["anchor"];
          switch (request.anchor.kind) {
            case "selection": {
              const projection = session.projectStory(request.anchor.story);
              if (projection.isErr())
                return fail(projection.error.message, projection.error.ground);
              // Selected cells end between cells: the comment spans their
              // text, from the first text inside to the last.
              const { doc } = projection.value;
              const textEdge = (position: number, bias: 1 | -1) => {
                if (position < 0 || position > doc.content.size)
                  return position;
                const resolved = doc.resolve(position);
                if (resolved.parent.isTextblock) return position;
                const found = PMSelection.findFrom(resolved, bias, true);
                if (found === null) return position;
                return bias > 0 ? found.from : found.to;
              };
              const collapsed = request.anchor.from === request.anchor.to;
              const from = projection.value.addressAt(
                collapsed
                  ? request.anchor.from
                  : textEdge(request.anchor.from, 1),
              );
              const to = projection.value.addressAt(
                collapsed ? request.anchor.to : textEdge(request.anchor.to, -1),
              );
              if (from.isErr())
                return fail(from.error.message, from.error.ground);
              if (to.isErr()) return fail(to.error.message, to.error.ground);
              anchor =
                request.anchor.from === request.anchor.to
                  ? { kind: "point", at: from.value }
                  : { kind: "range", from: from.value, to: to.value };
              break;
            }
            case "reply":
              anchor = { kind: "reply", parentId: request.anchor.parentId };
              break;
            case "revision":
              anchor = {
                kind: "revision",
                story: request.anchor.story,
                revisionId: request.anchor.revisionId,
              };
              break;
            default: {
              const unreachable: never = request.anchor;
              return unreachable;
            }
          }
          command = {
            type: "create",
            anchor,
            comment: {
              id: id.value,
              author: request.author,
              done: false,
              date: request.date ?? new Date().toISOString(),
              content: canonicalCommentBody(
                readModel(session.document),
                request.text,
                session.idLease,
              ),
            },
          };
        } else command = request;
        const compiled = compileCanonicalComments({
          document: readModel(session.document),
          command,
          idLease: session.idLease,
        });
        if (compiled.isErr())
          return fail(compiled.error.message, compiled.error.ground);
        if (compiled.value.ops.length > 0) {
          const prepared = session.prepareOperations(
            view.state,
            compiled.value.ops,
          );
          if (prepared.isErr())
            return fail(prepared.error.message, prepared.error.ground);
          let failure: { message: string; ground: CanonicalRefusalGround } = {
            message: "The comment projection could not publish.",
            ground: { condition: CANONICAL_CONDITION.notReady },
          };
          if (
            !publishCommit(prepared.value, (message, ground) => {
              failure = { message, ground: ground ?? failure.ground };
            })
          )
            return fail(failure.message, failure.ground);
        }
        return {
          status: "applied",
          comments: session.getCommittedComments(),
          ...(compiled.value.commentId === undefined
            ? {}
            : { commentId: compiled.value.commentId }),
        };
      },
      applyCanonicalDocumentOperations: (options) => {
        ensureView();
        return getPublicOperations()?.apply(options) ?? null;
      },
      undoCanonicalDocumentOperations: (handle) =>
        getPublicOperations()?.undo(handle) ?? null,
      updateCanonicalInputLifecycle: (action) => {
        if (editorSession.type !== "canonical") return false;
        switch (action) {
          case "beginComposition":
            return canonicalInputLifecycle.beginComposition();
          case "endComposition":
            canonicalInputLifecycle.endComposition();
            return true;
          case "settleComposition":
            canonicalInputLifecycle.settleComposition();
            return true;
          case "breakUndoGroup":
            canonicalInputLifecycle.breakUndoGroup();
            return true;
          default:
            return action satisfies never;
        }
      },
      getCanonicalStorySelection: (story) => {
        if (editorSession.type !== "canonical" || story === OP_STORIES.MAIN)
          return null;
        const session = editorSession.session;
        const selection = session.storySelection(story);
        // Only a text selection is restored as text; the editor keeps others.
        if (selection?.type !== "text") return null;
        const projection = session.projectStory(story);
        if (projection.isErr()) return null;
        const anchor = projection.value.positionAt(selection.anchor);
        const head = projection.value.positionAt(selection.head);
        return anchor.isOk() && head.isOk()
          ? { anchor: anchor.value, head: head.value }
          : null;
      },
      applyCanonicalStoryHistory: ({
        view: storyView,
        story,
        direction,
        shortcut,
      }) => {
        if (shortcut === true && !editorOwnsHistoryShortcuts()) return false;
        if (story === OP_STORIES.MAIN && storyView === view)
          return history(direction);
        return decidedTrue(
          decideHistory({ view: storyView, story }, direction),
        );
      },
      decideCanonicalStoryCommand: ({ view: storyView, story, command }) =>
        decideCommand({ view: storyView, story }, command),
      decideCanonicalStoryPaste: ({ view: storyView, story, slice, edit }) =>
        decidePaste({ view: storyView, story }, slice, edit),
      applyCanonicalOperations: (ops) => {
        ensureView();
        if (!view || editorSession.type !== "canonical" || deps.getReadOnly())
          return false;
        const prepared = editorSession.session.prepareOperations(
          view.state,
          ops,
        );
        if (prepared.isErr()) {
          refuse(prepared.error.message, prepared.error.ground);
          return false;
        }
        return publishCommit(prepared.value);
      },
      // A read: the view a canonical session lives in is requested by
      // `syncExternalDocument`, never as a side effect of asking for a story.
      getCanonicalStoryProjection: (story) => {
        if (
          editorSession.type !== "canonical" ||
          editorSession.session.isComposing
        )
          return null;
        const result = editorSession.session.projectStory(story);
        if (result.isErr()) {
          refuse(result.error.message, result.error.ground);
          return null;
        }
        return result.value.doc;
      },
      noteCanonicalStoryView: ({ story, view: storyView }) => {
        if (story === OP_STORIES.MAIN) return;
        const index = storyViews.findIndex((candidate) =>
          sameStory(candidate.story, story),
        );
        if (index >= 0) storyViews.splice(index, 1);
        storyViews.push({ story, view: storyView });
        // A stale or composing editor shows no selection the session can hold.
        if (editorSession.type === "canonical")
          void editorSession.session.recordStorySelection(
            storyView.state,
            story,
          );
      },
      applyCanonicalStoryStructure: ({ view: storyView, story, type }) => {
        if (!view || editorSession.type !== "canonical" || deps.getReadOnly())
          return false;
        syncCanonicalMode();
        const session = editorSession.session;
        let prepared;
        if (type === "deleteTable" || type === "addRowBelow") {
          // The table command, run against the story's own selection.
          const command = deps.getExtensionManager()?.getCommand(type)?.();
          const intents =
            command === undefined
              ? undefined
              : getCanonicalCommandIntents(command, storyView.state);
          // A host without the table extension has no table command.
          if (intents === undefined) {
            refuse(
              type === "deleteTable"
                ? "Deleting the table is unavailable."
                : "Adding a table row is unavailable.",
              {
                condition: CANONICAL_CONDITION.invalidRequest,
              },
            );
            return false;
          }
          prepared = prepareCanonicalCommands(
            session,
            storyView.state,
            intents,
            story,
          );
        } else
          prepared = prepareCanonicalStructure(
            session,
            storyView.state,
            story,
            type,
          );
        if (prepared.isErr()) {
          if (prepared.error.reason !== "noChange")
            refuse(prepared.error.message, prepared.error.ground);
          return false;
        }
        return publishStoryCommit(storyView, prepared.value);
      },
      cutCanonicalStory: ({ view: storyView, story, event }) =>
        cutCanonical(storyView, event, story),
      pasteCanonicalStory: ({ view: storyView, story, event, slice }) => {
        if (!view || editorSession.type !== "canonical") return false;
        if (deps.getReadOnly()) {
          deps.onReadOnlyEditAttempt();
          return true;
        }
        return pasteClipboard(storyView, event, slice, story);
      },
      replaceCanonicalStoryText: ({ view: storyView, story, intent }) => {
        if (!view || editorSession.type !== "canonical" || deps.getReadOnly())
          return false;
        syncCanonicalMode();
        const session = editorSession.session;
        const prepared = session.prepareReplace(storyView.state, {
          ...intent,
          story,
        });
        if (prepared.isErr()) {
          refuse(prepared.error.message, prepared.error.ground);
          return false;
        }
        return publishStoryCommit(storyView, prepared.value);
      },
    },
    isDestroying: viewPhase.isHeld,
    ensureView,
    ensureViewIfLoaded,
    isViewRequested,
    isCanonicalComposing: () =>
      editorSession.type === "canonical" && editorSession.session.isComposing,
    mountedBy: (event) => mountEvents.has(event),
    readCurrentState,
  });

  return {
    ensureView,
    prepareSession,
    notifyFirstPaint,
    notifyLayoutFailed,
    retryViewCreation,
    isViewRequested,
    readCurrentState,
    destroyView,
    retireReplacedView,
    syncExternalDocument,
    syncEditable,
    getView: () => view,
    isInitialized: () => lastShown !== null,
    api,
    readCanonicalDocument,
    readCommittedDocument: () => readSession()?.committedDocument ?? null,
    isCanonicalComposing: () =>
      editorSession.type === "canonical" && editorSession.session.isComposing,
    refreshFonts: () => {
      const markViews = editingMarkViews(deps.getDocument());
      // A redraw would replace the text a composition is drawing into; runs
      // drawn after it ends take the new context.
      if (!view || view.isDestroyed || view.composing) return;
      // ProseMirror rebuilds its views only when the node views it is given
      // change, and then redraws the runs whose constructor changed.
      view.setProps({ nodeViews: {}, markViews });
    },
  };
};
