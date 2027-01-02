import { panic } from "better-result";
import type { EditorState, Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
/**
 * useDocxEditor — Vue composable for the folio DOCX editor lifecycle.
 *
 * The load-bearing pipeline of the Vue adapter:
 *   DOCX / Document  →  ProseMirror state  →  layout  →  DOM paint.
 *
 * This is the Vue equivalent of the React `PagedEditor` + `HiddenProseMirror`
 * pair, RE-ENGINEERED against our fork's headless controller (`controller/*`)
 * rather than upstream's `editor` subsystem. The controller owns:
 *   - the off-screen EditorView lifecycle (`createHiddenEditorManager`), and
 *   - the compute-only layout pass (`controller/layoutPipeline#runLayoutPipeline`).
 *
 * This composable is the FRAMEWORK ADAPTER: it supplies the manager its ref
 * getters + callbacks (deciding WHEN to act), assembles the layout-pipeline deps
 * from Vue reactive state on every run, coalesces layout through the shared
 * scheduler, and exposes the reactive surface + a controller handle that
 * `DocxEditor.vue` subscribes to (mirroring how React's PagedEditor exposes its
 * imperative ref).
 *
 * Note on scroll suppression: upstream's Vue port ported a `stripScrollFlag`
 * helper because it created the EditorView itself. Our fork does NOT — the
 * hidden-editor manager owns `dispatchTransaction` and already installs
 * `handleScrollToSelection: suppressHiddenEditorScrollToSelection` on the view,
 * so no local scroll-flag stripping is needed here.
 */
import { computed, onScopeDispose, ref, shallowRef, toValue, watch } from "vue";
import type { MaybeRefOrGetter, Ref } from "vue";

import type {
  CanonicalHistoryDrop,
  CanonicalHistoryEffect,
} from "@stll/folio-core/canonical/canonicalSession";
import type { FirstPaintStage } from "@stll/folio-core/controller/afterFirstPaint";
import {
  type FolioAnonymizationTerm,
  NO_ANONYMIZATION_TERMS,
} from "@stll/folio-core/controller/anonymizationHighlights";
import type { CanonicalPasteWarning } from "@stll/folio-core/controller/canonicalClipboard";
import type { CanonicalRoomCollaboration } from "@stll/folio-core/controller/canonicalRoomEditor";
import { CanonicalSessionRefusalError } from "@stll/folio-core/controller/canonicalSessionRefusalError";
import { paintCommittedLine } from "@stll/folio-core/controller/committedLinePaint";
import { createDisplayListPainterLoader } from "@stll/folio-core/controller/deferredDisplayListPainter";
import {
  callHost,
  createDocumentChangeNotifiers,
} from "@stll/folio-core/controller/documentChangeNotification";
import {
  createFolioEditor,
  FOLIO_DOCX_SERIALIZATION_MODE,
  type FolioDocxSerializationPath,
  type FolioEditor,
  type FolioEditorDocumentIO,
  type FolioGetDocxOptions,
  type FolioSaveOptions,
  type InternalFolioEditor,
  readInternalFolioEditor,
} from "@stll/folio-core/controller/folioEditor";
import { createFolioEditorEmitter } from "@stll/folio-core/controller/folioEditorEvents";
import {
  readFontSetSignature,
  waitForInitialLayoutFonts,
  watchLayoutFontLoads,
} from "@stll/folio-core/controller/fontReadiness";
import { createHeaderFooterEditorManager } from "@stll/folio-core/controller/headerFooterEditorManager";
import type {
  HeaderFooterEditorManager,
  HeaderFooterPartKind,
} from "@stll/folio-core/controller/headerFooterEditorManager";
import {
  createHiddenEditorManager,
  createHiddenEditorState,
} from "@stll/folio-core/controller/hiddenEditorManager";
import type {
  HiddenEditorManager,
  HiddenEditorTransactionUpdate,
  HiddenProseMirrorRemoteSelection,
} from "@stll/folio-core/controller/hiddenEditorManager";
import { createHyphenationReadiness } from "@stll/folio-core/controller/hyphenationReadiness";
import type { LayoutOutcome } from "@stll/folio-core/controller/layoutPipeline";
import { runLayoutPipelineWithPainter as runLayoutPipelineCompute } from "@stll/folio-core/controller/layoutPipelineExecution";
import type { LayoutRunOptions } from "@stll/folio-core/controller/layoutRunOptions";
import {
  browserClock,
  createLayoutScheduler,
  TRANSACTION_LAYOUT_TIMING,
} from "@stll/folio-core/controller/layoutScheduler";
import {
  createLayoutSession,
  needsTemplatePreviewLayout,
  NO_TEMPLATE_PREVIEW,
  templatePreviewOf,
} from "@stll/folio-core/controller/layoutSession";
import {
  createNoteEditorManager,
  type NoteEditorManager,
  type NoteStoryKey,
} from "@stll/folio-core/controller/noteEditorManager";
import {
  createOpeningLayout,
  finishBeforePageInput,
} from "@stll/folio-core/controller/openingLayout";
import type { PreparePrint } from "@stll/folio-core/controller/preparePrint";
import { stageOpening } from "@stll/folio-core/controller/stageOpening";
import {
  PAGE_RENDERER,
  type PageRendererName,
} from "@stll/folio-core/display-list/editor/pageRenderer";
import {
  holdsUniqueParagraphIds,
  prepareCanonicalDocumentInput,
} from "@stll/folio-core/docx/canonicalSessionInput";
import { cloneDocumentWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import { DocxEncryptionError } from "@stll/folio-core/docx/encryption/errors";
import {
  PasswordLoad,
  type RequestPassword,
} from "@stll/folio-core/docx/passwordLoad";
import { isProtectedDocument } from "@stll/folio-core/docx/protectedDocument";
import type { FolioSelectiveSaveFlags } from "@stll/folio-core/docx/selectiveSaveFlags";
import type { TripwireResult } from "@stll/folio-core/docx/selectiveSaveTripwire";
import { getFootnoteText } from "@stll/folio-core/docx/storyPlainText";
import type { LaidOutFlow } from "@stll/folio-core/fields/flowPlaces";
import type {
  ConvertHeaderFooterOptions,
  HeaderFooterMetrics,
} from "@stll/folio-core/layout-bridge/convert/headerFooterLayout";
import {
  convertHeaderFooterPmDocToContent,
  convertHeaderFooterToContent,
} from "@stll/folio-core/layout-bridge/convert/headerFooterLayout";
import {
  type ColumnLayout,
  resolveSectionHeaderFooterRefs,
} from "@stll/folio-core/layout-engine";
import type {
  FlowBlock,
  FootnoteContent,
  HeaderFooterContent,
  Layout,
  Measure,
} from "@stll/folio-core/layout-engine/types";
import {
  LayoutPainter,
  releaseDisplayPageResources,
} from "@stll/folio-core/layout-painter";
import type { FootnoteRenderItem } from "@stll/folio-core/layout-painter/renderPage";
import type { DisplayMode } from "@stll/folio-core/managers/EditorModeManager";
import { LayoutSelectionGate } from "@stll/folio-core/paged-layout/LayoutSelectionGate";
import {
  getMargins,
  getPageSize,
  twipsToPixels,
} from "@stll/folio-core/paged-layout/sectionGeometry";
import type { HistoryShortcutOwner } from "@stll/folio-core/prosemirror/extensions/core/historyCommands";
import { ExtensionManager } from "@stll/folio-core/prosemirror/extensions/ExtensionManager";
import { createStarterKit } from "@stll/folio-core/prosemirror/extensions/StarterKit";
import type { CommandMap } from "@stll/folio-core/prosemirror/extensions/types";
import { createTemplateDirectivesPlugin } from "@stll/folio-core/prosemirror/plugins/templateDirectives";
import { createTemplatePreviewValuesPlugin } from "@stll/folio-core/prosemirror/plugins/templatePreviewValues";
import type {
  TemplateSlashMenuKeyAction,
  TemplateSlashMenuState,
} from "@stll/folio-core/prosemirror/plugins/templateSlashMenu";
import { templateSlashMenuPlugin } from "@stll/folio-core/prosemirror/plugins/templateSlashMenu";
import type { FolioAutocompleteState } from "@stll/folio-core/types/autocomplete";
import type { Footnote } from "@stll/folio-core/types/content";
import type {
  Document,
  HeaderFooter,
  SectionProperties,
} from "@stll/folio-core/types/document";
import {
  readModel,
  type ReadonlyDocument,
} from "@stll/folio-core/types/documentModel";
import type { FolioDerivedFields } from "@stll/folio-core/types/fields";
import type { DocxInput } from "@stll/folio-core/utils/docxInput";
import { resolveHeaderFooterContent } from "@stll/folio-core/utils/headerFooter";

import { rawDocument } from "../utils/rawDocument";
import {
  VUE_LAYOUT_INPUT_KEYS,
  type VueLayoutInputKey,
} from "./layoutInputsInternal";
import { registerSourceWithdrawal } from "./sourceWithdrawal";
import { useVisualLineNavigation } from "./useVisualLineNavigation";

// ============================================================================
// CONSTANTS (mirror React PagedEditor.tsx)
// ============================================================================

const DEFAULT_PAGE_GAP = 24;
const DEFAULT_SUGGESTION_AUTHOR = "User";

type HfPmsHandle = Pick<HeaderFooterEditorManager, "getView"> | null;

// ============================================================================
// HELPERS (ported from React PagedEditor.tsx — pure, framework-neutral)
// ============================================================================

/** Column geometry from `<w:cols>` (twips → px). */
function getColumns(
  sectionProps: SectionProperties | null | undefined,
): ColumnLayout | undefined {
  const count = sectionProps?.columnCount ?? 1;
  if (count <= 1) {
    return undefined;
  }
  const gap = twipsToPixels(sectionProps?.columnSpace ?? 720);
  const cols: ColumnLayout = {
    count,
    gap,
    equalWidth: sectionProps?.equalWidth ?? true,
  };
  if (sectionProps?.separator !== undefined) {
    cols.separator = sectionProps.separator;
  }
  return cols;
}

/**
 * Source HeaderFooterContent for the painter from a persistent hidden HF
 * EditorView when one exists (keeps the painter in lockstep with live PM
 * edits), otherwise straight from the HeaderFooter document blocks.
 */
function renderHfFromContentOrPm(
  hf: HeaderFooter | null | undefined,
  rId: string | null | undefined,
  hfPMs: HfPmsHandle,
  contentWidth: number,
  metrics: HeaderFooterMetrics,
  options: ConvertHeaderFooterOptions,
): HeaderFooterContent | undefined {
  if (!hf) {
    return undefined;
  }
  const optsWithRId: ConvertHeaderFooterOptions = rId
    ? { ...options, rId }
    : options;
  const view = rId ? hfPMs?.getView(rId) : null;
  if (view) {
    return convertHeaderFooterPmDocToContent(
      view.state.doc,
      contentWidth,
      metrics,
      optsWithRId,
    );
  }
  return convertHeaderFooterToContent(hf, contentWidth, metrics, optsWithRId);
}

function renderHeaderFooterContentByRId(
  source: Map<string, HeaderFooter> | undefined,
  hfPMs: HfPmsHandle,
  contentWidth: number,
  metrics: HeaderFooterMetrics,
  options: ConvertHeaderFooterOptions,
): Map<string, HeaderFooterContent> | undefined {
  if (!source || source.size === 0) {
    return undefined;
  }
  const rendered = new Map<string, HeaderFooterContent>();
  for (const [rId, hf] of source) {
    const content = renderHfFromContentOrPm(
      hf,
      rId,
      hfPMs,
      contentWidth,
      metrics,
      options,
    );
    if (content) {
      rendered.set(rId, content);
    }
  }
  return rendered.size > 0 ? rendered : undefined;
}

/** Build per-page footnote render items from the page → footnote-id mapping. */
function buildFootnoteRenderItems(
  pageFootnoteMap: Map<number, number[]>,
  footnoteContentMap: Map<number, FootnoteContent>,
  doc: Document | null,
): Map<number, FootnoteRenderItem[]> {
  const result = new Map<number, FootnoteRenderItem[]>();
  if (!doc || !doc.package.footnotes) {
    return result;
  }

  const fnLookup = new Map<number, Footnote>();
  for (const fn of doc.package.footnotes) {
    if (fn.noteType && fn.noteType !== "normal") {
      continue;
    }
    fnLookup.set(fn.id, fn);
  }

  for (const [pageNumber, footnoteIds] of pageFootnoteMap) {
    const items: FootnoteRenderItem[] = [];
    for (const fnId of footnoteIds) {
      const fn = fnLookup.get(fnId);
      if (!fn) {
        continue;
      }
      const content = footnoteContentMap.get(fnId);
      items.push({
        displayNumber: content?.displayNumber ?? "",
        noteId: fnId,
        text: getFootnoteText(fn),
        ...(content
          ? {
              content: {
                blocks: content.blocks,
                measures: content.measures,
                height: content.height,
              },
            }
          : {}),
      });
    }
    if (items.length > 0) {
      result.set(pageNumber, items);
    }
  }
  return result;
}

const VALID_HIGHLIGHT_COLORS = new Set([
  "black",
  "blue",
  "cyan",
  "darkBlue",
  "darkCyan",
  "darkGray",
  "darkGreen",
  "darkMagenta",
  "darkRed",
  "darkYellow",
  "green",
  "lightGray",
  "magenta",
  "none",
  "red",
  "white",
  "yellow",
]);

/** Diagnostic string listing highlight marks the painter would reject. */
function describeInvalidHighlightMarks(doc: EditorState["doc"]): string {
  const invalidHighlights: string[] = [];
  const visit = (node: EditorState["doc"], path: string): void => {
    for (const [index, mark] of node.marks.entries()) {
      if (
        mark.type.name === "highlight" &&
        !VALID_HIGHLIGHT_COLORS.has(String(mark.attrs["color"]))
      ) {
        invalidHighlights.push(
          `${path}.marks[${index}]=${JSON.stringify(mark.attrs)}`,
        );
      }
    }
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    node.forEach((child, _offset, index) => {
      visit(child, `${path}.content[${index}]`);
    });
  };
  visit(doc, "doc");
  return invalidHighlights.join("; ");
}

// ============================================================================
// COMPOSABLE
// ============================================================================

export type UseDocxEditorOptions = {
  /** Container element that hosts the off-screen ProseMirror editor. */
  hiddenContainer: Ref<HTMLElement | null>;
  /** Optional separate host for persistent header/footer ProseMirror views. */
  hiddenHeaderFooterContainer?: Ref<HTMLElement | null>;
  /** Visible host for the active footnote or endnote ProseMirror story. */
  noteEditorContainer?: Ref<HTMLElement | null>;
  /** Container element the paginated pages are painted into. */
  pagesContainer: Ref<HTMLElement | null>;
  /** Whether the editor is read-only. Reactive. */
  readOnly?: MaybeRefOrGetter<boolean>;
  /** Gap between pages in pixels. */
  pageGap?: number;
  /** Whether to paint each page's effective body-content boundary. Reactive. */
  pageRenderer?: MaybeRefOrGetter<PageRendererName | undefined>;
  openingPreview?: () => ((preview: HTMLDivElement) => void) | undefined;
  /**
   * The review view the body is laid out for (`all-markup` by default). A view
   * other than All Markup lays out the text it shows. Reactive.
   */
  markupView?: MaybeRefOrGetter<DisplayMode>;
  /** Paint comment highlights in All Markup. Defaults to true. Reactive. */
  showCommentHighlights?: MaybeRefOrGetter<boolean>;
  /** Localised text for a `w:altChunk` that has no text of its own to show. */
  altChunkMarkerText?: MaybeRefOrGetter<string>;
  showMarginGuides?: MaybeRefOrGetter<boolean | undefined>;
  /** CSS color used for margin guides. Reactive. */
  marginGuideColor?: MaybeRefOrGetter<string | undefined>;
  /** Password for Agile-encrypted .docx files (Office 2010+). Reactive. */
  password?: MaybeRefOrGetter<string | undefined>;
  requestPassword?: RequestPassword | undefined;
  /**
   * Editor mode. `'suggesting'` sets the canonical session's mode so typed
   * text becomes tracked changes. Reactive — flip at runtime.
   */
  editorMode?: MaybeRefOrGetter<"editing" | "suggesting" | "viewing">;
  /** Author name attached to tracked changes minted in suggesting mode. */
  author?: MaybeRefOrGetter<string>;
  /** External ProseMirror plugins supplied by the host app. */
  externalPlugins?: readonly Plugin[];
  /** Who answers the undo and redo keys. Read once, when the editor is created. */
  historyShortcuts?: HistoryShortcutOwner;
  /** A canonical commit was published, with what it did to the undo history. */
  onCanonicalHistory?: (effect: CanonicalHistoryEffect) => void;
  /** A peer's edit dropped local history steps, counted from the bottom. */
  onCanonicalHistoryDrop?: (drop: CanonicalHistoryDrop) => void;
  /** A paste put something else in place of content it could not keep. */
  onCanonicalPasteWarnings?: (
    warnings: readonly CanonicalPasteWarning[],
  ) => void;
  /** Reactive collaboration: the room the session joins. */
  collaboration?: MaybeRefOrGetter<CanonicalRoomCollaboration | undefined>;
  /** Defer mounting the hidden EditorView until after the first painted page. */
  deferView?: MaybeRefOrGetter<boolean>;
  /** Outer editor container for capture-phase deferred view mount listeners. */
  interactionContainer?: MaybeRefOrGetter<EventTarget | null | undefined>;
  /** The terms the editor highlights in the shown text; none when unset. */
  getAnonymizationTerms?: () => readonly FolioAnonymizationTerm[] | undefined;
  /** The fields whose display text the host derives; none when unset. */
  getDerivedFields?: () => FolioDerivedFields | undefined;
  /**
   * Install the template-directive + slash-menu plugins so `{{...}}` markers are
   * scanned and the `/` trigger is active. Reactive: toggling reconfigures the
   * live view's plugin set. Off for ordinary documents; on for the template
   * editor. Mirrors React's `showTemplateDirectives` plugin gate.
   */
  showTemplateDirectives?: MaybeRefOrGetter<boolean | undefined>;
  /** Fires when the slash-menu trigger opens, its query changes, or it closes. */
  onSlashMenuChange?: (state: TemplateSlashMenuState) => void;
  /** Resolves a navigation/commit key while the slash menu is open. */
  onSlashMenuKeyAction?: (action: TemplateSlashMenuKeyAction) => boolean;
  /** Called after each change of the inline suggestion, including view teardown. */
  onAutocompleteChange?: (state: FolioAutocompleteState) => void;
  /**
   * Callback on document change (debounced PM → Document model conversion).
   * A change not yet reported when the editor closes or another document
   * opens goes to `onUnreportedChange` instead.
   */
  onChange?: (doc: Document) => void;
  /**
   * Callback for such a change, before the document goes. `source` is what the
   * document was loaded from. An error it throws goes to `onError`.
   */
  onUnreportedChange?:
    | ((change: { document: Document; source: DocxInput | Document }) => void)
    | undefined;
  /** Callback on parse / layout / lifecycle error. */
  onError?: (error: Error) => void;
  /** Callback on every selection-bearing transaction. */
  onSelectionUpdate?: (state: EditorState) => void;
  /** Callback when the hidden EditorView is created or torn down. */
  onEditorViewReady?: (view: EditorView | null) => void;
  /** Fires when the editor receives a copy event. */
  onCopy?: () => void;
  /** Fires when an editable editor receives a cut event. */
  onCut?: () => void;
  /** Fires when an editable editor receives a paste event. */
  onPaste?: () => void;
  /** Callback when a read-only user action would mutate the document. */
  onReadOnlyEditAttempt?: () => void;
  /**
   * Operational flags for the save path. Selective save is on by default —
   * a save always succeeds, falling back to a full repack whenever the
   * patch-safety checks refuse. Pass `{ selectiveSave: false }` to always
   * full-repack. The tripwire mode stays off by default. Reactive — read
   * fresh on each `save()`. Mirrors React's `featureFlags`.
   */
  featureFlags?: MaybeRefOrGetter<FolioSelectiveSaveFlags | undefined>;
  /**
   * Fired with the structured selective-vs-full comparison after a save when
   * {@link FolioSelectiveSaveFlags.selectiveSaveTripwire} is on. Observability
   * only — never blocks or poisons the save. Mirrors React's callback.
   */
  onSelectiveSaveTripwire?: ((result: TripwireResult) => void) | undefined;
};

export type HeaderFooterSelectionState = {
  from: number;
  kind: HeaderFooterPartKind;
  rId: string;
  to: number;
};

export type UseDocxEditorReturn = {
  setEmbeddedFontFamilies: (
    families: ReadonlyMap<string, string> | null,
  ) => void;
  /** The headless controller (imperative API + layout access + events). */
  editor: FolioEditor;
  /** Off-screen ProseMirror EditorView, or null before mount. */
  editorView: Ref<EditorView | null>;
  /** Latest editor state, updated on each transaction. */
  editorState: Ref<EditorState | null>;
  /** Remote collaborative cursors decoded into body ProseMirror positions. */
  remoteSelections: Ref<HiddenProseMirrorRemoteSelection[]>;
  /** Selection in the currently active persistent header/footer view. */
  headerFooterSelection: Ref<HeaderFooterSelectionState | null>;
  /** The note story currently open in the visible note editor. */
  activeNoteStory: Ref<NoteStoryKey | null>;
  /** True once the hidden view is mounted and a document is loaded. */
  isReady: Ref<boolean>;
  /**
   * True when the live PM state has doc edits not yet committed by `save()`.
   * Set on every doc-changing transaction, cleared on a successful host-facing
   * save and on document load/swap. Controller serialization through
   * `editor.getDocx()` does not clear it. Backs the ref API's
   * `hasPendingChanges` (OR-ed with the comment-list dirty flag).
   */
  isDirty: Ref<boolean>;
  /** Last parse error message, or null if the most recent load succeeded. */
  parseError: Ref<string | null>;
  /** Computed page layout, or null before first paint. */
  layout: Ref<Layout | null>;
  /**
   * The document model the editor holds, to derive toolbar and overlay state
   * from: in a canonical session the session's own document, replaced on each
   * edit (read it, never hand it out); otherwise the document the last change
   * notification wrote back. Reading it never builds a document.
   */
  modelDocument: Readonly<Ref<ReadonlyDocument | null>>;
  /**
   * The session's own document in a canonical session, read without a copy
   * (read it, never write it); otherwise null.
   */
  readDocumentModel: () => ReadonlyDocument | null;
  preparePrint: PreparePrint;
  /**
   * The bytes the current document was loaded from: replaced when a document
   * is loaded or set, never by an edit.
   */
  sourceBuffer: Readonly<Ref<ArrayBuffer | null>>;
  /** Changes with every document loaded or set, equal ones too; never by an edit. */
  loadSequence: Readonly<Ref<number>>;
  /**
   * Width in pixels of the first section's text column, for the hidden editor
   * to lay out its content at; 0 before the first layout pass.
   */
  hiddenEditorWidth: Ref<number>;
  /** Flow blocks from the latest layout pass — the range-projection fallback. */
  blocks: Ref<FlowBlock[]>;
  /** Measures from the latest layout pass — the range-projection fallback. */
  measures: Ref<Measure[]>;
  /** Gate that schedules overlay work only after the matching layout paint. */
  syncCoordinator: LayoutSelectionGate;
  /** Load a DOCX from a binary buffer / Blob / File. */
  loadBuffer: (buffer: DocxInput) => Promise<void>;
  /** Load an already-parsed `Document` directly. */
  loadDocument: (doc: Document) => void;
  /** Cancel an active or waiting document load. */
  cancelLoad: () => void;
  /** True when the last load ended by cancellation without an open document. */
  loadCancelled: Ref<boolean>;
  /** Serialize the current document to a DOCX blob. */
  save: (options?: FolioSaveOptions) => Promise<Blob | null>;
  /**
   * Build a copy of the current document, in time proportional to its size.
   * For a host that owns the result; derived state reads `modelDocument`.
   */
  getDocument: () => Document | null;
  /**
   * The current document for a reader, never copied: what `getDocument`
   * copies. In a canonical session it is `readDocumentModel`'s, the session's
   * own document; otherwise the document built from the editor state. Read
   * it, never write it or hand it on.
   */
  readDocument: () => ReadonlyDocument | null;
  /**
   * Replace the document with `doc`, as `loadDocument` does: the editor opens
   * it in a new session, so its undo history starts over.
   */
  setDocument: (doc: Document) => void;
  /** Resolve a persistent header/footer EditorView by relationship id. */
  getHeaderFooterView: (rId: string) => EditorView | null;
  insertHeaderFooterPageField: HeaderFooterEditorManager["insertPageField"];
  /** Synchronize persistent header/footer views after a document-model change. */
  syncHeaderFooterViews: () => void;
  /** Open an existing footnote or endnote story. */
  openNoteStory: (story: NoteStoryKey) => void;
  /** Close the visible note-story editor. */
  closeNoteStory: () => void;
  /** Resolve the active note-story view. */
  getActiveNoteView: () => EditorView | null;
  /** Access the extension command map for invoking marks / nodes / features. */
  getCommands: () => CommandMap;
  /** Focus the hidden ProseMirror view. */
  focus: () => void;
  /** Force a re-layout without a doc change (e.g. after page-setup edits). */
  reLayout: () => void;
  /** Destroy the editor view and clean up listeners. */
  destroy: () => void;
};

export function useDocxEditor(
  options: UseDocxEditorOptions,
): UseDocxEditorReturn {
  const {
    hiddenContainer,
    hiddenHeaderFooterContainer,
    noteEditorContainer,
    pagesContainer,
    readOnly: hostReadOnly = false,
    pageGap = DEFAULT_PAGE_GAP,
    pageRenderer,
    openingPreview,
    markupView = "all-markup",
    showCommentHighlights = true,
    altChunkMarkerText,
    showMarginGuides,
    marginGuideColor,
    password,
    editorMode,
    author,
    externalPlugins = [],
    historyShortcuts = "editor",
    onCanonicalHistory,
    onCanonicalHistoryDrop,
    onCanonicalPasteWarnings,
    collaboration,
    deferView = false,
    interactionContainer,
    getAnonymizationTerms,
    getDerivedFields,
    showTemplateDirectives,
    onSlashMenuChange,
    onSlashMenuKeyAction,
    onChange,
    onError,
    onSelectionUpdate,
    onEditorViewReady,
    onCopy,
    onCut,
    onPaste,
    onReadOnlyEditAttempt,
    featureFlags,
    onSelectiveSaveTripwire,
  } = options;
  const headerFooterHost = hiddenHeaderFooterContainer ?? hiddenContainer;
  const getSuggestionAuthor = () =>
    toValue(author) ?? DEFAULT_SUGGESTION_AUTHOR;

  // ---- Reactive state -----------------------------------------------------
  // `docModel` (not `document`) so the global `document` stays reachable for the
  // FontFaceSet probe + DOM host lookups.
  const docModel = shallowRef<ReadonlyDocument | null>(null);
  const protectedView = computed(
    () => docModel.value !== null && isProtectedDocument(docModel.value),
  );
  const readOnly = computed(() => protectedView.value || toValue(hostReadOnly));
  /** The model's styles, for a reader that takes plain style definitions. */
  const readModelStyles = () => {
    const model = docModel.value;
    return (model && readModel(model).package.styles) ?? null;
  };
  const sourceBuffer = shallowRef<ArrayBuffer | null>(null);
  // Per-load identity, also for the hidden-editor manager: advanced on every
  // document swap, unchanged across internal edits.
  const loadSequence = ref(0);
  let destroyed = false;
  /** What the open document was loaded from; null before the first. */
  let openedSource: DocxInput | Document | null = null;
  /** The opened document's first layout, until its pages are painted. */
  const openingLayout = createOpeningLayout();
  const editorView = shallowRef<EditorView | null>(null);
  const editorState = shallowRef<EditorState | null>(null);
  const canonicalRoom = (): CanonicalRoomCollaboration | undefined =>
    protectedView.value ? undefined : toValue(collaboration);
  const remoteSelections = shallowRef<HiddenProseMirrorRemoteSelection[]>([]);
  const headerFooterSelection = shallowRef<HeaderFooterSelectionState | null>(
    null,
  );
  const activeNoteStory = shallowRef<NoteStoryKey | null>(null);
  const layout = shallowRef<Layout | null>(null);
  const hiddenEditorWidth = ref(0);
  // Latest flow blocks + measures — the range-projection fallback (off-screen /
  // not-yet-painted ranges) needs them; the primary DOM-rect path does not.
  const blocks = shallowRef<FlowBlock[]>([]);
  const measures = shallowRef<Measure[]>([]);
  const isReady = ref(false);
  const parseError = ref<string | null>(null);
  // "Live PM state has edits not yet committed by a host-facing save" flag,
  // backing `hasPendingChanges`. Set on every doc-changing transaction (the
  // same signal that drives the debounced writeback/`onChange`) and cleared on
  // a successful `save()` and on document load/swap. Controller serialization
  // alone leaves it intact.
  const isDirty = ref(false);
  // The model is never handed out: a host gets a copy it owns.
  const cloneForHost = (document: ReadonlyDocument) =>
    cloneDocumentWithParagraphPropertySources(document);
  // A settled change hands the host one copy of the model, in both sessions;
  // both change listeners are the host's, so they share it.
  const notifyHosts = (model: ReadonlyDocument) => {
    if (!onChange) {
      emitter.emitLazy("docChange", () => cloneForHost(model));
      return;
    }
    const forHosts = cloneForHost(model);
    onChange(forHosts);
    emitter.emit("docChange", forHosts);
  };
  // ---- Long-lived controller singletons -----------------------------------
  // One ExtensionManager owns the schema + plugins + commands for the body view.
  const extensionManager = new ExtensionManager(
    createStarterKit({ historyShortcuts }),
  );
  extensionManager.buildSchema();
  extensionManager.initializeRuntime();

  // Template-directive scan + slash-menu trigger. Installed only when
  // `showTemplateDirectives` is on (see `buildExternalPlugins`).
  // Preview plugin is inert until values are pushed.
  const templateDirectivesPlugin = createTemplateDirectivesPlugin();
  const templateSlashMenu = templateSlashMenuPlugin({
    onChange: (state) => onSlashMenuChange?.(state),
    onKeyAction: (action) => onSlashMenuKeyAction?.(action) ?? false,
  });
  const templatePreviewPlugin = createTemplatePreviewValuesPlugin();

  const templatePluginsEnabled = (): boolean =>
    toValue(showTemplateDirectives) === true;

  // Plugin list installed on every (re)created hidden-editor state: host and
  // collaboration plugins, then inert feature decorations. The template
  // directive/slash-menu pair remains feature-gated.
  function buildExternalPlugins(): Plugin[] {
    return [
      ...externalPlugins,
      ...(templatePluginsEnabled()
        ? [templateDirectivesPlugin, templateSlashMenu]
        : []),
      templatePreviewPlugin,
    ];
  }

  // A refused document has only the state it was last laid out from.
  const readLayoutState = (): EditorState | null =>
    editorView.value?.state ??
    manager.readCurrentState() ??
    session.lastEditorState;

  const emitter = createFolioEditorEmitter();
  const syncCoordinator = new LayoutSelectionGate();
  const session = createLayoutSession();
  // One per editor: a layout run that lacked a hyphenation dictionary re-runs
  // when it loads (the load already invalidated measured paragraphs) or
  // reports the failure once. Mirrors React's PagedEditor.
  const hyphenationReadiness = createHyphenationReadiness({
    relayout: () => {
      const state = readLayoutState();
      if (state) {
        runLayoutPipeline(state, { reason: "hyphenation-ready" });
      }
    },
    onError: (error) => onError?.(error),
  });
  onScopeDispose(hyphenationReadiness.cancel);
  // Re-layout when a face loads that the committed layout measured without,
  // such as a `unicode-range` subset fetched once painted text first needed
  // it. Mirrors React's PagedEditor.
  onScopeDispose(
    watchLayoutFontLoads({
      measuredFontSet: () => session.lastMeasureInputs?.fontSet ?? null,
      relayout: () => {
        if (openingLayout.isPending()) {
          return;
        }
        const state = readLayoutState();
        if (state) {
          runLayoutPipeline(state, { reason: "font-ready" });
        }
      },
    }),
  );
  const painter = new LayoutPainter({ pageGap, showShadow: true });
  const headerFooterManager = createHeaderFooterEditorManager({
    getHost: () => headerFooterHost.value,
    getReadOnly: () => toValue(readOnly),
    getCanonicalApi: () => manager.api,
    readCanonicalDocument: () => manager.readCanonicalDocument(),
    // The editor shows the catalog's notice for it, as for the body.
    onSessionRefusal: (message, ground, error) => {
      onError?.(error ?? new CanonicalSessionRefusalError({ ground, message }));
    },
    getStyles: readModelStyles,
    onTransaction: ({ rId, kind, view, docChanged, selectionChanged }) => {
      if (docChanged) {
        isDirty.value = true;
        scheduler.schedule();
      }
      if (docChanged || selectionChanged) {
        const { from, to } = view.state.selection;
        headerFooterSelection.value = { from, kind, rId, to };
        onSelectionUpdate?.(view.state);
        emitter.emit("selectionChange", { from, to });
      }
      syncCoordinator.requestRender();
    },
  });
  const noteEditorManagerHolder: { current: NoteEditorManager | null } = {
    current: null,
  };
  const noteEditorManager = createNoteEditorManager({
    getHost: () => noteEditorContainer?.value ?? null,
    getReadOnly: () => toValue(readOnly),
    getCanonicalApi: () => manager.api,
    readCanonicalDocument: () => manager.readCanonicalDocument(),
    // The editor shows the catalog's notice for it, as for the body.
    onSessionRefusal: (message, ground, error) => {
      onError?.(error ?? new CanonicalSessionRefusalError({ ground, message }));
    },
    getStyles: readModelStyles,
    onTransaction: ({ docChanged, selectionChanged, view }) => {
      if (docChanged) {
        isDirty.value = true;
        const current = docModel.value;
        if (current) {
          docModel.value = manager.readCanonicalDocument() ?? current;
          // The host hears of a note edit once it settles, as of a body edit.
          scheduleNoteChangeNotification();
        }
        scheduler.schedule();
      }
      if (docChanged || selectionChanged) {
        onSelectionUpdate?.(view.state);
        const { from, to } = view.state.selection;
        emitter.emit("selectionChange", { from, to });
      }
    },
  });
  noteEditorManagerHolder.current = noteEditorManager;

  const syncSecondaryStoryEditors = (): void => {
    headerFooterManager.sync();
    noteEditorManager.sync();
  };

  // ---- Layout pipeline ----------------------------------------------------

  /** The parts of one finished pass, which field updates read together. */
  let laidOutFlow: LaidOutFlow | null = null;

  function applyOutcome(outcome: LayoutOutcome): void {
    if (outcome.layout) {
      layout.value = outcome.layout;
      laidOutFlow =
        outcome.blocks && outcome.measures
          ? {
              layout: outcome.layout,
              blocks: outcome.blocks,
              measures: outcome.measures,
            }
          : null;
    }
    if (outcome.blocks) {
      blocks.value = outcome.blocks;
    }
    if (outcome.measures) {
      measures.value = outcome.measures;
    }
    if (outcome.blockLookup) {
      painter.setBlockLookup(outcome.blockLookup);
    }
    if (outcome.layout) {
      emitter.emit("layoutComplete", outcome.layout);
    }
  }

  function reportLayoutOutcome(
    outcome: "painted" | "waiting" | "failed",
    stage: FirstPaintStage = "firstPaint",
  ): void {
    switch (outcome) {
      case "painted":
        if (manager.readCurrentState() !== null) {
          isReady.value = true;
        }
        manager.notifyFirstPaint(stage);
        return;
      case "failed":
        // The view mounts next, and its mount sets isReady.
        manager.notifyLayoutFailed();
        return;
      case "waiting":
        return;
    }
  }

  const readDisplayListPainter = createDisplayListPainterLoader({
    onReady: () => {
      if (destroyed || toValue(pageRenderer) !== PAGE_RENDERER.displayList)
        return;
      const state = readLayoutState();
      if (state) runLayoutPipeline(state, { reason: "layout-input" });
    },
    onError: (error) => {
      if (!destroyed && toValue(pageRenderer) === PAGE_RENDERER.displayList) {
        reportLayoutOutcome("failed");
        onError?.(error);
      }
    },
  });

  /**
   * Assemble the compute deps from current reactive state and run the shared
   * layout pipeline (blocks → measure → layout → paint). All values are read
   * fresh here, so there is no stale-closure risk (the pipeline treats them as
   * plain inputs, matching the React adapter).
   */
  function runLayoutPipeline(
    state: EditorState,
    runOptions: LayoutRunOptions = {},
    preview?: typeof runLayoutPipelineCompute,
  ): void {
    if (openingLayout.isPending() && !preview) {
      reportLayoutOutcome("waiting");
      return;
    }
    const selectedRenderer = toValue(pageRenderer);
    const displayListPagePainter =
      selectedRenderer === PAGE_RENDERER.displayList
        ? readDisplayListPainter()
        : undefined;
    if (
      selectedRenderer === PAGE_RENDERER.displayList &&
      !displayListPagePainter
    ) {
      reportLayoutOutcome("waiting");
      return;
    }
    const container = pagesContainer.value;
    // The pipeline paints into an HTMLDivElement; narrow without a cast so a
    // non-div host (or a not-yet-mounted ref) simply computes without painting.
    const paintTarget = container instanceof HTMLDivElement ? container : null;

    const model = docModel.value;
    // The pipeline takes the model as it is; the section, style and
    // header/footer readers below take plain values, so they read it through
    // `readModel`.
    const plain = model && readModel(model);
    const body = plain?.package.document;
    // Lead geometry from the first section; trailing section falls back to the
    // body's final section properties. Mirrors the React split.
    const sectionProps =
      body?.sections?.[0]?.properties ?? body?.finalSectionProperties ?? null;

    const pageSize = getPageSize(sectionProps);
    const margins = getMargins(sectionProps, model?.package.settings);
    const columns = getColumns(sectionProps);
    const contentWidth = pageSize.w - margins.left - margins.right;
    hiddenEditorWidth.value = contentWidth;
    const styles = plain?.package.styles ?? null;
    const theme = model?.package.theme ?? null;
    const defaultTabStop = model?.package.settings?.defaultTabStop;
    const mirrorMargins = model?.package.settings?.mirrorMargins === true;
    const hf = resolveHeaderFooterContent(plain?.package);

    try {
      const outcome = (preview ?? runLayoutPipelineCompute)<HfPmsHandle>(
        {
          contentWidth,
          columns,
          pageSize,
          margins,
          pageGap,
          showMarginGuides: toValue(showMarginGuides) === true,
          marginGuideColor: toValue(marginGuideColor),
          ...(displayListPagePainter ? { displayListPagePainter } : {}),
          syncCoordinator,
          headerContent: hf.headerContent,
          footerContent: hf.footerContent,
          firstPageHeaderContent: hf.firstPageHeaderContent,
          firstPageFooterContent: hf.firstPageFooterContent,
          headerContentRId: hf.activeHeaderRId,
          footerContentRId: hf.activeFooterRId,
          firstPageHeaderContentRId: hf.activeFirstHeaderRId,
          firstPageFooterContentRId: hf.activeFirstFooterRId,
          sectionHeaderFooterRefs: resolveSectionHeaderFooterRefs(plain),
          theme,
          sectionProperties: sectionProps,
          document: model,
          defaultTabStop,
          mirrorMargins,
          styles,
          layout: layout.value,
          hfPMs: headerFooterManager,
          painter,
          pagesContainer: paintTarget,
          session,
          renderHfFromContentOrPm,
          renderHeaderFooterContentByRId,
          readFontSetSignature,
          buildFootnoteRenderItems,
          describeInvalidHighlightMarks,
          emptyTemplatePreviewEntries: NO_TEMPLATE_PREVIEW.entries,
          emptyTemplatePreviewHidden: NO_TEMPLATE_PREVIEW.hidden,
          hyphenationReadiness,
          markupView: toValue(markupView),
          showCommentHighlights: toValue(showCommentHighlights),
          ...(altChunkMarkerText === undefined
            ? {}
            : { altChunkMarkerText: toValue(altChunkMarkerText) }),
        },
        state,
        runOptions,
      );
      if (!preview) {
        applyOutcome(outcome);
        reportLayoutOutcome("painted", runOptions.firstPaintStage);
      }
    } catch (err) {
      const error = err instanceof Error ? err : new Error(String(err));
      // The full layout still follows a preview that failed.
      if (!preview) reportLayoutOutcome("failed");
      onError?.(error);
    }
  }

  // rAF-coalescing scheduler (shared with React via core). A burst of
  // keystrokes lays out once per frame instead of synchronously per keystroke.
  const scheduler = createLayoutScheduler({
    // The pass lays out the state the view holds when it runs, never the one a
    // transaction produced before a document load replaced it.
    readState: () => editorView.value?.state ?? null,
    runLayout: (state, runOptions) => runLayoutPipeline(state, runOptions),
    ...TRANSACTION_LAYOUT_TIMING,
    clock: browserClock,
  });
  const { handlePMKeyDown } = useVisualLineNavigation(pagesContainer, () => {
    openingLayout.finish();
    scheduler.flush();
  });
  watch(
    pagesContainer,
    (container, _previous, onCleanup) => {
      if (container)
        onCleanup(finishBeforePageInput(container, openingLayout.finish));
    },
    { immediate: true },
  );

  // ---- Debounced PM → Document writeback ----------------------------------

  const changeNotifiers = createDocumentChangeNotifiers({
    clock: browserClock,
    composingViews: () => {
      if (!manager.isCanonicalComposing()) return null;
      const headerFooter = headerFooterSelection.value;
      return [
        getActiveNoteView(),
        headerFooter && headerFooterManager.getView(headerFooter.rId),
        editorView.value,
      ];
    },
  });
  const documentChangeNotifier = changeNotifiers.create();

  function notifyDocumentChange(): void {
    if (!editorView.value || !docModel.value) {
      return;
    }
    try {
      const updated = manager.readCanonicalDocument();
      if (!updated) return;
      docModel.value = updated;
      syncSecondaryStoryEditors();
      noteChangeNotifier.cancel();
      notifyHosts(updated);
    } catch (err) {
      onError?.(err instanceof Error ? err : new Error(String(err)));
    }
  }

  // A note edit changes the model in place of a body build, so its settled
  // notification only copies the model; a body notification due by then
  // carries it instead.
  const noteChangeNotifier = changeNotifiers.create();

  function scheduleNoteChangeNotification(): void {
    noteChangeNotifier.schedule(() => {
      if (documentChangeNotifier.isPending()) return;
      const model = docModel.value;
      if (model) notifyHosts(model);
    });
  }

  /** The document is about to go: hand the host what it was not told. */
  function reportUnreportedChange(): void {
    // Read now: a host may start or stop listening.
    const report = options.onUnreportedChange;
    const source = openedSource;
    if (!report || source === null) return;
    changeNotifiers.finishComposition();
    if (!changeNotifiers.takePending()) return;
    const model = manager.readCanonicalDocument() ?? docModel.value;
    if (!model) return;
    callHost(
      () => report({ document: cloneForHost(model), source }),
      (error) => onError?.(error),
    );
  }

  // ---- Hidden-editor manager ----------------------------------------------
  // The off-screen EditorView lifecycle (create/destroy, editorProps, external-
  // document sync) lives in the framework-agnostic manager. This composable
  // supplies the ref getters + callbacks and drives it through its methods —
  // the Vue equivalent of React's HiddenProseMirror.

  const manager: HiddenEditorManager = createHiddenEditorManager({
    getHost: () => hiddenContainer.value,
    getDocument: () => docModel.value,
    getStyles: readModelStyles,
    getExtensionManager: () => extensionManager,
    getExternalPlugins: buildExternalPlugins,
    getAnonymizationTerms: () =>
      getAnonymizationTerms?.() ?? NO_ANONYMIZATION_TERMS,
    getDerivedFields: () => getDerivedFields?.(),
    getCanonicalRoom: canonicalRoom,
    getReadOnly: () => toValue(readOnly),
    getHistoryShortcuts: () => historyShortcuts,
    onCanonicalHistory: (effect) => onCanonicalHistory?.(effect),
    onCanonicalHistoryDrop: (drop) => onCanonicalHistoryDrop?.(drop),
    onCanonicalPasteWarnings: (warnings) =>
      onCanonicalPasteWarnings?.(warnings),
    getEditingMode: () => toValue(editorMode) ?? "editing",
    getSuggestionAuthor,
    onSessionRefusal: (message, ground, error) => {
      onError?.(error ?? new CanonicalSessionRefusalError({ ground, message }));
    },
    getDocumentIdentity: () => String(loadSequence.value),
    getDocumentContext: () => docModel.value,
    getLaidOutFlow: () =>
      laidOutFlow?.layout === layout.value ? laidOutFlow : null,
    onTransaction: handleTransaction,
    onCanonicalCompositionLayout: layoutCanonicalComposition,
    getEmbeddedFontFamilyMap: () => session.embeddedFontFamilyMap,
    onSelectionChange: (state) => {
      editorState.value = state;
      onSelectionUpdate?.(state);
      emitter.emit("selectionChange", {
        from: state.selection.from,
        to: state.selection.to,
      });
    },
    onKeyDown: handlePMKeyDown,
    onCopy: () => onCopy?.(),
    onCut: () => onCut?.(),
    onPaste: () => onPaste?.(),
    onReadOnlyEditAttempt: () => onReadOnlyEditAttempt?.(),
    onEditorViewReady: handleEditorViewReady,
    onEditorViewDestroy: () => {
      editorView.value = null;
      isReady.value = false;
      onEditorViewReady?.(null);
    },
    onRemoteSelectionsChange: (selections) => {
      remoteSelections.value = selections;
    },
    deferView: () =>
      toValue(deferView) &&
      pagesContainer.value !== null &&
      canonicalRoom() === undefined,
    getInteractionContainer: () => toValue(interactionContainer) ?? null,
  });

  const offAutocomplete = manager.api.autocomplete.subscribe((state) =>
    options.onAutocompleteChange?.(state),
  );

  // The room editor reports its peers' selections itself.
  watch(
    () => canonicalRoom(),
    () => {
      remoteSelections.value = [];
      manager.retryViewCreation();
      manager.syncExternalDocument();
    },
    { immediate: true },
  );

  let shownPreview = NO_TEMPLATE_PREVIEW;

  /** Follow the state's template preview; whether it needs other pages. */
  function followTemplatePreview(state: EditorState): boolean {
    const next = templatePreviewOf(state, shownPreview);
    if (next === shownPreview) return false;
    shownPreview = next;
    return needsTemplatePreviewLayout(session.lastTemplatePreview, next);
  }

  function handleTransaction(update: HiddenEditorTransactionUpdate): void {
    const { newState, docChanged } = update;
    editorState.value = newState;
    const previewNeedsLayout = followTemplatePreview(newState);
    if (docChanged) {
      // The model only reads the session's document, so it takes it without
      // a copy; hosts get theirs when the change is notified.
      const canonical = manager.readCanonicalDocument();
      if (canonical) {
        docModel.value = canonical;
        syncSecondaryStoryEditors();
      }
      isDirty.value = true;
      const current = syncCoordinator.isSafeToRender();
      syncCoordinator.incrementStateSeq();
      scheduler.schedule(
        current
          ? () => paintCommittedLine(pagesContainer.value, update)
          : undefined,
      );
      documentChangeNotifier.schedule(notifyDocumentChange);
    } else if (previewNeedsLayout) {
      scheduler.schedule();
    }
    syncCoordinator.requestRender();
  }

  /**
   * Lay out what the hidden view shows while a canonical composition grows or
   * after it ends, as an edit would, without reporting a document change: the
   * composition reaches the host once it commits.
   */
  function layoutCanonicalComposition(): void {
    const view = editorView.value;
    if (view) editorState.value = view.state;
    syncCoordinator.incrementStateSeq();
    scheduler.schedule();
    syncCoordinator.requestRender();
  }

  type BeginOpeningOptions = {
    state: EditorState;
    layOut: (state: EditorState, stage: FirstPaintStage) => void;
  };

  function beginOpening({ state, layOut }: BeginOpeningOptions) {
    openingLayout.open({
      documentIdentity: String(loadSequence.value),
      fonts: waitForInitialLayoutFonts(docModel.value, state.doc),
      preview: (finish) => {
        const show = openingPreview?.();
        // The view may have been typed in while the fonts loaded.
        const shown = readLayoutState() ?? state;
        if (!show || shown.doc.childCount < 2) return null;
        return stageOpening({
          show,
          run: (compute) => runLayoutPipeline(shown, {}, compute),
          finish,
          error: (error) => onError?.(error),
        });
      },
      layout: (stage) => {
        layOut(readLayoutState() ?? state, stage);
      },
    });
  }

  function handleEditorViewReady(view: EditorView): void {
    editorView.value = view;
    editorState.value = view.state;
    isReady.value = true;
    syncSecondaryStoryEditors();

    const focusReadyView = (): void => {
      // The body takes focus so the user can type at once, unless another
      // field holds it by the time the view mounts.
      if (toValue(readOnly)) return;
      requestAnimationFrame(() => {
        if (editorView.value !== view || view.hasFocus()) return;
        const ownerDoc = view.dom.ownerDocument;
        const active = ownerDoc.activeElement;
        const anotherFieldFocused =
          active !== null &&
          active !== ownerDoc.body &&
          active !== ownerDoc.documentElement &&
          !view.dom.contains(active);
        if (!anotherFieldFocused) {
          view.focus();
        }
      });
    };

    if (layout.value !== null && session.lastPmDoc?.eq(view.state.doc)) {
      // A wait begun again for these pages has nothing left to lay out.
      openingLayout.settle();
      syncCoordinator.requestRender();
      onEditorViewReady?.(view);
      focusReadyView();
      return;
    }

    beginOpening({
      state: view.state,
      layOut: (state) => {
        runLayoutPipeline(state, { reason: "initial" });
        syncCoordinator.requestRender();
      },
    });

    onEditorViewReady?.(view);
    focusReadyView();
  }

  // ---- Headless controller handle -----------------------------------------

  const documentIO = {
    getDocx: async (serializationOptions) => {
      const result = await serializeCurrentDocx(serializationOptions);
      if (result?.tripwireResult)
        onSelectiveSaveTripwire?.(result.tripwireResult);
      return result?.buffer ?? null;
    },
    loadDocument,
    loadDocx: loadBuffer,
  } satisfies FolioEditorDocumentIO;
  const editor: FolioEditor = createFolioEditor({
    getEditorApi: () => manager.api,
    getLayout: () => layout.value,
    runLayout: (state, runOptions) => {
      // The layout still to come is the one asked for.
      if (openingLayout.isPending()) openingLayout.finish();
      else runLayoutPipeline(state, runOptions);
    },
    getDocumentIO: () => documentIO,
    emitter,
  });
  const internalEditor: InternalFolioEditor =
    readInternalFolioEditor(editor) ??
    panic("Expected internal FolioEditor accessor");

  // ---- Editing-mode sync ---------------------------------------------------

  watch([() => toValue(editorMode), getSuggestionAuthor], () => {
    internalEditor.setCanonicalMode(
      toValue(editorMode) === "suggesting"
        ? { type: "suggesting", author: getSuggestionAuthor() }
        : { type: "editing" },
    );
  });

  // Keep the hidden view's editable() ARIA state in sync with readOnly.
  watch(
    () => toValue(readOnly),
    (isReadOnly) => {
      manager.syncEditable();
      if (isReadOnly) closeNoteStory();
      headerFooterManager.sync();
      noteEditorManager.sync();
    },
  );

  watch(templatePluginsEnabled, () => {
    if (editorView.value) manager.syncExternalDocument();
  });

  // ---- View lifecycle -----------------------------------------------------

  function mountView(): void {
    // Fresh boot: request creation once the host is present. The manager gates
    // creation on the host, so this is safe to call before the ref resolves.
    manager.ensureView();
  }

  function remountForNewDocument(): void {
    openingLayout.close(String(loadSequence.value));
    // A new document is a truly external swap: tear the view down and rebuild it
    // so the seed state + initial layout run fresh, and advance the load
    // identity the hidden-editor manager compares on its next sync. The freshly
    // loaded document has no unsaved edits yet (mirrors React clearing its dirty
    // signals on document reset).
    loadSequence.value += 1;
    // Keep the previous layout during parsing. Once a replacement commits,
    // the old pages no longer describe the document waiting for fonts.
    layout.value = null;
    session.lastEditorState = null;
    isReady.value = false;
    sourceBuffer.value = docModel.value?.originalBuffer ?? null;
    isDirty.value = false;
    headerFooterSelection.value = null;
    activeNoteStory.value = null;
    noteEditorManager.activate(null);
    scheduler.dispose();
    manager.destroyView();
    // An edit still unreported is dropped: the host has already chosen the
    // next document, and its `v-model` would take this one back in.
    // `onUnreportedChange` has had it before.
    changeNotifiers.cancelAll();
    const eager = !toValue(deferView) || canonicalRoom() !== undefined;
    if (eager) {
      manager.ensureView();
      syncSecondaryStoryEditors();
      manager.ensureView();
      if (!manager.getView()) {
        paintFromPrecomputedState();
      }
      return;
    }
    manager.prepareSession();
    syncSecondaryStoryEditors();
    if (pagesContainer.value !== null) {
      paintFromPrecomputedState();
    }
  }

  /**
   * Paint an initial layout from a precomputed hidden-editor state before the
   * EditorView mounts, so the document is visible on cold boot without waiting
   * for the host element. Mirrors React's pre-hidden initial-layout effect.
   */
  function paintFromPrecomputedState(): void {
    const model = docModel.value;
    if (!model) {
      return;
    }
    try {
      const preparedState = manager.prepareSession();
      const initialState =
        preparedState ??
        createHiddenEditorState({
          document: model,
          styles: readModel(model).package.styles ?? null,
          manager: extensionManager,
          externalPlugins: buildExternalPlugins(),
          reason: "mount",
        });
      editorState.value = initialState;
      beginOpening({
        state: initialState,
        layOut: (state, stage) => {
          runLayoutPipeline(state, {
            reason: "initial",
            firstPaintStage: stage,
          });
        },
      });
    } catch (err) {
      onError?.(err instanceof Error ? err : new Error(String(err)));
    }
  }

  // Recreate / repaint whenever the host mounts or the document identity flips.
  watch(
    [
      hiddenContainer,
      pagesContainer,
      headerFooterHost,
      ...(noteEditorContainer ? [noteEditorContainer] : []),
    ],
    () => {
      if (hiddenContainer.value && docModel.value && !manager.getView()) {
        if (
          !toValue(deferView) ||
          canonicalRoom() !== undefined ||
          manager.isViewRequested()
        ) {
          mountView();
        } else {
          manager.prepareSession();
          if (pagesContainer.value !== null && layout.value === null) {
            paintFromPrecomputedState();
          }
        }
      }
      syncSecondaryStoryEditors();
    },
    { flush: "post" },
  );

  // ---- Public loading API -------------------------------------------------

  // A load started later supersedes one still preparing its document.
  let loadGeneration = 0;
  const loadCancelled = ref(false);
  const prompt = new PasswordLoad();
  // The load asked for last. An encrypted file that did not open stays
  // "unopened": a password may still open it.
  let lastLoad: {
    source: DocxInput | Document;
    status: "unopened" | "settled";
  } | null = null;
  function startLoad(source: DocxInput | Document): number {
    lastLoad = { source, status: "unopened" };
    loadCancelled.value = false;
    parseError.value = null;
    return (loadGeneration += 1);
  }
  function settleLoad(): void {
    if (lastLoad) lastLoad.status = "settled";
  }
  /** The load ended without a document: the one open before, if any, stays. */
  function settleCancelledLoad(): void {
    settleLoad();
    parseError.value = null;
    isReady.value = manager.readCurrentState() !== null;
    loadCancelled.value = !isReady.value;
  }
  function cancelLoad(): void {
    prompt.cancel();
    loadGeneration += 1;
    if (lastLoad?.status === "unopened") settleCancelledLoad();
  }
  registerSourceWithdrawal(editor, (source) => {
    if (lastLoad?.source === source) cancelLoad();
  });
  // A simultaneous source change starts its own load before this retry.
  watch(
    () => toValue(password),
    (value) => {
      if (value === undefined) return;
      if (prompt.update) prompt.update(value);
      else if (prompt.waiting) void loadBuffer(prompt.waiting);
    },
    { flush: "post" },
  );
  type DocumentLoad = { generation: number; source: DocxInput | Document };

  async function loadBuffer(buffer: DocxInput): Promise<void> {
    if (destroyed) return;
    const generation = startLoad(buffer);
    isReady.value = false;
    try {
      const opened = await prompt.open(buffer, {
        password: toValue(password),
        requestPassword: options.requestPassword,
      });
      if (generation !== loadGeneration) return;
      if (!opened) {
        settleCancelledLoad();
        return;
      }
      if (opened.isErr()) throw opened.error;
      commitLoadedDocument(opened.value.document, {
        generation,
        source: buffer,
      });
    } catch (err) {
      if (generation !== loadGeneration) return;
      const error = err instanceof Error ? err : new Error(String(err));
      const isEncrypted = error instanceof DocxEncryptionError;
      if (!isEncrypted) settleLoad();
      if (docModel.value && isEncrypted)
        isReady.value = manager.readCurrentState() !== null;
      else {
        isReady.value = false;
        parseError.value = error.message;
      }
      onError?.(error);
    }
  }

  function loadDocument(doc: Document): void {
    if (destroyed) return;
    // A host's document may hold reactive proxies; the model is its raw
    // data, which the copies the host is handed can clone.
    const raw = rawDocument(doc);
    // Throws on a malformed model, before it could supersede a running load.
    const hasIds = holdsUniqueParagraphIds(raw);
    prompt.cancel();
    const generation = startLoad(doc);
    if (hasIds) {
      commitLoadedDocument(raw, { generation, source: doc });
      return;
    }
    // A canonical session opens the model with the paragraph ids the byte
    // path establishes for it.
    void loadCanonicalDocument(raw, { generation, source: doc });
  }

  async function loadCanonicalDocument(
    doc: Document,
    load: DocumentLoad,
  ): Promise<void> {
    const prepared = await prepareCanonicalDocumentInput(doc);
    if (load.generation !== loadGeneration) return;
    if (prepared.isErr()) {
      settleLoad();
      parseError.value = prepared.error.message;
      onError?.(prepared.error);
      return;
    }
    commitLoadedDocument(prepared.value, load);
  }

  function commitLoadedDocument(
    doc: Document,
    { generation, source }: DocumentLoad,
  ): void {
    reportUnreportedChange();
    // The host may have opened yet another document from there, or closed.
    if (generation !== loadGeneration) return;
    openedSource = source;
    settleLoad();
    docModel.value = doc;
    remountForNewDocument();
  }

  // ---- Public API ---------------------------------------------------------

  type SerializedDocxResult = {
    buffer: ArrayBuffer;
    document: Document;
    version?: number;
    path: FolioDocxSerializationPath;
    tripwireResult: TripwireResult | null;
  };

  async function serializeCurrentDocx(
    serializationOptions?: FolioGetDocxOptions,
  ): Promise<SerializedDocxResult | null> {
    const view = editorView.value;
    const currentDocument = docModel.value;
    if (!view || !currentDocument || protectedView.value) {
      return null;
    }
    try {
      const snapshot = manager.api.captureCanonicalSave();
      if (snapshot) {
        const saveFlags = toValue(featureFlags);
        const { canonicalSaveDiagnosticError, serializeCanonicalSave } =
          await import("@stll/folio-core/docx/canonicalSave");
        const result = await serializeCanonicalSave({
          snapshot,
          options: serializationOptions,
          featureFlags: saveFlags,
        });
        for (const diagnostic of result.diagnostics) {
          if (!serializationOptions?.onDiagnostic)
            onError?.(canonicalSaveDiagnosticError(diagnostic));
        }
        return result;
      }
      return null;
    } catch (error) {
      onError?.(error instanceof Error ? error : new Error(String(error)));
      return null;
    }
  }

  async function save(saveOptions?: FolioSaveOptions): Promise<Blob | null> {
    const savedView = editorView.value;
    const savedState = savedView?.state;
    const result = await serializeCurrentDocx({
      onDiagnostic: saveOptions?.onDiagnostic,
      onSelectiveDecline: saveOptions?.onSelectiveDecline,
      onSerializationPath: saveOptions?.onSerializationPath,
      mode:
        saveOptions?.selective === false
          ? FOLIO_DOCX_SERIALIZATION_MODE.full
          : FOLIO_DOCX_SERIALIZATION_MODE.preferSelective,
    });
    if (!result) {
      return null;
    }

    // Host-facing save policy lives outside the controller's serialization
    // method. Commit the exact document snapshot that produced these bytes,
    // refresh the story managers, and clear the document dirty signal only
    // after serialization succeeds. The ref API owns comment-dirty reset and
    // the host's onSave callback.
    if (
      editorView.value === savedView &&
      savedView?.state.doc === savedState?.doc &&
      (result.version === undefined ||
        manager.api.isCanonicalSaveCurrent(result.version))
    ) {
      // The saved package becomes the canonical session's save baseline.
      if (result.version !== undefined)
        manager.api.markCanonicalSaved(result.version, {
          buffer: result.buffer,
          path: result.path,
        });
      docModel.value = result.document;
      syncSecondaryStoryEditors();
      isDirty.value = false;
    }

    // The observational host callback can throw to fail a harness, after the
    // saved snapshot is acknowledged and outside serializer error handling.
    if (result.tripwireResult) onSelectiveSaveTripwire?.(result.tripwireResult);
    return new Blob([result.buffer], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }

  /**
   * The session's own document in a canonical session, never copied, and
   * without a word still being composed.
   */
  function readDocumentModel(): ReadonlyDocument | null {
    return manager.readCommittedDocument();
  }

  const preparePrint: PreparePrint = async (choice) => {
    const core = await import("@stll/folio-core/controller/preparePrint");
    return core.preparePrint(choice, (compute) => {
      changeNotifiers.finishComposition();
      openingLayout.finish();
      scheduler.flush();
      const state = readLayoutState();
      if (state) runLayoutPipeline(state, {}, compute);
    });
  };

  function readDocument(): ReadonlyDocument | null {
    return manager.readCanonicalDocument();
  }

  function getDocument(): Document | null {
    const document = readDocument();
    return document && cloneForHost(document);
  }

  function setDocument(doc: Document): void {
    loadDocument(doc);
  }

  function getHeaderFooterView(rId: string): EditorView | null {
    return headerFooterManager.getView(rId);
  }

  function syncHeaderFooterViews(): void {
    syncSecondaryStoryEditors();
  }

  function openNoteStory(story: NoteStoryKey): void {
    const view = noteEditorManager.activate(story);
    if (!view) return;
    activeNoteStory.value = story;
    requestAnimationFrame(() => view.focus());
  }

  function closeNoteStory(): void {
    noteEditorManager.activate(null);
    activeNoteStory.value = null;
  }

  function getActiveNoteView(): EditorView | null {
    const story = activeNoteStory.value;
    return story ? noteEditorManager.getView(story) : null;
  }

  function getCommands(): CommandMap {
    return extensionManager.getCommands();
  }

  function focus(): void {
    const noteView = getActiveNoteView();
    if (noteView) noteView.focus();
    else editorView.value?.focus();
  }

  function reLayout(): void {
    const state = readLayoutState();
    if (state) {
      runLayoutPipeline(state, { reason: "manual" });
    }
  }

  const layoutInputSources = {
    showMarginGuides,
    marginGuideColor,
    pageRenderer,
    markupView,
    showCommentHighlights,
    altChunkMarkerText,
  } as const satisfies Record<VueLayoutInputKey, MaybeRefOrGetter<unknown>>;

  watch(
    VUE_LAYOUT_INPUT_KEYS.map((key) => () => toValue(layoutInputSources[key])),
    () => reLayout(),
  );

  function destroy(): void {
    destroyed = true;
    prompt.cancel();
    loadGeneration += 1;
    settleLoad();
    reportUnreportedChange();
    if (pagesContainer.value) {
      releaseDisplayPageResources(pagesContainer.value);
    }
    openingLayout.close(String(loadSequence.value));
    scheduler.dispose();
    manager.destroyView();
    changeNotifiers.cancelAll();
    remoteSelections.value = [];
    headerFooterManager.destroy();
    noteEditorManager.destroy();
    extensionManager.destroy();
    editorState.value = null;
    layout.value = null;
    docModel.value = null;
    sourceBuffer.value = null;
    isReady.value = false;
  }

  onScopeDispose(() => {
    destroy();
    offAutocomplete();
  });

  return {
    setEmbeddedFontFamilies: (
      families: ReadonlyMap<string, string> | null,
    ): void => {
      if (families) session.embeddedFontFamilyMap = new Map(families);
      else delete session.embeddedFontFamilyMap;
      manager.refreshFonts();
    },
    editor,
    editorView,
    editorState,
    remoteSelections,
    headerFooterSelection,
    activeNoteStory,
    isReady,
    isDirty,
    parseError,
    modelDocument: docModel,
    readDocumentModel,
    preparePrint,
    sourceBuffer,
    loadSequence,
    hiddenEditorWidth,
    layout,
    blocks,
    measures,
    syncCoordinator,
    loadBuffer,
    loadDocument,
    cancelLoad,
    loadCancelled,
    save,
    getDocument,
    readDocument,
    setDocument,
    getHeaderFooterView,
    insertHeaderFooterPageField: headerFooterManager.insertPageField,
    syncHeaderFooterViews,
    openNoteStory,
    closeNoteStory,
    getActiveNoteView,
    getCommands,
    focus,
    reLayout,
    destroy,
  };
}
