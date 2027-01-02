import type { CSSProperties, ReactNode } from "react";

import type { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type {
  FolioAIEditApplyMode,
  FolioAIEditApplyResult,
  FolioAIEditOperation,
  FolioAIEditSnapshot,
  FolioCommentAnchor,
  FolioDocumentNavigationTarget,
  FolioPendingSuggestionLoadResult,
  FolioPendingSuggestionRecord,
  FolioReviewChange,
  FolioUndefinedReferencePolicy,
} from "@stll/folio-core/ai-edits";
import type {
  CanonicalHistoryDrop,
  CanonicalHistoryEffect,
} from "@stll/folio-core/canonical/canonicalSession";
import type {
  ContentControlFilter,
  SetContentControlContentInput,
  SetContentControlValueInput,
} from "@stll/folio-core/content-controls";
import type {
  FolioAnonymizationMatch,
  FolioAnonymizationTerm,
} from "@stll/folio-core/controller/anonymizationHighlights";
import type {
  FolioAutocompleteApi,
  FolioAutocompleteState,
} from "@stll/folio-core/controller/autocompleteSuggestion";
import type { CanonicalPasteWarning } from "@stll/folio-core/controller/canonicalClipboard";
import type { CanonicalRoomCollaboration } from "@stll/folio-core/controller/canonicalRoomEditor";
import type {
  FolioEditor,
  FolioSaveOptions,
  TextPosition,
} from "@stll/folio-core/controller/folioEditor";
import type { ToolbarPlacement } from "@stll/folio-core/controller/observeToolbarOverlay";
import type { PreparePrint } from "@stll/folio-core/controller/preparePrint";
import type { ReviewState } from "@stll/folio-core/controller/readReviewState";
import type { PageRendererName } from "@stll/folio-core/display-list/editor/pageRenderer";
import type { DocxCompatibility } from "@stll/folio-core/docx/compatibility";
import type { FolioSelectiveSaveFlags } from "@stll/folio-core/docx/selectiveSaveFlags";
import type { TripwireResult } from "@stll/folio-core/docx/selectiveSaveTripwire";
import type { EditorReadOnlyReason } from "@stll/folio-core/managers/EditorModeManager";
import type {
  HostShortcut,
  KeyboardShortcutScope,
} from "@stll/folio-core/managers/editorShortcuts";
import type { ReviewDisplayMode } from "@stll/folio-core/managers/reviewDisplayMode";
import type { BlockRect } from "@stll/folio-core/paged-layout/blockGeometry";
import type { ScrollToParaIdOptions } from "@stll/folio-core/paged-layout/paragraphFlash";
import type {
  SelectionState,
  TableContextInfo,
} from "@stll/folio-core/prosemirror";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import type {
  TemplateSlashMenuKeyAction,
  TemplateSlashMenuState,
} from "@stll/folio-core/prosemirror/plugins/templateSlashMenu";
import type {
  FolioSuggestion,
  SuggestionAppliedAs,
} from "@stll/folio-core/prosemirror/suggestionQueries";
import type {
  FolioDocumentOperationBatch,
  FolioDocumentOperationResult,
  FolioDocumentOperationUndoHandle,
  FolioDocumentOperationUndoResult,
} from "@stll/folio-core/server";
import type { CanonicalCommentResult } from "@stll/folio-core/types/canonicalComments";
import type { Comment } from "@stll/folio-core/types/content";
import type {
  Document,
  SdtProperties,
  TabStop,
  Theme,
} from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";
import type {
  FolioDerivedFields,
  FolioFieldInsertion,
} from "@stll/folio-core/types/fields";
import type { DocxInput } from "@stll/folio-core/utils/docxInput";
import type {
  FindMatch,
  FindOptions,
  FindResult,
} from "@stll/folio-core/utils/findReplace";
import type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";

import type { FontDefinition } from "../paged-editor/hostFonts";
import type { PagedEditorRef } from "../paged-editor/PagedEditor";
import type { FolioUIComponents } from "../ui/folio-ui";
import type { DocumentLoadState } from "./hooks/useDocumentLoader";
// `EditorMode` is owned by `./hooks/useEditorMode`. Re-imported here for use
// in `DocxEditorProps`; the canonical export is from the hook module.
import type { EditorMode } from "./hooks/useEditorMode";
import type { SelectionFormatting } from "./Toolbar";
import type { FontOption } from "./ui/FontPicker";

/** Image context surfaced to the toolbar when the cursor is on an image node. */
export type ImageContextInfo = {
  pos: number;
  wrapType: string;
  displayMode: string;
  cssFloat: string | null;
  transform: string | null;
  alt: string | null;
  borderWidth: number | null;
  borderColor: string | null;
  borderStyle: string | null;
};

/** Tracked-change context surfaced to the contextual review toolbar. */
export type ActiveTrackedChangeInfo = {
  type: "insertion" | "deletion";
  author: string;
  date: string | null;
  from: number;
  to: number;
  /**
   * Whether a content control's lock keeps the change from being accepted or
   * rejected: resolving it would change a content-locked control's content,
   * or remove a control locked against removal.
   */
  heldByLock: { accept: boolean; reject: boolean };
};

export type DocxEditorProps = {
  /** Accessible name announced for the editor or read-only document. */
  accessibleName: string;
  /** Active document search result, including the zero-based current match index. */
  onFindResultChange?: (result: FindResult | null) => void;
  /** Document data — ArrayBuffer, Uint8Array, Blob, or File */
  documentBuffer?: DocxInput | null;
  /** Password for Agile-encrypted .docx files (Office 2010+). */
  password?: string | undefined;
  /**
   * Fields whose display text the host derives from the document (numbered
   * references, for one). After each local edit the owned fields show what
   * `displayTexts` gives them, in the same undo step as the edit; a peer in a
   * shared room receives the update with it.
   */
  derivedFields?: FolioDerivedFields | undefined;
  /** Pre-parsed document (alternative to documentBuffer) */
  document?: Document | null;
  /** Callback when document is saved */
  onSave?: (buffer: ArrayBuffer) => void;
  /** Author name used for comments and track changes */
  author?: string;
  /**
   * Callback when document changes. A change not yet reported when the editor
   * closes or another document opens goes to `onUnreportedChange` instead.
   * While another document loads, changes to the shown one still come here.
   */
  onChange?: (document: Document) => void;
  /**
   * Callback for a change `onChange` has not reported when the editor closes
   * or another document opens in it, called at most once each time, before the
   * document goes. `document` is the host's own copy, text still being
   * composed included; `source` is the value it was opened from: the
   * `documentBuffer` or `document` given, or the ref's load argument.
   * Hiding the editor (`<Activity>`) counts as closing it. Without this
   * callback, `onChange` reports the change once the editor is shown again.
   * A failed load closes the editor too: its error replaces the document.
   * In a room, `document` may hold edits the room has not received.
   * An error it throws goes to `onError`. It may set state; to unmount a root
   * from it, wait until it has returned.
   */
  onUnreportedChange?: (change: {
    document: Document;
    source: DocxInput | Document;
  }) => void;
  /** Callback when selection changes */
  onSelectionChange?: (state: SelectionState | null) => void;
  /**
   * Callback fired with the resolved PM positions and the
   * selected plain text on every selection-bearing
   * transaction. Useful for consumers (e.g. the inspector
   * "Term to anonymize" prefill) that want the selected
   * phrase without holding a reference to the editor view.
   * Atom inline nodes (tab, hard_break) collapse to a
   * single space in the returned text. Empty string when
   * the selection is collapsed.
   */
  onSelectionTextChange?: (selection: {
    from: number;
    to: number;
    text: string;
  }) => void;
  /** Callback on error */
  onError?: (error: Error) => void;
  /** Callback when fonts are loaded */
  onFontsLoaded?: () => void;
  /**
   * Custom families shown in the toolbar's font-family dropdown. Strings render
   * as plain family names; pass `FontOption` objects for a CSS fallback chain
   * and category grouping. Omit to use folio's built-in defaults; an empty
   * array renders an empty (but enabled) dropdown. Pass a stable reference — an
   * inline array is a fresh identity every render.
   */
  fontFamilies?: ReadonlyArray<string | FontOption>;
  /**
   * Custom font faces the host registers with the browser (its own brand/web
   * fonts) so runs render in them. Each entry injects one face via the
   * `FontFace` API; multiple entries can share `family` for different weights.
   * Registration is best-effort: a malformed entry is skipped, never thrown.
   * Match `family` to the `fontFamilies` name a user applies. Pass a stable
   * reference — a new array identity re-registers on every render.
   */
  fonts?: ReadonlyArray<FontDefinition>;
  /** Theme for styling */
  theme?: DeepReadonly<Theme> | null;
  /** Whether to show toolbar (default: true) */
  showToolbar?: boolean;
  /**
   * Where the toolbar stands (default: "row"). "row" keeps it above the
   * document; "overlay" floats it over the document, which scrolls beneath.
   */
  toolbarPlacement?: ToolbarPlacement;
  /** Whether to show zoom control (default: true) */
  showZoomControl?: boolean;
  /**
   * Whether to show the review controls — the track-changes toggle and the
   * markup display-mode selector (All Markup / Simple / No Markup / Original)
   * (default: true). Turn off for plain-markdown editing, where tracked changes
   * and markup views are meaningless.
   */
  showReviewControls?: boolean;
  /**
   * Whether the page header/footer can be edited — the double-click-to-edit
   * behavior and the "Double-click to add header/footer" hover hints
   * (default: true). Turn off for plain-markdown editing, which has no running
   * header/footer.
   */
  showHeaderFooterEditing?: boolean;
  /**
   * Which renderer paints the pages (default: `"legacy"`).
   *
   * `"display-list"` builds folio's painter-neutral paint IR from the layout
   * and paints the pages from it, so the editor and a document export draw
   * from one structure rather than from two painters that have to agree. It
   * places every code point at the advance the layout engine measured, which
   * costs substantially more DOM per page; measure before turning it on for a
   * long document.
   */
  pageRenderer?: PageRendererName;
  /** Optionally mount this inert first page outside the editor during initial layout. Removed automatically. Only eligible plain-text documents with an early page break receive a preview. */
  onOpeningPreview?: (preview: HTMLDivElement) => void;
  /** Whether to show page margin guides/boundaries (default: false) */
  showMarginGuides?: boolean;
  /** Color for margin guides (default: '#c0c0c0') */
  marginGuideColor?: string;
  /**
   * Whether the horizontal and vertical rulers start visible (default: false).
   * Seeds the initial state of the toolbar's ruler toggle; users show/hide the
   * rulers at runtime from there (like Word's View > Ruler).
   */
  showRuler?: boolean;
  /** When supplied, showRuler is controlled and toolbar toggles request the next value. */
  onShowRulerChange?: (visible: boolean) => void;
  /** Measurement unit shown on the rulers (default: 'inch'). */
  rulerUnit?: "inch" | "cm";
  /**
   * Initial zoom level as a number (default: 1.0 = 100%), or `"fit-width"` to
   * size the page to the editor's width and keep it fit as the editor resizes.
   * A zoom by hand or `ref.setZoom` ends the fit; a change of this prop from a
   * number back to `"fit-width"` starts it again.
   */
  initialZoom?: number | "fit-width";
  /** Whether Ctrl/Cmd+wheel and trackpad-pinch zoom are enabled (default: true) */
  enableWheelZoom?: boolean;
  /**
   * Which key presses the editor's page-level shortcuts answer: find and
   * replace (Cmd/Ctrl+F, Cmd/Ctrl+H), print (Cmd/Ctrl+P) and deleting the
   * selected table (Delete/Backspace). Editing keymaps inside the document
   * body are unaffected, and so are the zoom keys, which the editor leaves to
   * the browser (`useWheelZoom` takes the same scope for a host that binds
   * them itself).
   *  - `"document"`: every press on the page; for a page whose only
   *    surface is the editor.
   *  - `"editor"` (default): only a press whose target is inside this editor (its root
   *    element, which contains the find/replace dialog), so a host that docks
   *    the editor beside other panes keeps its own bindings elsewhere.
   *  - `"none"`: no page-level listener. The host dispatches shortcuts itself
   *    and opens the dialog through `DocxEditorRef.openFind` / `openReplace`.
   */
  keyboardShortcuts?: KeyboardShortcutScope;
  /**
   * Shortcuts the host binds itself; the editor leaves their keys alone
   * (default: none). `"history"` unbinds undo and redo (Mod-z, Mod-y,
   * Mod-Shift-z) so a host with its own undo stack calls
   * `DocxEditorRef.undo` / `redo` instead; `"print"` leaves Cmd/Ctrl+P to the
   * host. Read when the editor mounts; remount to change it.
   */
  hostShortcuts?: readonly HostShortcut[];
  /** Whether the editor is read-only. When true, hides toolbar and rulers */
  readOnly?: boolean;
  /** Controlled review view. Defaults to all-markup; saving preserves all revisions. */
  reviewDisplayMode?: ReviewDisplayMode;
  /** Show comment highlights in all-markup (default: true); hidden in final/original. */
  showCommentHighlights?: boolean;
  /**
   * Whether the comments sidebar opens when a document with open comment
   * threads loads (default: true). It stays closed when it would be empty:
   * tracked changes are painted inline and have no card, and resolved threads
   * are hidden. Where the comments do not fit beside the page they stay in
   * their drawer, and the toolbar toggle shows how many threads are open.
   */
  autoOpenReviewSidebar?: boolean;
  /**
   * Override folio's built-in chrome UI primitives (Button, …) with a
   * consumer's design-system components. Omitted entries fall back to folio's
   * built-in defaults, so standalone folio works without any injection.
   */
  components?: Partial<FolioUIComponents>;
  /** Custom toolbar actions */
  toolbarExtra?: ReactNode;
  /** Additional CSS class name */
  className?: string;
  /** Additional inline styles */
  style?: CSSProperties;
  /** Placeholder when no document */
  placeholder?: ReactNode;
  /** Loading indicator */
  loadingIndicator?: ReactNode;
  /** Keep the current parsed document visible while a new buffer is loading. */
  preserveDocumentWhileLoading?: boolean;
  /** Initial scroll offset for the editor's document scroll container. */
  initialScrollTop?: number;
  /** Callback when the editor's document scroll container scrolls. */
  onScrollTopChange?: (scrollTop: number) => void;
  /** First layout of each document, then changes to the one-based viewport page or page count. */
  onPagesChange?: (pages: { current: number; total: number }) => void;
  /**
   * Whether to show the document outline when it has two or more headings
   * (default: true). The editor lays the page out between the outline (start
   * side) and the comments (end side) by the width it has, so neither covers
   * the page:
   *
   * - wide: the outline and the comments each get a column beside the page;
   * - medium: the outline shrinks to a rail of heading ticks (hover or focus
   *   names a heading; its button opens the full outline as a drawer);
   * - narrow: the outline, and the comments when they no longer fit beside
   *   the page, open as drawers from toolbar toggles.
   *
   * The thresholds derive from the page width at the current zoom plus the
   * panel widths, not from fixed breakpoints.
   */
  showOutline?: boolean;
  /** Keep a column beside the page even for one heading. Defaults to responsive. */
  outlinePresentation?: "responsive" | "pinned";
  /** Maximum heading depth shown in the outline. Defaults to 2 (Heading 1–2). */
  outlineDepth?: OutlineDepth;
  /** Called when the outline depth selector changes. */
  onOutlineDepthChange?: (depth: OutlineDepth) => void;
  /** Whether to show print button in toolbar (default: true) */
  showPrintButton?: boolean;
  /** Callback when print is triggered */
  onPrint?: () => void;
  /**
   * Insert controls are opt-in: each toolbar control renders only when its
   * handler is provided (and, for tables, `showTableInsert` is not false). Omit
   * a handler to keep that control out of the toolbar. Wire these to the
   * view-level helpers exported from the package (`insertTableInView`,
   * `insertPageBreakInView`, `insertTableOfContentsInView`, `insertImageFromFile`).
   */
  onInsertImage?: (() => void) | undefined;
  /** Insert a `rows × columns` table at the current selection. */
  onInsertTable?: ((rows: number, columns: number) => void) | undefined;
  /** Whether the Insert Table control is shown when `onInsertTable` is set (default: true). */
  showTableInsert?: boolean | undefined;
  /** Insert a page break at the current selection. */
  onInsertPageBreak?: (() => void) | undefined;
  /** Insert a table of contents generated from the document's headings. */
  onInsertTOC?: (() => void) | undefined;
  /** Callback when content is copied */
  onCopy?: () => void;
  /** Callback when content is cut */
  onCut?: () => void;
  /** Callback when content is pasted */
  onPaste?: () => void;
  /** Editor mode: 'editing' (direct edits), 'suggesting' (track changes), or 'viewing' (read-only). Default: 'editing' */
  mode?: EditorMode;
  /** Callback when the editing mode changes */
  onModeChange?: (mode: EditorMode) => void;
  /** Callback when a readonly user action would mutate the document. */
  onReadonlyEditAttempt?: (reason: EditorReadOnlyReason) => void;
  /**
   * Controlled comments array. When provided, the editor reads comment thread
   * metadata from this prop and emits every change through `onCommentsChange`.
   * The first value for a loaded document is never written into it: the
   * document's own list is reported through `onCommentsChange`, and a value set
   * after that changes the comments.
   * The host has to take that report over: a different list sent later, also
   * one that never held the document's comments, replaces them.
   * In a canonical room the comments are operations of the room's journal:
   * the editor reports them through `onCommentsChange` and never reads this
   * prop back.
   */
  comments?: Comment[];
  /**
   * Fires whenever the comments array changes (controlled and uncontrolled),
   * and with a loaded document's own list when `comments` holds another one.
   * Build the next `comments` from the list reported last: the document's
   * comments that are missing from it are removed.
   */
  onCommentsChange?: (comments: Comment[]) => void;
  /** A local composer created a comment or reply. Does not fire for loaded,
   * synchronized or programmatically applied comments. Persistence is separate. */
  onCommentSubmitted?: (submission: {
    commentId: number;
    text: string;
  }) => void;
  /** Initial visibility and changes of the actual comments column or drawer. */
  onCommentsPanelOpenChange?: (open: boolean) => void;
  /** Callback with the parsed document's editing compatibility report. */
  onCompatibilityChange?: (compatibility: DocxCompatibility) => void;
  /**
   * Fires when the live ProseMirror view is captured (or torn down).
   * The host wires this so it can drive the AI suggestion overlay
   * (decoration meta, apply, scroll-to) from outside the editor.
   */
  onEditorViewReady?: (view: EditorView | null) => void;
  /**
   * With the canonical session: called after each edit, undo or redo is
   * published in any story, with what it did to the session's undo history.
   * A host that keeps its own undo stack (and owns `hostShortcuts`'
   * `"history"`) adds one entry per `opened` and sends undo / redo back
   * through `DocxEditorRef.undo` / `redo`.
   */
  onCanonicalHistory?: (effect: CanonicalHistoryEffect) => void;
  /**
   * With the canonical session: called when a peer's edit in a canonical
   * room left local history steps unusable, with how many of each stack it
   * dropped, counted from the bottom. A host that mirrors the steps in its
   * own undo stack removes as many.
   */
  onCanonicalHistoryDrop?: (drop: CanonicalHistoryDrop) => void;
  /**
   * A paste put something else in place of content whose package parts could
   * not come with it (a chart, an embedded object, kept block markup copied
   * from outside the editor): its preview picture, the text it holds, or
   * nothing. Each warning names what it did, the part and the element.
   */
  onCanonicalPasteWarnings?: (
    warnings: readonly CanonicalPasteWarning[],
  ) => void;
  /**
   * Host ProseMirror plugins for the body editor, retained across document
   * replacements. Keep the array and plugin instances stable for a mounted
   * editor; remount to change the plugin set. Plugin keys must be unique across
   * host, collaboration, and built-in plugins.
   */
  plugins?: readonly Plugin[] | undefined;
  /**
   * Edit together with other editors. With the canonical session, the
   * canonical room the session joins; with the legacy session, the Yjs
   * fragment it edits. Experimental and opt-in.
   */
  collaboration?: DocxEditorCollaboration | undefined;
  /**
   * Terms to highlight wherever they occur in the shown text of every story
   * (body, table cells, headers, footers, notes), in either session. A term
   * matches literally, case-insensitively and on word boundaries, across
   * formatting runs; text inside a tracked deletion is matched too.
   * Highlights are view state: they never change the document, its undo
   * history or its pending changes, and they follow every edit, a peer's
   * included. Pass a new array to change the terms.
   */
  anonymizationTerms?: readonly FolioAnonymizationTerm[] | undefined;
  /** Called with the inline autocomplete suggestion each time it changes. */
  onAutocompleteChange?: ((state: FolioAutocompleteState) => void) | undefined;
  /**
   * Fires with every occurrence, as text positions, each time the set of
   * occurrences changes (new terms, an edit, a load). An edit elsewhere in
   * the document does not fire it.
   */
  onAnonymizationMatchesChange?: (
    matches: readonly FolioAnonymizationMatch[],
  ) => void;
  /**
   * Fires when the user clicks an anonymization highlight in
   * the rendered document. Hosts use this to push the
   * selection into a sidebar bridge so the inspector facet can
   * scroll/flash the matching row.
   */
  onAnonymizationTermClick?:
    ((canonical: string, label: string) => void) | undefined;
  /**
   * Canonical to mark as selected in the rendered document.
   * The first matching rect scrolls into view whenever
   * `anonymizationSelectionSeq` increments (so repeated
   * sidebar clicks of the same term re-trigger the scroll).
   */
  selectedAnonymizationCanonical?: string | null | undefined;
  /** Monotonic counter from the bridge store; drives the re-scroll. */
  anonymizationSelectionSeq?: number | undefined;
  /**
   * Render legal-template markers (`{{ field }}`, `{{ clause("Name") }}`,
   * `{% if %}`/`{% for %}`) as rich widgets on the page instead of raw
   * text. Off for ordinary documents; on for the template editor.
   */
  showTemplateDirectives?: boolean | undefined;
  /**
   * Fires when the template editor's `/` slash-command trigger opens, its
   * typed query changes, or it closes. Only active alongside
   * `showTemplateDirectives`. The host renders the floating menu and inserts
   * the chosen marker; the plugin owns only the trigger state.
   */
  onSlashMenuChange?: ((state: TemplateSlashMenuState) => void) | undefined;
  /**
   * Resolves a navigation/commit key (Up / Down / Enter) while the slash menu
   * is open. Return `true` to let the editor swallow the key (the host moved
   * the highlight or performed the insertion). Escape is handled inside the
   * plugin and never reaches this callback.
   */
  onSlashMenuKeyAction?:
    ((action: TemplateSlashMenuKeyAction) => boolean) | undefined;
  /** Return "handled" to replace the entire text menu, or "default" for built-in actions. */
  onContextMenuRequest?: (request: {
    x: number;
    y: number;
    position: number | null;
    story: "body" | "headerFooter" | "note" | "none";
    readOnly: boolean;
    selection: { from: number; to: number } | null;
  }) => "handled" | "default";
  /** Receives a validated external URL before the built-in link popup opens. */
  onExternalLink?: (link: {
    anchorEl: HTMLAnchorElement;
    href: string;
    displayText: string;
    tooltip?: string;
  }) => "handled" | "default";
  /**
   * Host-provided text context-menu entries, shown before the built-ins.
   * In read-only or viewing mode, an item needs both `allowInReadOnly: true`
   * and `requiresSelection: true`, with a non-empty selection at menu open.
   * `requiresSelection` items only render when text is selected. Selecting one
   * fires `onCustomContextAction` with the item id and the selection range
   * captured when the menu opened (right-click can collapse the live PM
   * selection, so the captured range is the reliable one).
   */
  customContextMenuItems?:
    | readonly {
        id: string;
        label: string;
        requiresSelection?: boolean;
        allowInReadOnly?: boolean;
        icon?: ReactNode;
      }[]
    | undefined;
  onCustomContextAction?:
    | ((id: string, selectionRange: { from: number; to: number }) => void)
    | undefined;
  /**
   * Operational flags for save-path features. Selective save is ON by
   * default — a save always succeeds, falling back to a full repack whenever
   * the patch-safety checks refuse. Pass `featureFlags={{ selectiveSave:
   * false }}` to always full-repack. The tripwire mode stays OFF by default.
   */
  featureFlags?: FolioSelectiveSaveFlags;
  /**
   * Receives the structured comparison between selective save and full repack
   * whenever {@link FolioSelectiveSaveFlags.selectiveSaveTripwire} is enabled.
   * Saves are never blocked by the tripwire; this is observability only.
   */
  onSelectiveSaveTripwire?: (result: TripwireResult) => void;
};

export type { FolioSelectiveSaveFlags, TripwireResult };

/** The room an editor joins. */
export type DocxEditorCollaboration = CanonicalRoomCollaboration;

export type DocxEditorApplyDocumentOperationsOptions = {
  undefinedReferences: FolioUndefinedReferencePolicy;
  snapshot: FolioAIEditSnapshot;
  batch: FolioDocumentOperationBatch;
  author?: string;
};

/**
 * Outcome of {@link DocxEditorRef.highlightPassage}:
 * - `"passage"`: the text matched inside the block; scrolled there and painted
 *   the range highlight.
 * - `"block"`: the text did not match but the block resolved; behaved like
 *   {@link DocxEditorRef.scrollToBlock} (scroll + whole-paragraph flash where a
 *   paraId exists).
 * - `"none"`: the block did not resolve; no-op.
 */
export type HighlightPassageResult = "passage" | "block" | "none";

export type HighlightPassageOptions = {
  blockId: string;
  text: string;
  snapshot?: FolioAIEditSnapshot;
};

/**
 * Imperative handle exposed by the DocxEditor component.
 */
export type DocxEditorRef = {
  /** Current reason user editing is refused, or null in an editable view. */
  getReadOnlyReason: () => EditorReadOnlyReason | null;
  /** Find and highlight every occurrence in the document's stories. */
  find: (
    searchText: string,
    options?: Partial<FindOptions>,
  ) => FindResult | null;
  findNext: () => FindMatch | null;
  findPrevious: () => FindMatch | null;
  getFindResult: () => FindResult | null;
  clearFind: () => void;
  /** Get the current document */
  getDocument: () => Document | null;
  /** Whether the live ProseMirror state has edits that have not been serialized. */
  hasPendingChanges: () => boolean;
  /** Get the editor ref */
  getEditorRef: () => PagedEditorRef | null;
  /** The headless editor controller (Seam 6), or null before the editor mounts. */
  getEditor: () => FolioEditor | null;
  /** Start a worker mirror from a detached snapshot. Acknowledge only after storage succeeds. */
  observeCanonicalSaves: FolioEditor["observeCanonicalSaves"];
  /** Save the document to buffer. Pass { selective: false } to force full repack. */
  save: (options?: FolioSaveOptions) => Promise<ArrayBuffer | null>;
  /** Set zoom level */
  setZoom: (zoom: number) => void;
  /** Get current zoom level */
  getZoom: () => number;
  /** Focus the editor */
  focus: () => void;
  /** Get current page number */
  getCurrentPage: () => number;
  /** Get total page count */
  getTotalPages: () => number;
  /** Scroll to a specific page */
  scrollToPage: (pageNumber: number) => void;
  /**
   * Scroll the paginated view to the paragraph with the given Word `w14:paraId`.
   * Pass `options.highlight` to briefly flash it in a custom color.
   */
  scrollToParaId: (paraId: string, options?: ScrollToParaIdOptions) => boolean;
  /** Open print preview */
  openPrintPreview: () => void;
  /** Print the document directly */
  print: () => void;
  /**
   * Lay the document out in the chosen view and make it ready to print, while
   * the editor keeps its own view. Call the result's `print` from the reader's
   * press. Never calls `onPrint`. Resolves to null when the pages, or a style
   * or picture they need, could not be made ready.
   */
  preparePrint: PreparePrint;
  /**
   * The view on screen, and whether any part of the document, headers and notes
   * included, holds tracked changes or comments. Null before a document is open.
   */
  getReviewState: () => ReviewState | null;
  /** Open the find dialog, seeded with the current text selection when there is one. */
  openFind: () => void;
  /** Open the replace dialog, seeded with the current text selection when there is one. */
  openReplace: () => void;
  /** Load a pre-parsed document programmatically */
  loadDocument: (doc: Document) => void;
  /** Load a DOCX buffer programmatically (ArrayBuffer, Uint8Array, Blob, or File) */
  loadDocumentBuffer: (buffer: DocxInput) => Promise<void>;
  /**
   * Force-create the underlying editor view if it has been deferred.
   * Surfaces that need a live view before the user interacts with the
   * document body (notably the AI chat composer, which gates "send"
   * on snapshot availability) must call this once on mount with
   * `focus: false`; otherwise the perf deferral keeps the view null
   * and they wait forever.
   */
  ensureEditorView: (options?: { focus?: boolean }) => void;
  /** Create the block snapshot that an external AI editor should reference. */
  createAIEditSnapshot: () => FolioAIEditSnapshot | null;
  /** Apply a versioned document-operation batch against a previously created block snapshot. */
  applyDocumentOperations: (
    options: DocxEditorApplyDocumentOperationsOptions,
  ) => FolioDocumentOperationResult;
  /** Undo the latest unchanged document-operation batch. */
  undoDocumentOperations: (
    undoHandle: FolioDocumentOperationUndoHandle,
  ) => FolioDocumentOperationUndoResult;
  /** Apply AI-authored operations against a previously created block snapshot. */
  applyAIEditOperations: (options: {
    undefinedReferences: FolioUndefinedReferencePolicy;
    snapshot: FolioAIEditSnapshot;
    operations: FolioAIEditOperation[];
    mode?: FolioAIEditApplyMode;
    author?: string;
  }) => FolioAIEditApplyResult;
  /**
   * Accept the tracked-change marks belonging to a previously applied AI edit.
   * Pass a single id for inserts/standalone deletions, or the full id list
   * (`applied.revisionIds`) for a replace, which has separate ids for its
   * deletion and insertion sides. Returns whether a matching range was found.
   */
  acceptAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  /**
   * Reject the tracked-change marks belonging to a previously applied AI edit.
   * Same id semantics as `acceptAIEditOperation`.
   */
  rejectAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  /**
   * Undo / redo the last history-recorded edit IN PLACE — e.g. an
   * `acceptAIEditOperation` / `rejectAIEditOperation` resolution — without
   * reloading the document, so the view and scroll position are preserved.
   * Routes to whichever surface is active: the inline header/footer editor
   * when one is being edited, otherwise the document body. Only edits that
   * produce document changes are recorded; selection-only changes (scroll /
   * locate) carry no steps and are never undone. Returns `false` when there
   * is nothing to undo / redo.
   *
   * Ports upstream docx-editor `feat(react): accept/reject and undo/redo
   * tracked changes via the editor ref` (ff971a7b): folio already exposes
   * id-scoped accept/reject through `acceptAIEditOperation` /
   * `rejectAIEditOperation`, so only the in-place undo/redo surface is new.
   */
  undo: () => boolean;
  redo: () => boolean;
  /**
   * Scroll the editor viewport so the tracked-change marks belonging to the
   * given `revisionIds` come into view, and select them. No-op when none of the
   * revisions are present.
   */
  scrollToAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  /**
   * Scroll the editor viewport so the block referenced by `blockId` is in view,
   * and place the selection inside it. Returns `false` when the block can't be
   * resolved on the live document (e.g. it was edited away).
   *
   * When `snapshot` is supplied, ids resolve against it — required for review
   * panel pending-suggestion navigation, because block ids are sequential and
   * a freshly recomputed snapshot would re-number blocks after a structural
   * accept (insertAfterBlock / deleteBlock). Without `snapshot`, falls back to
   * a fresh-from-live-doc snapshot.
   */
  scrollToBlock: (blockId: string, snapshot?: FolioAIEditSnapshot) => boolean;
  /**
   * Resolve a text passage inside a block, scroll to it, and paint a persistent
   * translucent highlight over the matched range. Unlike {@link scrollToBlock},
   * the passage outcome does not move the PM selection, so the highlight is not
   * confused with a selection. Replaces any previous passage highlight. Returns
   * which outcome happened; see {@link HighlightPassageResult}. The highlight is
   * ephemeral view state: cleared on the next doc-changing transaction and by
   * {@link clearPassageHighlight}.
   */
  highlightPassage: (
    options: HighlightPassageOptions,
  ) => HighlightPassageResult;
  /** Clear the passage highlight painted by {@link highlightPassage}, if any. */
  clearPassageHighlight: () => void;
  /** Resolve a stable block or text-range target and reveal it in the editor. */
  showInDocument: (
    target: FolioDocumentNavigationTarget,
    snapshot?: FolioAIEditSnapshot,
  ) => boolean;

  // -------------------------------------------------------------------------
  // Suggestions (AI-proposed tracked changes)
  // -------------------------------------------------------------------------

  /**
   * The pending suggestions in the live document: AI-proposed tracked changes
   * (provenance "suggested") grouped by suggestionId. Empty before the editor
   * view mounts. Apply suggestions by passing `mode: "suggested"` to
   * {@link applyDocumentOperations}; the result's `applied[].suggestionId`
   * identifies each one.
   */
  getSuggestions: () => FolioSuggestion[];
  /** Export active pending suggestions for storage outside the DOCX. */
  exportPendingSuggestions: () => FolioPendingSuggestionRecord[];
  /** Revalidate and restage saved suggestions against the current document. */
  loadPendingSuggestions: (
    records: readonly unknown[],
  ) => FolioPendingSuggestionLoadResult[];
  /**
   * Accept a suggestion: convert it into a normal tracked change authored by
   * `options.author` (defaults to the editor's configured author). Whole
   * inserted tables apply directly (`appliedAs: "direct"`); everything else
   * becomes a tracked change (`"tracked"`). `accepted` is `false` (and
   * `appliedAs` `null`) when the suggestion is not present.
   */
  acceptSuggestion: (
    suggestionId: string,
    options?: { author?: string },
  ) => { accepted: boolean; appliedAs: SuggestionAppliedAs | null };
  /**
   * Reject a suggestion: inverse-apply its marks (remove suggested-inserted
   * text, drop suggested deletions, revert suggested formatting). Returns
   * `false` when the suggestion is not present.
   */
  rejectSuggestion: (suggestionId: string) => boolean;
  /**
   * Scroll the editor viewport so the given suggestion comes into view, and
   * select it. No-op when the suggestion is not present.
   */
  scrollToSuggestion: (suggestionId: string) => boolean;

  // -------------------------------------------------------------------------
  // Read surface (agents, review tooling)
  // -------------------------------------------------------------------------

  /**
   * The tracked changes (insertions and deletions) present in the live
   * document, read from the current ProseMirror `state.doc`. Empty array
   * before the editor view mounts.
   */
  getTrackedChanges: () => FolioReviewChange[];
  /**
   * The comment anchors present in the live document, read from the current
   * ProseMirror `state.doc`. Empty array before the editor view mounts.
   */
  getCommentAnchors: () => FolioCommentAnchor[];
  /** Opens or dismisses the comments column or drawer using the editor's current layout. */
  setCommentsPanelOpen: (open: boolean) => void;
  /** Open the native comment draft for the current editable body text selection.
   * Returns false if unavailable or a draft is already open. */
  openCommentComposer: () => boolean;
  /**
   * Capture a nonempty body text selection. Moving the caret preserves the target.
   * Another commit, document, or active story makes the captured action stale.
   * Use getEditor().applyCanonicalComment to reply or update by comment id.
   */
  captureCommentSelection: () => {
    create: (
      text: string,
    ) => ReturnType<FolioEditor["applyCanonicalComment"]> | { status: "stale" };
  } | null;
  /**
   * Reply to comment `parentId` in the document's thread. The editing session
   * issues the reply's id from the document's shared id space.
   */
  replyToComment: (
    parentId: number,
    input: { author: string; text: string },
  ) => CanonicalCommentResult | { status: "unmounted" };
  /**
   * The plain text of the current selection, or `""` when the editor has no
   * view or the selection is collapsed.
   */
  getSelectionText: () => string;
  /**
   * The plain text of a single rendered page (1-based), joining each of its
   * layout fragments with a newline. Returns `null` when the page number is
   * out of range or the layout hasn't been computed yet.
   */
  getPageText: (page: number) => string | null;
  /** Resolve a stable block or text range to its real 1-based rendered page. */
  getTargetPage: (
    target: FolioDocumentNavigationTarget,
    snapshot?: FolioAIEditSnapshot,
  ) => number | null;
  /**
   * The 1-based rendered page that shows a body text position (story,
   * paragraph id, offset), or null before layout or when no paragraph in the
   * body has that id.
   */
  getPositionPage: (position: TextPosition) => number | null;
  /**
   * The inline autocomplete suggestion: ghost text streamed in at a text
   * position and shown beside the caret, in either session. It is view
   * state: it never changes the document, its undo history or its pending
   * changes, and it stays on its text when a peer edits. Typing its next
   * characters consumes them; any other edit dismisses it. Tab accepts it,
   * Mod-ArrowRight its next word, Escape dismisses it.
   */
  autocomplete: FolioAutocompleteApi;
  /** Every occurrence of the `anonymizationTerms`, as text positions. */
  getAnonymizationMatches: () => readonly FolioAnonymizationMatch[];
  /**
   * Open the existing header or footer on a painted, one-based page.
   * Returns false when unavailable or read-only. Wait for the next render
   * before inserting into the newly active story.
   */
  openHeaderFooter: (
    position: "header" | "footer",
    pageNumber: number,
  ) => boolean;
  /**
   * Replace the body selection in one undo step, tracked when suggesting.
   * Pass `{ target: "active" }` to use a header, footer or note being edited.
   * Returns false when the selected story is unavailable or not editable.
   */
  insertField: (
    field: FolioFieldInsertion,
    options?: { target: "body" | "active" },
  ) => boolean;
  /**
   * Recompute unlocked main-story fields on demand and write their results as
   * one undo step, tracked when suggesting. Resolves to false if no edit was made.
   */
  updateFields: () => Promise<boolean>;
  /** Painted geometry for one block, relative to this editor's scroll root. */
  getBlockRect: (blockId: string) => BlockRect | null;
  /** Painted geometry for many blocks in one layout read; missing ids are omitted. */
  getBlockRects: (
    blockIds: readonly string[],
  ) => ReadonlyMap<string, BlockRect>;
  /** The element that scrolls this editor's painted pages. */
  getScrollRoot: () => HTMLElement | null;
  /** Subscribe after a layout pass changes the painted pages. */
  onLayoutChange: (listener: () => void) => () => void;

  // -------------------------------------------------------------------------
  // Block-level content controls (w:sdt)
  // -------------------------------------------------------------------------

  /**
   * List every block-level content control in the live document, filtered by
   * tag / alias / id / sdtType. Returns the modeled SdtProperties projection
   * plus a synthetic identifier so callers can address each control by
   * insertion order even if tag/alias collide.
   *
   * IMPORTANT: the returned `pmPos` values are valid only for the document
   * state at fetch time. After any mutation that changes earlier content's
   * size (`setContentControlContent`, `setContentControlValue`,
   * `removeContentControl`, etc.), later controls shift and stored
   * `pmPos` values become stale. For batch-fill flows over duplicate-tag
   * controls, either refetch via `getContentControls()` after each
   * mutation, or address by stable `{ tag }` / `{ id }` / `{ alias }` so
   * the lookup uses the document's current shape on every call.
   */
  getContentControls: (filter?: ContentControlFilter) => {
    properties: SdtProperties;
    /** Index in the PM document tree, outer→inner. */
    path: number[];
    /**
     * PM position of the control's open token in the SOURCE document state.
     * Disambiguates duplicates within one snapshot, but does not survive
     * mutations that resize earlier content — see `getContentControls`
     * for the refetch / address-by-tag guidance.
     */
    pmPos: number;
  }[];
  /**
   * Scroll to the first content control matching the filter and place the
   * caret inside it. Returns false when no match is present.
   */
  scrollToContentControl: (filter: ContentControlFilter) => boolean;
  /**
   * Replace a control's inner content with plain text or pre-built block
   * content. Locked controls throw `ContentControlLockedError` unless
   * `{ force: true }` is passed. Writes go through a normal undoable
   * transaction. No matching control refuses the edit.
   */
  setContentControlContent: (
    filter: ContentControlFilter,
    input: SetContentControlContentInput,
    options?: { force?: boolean },
  ) => DocumentEditOutcome;
  /**
   * Set a structured value on a typed control (dropdown / checkbox / date).
   * Throws `ContentControlTypeError` when the input shape does not match the
   * control's sdtType. Writes go through a normal undoable transaction. No
   * matching control refuses the edit.
   */
  setContentControlValue: (
    filter: ContentControlFilter,
    input: SetContentControlValueInput,
    options?: { force?: boolean },
  ) => DocumentEditOutcome;
  /**
   * Remove a control. With `{ keepContent: true }` the inner blocks survive
   * in-place; otherwise the wrapper and its children are dropped. Refuses to
   * unwrap a `w15:repeatingSection` (would orphan its row items) unless
   * `{ force: true }` is passed. No matching control refuses the edit.
   */
  removeContentControl: (
    filter: ContentControlFilter,
    options?: { keepContent?: boolean; force?: boolean },
  ) => DocumentEditOutcome;
};

/** Aggregated internal state held by DocxEditor's top-level reducer slot. */
export type EditorState = {
  documentLoad: DocumentLoadState;
  /** Current selection formatting for toolbar */
  selectionFormatting: SelectionFormatting;
  /** Paragraph indent data for ruler */
  paragraphIndentLeft: number;
  paragraphIndentRight: number;
  paragraphFirstLineIndent: number;
  paragraphHangingIndent: boolean;
  paragraphTabs: readonly DeepReadonly<TabStop>[] | null;
  /** ProseMirror table context (for showing table toolbar) */
  pmTableContext: TableContextInfo | null;
  /** Image context when cursor is on an image node */
  pmImageContext: ImageContextInfo | null;
  /**
   * Active tracked change at cursor (for contextual toolbar): what the card
   * shows. Its range is read from the editor when the user acts, so typing
   * inside the change, which moves its end, leaves this value as it was.
   */
  activeTrackedChange: Omit<ActiveTrackedChangeInfo, "from" | "to"> | null;
};
