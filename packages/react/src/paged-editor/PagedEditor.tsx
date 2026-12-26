import React, {
  forwardRef,
  lazy,
  Suspense,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import type { CSSProperties } from "react";
import { createPortal } from "react-dom";

import { panic } from "better-result";
/**
 * PagedEditor Component
 *
 * Main paginated editing component that integrates:
 * - HiddenProseMirror: off-screen editor for keyboard input
 * - Layout engine: computes page layout from PM state
 * - DOM painter: renders pages to visible DOM
 * - Selection overlay: renders caret and selection highlights
 *
 * Architecture:
 * 1. User clicks on visible pages → hit test → update PM selection
 * 2. User types → hidden PM receives input → PM transaction
 * 3. PM transaction → convert to blocks → measure → layout → paint
 * 4. Selection changes → compute rects → update overlay
 */
import type { Node as PMNode } from "prosemirror-model";
import { NodeSelection, TextSelection } from "prosemirror-state";
import type { Command, EditorState, Plugin } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";

import { createFolioAIEditSnapshot } from "@stll/folio-core/ai-edits/snapshot";
import type { AISuggestion } from "@stll/folio-core/ai-suggestions/types";
import type { OpStory } from "@stll/folio-core/canonical/canonicalOperations";
import type {
  CanonicalHistoryDrop,
  CanonicalHistoryEffect,
} from "@stll/folio-core/canonical/canonicalSession";
import { resolveActiveEditorStory } from "@stll/folio-core/controller/activeEditorStory";
import type { FirstPaintStage } from "@stll/folio-core/controller/afterFirstPaint";
import {
  type FolioAnonymizationMatch,
  type FolioAnonymizationTerm,
  NO_ANONYMIZATION_HIGHLIGHTS,
} from "@stll/folio-core/controller/anonymizationHighlights";
import {
  type FolioAutocompleteState,
  IDLE_AUTOCOMPLETE,
} from "@stll/folio-core/controller/autocompleteSuggestion";
import type { CanonicalPasteWarning } from "@stll/folio-core/controller/canonicalClipboard";
import type { CanonicalRoomCollaboration } from "@stll/folio-core/controller/canonicalRoomEditor";
import { CanonicalSessionRefusalError } from "@stll/folio-core/controller/canonicalSessionRefusalError";
import { paintCommittedLine } from "@stll/folio-core/controller/committedLinePaint";
import { createDisplayListPainterLoader } from "@stll/folio-core/controller/deferredDisplayListPainter";
import { createDocumentChangeNotifiers } from "@stll/folio-core/controller/documentChangeNotification";
import {
  createFolioEditor,
  readInternalFolioEditor,
} from "@stll/folio-core/controller/folioEditor";
import type {
  FolioEditor,
  FolioEditorDocumentIO,
} from "@stll/folio-core/controller/folioEditor";
import { createFolioEditorEmitter } from "@stll/folio-core/controller/folioEditorEvents";
import {
  readFontSetSignature,
  waitForInitialLayoutFonts,
  watchLayoutFontLoads,
} from "@stll/folio-core/controller/fontReadiness";
import { forwardMountKeyDown } from "@stll/folio-core/controller/forwardMountKeyDown";
import type { PageField } from "@stll/folio-core/controller/headerFooterEditorManager";
import type { HiddenEditorTransactionUpdate } from "@stll/folio-core/controller/hiddenEditorManager";
import { createHyphenationReadiness } from "@stll/folio-core/controller/hyphenationReadiness";
import { createLatestRequestGate } from "@stll/folio-core/controller/latestRequestGate";
import { runLayoutPipelineWithPainter as runLayoutPipelineCompute } from "@stll/folio-core/controller/layoutPipelineExecution";
import type { LayoutRunOptions } from "@stll/folio-core/controller/layoutRunOptions";
import {
  browserClock,
  createLayoutScheduler,
  TRANSACTION_LAYOUT_TIMING,
} from "@stll/folio-core/controller/layoutScheduler";
import { createLayoutSession } from "@stll/folio-core/controller/layoutSession";
import type { NoteStoryKey } from "@stll/folio-core/controller/noteEditorManager";
import {
  createOpeningLayout,
  finishBeforePageInput,
} from "@stll/folio-core/controller/openingLayout";
import { isReadOnlySelectionKey } from "@stll/folio-core/controller/readOnlySelection";
import {
  bindRefWithViewPolicy,
  PAGED_EDITOR_REF_NO_VIEW_KEYS,
} from "@stll/folio-core/controller/refViewPolicy";
import { stageOpening } from "@stll/folio-core/controller/stageOpening";
import {
  PAGE_RENDERER,
  type PageRendererName,
} from "@stll/folio-core/display-list/editor/pageRenderer";
import { cloneDocumentWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import { getFootnoteText } from "@stll/folio-core/docx/storyPlainText";
import type { LaidOutFlow } from "@stll/folio-core/fields/flowPlaces";
import { FontFaceLifecycle } from "@stll/folio-core/fonts/FontFaceLifecycle";
import {
  convertHeaderFooterPmDocToContent,
  convertHeaderFooterToContent,
} from "@stll/folio-core/layout-bridge/convert/headerFooterLayout";
import type {
  ConvertHeaderFooterOptions,
  HeaderFooterMetrics,
} from "@stll/folio-core/layout-bridge/convert/headerFooterLayout";
import { templatePreviewDirtyRange } from "@stll/folio-core/layout-bridge/convert/templatePreviewFlow";
import {
  clickToPositionDom,
  domCaretPlace,
  type DomCaretResult,
  getCaretPositionFromDom,
  getSelectionRectsFromDom,
  visibleSelectionPages,
} from "@stll/folio-core/layout-bridge/dom/clickToPositionDom";
import { findBodyPmAnchor } from "@stll/folio-core/layout-bridge/dom/findBodyPmSpans";
import {
  clickToPositionInHfSlot,
  findHfSlotForTarget,
  findHfSlotKindForTarget,
} from "@stll/folio-core/layout-bridge/dom/findHfPmSpans";
import {
  resetImeCaretAnchor,
  syncImeCaretAnchor,
} from "@stll/folio-core/layout-bridge/dom/imeCaretAnchor";
import { findNoteStoryForTarget } from "@stll/folio-core/layout-bridge/dom/noteStoryDom";
import { clickToPosition } from "@stll/folio-core/layout-bridge/engine/clickToPosition";
import {
  getPageTop,
  hitTestFragment,
  hitTestTableCell,
} from "@stll/folio-core/layout-bridge/engine/hitTest";
import {
  clearAllCaches,
  resetCanvasContext,
} from "@stll/folio-core/layout-bridge/engine/measuring";
import type {
  CaretPosition,
  SelectionRect,
} from "@stll/folio-core/layout-bridge/engine/selectionRects";
import type * as SelectionGeometry from "@stll/folio-core/layout-bridge/engine/selectionRects";
// Layout engine
import {
  type ColumnLayout,
  resolveSectionHeaderFooterRefs,
} from "@stll/folio-core/layout-engine";
import { recordLayoutPhase } from "@stll/folio-core/layout-engine/layoutInstrumentation";
import type {
  FlowBlock,
  FootnoteContent,
  Layout,
  Measure,
  PageHeaderFooterRefs,
  PageMargins,
  TableBlock,
  TableMeasure,
} from "@stll/folio-core/layout-engine/types";
// Layout painter
import {
  LayoutPainter,
  releaseDisplayPageResources,
} from "@stll/folio-core/layout-painter";
import { findImageElement } from "@stll/folio-core/layout-painter/imageLayout";
import { PAINTER_PAINTED_EVENT } from "@stll/folio-core/layout-painter/renderPage";
import type {
  FootnoteRenderItem,
  HeaderFooterContent,
} from "@stll/folio-core/layout-painter/renderPage";
import type { DisplayMode } from "@stll/folio-core/managers/EditorModeManager";
import {
  type BlockRect,
  onPaintedLayoutChange,
  readBlockRects,
} from "@stll/folio-core/paged-layout/blockGeometry";
import {
  getEditorScrollRoot,
  scrollEditorElementIntoView,
  scrollEditorTo,
} from "@stll/folio-core/paged-layout/editorScrollRoot";
// Selection sync
import { LayoutSelectionGate } from "@stll/folio-core/paged-layout/LayoutSelectionGate";
import {
  flashParagraphFragmentsByParaId,
  type ScrollToParaIdOptions,
} from "@stll/folio-core/paged-layout/paragraphFlash";
import {
  collectRunFontsAtPmPositions,
  type DirectiveGutterGeometry,
  measureDirectiveGutter,
  projectRangesToRects,
} from "@stll/folio-core/paged-layout/rangeProjection";
import {
  isReadOnlyEditKey,
  refuseReadOnlyKey,
} from "@stll/folio-core/paged-layout/readOnlyEditAttempt";
import { getPageScrollTarget } from "@stll/folio-core/paged-layout/scrollNavigation";
import {
  PAGES_CONTAINER_CLASS,
  scrollPagesToPmPosition,
} from "@stll/folio-core/paged-layout/scrollToPmPosition";
import {
  DEFAULT_PAGE_HEIGHT_PX,
  getMargins,
  getPageSize,
  twipsToPixels,
} from "@stll/folio-core/paged-layout/sectionGeometry";
import { FOLIO_INPUT_HIDDEN_ATTRIBUTE } from "@stll/folio-core/paged-layout/selectionViewportRect";
import { resizeColumnPair } from "@stll/folio-core/paged-layout/tableColumnResize";
import { tableInsertButtonOffset } from "@stll/folio-core/paged-layout/tableInsertButtonGeometry";
import { bookmarkCaret } from "@stll/folio-core/prosemirror/bookmarkCaret";
import { linkTextAtCursor } from "@stll/folio-core/prosemirror/commands/hyperlink";
import { refuseWithoutEditor } from "@stll/folio-core/prosemirror/documentEdit";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import type { HistoryShortcutOwner } from "@stll/folio-core/prosemirror/extensions/core/historyCommands";
import type { ExtensionManager } from "@stll/folio-core/prosemirror/extensions/ExtensionManager";
import {
  commitImageFloatMove,
  commitImageInlineMove,
  commitImageResize,
  editableImageAt,
  isFloatingImage,
  type PictureCommitOutcome,
  refuseLostPicture,
} from "@stll/folio-core/prosemirror/imageCommit";
import {
  projectMarkupView,
  visibleCaretPosition,
} from "@stll/folio-core/prosemirror/markupViewProjection";
import { aiSuggestionDecorationsKey } from "@stll/folio-core/prosemirror/plugins/aiSuggestionDecorations";
import { templateDirectivesKey } from "@stll/folio-core/prosemirror/plugins/templateDirectives";
import type { DirectiveRange } from "@stll/folio-core/prosemirror/plugins/templateDirectives";
import { templatePreviewValuesKey } from "@stll/folio-core/prosemirror/plugins/templatePreviewValues";
import type {
  TemplatePreviewEntry,
  TemplatePreviewHiddenRange,
  TemplatePreviewValues,
} from "@stll/folio-core/prosemirror/plugins/templatePreviewValues";
import { singletonManager } from "@stll/folio-core/prosemirror/schema";
import {
  clampRowResizeDelta,
  columnResizeCommand,
  MIN_ROW_HEIGHT_TWIPS,
  rightEdgeResizeCommand,
  rowResizeCommand,
  screenPixelsToTwips,
  tableDragStep,
} from "@stll/folio-core/prosemirror/tableResize";
import { findStartPosForParaId } from "@stll/folio-core/prosemirror/utils/findParagraphByParaId";
import {
  headerFooterSelectionForPaint,
  resolveHeaderFooterSelectionGeometry,
} from "@stll/folio-core/render-dom/HeaderFooterSelectionOverlay";
import type { CanonicalRefusalGround } from "@stll/folio-core/types/canonicalCapabilities";
import type { Footnote } from "@stll/folio-core/types/content";
// Types
import type {
  Document,
  HeaderFooter,
  SectionProperties,
  StyleDefinitions,
  Theme,
} from "@stll/folio-core/types/document";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "@stll/folio-core/types/documentModel";
import type { FolioDerivedFields } from "@stll/folio-core/types/fields";
import {
  closestHtmlElement,
  htmlQueryAll,
  queryHtmlElement,
} from "@stll/folio-core/utils/domGuards";
import { resolveEffectiveSectionProperties } from "@stll/folio-core/utils/headerFooter";
import {
  readPaintedStart,
  readPaintedTableStart,
} from "@stll/folio-core/utils/paintedPositions";
import { paintedScale } from "@stll/folio-core/utils/paintedScale";

import { HiddenHeaderFooterPMs } from "../components/HiddenHeaderFooterPMs";
import type { HiddenHeaderFooterPMsRef } from "../components/HiddenHeaderFooterPMs";
import { NoteStoryEditor } from "../components/NoteStoryEditor";
import type { NoteStoryEditorRef } from "../components/NoteStoryEditor";
import { structurallyEqual, useEqualState } from "../hooks/keepEqual";
import { containedHandler } from "../utils/contained-handler";
// Internal components
import type { AISuggestionRectGroup } from "./AISuggestionRectsOverlay";
import type { AnonymizationRectGroup } from "./AnonymizationRectsOverlay";
import type { AutocompleteCaretRect } from "./AutocompleteCaretOverlay";
import { autocompleteCaretPosition } from "./autocompleteCaretPosition";
import { loadEmbeddedFontFaces, removeFontFaces } from "./embeddedFonts";
import {
  createHiddenEditorState,
  HiddenProseMirror,
} from "./HiddenProseMirror";
import type {
  HiddenProseMirrorRef,
  HiddenProseMirrorRemoteSelection,
} from "./HiddenProseMirror";
import type { FontDefinition } from "./hostFonts";
import type { ImageSelectionInfo } from "./ImageSelectionOverlay";
import { SelectionOverlay } from "./SelectionOverlay";
import type { DirectiveRectGroup } from "./TemplateDirectivesOverlay";
import { useDragAutoScroll } from "./useDragAutoScroll";
// Visual line navigation hook
import { useVisualLineNavigation } from "./useVisualLineNavigation";

// =============================================================================
// TYPES
// =============================================================================

const AISuggestionRectsOverlay = lazy(() =>
  import("./AISuggestionRectsOverlay").then((m) => ({
    default: m.AISuggestionRectsOverlay,
  })),
);

const AnonymizationRectsOverlay = lazy(() =>
  import("./AnonymizationRectsOverlay").then((m) => ({
    default: m.AnonymizationRectsOverlay,
  })),
);

const AutocompleteCaretOverlay = lazy(() =>
  import("./AutocompleteCaretOverlay").then((m) => ({
    default: m.AutocompleteCaretOverlay,
  })),
);

const RemoteSelectionOverlays = lazy(() =>
  import("./RemoteSelectionOverlay").then((m) => ({
    default: m.RemoteSelectionOverlays,
  })),
);

const PassageHighlightOverlay = lazy(() =>
  import("./PassageHighlightOverlay").then((m) => ({
    default: m.PassageHighlightOverlay,
  })),
);

const TemplateDirectivesOverlay = lazy(() =>
  import("./TemplateDirectivesOverlay").then(
    ({ TemplateDirectivesOverlay: Overlay }) => ({ default: Overlay }),
  ),
);

const ImageSelectionOverlay = lazy(() =>
  import("./ImageSelectionOverlay").then(
    ({ ImageSelectionOverlay: Overlay }) => ({ default: Overlay }),
  ),
);

/**
 * A change to the editor's document. `model` is the editor's document model:
 * in a canonical session the session's own document, otherwise the document
 * built from the editor state; read it, never write it. `forHost` returns the copy
 * of the model the host owns, made once the change settles: a change still in
 * progress (typing in a note) moves the model alone, and the host hears of it
 * when it settles, with no model left to move.
 */
export type DocumentChange =
  | SettledDocumentChange
  | { model: ReadonlyDocument; forHost: null }
  | { model: null; forHost: () => Document };

type SettledDocumentChange = {
  model: ReadonlyDocument;
  forHost: () => Document;
};

/** The callback and editor event share one copy, even if a callback subscribes during notification. */
const hostCopyOf = (model: ReadonlyDocument) => {
  let copy: Document | undefined;
  return () => (copy ??= cloneDocumentWithParagraphPropertySources(model));
};

export type PagedEditorProps = {
  /** Accessible name announced for the editor or read-only document. */
  accessibleName: string;
  /** The document model to edit; the editor reads it and never writes it. */
  document: ReadonlyDocument | null;
  /** Who answers the undo and redo keys; the editor when unset. */
  historyShortcuts?: HistoryShortcutOwner;
  /** Adapter-owned document I/O exposed through the shared controller. */
  documentIO: FolioEditorDocumentIO;
  /**
   * Identity of the loaded document (same across internal edits, distinct per
   * load), used to distinguish a genuine external load from an edited document
   * passed back. `DocxEditor` supplies its loader's per-load identity so the
   * identity and the new document reach the hidden editor in the same render.
   */
  documentIdentity: string;
  /**
   * Host-provided custom font faces to register with the browser (the
   * DocxEditor `fonts` prop). Registered on the same best-effort FontFace path
   * as embedded document fonts, with the same font-ready re-layout so first
   * paint measures against the real metrics.
   */
  fonts?: ReadonlyArray<FontDefinition>;
  /** Theme for styling. */
  theme?: DeepReadonly<Theme> | null;
  /**
   * Whether the first page has its own header and footer, inferred from the
   * header and footer references: merged into the section properties (page
   * size, margins) the editor reads from its document.
   */
  hasTitlePg?: boolean;
  /** Header content for all pages (or pages 2+ when titlePg is set). */
  headerContent?: HeaderFooter | null;
  /** Footer content for all pages (or pages 2+ when titlePg is set). */
  footerContent?: HeaderFooter | null;
  /** Header content for first page only (when titlePg is set). */
  firstPageHeaderContent?: HeaderFooter | null;
  /** Footer content for first page only (when titlePg is set). */
  firstPageFooterContent?: HeaderFooter | null;
  /**
   * Relationship ids for the displayed HF slots — used by the painter to
   * emit `data-rid` on `.layout-page-header` / `.layout-page-footer` and
   * by the layout pipeline to look up persistent hidden HF EditorViews.
   */
  headerContentRId?: string | null;
  footerContentRId?: string | null;
  firstPageHeaderContentRId?: string | null;
  firstPageFooterContentRId?: string | null;
  /** Whether the editor is read-only. */
  readOnly?: boolean;
  /** Gap between pages in pixels. */
  pageGap?: number;
  /** Zoom level (1 = 100%). */
  zoom?: number;
  /** Show the effective body-content boundary for each page. */
  pageRenderer?: PageRendererName;
  /** Optionally mount this inert first page outside the editor during initial layout. Removed automatically. Only eligible plain-text documents with an early page break receive a preview. */
  onOpeningPreview?: (preview: HTMLDivElement) => void;
  /**
   * The review view the body is laid out for: All Markup lays out the authored
   * text, the other views the text they show (see `projectMarkupView`).
   */
  markupView: DisplayMode;
  showCommentHighlights?: boolean;
  /** Localised text for a `w:altChunk` that has no text of its own to show. */
  altChunkMarkerText?: string;
  showMarginGuides?: boolean;
  /** CSS color used for margin guides. */
  marginGuideColor?: string;
  /**
   * Callback when the document changes, once the edits settle: the editor's
   * document model, and the document the host owns.
   */
  onDocumentChange?: (change: DocumentChange) => void;
  /** Callback when a readonly user action would mutate the document. */
  onReadOnlyEditAttempt?: () => void;
  /** Fires when the editor receives a copy event. */
  onCopy?: () => void;
  /** Fires when an editable editor receives a cut event. */
  onCut?: () => void;
  /** Fires when an editable editor receives a paste event. */
  onPaste?: () => void;
  /** Callback when selection changes. */
  onSelectionChange?: (from: number, to: number) => void;
  /**
   * Callback when the active text selection changes. Fires
   * with the resolved PM positions and the selected plain
   * text (atom inline nodes — tab, hard_break — are
   * collapsed to a single space). Useful for consumers that
   * want the selected phrase without having to hold a
   * reference to the editor view themselves; fires on every
   * selection-bearing transaction (caret moves, drag,
   * word-select, programmatic `setSelection`).
   */
  onSelectionTextChange?: (selection: {
    from: number;
    to: number;
    text: string;
  }) => void;
  /** Callback when the hidden body EditorView is created or destroyed. */
  onEditorViewReady?: (view: EditorView | null) => void;
  /** A canonical commit was published, with what it did to the undo history. */
  onCanonicalHistory?: (effect: CanonicalHistoryEffect) => void;
  /** A peer's edit dropped local history steps. */
  onCanonicalHistoryDrop?: (drop: CanonicalHistoryDrop) => void;
  /** A paste put something else in place of content it could not keep. */
  onCanonicalPasteWarnings?: (
    warnings: readonly CanonicalPasteWarning[],
  ) => void;
  /** External ProseMirror plugins. */
  externalPlugins?: Plugin[];
  /** Paint the template-directive overlay. Toggling this hides the chips even
   *  while the directive plugin stays installed — the hidden view isn't
   *  reconfigured on a same-document plugin change, so gate the overlay here. */
  showTemplateDirectives?: boolean;
  /** The canonical room the canonical session joins. */
  canonicalRoom?: CanonicalRoomCollaboration | undefined;
  /** Extension manager for plugins/schema/commands (optional — falls back to default) */
  extensionManager?: ExtensionManager;
  /** Current tracked-editing state for secondary note stories. */
  suggestionModeActive?: boolean;
  /** Author attached to tracked edits made inside note stories. */
  suggestionAuthor?: string;
  /** Reports the visible note story so outer chrome can target its commands. */
  onActiveNoteStoryChange?: ((story: NoteStoryKey | null) => void) | undefined;
  /** Callback when header or footer is double-clicked for editing. Pass
   * `undefined` to disable header/footer editing entirely. */
  onHeaderFooterDoubleClick?:
    ((position: "header" | "footer", pageNumber?: number) => void) | undefined;
  /** Active header/footer editing mode (dims body, intercepts body clicks). */
  hfEditMode?: "header" | "footer" | null;
  /** Relationship id of the active header/footer story. */
  activeHeaderFooterRId?: string | null;
  activeHeaderFooterPageNumber?: number;
  /** Called when user clicks the body area while in HF editing mode. */
  onBodyClick?: () => void;
  /** Custom class name. */
  className?: string;
  /** Custom styles. */
  style?: CSSProperties;
  /** Width reserved after the page for the comments column; the page centres in what is left. */
  pageEndGutter?: number;
  /** Sidebar overlay rendered inside the scroll container (scrolls with document). */
  sidebarOverlay?: React.ReactNode;
  /** Ref callback for the scroll container element. */
  scrollContainerRef?: React.Ref<HTMLDivElement>;
  /** Callback when a hyperlink is clicked (for showing popup). */
  onHyperlinkClick?: (data: {
    href: string;
    displayText: string;
    tooltip?: string;
    anchorEl: HTMLAnchorElement;
  }) => void;
  /** Callback when user right-clicks on the pages (for context menu). */
  onContextMenu?: (data: {
    x: number;
    y: number;
    hasSelection: boolean;
    /**
     * The position under the pointer in the story the menu acts on (a
     * header or footer in their edit mode, else the body), or null when the
     * pointer is on none.
     */
    position: number | null;
  }) => void;
  /** Callback with pre-computed Y positions for comment/tracked-change anchors (for sidebar positioning without DOM queries). */
  onAnchorPositionsChange?: (positions: Map<string, number>) => void;
  /** Reports each completed layout, including replacements with the same page count. */
  onPagesLayout?: (layout: Layout, documentIdentity: string) => void;
  /** Callback for failures the editor recovers from, such as a hyphenation dictionary that cannot load. */
  onError?: (error: Error) => void;
  /** Which mark anchors should be mapped for sidebars/margin markers. */
  anchorPositionMode?: "comments" | "comments-and-revisions";
  /**
   * Terms to highlight wherever they occur in the shown text. Highlights
   * are view state: they never change the document or its history.
   */
  anonymizationTerms?: readonly FolioAnonymizationTerm[] | undefined;
  /** Fields whose display text the host derives, kept current with each edit. */
  derivedFields?: FolioDerivedFields | undefined;
  /** Called with every occurrence each time the set of occurrences changes. */
  onAnonymizationMatchesChange?:
    ((matches: readonly FolioAnonymizationMatch[]) => void) | undefined;
  /** Called with the inline suggestion each time it changes. */
  onAutocompleteChange?: ((state: FolioAutocompleteState) => void) | undefined;
  /**
   * Called when the user clicks an anonymization highlight in
   * the rendered document. Receives the canonical surface form
   * and label slug; the host wires this to the sidebar bridge.
   */
  onAnonymizationTermClick?:
    ((canonical: string, label: string) => void) | undefined;
  /**
   * Canonical to highlight as "selected" in the overlay. The
   * first matching rect scrolls into view whenever
   * `anonymizationSelectionSeq` changes (so repeated sidebar
   * clicks of the same term re-trigger the scroll).
   */
  selectedAnonymizationCanonical?: string | null | undefined;
  /** Monotonic counter from the bridge store; drives the re-scroll. */
  anonymizationSelectionSeq?: number | undefined;
  /** Outer editor container for capture-phase deferred view mount listeners. */
  getInteractionContainer?: () => EventTarget | null;
};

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
  /** Get the active body, header/footer, or note-story view. */
  getActiveView: () => EditorView | null;
  /** Close the visible note story, if one is active. */
  closeNoteStory: () => void;
  /**
   * Look up the persistent hidden HF EditorView by `rId`. Returns null when
   * the slot isn't mounted (e.g. document has no HF for that rId, or the
   * hidden host hasn't mounted yet).
   */
  getHfView: (rId: string) => EditorView | null;
  insertHeaderFooterPageField: HiddenHeaderFooterPMsRef["insertPageField"];
  /**
   * Force-create the hidden editor view if it has been deferred.
   * Use from surfaces that need a live view before any user
   * interaction (e.g. AI chat reading a snapshot of the doc).
   */
  ensureView: (options?: { focus?: boolean }) => void;
  /** Focus the editor. */
  focus: () => void;
  /** Blur the editor. */
  blur: () => void;
  /** Check if focused. */
  isFocused: () => boolean;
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

type PendingHiddenEditorSelection =
  | { type: "node"; pos: number }
  | { type: "text"; anchor: number; head?: number };

type QueuedHiddenEditorInput =
  | { type: "text"; text: string }
  | { type: "keydown"; eventInit: KeyboardEventInit };

type EnsureHiddenEditorViewOptions = {
  focus?: boolean;
  sync?: boolean;
};

// =============================================================================
// CONSTANTS
// =============================================================================

export const DEFAULT_PAGE_GAP = 24;

/** Distance in px from a row/column boundary that triggers the insert button */
/** Distance in px from the table edge where boundary detection is active */
const TABLE_INSERT_EDGE_PROXIMITY = 30;

/** Delay in ms before hiding the insert button when cursor moves away */
const TABLE_INSERT_HIDE_DELAY = 200;
/** Keep the visual caret hidden briefly while typed content relayouts. */
const SELECTION_REVEAL_AFTER_INPUT_DELAY = 120;

/**
 * Hide the selection overlay while typed content lays out again. It is a DOM
 * write, not a state change: a keystroke must not render the editor, since
 * every commit with the editor focused reads its whole DOM.
 */
/** Reads no hidden editor state: a view holds the document, or there is none. */
const readNoHiddenEditorState = (): EditorState | null => null;

/** Converts the hidden editor state on the first read and returns it after. */
const readHiddenEditorStateOnce = (
  options: Parameters<typeof createHiddenEditorState>[0],
): (() => EditorState) => {
  let state: EditorState | undefined;
  return () => {
    state ??= createHiddenEditorState(options);
    return state;
  };
};

const hideSelectionOverlay = (overlay: HTMLElement | null): void => {
  overlay?.setAttribute(FOLIO_INPUT_HIDDEN_ATTRIBUTE, "");
  overlay?.style.setProperty("visibility", "hidden");
};

const showSelectionOverlay = (overlay: HTMLElement | null): void => {
  if (!overlay?.hasAttribute(FOLIO_INPUT_HIDDEN_ATTRIBUTE)) return;
  overlay.removeAttribute(FOLIO_INPUT_HIDDEN_ATTRIBUTE);
  overlay.style.removeProperty("visibility");
};
/**
 * Readability floor for the autocomplete ghost width: with the caret at the
 * right content boundary, an unfloored width plus `overflow-wrap: anywhere`
 * would wrap the suggestion into a one-character-wide vertical column. Near
 * the margin the ghost overflows slightly past it instead.
 */
const AUTOCOMPLETE_GHOST_MIN_WIDTH = 100;
// Stable empty array to avoid re-creating on each render
const EMPTY_PLUGINS: Plugin[] = [];

// Stable empty fallbacks for plugin-state reads, so transactions on
// editors without the corresponding plugin don't churn the overlay refs
// (a fresh `[]` per transaction would fail every identity comparison).
const EMPTY_TEMPLATE_PREVIEW_ENTRIES: readonly TemplatePreviewEntry[] = [];
const EMPTY_TEMPLATE_PREVIEW_HIDDEN: readonly TemplatePreviewHiddenRange[] = [];
const EMPTY_AI_SUGGESTIONS: readonly AISuggestion[] = [];
const EMPTY_SELECTION_RECTS: SelectionRect[] = [];

const DEFERRED_KEYDOWN_REPLAY_KEYS = new Set([
  "ArrowDown",
  "ArrowLeft",
  "ArrowRight",
  "ArrowUp",
  "Backspace",
  "Delete",
  "End",
  "Enter",
  "Home",
  "PageDown",
  "PageUp",
  "Tab",
]);
const DEFERRED_MODIFIER_KEYDOWN_REPLAY_KEYS = new Set([
  "a",
  "b",
  "i",
  "u",
  "v",
  "x",
  "y",
  "z",
]);

const isPlainTextInputEvent = (event: React.KeyboardEvent): boolean =>
  event.key.length === 1 &&
  !event.altKey &&
  !event.ctrlKey &&
  !event.metaKey &&
  !event.nativeEvent.isComposing;

type DeferredEditorKeyDownEvent = {
  altKey: boolean;
  ctrlKey: boolean;
  key: string;
  metaKey: boolean;
  nativeEvent: {
    isComposing: boolean;
  };
};

export const isDeferredEditorKeyDown = (
  event: DeferredEditorKeyDownEvent,
): boolean => {
  if (event.nativeEvent.isComposing) {
    return true;
  }

  if (DEFERRED_KEYDOWN_REPLAY_KEYS.has(event.key)) {
    return true;
  }

  if (event.metaKey || event.ctrlKey) {
    return DEFERRED_MODIFIER_KEYDOWN_REPLAY_KEYS.has(event.key.toLowerCase());
  }

  return isReadOnlyEditKey(event);
};

const toDeferredKeyboardEventInit = (
  event: React.KeyboardEvent,
): KeyboardEventInit => ({
  altKey: event.altKey,
  bubbles: true,
  cancelable: true,
  code: event.code,
  composed: true,
  ctrlKey: event.ctrlKey,
  isComposing: event.nativeEvent.isComposing,
  key: event.key,
  location: event.location,
  metaKey: event.metaKey,
  repeat: event.repeat,
  shiftKey: event.shiftKey,
});

const replayDeferredKeyDown = (
  view: EditorView,
  eventInit: KeyboardEventInit,
) => {
  view.dom.dispatchEvent(new KeyboardEvent("keydown", eventInit));
};

// =============================================================================
// STYLES
// =============================================================================

const containerStyles: CSSProperties = {
  position: "relative",
  width: "100%",
  minHeight: "100%",
  overflow: "visible",
  backgroundColor: "var(--doc-bg, #f8f9fa)",
};

/** Padding above page content in the viewport div. */
export const VIEWPORT_PADDING_TOP = 24;

const viewportStyles: CSSProperties = {
  position: "relative",
  display: "flex",
  flexDirection: "column",
  alignItems: "center",
  paddingTop: VIEWPORT_PADDING_TOP,
  paddingBottom: 24,
  backgroundColor: "transparent",
};

type PagesFrameInput = {
  pageCount: number;
  widestPageWidth: number;
  pageHeight: number;
  pageGap: number;
  zoom: number;
  pageEndGutter: number;
};

/** The sizes of the two boxes around the pages, for the pages they hold. */
const pagesFrame = ({
  pageCount,
  widestPageWidth,
  pageHeight,
  pageGap,
  zoom,
  pageEndGutter,
}: PagesFrameInput) => {
  const height = pageCount * pageHeight + (pageCount - 1) * pageGap + 48;
  const scaledWidth = Math.max(1, widestPageWidth * zoom + pageEndGutter);
  return {
    extent: {
      width: `max(100%, ${String(scaledWidth)}px)`,
      height: `${String(Math.max(1, height * zoom))}px`,
    },
    viewport: {
      left: `max(0px, calc((100% - ${String(scaledWidth)}px) / 2))`,
      width: `${String(widestPageWidth)}px`,
      minHeight: `${String(height)}px`,
    },
  };
};

type SelectionGeometryModule = typeof SelectionGeometry;

let selectionGeometryPromise: Promise<SelectionGeometryModule> | null = null;

const loadSelectionGeometry = (): Promise<SelectionGeometryModule> => {
  selectionGeometryPromise ??=
    import("@stll/folio-core/layout-bridge/engine/selectionRects").catch(
      (error: unknown) => {
        selectionGeometryPromise = null;
        throw error;
      },
    );

  return selectionGeometryPromise;
};

type PagedRuntimeInputs = {
  controller: Omit<
    Parameters<typeof createFolioEditor>[0],
    "emitter" | "getDocumentIO"
  > & {
    getDocumentIO: () => FolioEditorDocumentIO;
  };
  hyphenation: Parameters<typeof createHyphenationReadiness>[0];
  readState: () => EditorState | null;
  composingViews: Parameters<
    typeof createDocumentChangeNotifiers
  >[0]["composingViews"];
};

// Construct the persistent runtime without reading refs. The commit phase
// publishes its event-time inputs before descendants request editor views.
const createPagedRuntime = (
  emitter: Parameters<typeof createFolioEditor>[0]["emitter"],
) => {
  let inputs: PagedRuntimeInputs | null = null;
  let selectionUpdate: ((state: EditorState) => void) | null = null;
  const readInputs = () =>
    inputs ?? panic("Paged runtime inputs must be committed before use.");
  return {
    commit: (next: PagedRuntimeInputs) => {
      inputs = next;
    },
    commitSelectionUpdate: (next: (state: EditorState) => void) => {
      selectionUpdate = next;
    },
    updateSelection: (state: EditorState) => {
      const update =
        selectionUpdate ??
        panic("Selection callback must be committed before use.");
      update(state);
    },
    folioEditor: createFolioEditor({
      getEditorApi: () => readInputs().controller.getEditorApi(),
      getLayout: () => readInputs().controller.getLayout(),
      runLayout: (state, options) =>
        readInputs().controller.runLayout(state, options),
      getDocumentIO: () => readInputs().controller.getDocumentIO(),
      emitter,
    }),
    hyphenationReadiness: createHyphenationReadiness({
      relayout: () => readInputs().hyphenation.relayout(),
      onError: (error) => readInputs().hyphenation.onError(error),
    }),
    layoutScheduler: createLayoutScheduler({
      readState: () => readInputs().readState(),
      runLayout: (state, options) =>
        readInputs().controller.runLayout(state, options),
      ...TRANSACTION_LAYOUT_TIMING,
      clock: browserClock,
    }),
    changeNotifiers: createDocumentChangeNotifiers({
      clock: browserClock,
      composingViews: () => readInputs().composingViews(),
    }),
  };
};

// HF caret overlay — minimal "paint the caret + selection rects for the
// currently focused HF PM" implementation. Re-runs the DOM lookup on each
// painter:painted event and whenever the selection changes.
type HfCaretSelection = {
  rId: string;
  kind: "header" | "footer";
  from: number;
  to: number;
  /**
   * Page number (1-indexed) the user clicked/typed into. When a shared HF
   * rId is painted on multiple pages, the caret + range rects must scope to
   * the page the user is actually editing — otherwise the lookup picks the
   * first matching slot and the caret appears on page 1 while the user is
   * typing on page 5 (Codex #487 P2: 21:28 review).
   */
  pageNumber?: number;
};

function HfCaretOverlay({
  selection,
  getSurface,
  zoom,
}: {
  selection: HfCaretSelection;
  getSurface: (rId: string) => {
    pagesContainer: HTMLDivElement | null;
    hiddenHost: HTMLElement | null;
    editorView: EditorView | null;
  };
  zoom: number;
}) {
  const [caretProjection, setCaretProjection] = useEqualState<{
    caret: { x: number; y: number; height: number } | null;
    pagesContainer: HTMLDivElement | null;
  }>({ caret: null, pagesContainer: null });
  const { caret, pagesContainer: portalTarget } = caretProjection;
  const [rangeRects, setRangeRects] = useEqualState<
    { x: number; y: number; width: number; height: number }[]
  >([]);

  const { rId, kind, from, to, pageNumber } = selection;

  useEffect(() => {
    const { pagesContainer, hiddenHost } = getSurface(rId);
    if (!pagesContainer) {
      return;
    }
    const recompute = () => {
      const currentSurface = getSurface(rId);
      const cr = pagesContainer.getBoundingClientRect();
      const zoomDivisor = zoom !== 0 ? zoom : 1;
      const active = headerFooterSelectionForPaint(
        {
          rId,
          kind,
          from,
          to,
          ...(pageNumber === undefined ? {} : { pageNumber }),
        },
        currentSurface.editorView,
      );
      const geometry = active
        ? resolveHeaderFooterSelectionGeometry(pagesContainer, active)
        : { caret: null, ranges: [] };
      setCaretProjection({ caret: geometry.caret, pagesContainer });
      setRangeRects(geometry.ranges);
      if (geometry.caret) {
        syncImeCaretAnchor({
          hiddenHost: currentSurface.hiddenHost,
          editorView: currentSurface.editorView,
          visibleCaret: {
            left: cr.left + geometry.caret.x * zoomDivisor,
            top: cr.top + geometry.caret.y * zoomDivisor,
          },
        });
        return;
      }
      syncImeCaretAnchor({
        hiddenHost: currentSurface.hiddenHost,
        editorView: currentSurface.editorView,
        visibleCaret: null,
      });
    };
    recompute();
    const onPainted = () => recompute();
    let animationFrame: number | null = null;
    const scheduleRecompute = () => {
      if (animationFrame !== null) {
        cancelAnimationFrame(animationFrame);
      }
      animationFrame = requestAnimationFrame(() => {
        animationFrame = null;
        recompute();
      });
    };
    pagesContainer.addEventListener(PAINTER_PAINTED_EVENT, onPainted);
    hiddenHost?.addEventListener("focusin", recompute);
    hiddenHost?.addEventListener("focusout", scheduleRecompute);
    hiddenHost?.addEventListener("compositionend", scheduleRecompute);
    window.addEventListener("scroll", scheduleRecompute, true);
    return () => {
      if (animationFrame !== null) {
        cancelAnimationFrame(animationFrame);
      }
      pagesContainer.removeEventListener(PAINTER_PAINTED_EVENT, onPainted);
      hiddenHost?.removeEventListener("focusin", recompute);
      hiddenHost?.removeEventListener("focusout", scheduleRecompute);
      hiddenHost?.removeEventListener("compositionend", scheduleRecompute);
      window.removeEventListener("scroll", scheduleRecompute, true);
      resetImeCaretAnchor(hiddenHost);
    };
    // Destructure selection so the effect only re-runs when a field
    // actually changes; otherwise every handleHfPmTransaction-driven
    // setHfCaretSelection allocates a new object and we'd churn the
    // DOM lookup + getBoundingClientRect chain on every keystroke.
  }, [
    rId,
    kind,
    from,
    to,
    pageNumber,
    getSurface,
    zoom,
    setCaretProjection,
    setRangeRects,
  ]);

  if (!portalTarget) {
    return null;
  }
  // Portal into pagesContainer so the absolute-positioned caret + rects
  // share the same containing block as the painted spans we measured
  // against. Previously the JSX rendered as siblings of pagesContainer
  // inside .paged-editor__viewport, which has VIEWPORT_PADDING_TOP +
  // a scale transform applied — HF carets/rects drifted above the
  // painted slot. Portalling restores positional alignment without
  // changing the coordinate math.
  return createPortal(
    <>
      {rangeRects.map((r, i) => (
        <div
          key={`hf-sel-${i}-${r.x}-${r.y}-${r.width}`}
          data-testid="hf-selection-rect"
          style={{
            position: "absolute",
            left: r.x,
            top: r.y,
            width: r.width,
            height: r.height,
            backgroundColor: "var(--doc-selection, rgba(66, 133, 244, 0.3))",
            pointerEvents: "none",
            zIndex: 10,
          }}
        />
      ))}
      {caret && (
        <div
          data-testid="hf-caret"
          style={{
            position: "absolute",
            left: caret.x,
            top: caret.y,
            width: 2,
            height: caret.height,
            backgroundColor: "var(--doc-canvas-text, #000)",
            pointerEvents: "none",
            zIndex: 11,
            animation: "folio-caret-blink 1060ms steps(1, end) infinite",
          }}
        />
      )}
    </>,
    portalTarget,
  );
}

// Source HeaderFooterContent for the painter from either a persistent hidden
// HF EditorView (preferred — keeps the painter in lockstep with live PM edits)
// or the HeaderFooter document blocks (fallback before the view mounts).
// `rId` is stamped on the result so the painter emits `data-rid` and the
// pointer pipeline can route clicks back to the matching EditorView.
function renderHfFromContentOrPm(
  hf: HeaderFooter | null | undefined,
  rId: string | null | undefined,
  hfPMs: HiddenHeaderFooterPMsRef | null,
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
  hfPMs: HiddenHeaderFooterPMsRef | null,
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

type LayoutInputSignatureOptions = {
  columns: ColumnLayout | undefined;
  markupView: DisplayMode;
  showCommentHighlights?: boolean;
  altChunkMarkerText?: string | undefined;
  contentWidth: number;
  defaultTabStop: number | undefined;
  mirrorMargins: boolean;
  firstPageFooterContent: HeaderFooter | null | undefined;
  firstPageHeaderContent: HeaderFooter | null | undefined;
  footerContent: HeaderFooter | null | undefined;
  headerContent: HeaderFooter | null | undefined;
  // Active rId per HF slot. Switching to a different HF part with
  // identical content + height previously left the layout signature
  // unchanged so the painter incremental path skipped repaint and the
  // old `data-rid` lingered in the DOM, routing clicks to a stale HF
  // view (Codex #487 P2: 22:48 review). Including the rId guarantees a
  // relayout when the slot's owning rId changes even if the rendered
  // content is byte-equivalent.
  headerContentRId: string | null | undefined;
  footerContentRId: string | null | undefined;
  firstPageHeaderContentRId: string | null | undefined;
  firstPageFooterContentRId: string | null | undefined;
  sectionHeaderFooterRefs: PageHeaderFooterRefs[] | undefined;
  margins: PageMargins;
  pageGap: number;
  pageSize: { h: number; w: number };
  sectionProperties: SectionProperties | null | undefined;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  theme: DeepReadonly<Theme> | null | undefined;
};

function buildLayoutInputSignature(
  options: LayoutInputSignatureOptions,
): string {
  return stableJsonStringify(options);
}

function stableJsonStringify(value: unknown): string {
  return JSON.stringify(value, (_key, nestedValue: unknown) => {
    if (nestedValue instanceof Map) {
      return Array.from(nestedValue.entries());
    }
    return nestedValue;
  });
}

function describeInvalidHighlightMarks(doc: EditorState["doc"]): string {
  const invalidHighlights: string[] = [];
  const validHighlightColors = new Set([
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

  const visit = (node: EditorState["doc"], path: string): void => {
    for (const [index, mark] of node.marks.entries()) {
      if (
        mark.type.name === "highlight" &&
        !validHighlightColors.has(String(mark.attrs["color"]))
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

const pagesContainerStyles: CSSProperties = {
  position: "relative",
  display: "flex",
  flexDirection: "column",
  alignItems: "center",
};

// =============================================================================
// HELPER FUNCTIONS
// =============================================================================

/**
 * Compute anchor Y positions for comments/tracked-changes sidebar.
 * A position without a caret uses its table row, or its fragment.
 * Returns a Map of "comment-{id}" / "revision-{revisionId}" → scroll-container Y.
 */
function computeAnchorPositions(
  state: EditorState | null,
  layout: Layout,
  blocks: FlowBlock[],
  measures: Measure[],
  _renderedPageGap: number,
  options: { includeRevisions: boolean },
  readLayoutPositions: SelectionGeometryModule["readLayoutPositions"],
): Map<string, number> {
  const positions = new Map<string, number>();
  if (!state) {
    return positions;
  }

  const { doc: pmDoc, schema } = state;
  const commentType = schema.marks["comment"];
  const insertionType = options.includeRevisions
    ? schema.marks["insertion"]
    : undefined;
  const deletionType = options.includeRevisions
    ? schema.marks["deletion"]
    : undefined;
  if (!commentType && !insertionType && !deletionType) {
    return positions;
  }

  const seen = new Set<string>();
  const { caretAt } = readLayoutPositions(layout, blocks, measures);
  const contentOffset = VIEWPORT_PADDING_TOP;

  pmDoc.descendants((node, pos) => {
    if (!node.isText) {
      return;
    }
    for (const mark of node.marks) {
      let key: string | null = null;
      if (commentType && mark.type === commentType) {
        key = `comment-${mark.attrs["commentId"]}`;
      } else if (
        (insertionType && mark.type === insertionType) ||
        (deletionType && mark.type === deletionType)
      ) {
        key = `revision-${mark.attrs["revisionId"]}`;
      }
      if (!key || seen.has(key)) {
        continue;
      }
      seen.add(key);

      // The line itself, or the edge of the cell that hides it.
      const anchor = caretAt(pos);
      if (anchor.type !== "notFound") {
        positions.set(
          key,
          (anchor.type === "shown" ? anchor.caret.y : anchor.y) + contentOffset,
        );
        continue;
      }

      // Fallback: find containing fragment (tables, etc.) by PM position
      for (let pi = 0; pi < layout.pages.length; pi++) {
        const page = layout.pages[pi]!; // SAFETY: pi < layout.pages.length
        let found = false;
        for (const frag of page.fragments) {
          const fStart = frag.pmStart ?? 0;
          const fEnd = (frag as { pmEnd?: number }).pmEnd ?? fStart;
          if (pos < fStart || pos > fEnd) {
            continue;
          }

          const rowOffsetY =
            frag.kind === "table"
              ? getTableRowOffset(blocks, measures, frag, pos)
              : 0;
          positions.set(
            key,
            frag.y + rowOffsetY + getPageTop(layout, pi) + contentOffset,
          );
          found = true;
          break;
        }
        if (found) {
          break;
        }
      }
    }
  });

  return positions;
}

/**
 * Find the Y offset within a table fragment to the row containing a PM position.
 * Sums row heights until finding the row that contains the given position.
 */
function getTableRowOffset(
  blocks: FlowBlock[],
  measures: Measure[],
  frag: { blockId: string | number; fromRow: number; toRow: number },
  pmPos: number,
): number {
  const blockIdx = blocks.findIndex((b) => b.id === frag.blockId);
  if (blockIdx === -1) {
    return 0;
  }
  const tBlock = blocks[blockIdx]!; // SAFETY: blockIdx from findIndex, checked !== -1 above
  const tMeasure = measures[blockIdx]!; // SAFETY: same index, blocks and measures have equal length
  if (tBlock.kind !== "table" || tMeasure.kind !== "table") {
    return 0;
  }

  let offsetY = 0;
  for (let ri = frag.fromRow; ri < frag.toRow; ri++) {
    const row = (tBlock as TableBlock).rows[ri];
    if (!row) {
      break;
    }
    const posInRow = row.cells.some((cell) =>
      cell.blocks.some((b) => {
        const s = (b as { pmStart?: number }).pmStart ?? 0;
        const e = (b as { pmEnd?: number }).pmEnd ?? s;
        return pmPos >= s && pmPos <= e;
      }),
    );
    if (posInRow) {
      break;
    }
    offsetY += (tMeasure as TableMeasure).rows[ri]?.height ?? 0;
  }
  return offsetY;
}

/**
 * Extract column layout from section properties.
 * Returns undefined for single-column (default) to avoid unnecessary paginator overhead.
 */
function getColumns(
  sectionProps: SectionProperties | null | undefined,
): ColumnLayout | undefined {
  const count = sectionProps?.columnCount ?? 1;
  if (count <= 1) {
    return undefined;
  }
  // Default column spacing: 720 twips (0.5 inch) per OOXML spec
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

// =============================================================================
// FOOTNOTE HELPERS
// =============================================================================

/**
 * Build per-page footnote render items from page footnote mapping.
 */
function buildFootnoteRenderItems(
  pageFootnoteMap: Map<number, number[]>,
  footnoteContentMap: Map<number, FootnoteContent>,
  doc: Document | null,
): Map<number, FootnoteRenderItem[]> {
  const result = new Map<number, FootnoteRenderItem[]>();
  if (!doc || !doc.package.footnotes) {
    return result;
  }

  // Build lookup for footnote text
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
      const text = getFootnoteText(fn);

      items.push({
        displayNumber: content?.displayNumber ?? "",
        noteId: fnId,
        text,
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

// =============================================================================
// COMPONENT
// =============================================================================

/**
 * PagedEditor - Main paginated editing component.
 */
export const PagedEditor: React.ForwardRefExoticComponent<
  PagedEditorProps & React.RefAttributes<PagedEditorRef>
> = forwardRef<PagedEditorRef, PagedEditorProps>(
  // eslint-disable-next-line prefer-arrow-callback -- preserve the component name in React DevTools without reindenting this large component.
  function PagedEditor(props, ref) {
    const {
      accessibleName,
      document,
      documentIO,
      documentIdentity,
      historyShortcuts,
      fonts: hostFonts,
      theme: _theme,
      hasTitlePg = false,
      headerContent,
      footerContent,
      firstPageHeaderContent,
      firstPageFooterContent,
      headerContentRId,
      footerContentRId,
      firstPageHeaderContentRId,
      firstPageFooterContentRId,
      readOnly = false,
      pageGap = DEFAULT_PAGE_GAP,
      zoom = 1,
      pageRenderer,
      onOpeningPreview,
      markupView,
      showCommentHighlights = true,
      altChunkMarkerText,
      showMarginGuides = false,
      marginGuideColor,
      onDocumentChange,
      onReadOnlyEditAttempt,
      onCopy,
      onCut,
      onPaste,
      onSelectionChange,
      onSelectionTextChange,
      onEditorViewReady,
      getInteractionContainer,
      onCanonicalHistory,
      onCanonicalHistoryDrop,
      onCanonicalPasteWarnings,
      externalPlugins = EMPTY_PLUGINS,
      showTemplateDirectives = true,
      canonicalRoom,
      extensionManager,
      suggestionModeActive = false,
      suggestionAuthor,
      onActiveNoteStoryChange,
      onHeaderFooterDoubleClick,
      hfEditMode,
      activeHeaderFooterRId,
      activeHeaderFooterPageNumber,
      onBodyClick,
      className,
      style,
      pageEndGutter = 0,
      sidebarOverlay,
      scrollContainerRef: scrollContainerRefProp,
      onHyperlinkClick,
      onContextMenu,
      onAnchorPositionsChange,
      onPagesLayout,
      onError,
      anchorPositionMode = "comments-and-revisions",
      onAnonymizationTermClick,
      onAutocompleteChange,
      anonymizationTerms,
      onAnonymizationMatchesChange,
      derivedFields,
      selectedAnonymizationCanonical = null,
      anonymizationSelectionSeq,
    } = props;
    // The editor reads its model and never writes it: an edit goes through
    // the editor state. The model is passed on read-only, and each reader that
    // takes a plain `Document` (its section properties here) reads it through
    // `readModel`; a deep-freeze test runs them over frozen models. The styles
    // stay read-only for everything they feed: the style resolver, the hidden
    // editors and the layout.
    const styles = document?.package.styles;
    const sectionProperties = useMemo(
      () =>
        resolveEffectiveSectionProperties(
          document ? readModel(document).package.document : undefined,
          hasTitlePg,
        ) ?? null,
      [document, hasTitlePg],
    );

    // Resolve the scroll container: prefer parent-provided ref, fallback to own container
    const getScrollContainer = useCallback((): HTMLElement | null => {
      if (
        scrollContainerRefProp &&
        typeof scrollContainerRefProp === "object"
      ) {
        return getEditorScrollRoot(scrollContainerRefProp.current);
      }
      return getEditorScrollRoot(containerRef.current);
    }, [scrollContainerRefProp]);

    // Refs
    const containerRef = useRef<HTMLDivElement>(null);
    const pagesContainerRef = useRef<HTMLDivElement>(null);
    // An explicitly supplied host root keeps its existing public contract: the
    // host need not know the internal marker used by navigation helpers.
    useLayoutEffect(() => {
      if (
        !scrollContainerRefProp ||
        typeof scrollContainerRefProp !== "object"
      ) {
        return undefined;
      }
      const root = scrollContainerRefProp.current;
      if (!root || root.hasAttribute("data-folio-scroll")) {
        return undefined;
      }
      root.setAttribute("data-folio-scroll", "");
      return () => root.removeAttribute("data-folio-scroll");
    }, [scrollContainerRefProp]);
    // FolioEditor event emitter (Seam 6), declared early so the layout/selection/
    // doc emission points below can publish to it.
    const [folioEmitter] = useState(createFolioEditorEmitter);
    const folioEmitterRef = useRef(folioEmitter);
    const [runtime] = useState(() => createPagedRuntime(folioEmitter));
    const {
      folioEditor,
      hyphenationReadiness,
      layoutScheduler,
      changeNotifiers,
    } = runtime;
    /** The opened document's first layout, until its pages are painted. */
    const [openingLayout] = useState(createOpeningLayout);
    const finishOpeningRef = useRef<() => void>(() => undefined);
    /** Leave the page container showing the document the editor holds. */
    const finishOpening = useCallback(() => finishOpeningRef.current(), []);
    const finishLayout = useCallback(() => {
      finishOpening();
      layoutScheduler.flush();
    }, [finishOpening, layoutScheduler]);
    const hiddenPMRef = useRef<HiddenProseMirrorRef>(null);
    const hfPMsRef = useRef<HiddenHeaderFooterPMsRef>(null);
    const noteEditorRef = useRef<NoteStoryEditorRef>(null);
    const activeNoteStoryRef = useRef<NoteStoryKey | null>(null);
    const [noteStoryActive, setNoteStoryActive] = useState(false);
    const painterRef = useRef<LayoutPainter | null>(null);
    const handleActiveNoteStoryChange = useCallback(
      (story: NoteStoryKey | null) => {
        activeNoteStoryRef.current = story;
        setNoteStoryActive(story !== null);
        onActiveNoteStoryChange?.(story);
      },
      [onActiveNoteStoryChange],
    );

    useEffect(() => {
      if (readOnly) noteEditorRef.current?.close();
    }, [readOnly]);

    const getPagesContainer = useCallback(() => pagesContainerRef.current, []);
    const getHeaderFooterSurface = useCallback(
      (rId: string) => ({
        pagesContainer: pagesContainerRef.current,
        hiddenHost: hfPMsRef.current?.getHostElement() ?? null,
        editorView: hfPMsRef.current?.getView(rId) ?? null,
      }),
      [],
    );

    const getCanonicalApi = useCallback(() => hiddenPMRef.current, []);

    // Visual line navigation (ArrowUp/ArrowDown with sticky X)
    const { handlePMKeyDown } = useVisualLineNavigation({
      pagesContainerRef,
      finishLayout,
    });

    // While the template slash menu is open it captures the navigation keys
    // (arrows/Enter/Escape) to drive its own highlight + submenu. Visual-line
    // navigation runs as the hidden view's base `handleKeyDown`, which PM checks
    // before plugin handlers, so it would otherwise move the caret out of the
    // trigger and dismiss the menu before the slash plugin ever sees the key.
    // Defer to the plugin chain (return false) whenever the menu is active.
    // Stable ref for drag-extend callback (avoids circular deps with getPositionFromMouse)
    // oxlint-disable-next-line eslint/no-empty-function -- no-op placeholder until the real callback is assigned
    const dragExtendRef = useRef<(cx: number, cy: number) => void>(() => {});

    // Store callbacks in refs to avoid infinite re-render loops
    // when parent passes unstable callback references
    const onSelectionChangeRef = useRef(onSelectionChange);
    const onSelectionTextChangeRef = useRef(onSelectionTextChange);
    const cancelViewOpening = useRef<(() => void) | undefined>(undefined);
    const openingRef = useRef(onOpeningPreview);
    const onEditorViewReadyRef = useRef(onEditorViewReady);
    const onDocumentChangeRef = useRef(onDocumentChange);
    const onPagesLayoutRef = useRef(onPagesLayout);
    const onErrorRef = useRef(onError);

    // Publish callbacks only after this render commits.
    useLayoutEffect(() => {
      onSelectionChangeRef.current = onSelectionChange;
      onSelectionTextChangeRef.current = onSelectionTextChange;
      openingRef.current = onOpeningPreview;
      onEditorViewReadyRef.current = onEditorViewReady;
      onDocumentChangeRef.current = onDocumentChange;
      onPagesLayoutRef.current = onPagesLayout;
      onErrorRef.current = onError;
    }, [
      onSelectionChange,
      onSelectionTextChange,
      onEditorViewReady,
      onOpeningPreview,
      onDocumentChange,
      onPagesLayout,
      onError,
    ]);
    const handleSessionRefusal = useCallback(
      (message: string, ground: CanonicalRefusalGround, error?: Error) => {
        onErrorRef.current?.(
          error ?? new CanonicalSessionRefusalError({ ground, message }),
        );
      },
      [],
    );

    // State: React tracks only viewport geometry (page count and widest page
    // width); the full layout, blocks, and measures live in one imperative
    // holder below so edits that keep page extent trigger no React commit.
    const [pageExtent, setPageExtent] = useEqualState<{
      pageCount: number;
      widestPageWidth: number;
    } | null>(null);
    const pagesExtentRef = useRef<HTMLDivElement | null>(null);
    const pagesViewportRef = useRef<HTMLDivElement | null>(null);
    const frameScaleRef = useRef({ zoom, pageEndGutter });
    useLayoutEffect(() => {
      frameScaleRef.current = { zoom, pageEndGutter };
    }, [zoom, pageEndGutter]);
    const layoutRef = useRef<Layout | null>(null);
    const laidOutFlowRef = useRef<LaidOutFlow | null>(null);
    const layoutDocumentRef = useRef(documentIdentity);
    const blocksRef = useRef<FlowBlock[]>([]);
    const measuresRef = useRef<Measure[]>([]);
    const updateSelectionOverlayRef = useRef<
      ((state: EditorState) => void) | null
    >(null);
    const cancelPendingPaintedSelectionRef = useRef<(() => void) | null>(null);
    const getLayoutArtifacts = useCallback(
      () => ({
        layout: layoutRef.current,
        blocks: blocksRef.current,
        measures: measuresRef.current,
      }),
      [],
    );
    const subscribeLayout = useCallback(
      (listener: () => void) =>
        folioEmitterRef.current.on("layoutComplete", listener),
      [],
    );
    // Reactive "has the hidden editor been requested" signal scoped to the
    // current document identity so a document swap starts unrequested again.
    const [requestedViewIdentity, setRequestedViewIdentity] = useState<
      string | null
    >(null);
    const documentIdentityRef = useRef(documentIdentity);
    useLayoutEffect(() => {
      documentIdentityRef.current = documentIdentity;
    }, [documentIdentity]);
    const shouldCreateHiddenEditorView =
      requestedViewIdentity === documentIdentity;
    const shouldFocusHiddenEditorOnReadyRef = useRef(false);
    const layoutSessionRef = useRef(createLayoutSession());
    const readPrecomputedInitialStateRef = useRef<() => EditorState | null>(
      readNoHiddenEditorState,
    );
    const precomputedInitialDocumentRef = useRef<ReadonlyDocument | null>(null);
    const preHiddenInitialLayoutDoneRef = useRef(false);
    const pendingHiddenEditorSelectionRef =
      useRef<PendingHiddenEditorSelection | null>(null);
    const queuedInputBeforeHiddenEditorRef = useRef<QueuedHiddenEditorInput[]>(
      [],
    );
    /** A layout-input change arrived during the initial font wait. */
    const layoutInputDeferredByFontWaitRef = useRef(false);
    const [isFocused, setIsFocused] = useState(false);
    const [selectionRects, setSelectionRects] = useEqualState<SelectionRect[]>(
      [],
    );
    const [caretPosition, setCaretPositionState] =
      useEqualState<CaretPosition | null>(null);
    /** The selection overlay, hidden without a render while typing. */
    const selectionOverlayRef = useRef<HTMLDivElement>(null);
    /** The caret the overlay last painted. */
    const committedCaretRef = useRef<CaretPosition | null>(null);
    const [anonymizationRectGroups, setAnonymizationRectGroups] = useEqualState<
      AnonymizationRectGroup[]
    >([]);
    // The match list last reported to the host, so it hears of a change once.
    const anonymizationMatchesRef = useRef<readonly FolioAnonymizationMatch[]>(
      NO_ANONYMIZATION_HIGHLIGHTS.matches,
    );
    const onAnonymizationMatchesChangeRef = useRef(
      onAnonymizationMatchesChange,
    );
    useLayoutEffect(() => {
      onAnonymizationMatchesChangeRef.current = onAnonymizationMatchesChange;
    });
    const [anonymizationOverlayRequestGate] = useState(createLatestRequestGate);
    // Autocomplete (inline ghost-text) overlay state: a ref tracks the
    // latest suggestion of the editor's owner, a derived caret-rect lives in
    // state and drives the overlay painted on the paged canvas.
    const autocompleteSuggestionRef =
      useRef<FolioAutocompleteState>(IDLE_AUTOCOMPLETE);
    const onAutocompleteChangeRef = useRef(onAutocompleteChange);
    const lastAutocompleteNotificationRef =
      useRef<FolioAutocompleteState>(IDLE_AUTOCOMPLETE);
    const notifyAutocompleteChange = useCallback(
      (state: FolioAutocompleteState) => {
        const notify = onAutocompleteChangeRef.current;
        if (
          notify === undefined ||
          state === lastAutocompleteNotificationRef.current
        )
          return;
        lastAutocompleteNotificationRef.current = state;
        notify(state);
      },
      [],
    );
    useLayoutEffect(() => {
      onAutocompleteChangeRef.current = onAutocompleteChange;
    });
    const [autocompleteOverlayRequestGate] = useState(createLatestRequestGate);
    const [autocompleteCaret, setAutocompleteCaret] =
      useEqualState<AutocompleteCaretRect | null>(null);
    const [autocompleteText, setAutocompleteText] = useEqualState<string>("");
    const [autocompleteIsStreaming, setAutocompleteIsStreaming] =
      useState<boolean>(false);
    const [directiveProjection, setDirectiveProjection] = useEqualState<{
      groups: DirectiveRectGroup[];
      ranges: readonly DirectiveRange[];
    }>({ groups: [], ranges: [] });
    const directiveRectGroups = directiveProjection.groups;
    const [directiveGutter, setDirectiveGutter] =
      useEqualState<DirectiveGutterGeometry | null>(null);
    // Caret/selection head PM position, kept only while a template document has
    // block directives — drives the innermost-block rail emphasis in the overlay.
    const [directiveCaretPos, setDirectiveCaretPos] = useEqualState<
      number | null
    >(null);
    const directivesRef = useRef<readonly DirectiveRange[]>([]);
    const [directivesOverlayRequestGate] = useState(createLatestRequestGate);
    // Template fill preview — the hidden editor's plugin keeps marker↔value
    // entries in sync; the layout pipeline substitutes them into the flow
    // blocks so the painted pages reflow as if the values were the text.
    // `templatePreviewRef` mirrors the latest plugin state (change detection);
    // the layout session's `lastTemplatePreview` records what the last pipeline
    // run actually substituted.
    const templatePreviewRef = useRef<{
      entries: readonly TemplatePreviewEntry[];
      hidden: readonly TemplatePreviewHiddenRange[];
      mode: TemplatePreviewValues["mode"];
    }>({
      entries: EMPTY_TEMPLATE_PREVIEW_ENTRIES,
      hidden: EMPTY_TEMPLATE_PREVIEW_HIDDEN,
      mode: "plain",
    });
    // AI suggestion review — same pattern for the suggestion list and the
    // focused suggestion's in-text diff preview.
    const [aiSuggestionRectGroups, setAiSuggestionRectGroups] = useEqualState<
      AISuggestionRectGroup[]
    >([]);
    const aiSuggestionsRef = useRef<{
      suggestions: readonly AISuggestion[];
      focusedId: string | null;
    }>({ suggestions: EMPTY_AI_SUGGESTIONS, focusedId: null });
    const [aiSuggestionsOverlayRequestGate] = useState(createLatestRequestGate);
    // Passage highlight — an imperative, ephemeral view-state overlay. Unlike the
    // plugin-driven overlays above, the range is pushed in via the ref method
    // (`setPassageHighlight`), held in a ref, and projected to container-space
    // rects. It is cleared on the next doc-changing transaction (a citation
    // highlight should simply disappear once the user edits), so there is no
    // recompute-on-edit path here.
    const passageHighlightRangeRef = useRef<{
      from: number;
      to: number;
    } | null>(null);
    const [passageHighlightRects, setPassageHighlightRects] = useEqualState<
      SelectionRect[]
    >([]);
    const [passageHighlightOverlayRequestGate] = useState(
      createLatestRequestGate,
    );
    const [remoteSelections, setRemoteSelections] = useEqualState<
      HiddenProseMirrorRemoteSelection[]
    >([]);
    const suppressSelectionOverlayRef = useRef(false);
    const revealSelectionOverlayTimerRef = useRef<number | null>(null);
    /**
     * Write the caret. While typed content lays out again the overlay is
     * hidden instead of cleared, so a keystroke renders nothing for it; the
     * first caret written after that shows the overlay again, once the caret
     * it holds is the one painted.
     */
    const setCaretPosition = useCallback(
      (next: CaretPosition | null) => {
        setCaretPositionState(next);
        if (
          !suppressSelectionOverlayRef.current &&
          structurallyEqual(committedCaretRef.current, next)
        ) {
          showSelectionOverlay(selectionOverlayRef.current);
        }
      },
      [setCaretPositionState],
    );
    useLayoutEffect(() => {
      committedCaretRef.current = caretPosition;
      if (!suppressSelectionOverlayRef.current) {
        showSelectionOverlay(selectionOverlayRef.current);
      }
    }, [caretPosition]);
    const [selectionOverlayRequestGate] = useState(createLatestRequestGate);

    /**
     * Reads the hidden editor state converted from the document for the pages
     * while no view holds the document, converting it on the first read. A view
     * that holds the document never reads it: a canonical session seeds its view
     * with its own projection, so its open converts the document once, and only
     * a refused seed (or a view not created yet) pays for this conversion.
     */
    const readPrecomputedInitialState = useMemo(() => {
      if (shouldCreateHiddenEditorView || !document)
        return readNoHiddenEditorState;
      return readHiddenEditorStateOnce({
        document,
        styles,
        manager: extensionManager,
        externalPlugins,
        reason: "mount",
      });
    }, [
      shouldCreateHiddenEditorView,
      document,
      styles,
      extensionManager,
      externalPlugins,
    ]);
    useLayoutEffect(() => {
      readPrecomputedInitialStateRef.current = readPrecomputedInitialState;
    }, [readPrecomputedInitialState]);

    // Image selection state
    const [selectedImageInfo, setSelectedImageInfo] =
      useEqualState<ImageSelectionInfo | null>(null);
    // Keep the overlay mounted after the first selection so gestures can finish.
    const [imageOverlayRequested, setImageOverlayRequested] = useState(false);
    const isImageInteractingRef = useRef(false);

    /** Build ImageSelectionInfo from a DOM element with data-pm-start */
    const buildImageSelectionInfo = useCallback(
      (el: HTMLElement, pmPos: number): ImageSelectionInfo | null => {
        const pagesContainer = pagesContainerRef.current;
        const scale = pagesContainer ? paintedScale(pagesContainer) : undefined;
        if (scale === undefined) return null;
        const imgTagCandidate =
          el.tagName === "IMG" ? el : el.querySelector("img");
        const imgTag =
          imgTagCandidate instanceof HTMLElement ? imgTagCandidate : null;
        const element = imgTag ?? el;
        const rect = element.getBoundingClientRect();
        // The commit helpers refuse a drawing whose raw XML says more than the
        // model does. Resolve that here too, so the overlay never offers a
        // handle that would do nothing.
        const view = hiddenPMRef.current?.getView();
        return {
          element,
          pmPos,
          width: Math.round(rect.width / scale),
          height: Math.round(rect.height / scale),
          allowsDirectEdit: !!view && editableImageAt(view, pmPos) !== null,
        };
      },
      [],
    );

    // Drag selection state
    const isDraggingRef = useRef(false);
    const dragAnchorRef = useRef<number | null>(null);
    // When the drag originated inside a painted HF slot, the anchor lives in
    // that slot's PM (`hfPMsRef.current.getView(rId)`), not the body PM. The
    // pointer pipeline reads this on every mousemove + on shift-click extend
    // so drag-select / shift-extend dispatch on the right surface.
    const activeHfDragSurfaceRef = useRef<{
      rId: string;
      kind: "header" | "footer";
    } | null>(null);
    // Same idea for table resize: when the resize handle lives inside an HF
    // table the commit must dispatch setNodeMarkup on that slot's PM, not on
    // the body PM. Captured at mousedown, cleared on mouseup.
    const resizingHfSurfaceRef = useRef<{
      rId: string;
      kind: "header" | "footer";
    } | null>(null);

    const ensureHiddenEditorView = useCallback(
      ({ focus = true }: EnsureHiddenEditorViewOptions = {}) => {
        if (focus) {
          shouldFocusHiddenEditorOnReadyRef.current = true;
        } else if (
          !hiddenPMRef.current?.isViewRequested() &&
          !hiddenPMRef.current?.getView()
        ) {
          shouldFocusHiddenEditorOnReadyRef.current = false;
        }

        // Creation is synchronous now, so the former `sync`/flushSync path is
        // gone; the `sync` option is accepted (and ignored) for call-site compat.
        setRequestedViewIdentity(documentIdentityRef.current);
        hiddenPMRef.current?.ensureView();
      },
      [],
    );

    const queueHiddenEditorSelection = useCallback(
      (selection: PendingHiddenEditorSelection) => {
        pendingHiddenEditorSelectionRef.current = selection;
        ensureHiddenEditorView();
      },
      [ensureHiddenEditorView],
    );

    const queueHiddenEditorTextInput = useCallback((text: string) => {
      queuedInputBeforeHiddenEditorRef.current.push({ type: "text", text });
    }, []);

    const queueHiddenEditorKeyDown = useCallback(
      (event: React.KeyboardEvent) => {
        queuedInputBeforeHiddenEditorRef.current.push({
          type: "keydown",
          eventInit: toDeferredKeyboardEventInit(event),
        });
      },
      [],
    );

    const applyPendingHiddenEditorInput = useCallback((view: EditorView) => {
      const pendingSelection = pendingHiddenEditorSelectionRef.current;
      pendingHiddenEditorSelectionRef.current = null;

      if (pendingSelection?.type === "node") {
        try {
          view.dispatch(
            view.state.tr.setSelection(
              NodeSelection.create(view.state.doc, pendingSelection.pos),
            ),
          );
        } catch {
          // Fall through to queued text insertion at the current selection.
        }
      }

      if (pendingSelection?.type === "text") {
        const docEnd = view.state.doc.content.size;
        const anchor = Math.max(0, Math.min(pendingSelection.anchor, docEnd));
        const head =
          pendingSelection.head === undefined
            ? anchor
            : Math.max(0, Math.min(pendingSelection.head, docEnd));
        try {
          const selection = TextSelection.between(
            view.state.doc.resolve(anchor),
            view.state.doc.resolve(head),
          );
          view.dispatch(view.state.tr.setSelection(selection));
        } catch {
          // Keep the default selection if the cached visual position went stale.
        }
      }

      const queuedInput = queuedInputBeforeHiddenEditorRef.current;
      if (queuedInput.length === 0) {
        return;
      }

      queuedInputBeforeHiddenEditorRef.current = [];
      for (const input of queuedInput) {
        if (input.type === "text") {
          view.dom.dispatchEvent(
            new InputEvent("beforeinput", {
              inputType: "insertText",
              data: input.text,
              cancelable: true,
              bubbles: true,
            }),
          );
          continue;
        }

        replayDeferredKeyDown(view, input.eventInit);
      }
    }, []);

    // A key reaches the hidden editor before the container sees it. A click
    // made while the editor was being created leaves its selection (and any
    // keys typed meanwhile) pending until the next frame; a key pressed first
    // must act on that selection, not on the one the click replaced.
    const handleHiddenEditorKeyDown = useCallback(
      (view: EditorView, event: KeyboardEvent): boolean => {
        if (
          pendingHiddenEditorSelectionRef.current ||
          queuedInputBeforeHiddenEditorRef.current.length > 0
        ) {
          applyPendingHiddenEditorInput(view);
        }
        return handlePMKeyDown(view, event);
      },
      [applyPendingHiddenEditorInput, handlePMKeyDown],
    );

    // Column resize state
    const isResizingColumnRef = useRef(false);
    const resizeStartXRef = useRef(0);
    const resizeColumnIndexRef = useRef(0);
    const resizeTablePmStartRef = useRef(0);
    const resizeOrigWidthsRef = useRef({
      left: 0,
      right: 0,
    });
    const resizeHandleRef = useRef<HTMLElement | null>(null);
    const resizeBidiRef = useRef(false);

    // Row resize state
    const isResizingRowRef = useRef(false);
    const resizeStartYRef = useRef(0);
    const resizeRowIndexRef = useRef(0);
    const resizeRowTablePmStartRef = useRef(0);
    const resizeRowOrigHeightRef = useRef(0); // twips
    const resizeRowMinimumHeightRef = useRef(MIN_ROW_HEIGHT_TWIPS);
    const resizeRowHandleRef = useRef<HTMLElement | null>(null);
    const resizeRowIsEdgeRef = useRef(false);

    // Right edge resize state (grows last column only)
    const isResizingRightEdgeRef = useRef(false);
    const resizeRightEdgeStartXRef = useRef(0);
    const resizeRightEdgeColIndexRef = useRef(0);
    const resizeRightEdgePmStartRef = useRef(0);
    const resizeRightEdgeOrigWidthRef = useRef(0); // twips
    const resizeRightEdgeHandleRef = useRef<HTMLElement | null>(null);

    // Cell selection drag state
    const isCellDraggingRef = useRef(false);
    const cellDragAnchorPosRef = useRef<number | null>(null);
    const cellDragLastPmPosRef = useRef<number | null>(null);
    const cellDragOverflowXRef = useRef<number | null>(null);
    // Last text position inside the cell the drag started in. Overflow→whole-cell
    // escalation is only allowed once the drag actually reaches this position, so
    // a tiny initial nudge (pmPos hasn't crossed a glyph yet) can't be mistaken
    // for "dragged past the cell's text".
    const cellDragContentEndRef = useRef<number | null>(null);
    const CELL_SELECT_OVERFLOW_PX = 5; // px of continued drag after text selection maxes out

    // Table quick action insert button state
    type TableInsertButtonState = {
      type: "row" | "column";
      /** Pixel position relative to viewport container */
      x: number;
      y: number;
      /** PM position inside target cell (to set selection before dispatching) */
      cellPmPos: number;
    };
    const [tableInsertButton, setTableInsertButton] =
      useEqualState<TableInsertButtonState | null>(null);
    const tableInsertHideTimerRef = useRef<ReturnType<
      typeof setTimeout
    > | null>(null);

    const clearTableInsertTimer = useCallback(() => {
      if (tableInsertHideTimerRef.current) {
        clearTimeout(tableInsertHideTimerRef.current);
        tableInsertHideTimerRef.current = null;
      }
    }, []);

    // Cleanup timer on unmount
    useEffect(
      () => () => {
        if (tableInsertHideTimerRef.current) {
          clearTimeout(tableInsertHideTimerRef.current);
        }
      },
      [],
    );

    // Selection gate - ensures selection renders only when layout is current
    const syncCoordinator = useMemo(() => new LayoutSelectionGate(), []);

    // Compute page size and margins
    const pageSize = useMemo(
      () => getPageSize(sectionProperties),
      [sectionProperties],
    );
    const documentSettings = document?.package.settings;
    const margins = useMemo(
      () => getMargins(sectionProperties, documentSettings),
      [sectionProperties, documentSettings],
    );
    const columns = useMemo(
      () => getColumns(sectionProperties),
      [sectionProperties],
    );
    const contentWidth = pageSize.w - margins.left - margins.right;
    const defaultTabStop = document?.package.settings?.defaultTabStop;
    const mirrorMargins = document?.package.settings?.mirrorMargins === true;
    const sectionHeaderFooterRefs = useMemo(
      () => resolveSectionHeaderFooterRefs(document && readModel(document)),
      [document],
    );
    const layoutInputSignature = useMemo(
      () =>
        buildLayoutInputSignature({
          columns,
          markupView,
          showCommentHighlights,
          altChunkMarkerText,
          contentWidth,
          defaultTabStop,
          mirrorMargins,
          firstPageFooterContent,
          firstPageHeaderContent,
          footerContent,
          headerContent,
          headerContentRId,
          footerContentRId,
          firstPageHeaderContentRId,
          firstPageFooterContentRId,
          sectionHeaderFooterRefs,
          margins,
          pageGap,
          pageSize,
          sectionProperties,
          styles,
          theme: _theme,
        }),
      [
        columns,
        markupView,
        showCommentHighlights,
        altChunkMarkerText,
        contentWidth,
        defaultTabStop,
        mirrorMargins,
        firstPageFooterContent,
        firstPageHeaderContent,
        footerContent,
        headerContent,
        headerContentRId,
        footerContentRId,
        firstPageHeaderContentRId,
        firstPageFooterContentRId,
        sectionHeaderFooterRefs,
        margins,
        pageGap,
        pageSize,
        sectionProperties,
        styles,
        _theme,
      ],
    );

    // Initialize painter using useMemo to ensure it's ready before first render callbacks
    const painter = useMemo(
      () =>
        new LayoutPainter({
          pageGap,
          showShadow: false,
        }),
      [pageGap],
    );

    // Keep ref in sync with memoized painter
    useLayoutEffect(() => {
      painterRef.current = painter;
    }, [painter]);

    useLayoutEffect(() => {
      const pagesContainer = pagesContainerRef.current;
      return () => {
        if (pagesContainer) releaseDisplayPageResources(pagesContainer);
      };
    }, []);

    // =========================================================================
    // Layout Pipeline
    // =========================================================================

    /**
     * Run the full layout pipeline:
     * 1. Convert PM doc to blocks
     * 2. Measure blocks
     * 3. Layout blocks onto pages
     * 4. Paint pages to DOM
     */
    // One per editor: a layout run that lacked a hyphenation dictionary re-runs
    // when it loads (the load already invalidated measured paragraphs) or
    // reports the failure once. Unmount cancels loads still pending.
    useEffect(() => hyphenationReadiness.cancel, [hyphenationReadiness]);

    // The layout inputs the committed layout was laid out with. A pass reads
    // the inputs of the render that created this callback, so one the
    // scheduler runs between a render and its effects has already laid out
    // inputs the layout-input effect below has not seen.
    const laidOutLayoutInputSignatureRef = useRef<string | null>(null);
    const pageRendererRef = useRef(pageRenderer);
    const reportLayoutOutcome = useCallback(
      (
        outcome: "painted" | "waiting" | "failed",
        stage: FirstPaintStage = "firstPaint",
      ) => {
        switch (outcome) {
          case "painted":
            hiddenPMRef.current?.notifyFirstPaint(stage);
            return;
          case "failed":
            hiddenPMRef.current?.notifyLayoutFailed();
            return;
          case "waiting":
            return;
        }
      },
      [],
    );
    // A refused document has only the state it was last laid out from. After a
    // swap that state is another document's, so it counts for its own only.
    const readLayoutState = useCallback(
      () =>
        hiddenPMRef.current?.readCurrentState() ??
        readPrecomputedInitialStateRef.current() ??
        (layoutDocumentRef.current === documentIdentityRef.current
          ? layoutSessionRef.current.lastEditorState
          : null),
      [],
    );
    const displayListPainterLoaderRef = useRef<ReturnType<
      typeof createDisplayListPainterLoader
    > | null>(null);
    const readDisplayListPainter = useCallback(() => {
      displayListPainterLoaderRef.current ??= createDisplayListPainterLoader({
        onReady: () => {
          if (
            pageRendererRef.current !== PAGE_RENDERER.displayList ||
            !pagesContainerRef.current ||
            openingLayout.isPending()
          )
            return;
          const state = readLayoutState();
          if (state)
            runLayoutPipelineRef.current(state, { reason: "layout-input" });
        },
        onError: (error) => {
          if (
            pagesContainerRef.current &&
            pageRendererRef.current === PAGE_RENDERER.displayList
          ) {
            reportLayoutOutcome("failed");
            onErrorRef.current?.(error);
          }
        },
      });
      return displayListPainterLoaderRef.current();
    }, []);
    const runLayoutPipeline = useCallback(
      (
        state: EditorState,
        options: LayoutRunOptions = {},
        preview?: typeof runLayoutPipelineCompute,
      ): void => {
        const displayListPagePainter =
          pageRenderer === PAGE_RENDERER.displayList
            ? readDisplayListPainter()
            : undefined;
        if (
          pageRenderer === PAGE_RENDERER.displayList &&
          !displayListPagePainter
        ) {
          reportLayoutOutcome("waiting");
          return;
        }
        try {
          const outcome = (preview ?? runLayoutPipelineCompute)(
            {
              contentWidth,
              columns,
              pageSize,
              margins,
              pageGap,
              showMarginGuides,
              marginGuideColor,
              ...(displayListPagePainter ? { displayListPagePainter } : {}),
              syncCoordinator,
              headerContent,
              footerContent,
              firstPageHeaderContent,
              firstPageFooterContent,
              headerContentRId,
              footerContentRId,
              firstPageHeaderContentRId,
              firstPageFooterContentRId,
              sectionHeaderFooterRefs,
              theme: _theme,
              sectionProperties,
              document,
              defaultTabStop,
              mirrorMargins,
              styles,
              layout: layoutRef.current,
              hfPMs: hfPMsRef.current,
              painter: painterRef.current,
              pagesContainer: pagesContainerRef.current,
              session: layoutSessionRef.current,
              renderHfFromContentOrPm,
              renderHeaderFooterContentByRId,
              readFontSetSignature,
              buildFootnoteRenderItems,
              describeInvalidHighlightMarks,
              emptyTemplatePreviewEntries: EMPTY_TEMPLATE_PREVIEW_ENTRIES,
              emptyTemplatePreviewHidden: EMPTY_TEMPLATE_PREVIEW_HIDDEN,
              hyphenationReadiness,
              markupView,
              showCommentHighlights,
              ...(altChunkMarkerText === undefined
                ? {}
                : { altChunkMarkerText }),
            },
            state,
            options,
          );
          if (preview) return;
          if (outcome.blocks) {
            blocksRef.current = outcome.blocks;
          }
          if (outcome.measures !== undefined) {
            measuresRef.current = outcome.measures;
          }
          if (outcome.blockLookup) {
            painterRef.current?.setBlockLookup(outcome.blockLookup);
          }
          if (outcome.layout) {
            let widestPageWidth = outcome.layout.pages.length ? 0 : pageSize.w;
            for (const page of outcome.layout.pages) {
              if (page.size.w > widestPageWidth) {
                widestPageWidth = page.size.w;
              }
            }
            // Publish before emitting so subscribers read the completed layout.
            layoutRef.current = outcome.layout;
            // One pass's parts together: a pass that ends early replaces only
            // the blocks or measures read above.
            laidOutFlowRef.current =
              outcome.blocks && outcome.measures
                ? {
                    layout: outcome.layout,
                    blocks: outcome.blocks,
                    measures: outcome.measures,
                  }
                : null;
            layoutDocumentRef.current = documentIdentity;
            laidOutLayoutInputSignatureRef.current = layoutInputSignature;
            if (documentIdentity === documentIdentityRef.current)
              openingLayout.settle();
            const extent = {
              pageCount: outcome.layout.pages.length,
              widestPageWidth,
            };
            // The pages are painted now, so the boxes around them fit them
            // now: until the next render they would centre and scroll these
            // pages as the previous ones, and a position read or pressed in
            // between would be off.
            const frame = pagesFrame({
              ...extent,
              ...frameScaleRef.current,
              pageHeight: pageSize.h,
              pageGap,
            });
            if (pagesExtentRef.current)
              Object.assign(pagesExtentRef.current.style, frame.extent);
            if (pagesViewportRef.current)
              Object.assign(pagesViewportRef.current.style, frame.viewport);
            setPageExtent(extent);
            // Update our own selection overlay before invoking host callbacks so
            // a throwing listener cannot leave the caret stale, and cancel any
            // redundant rAF scheduled by PAINTER_PAINTED_EVENT during this pass.
            const currentState = hiddenPMRef.current?.getState();
            if (currentState) {
              cancelPendingPaintedSelectionRef.current?.();
              updateSelectionOverlayRef.current?.(currentState);
            }
            folioEmitterRef.current.emit("layoutComplete", outcome.layout);
            if (layoutRef.current === outcome.layout) {
              onPagesLayoutRef.current?.(outcome.layout, documentIdentity);
            }
          }
          reportLayoutOutcome("painted", options.firstPaintStage);
        } catch (error) {
          // The full layout still follows a preview that failed.
          if (!preview) reportLayoutOutcome("failed");
          throw error;
        }
      },
      [
        openingLayout,
        reportLayoutOutcome,
        contentWidth,
        columns,
        pageSize,
        margins,
        pageGap,
        showMarginGuides,
        marginGuideColor,
        pageRenderer,
        setPageExtent,
        readDisplayListPainter,
        syncCoordinator,
        headerContent,
        footerContent,
        firstPageHeaderContent,
        firstPageFooterContent,
        // HF rIds drive which hidden EditorView the pipeline sources from
        // AND the `data-rid` stamped on each painted slot. Omitting them
        // from this dep array let an rId swap between byte-identical
        // HeaderFooter objects reuse a stale runLayoutPipeline closure
        // and the painter emitted the previous slot's `data-rid` so
        // clicks routed to the wrong HF view (Codex #487 P2: 23:21).
        headerContentRId,
        footerContentRId,
        firstPageHeaderContentRId,
        firstPageFooterContentRId,
        sectionHeaderFooterRefs,
        _theme,
        sectionProperties,
        document,
        documentIdentity,
        defaultTabStop,
        mirrorMargins,
        styles,
        markupView,
        showCommentHighlights,
        altChunkMarkerText,
        layoutInputSignature,
        hyphenationReadiness,
      ],
    );
    const runLayoutPipelineRef = useRef(runLayoutPipeline);
    const layoutInputSignatureRef = useRef(layoutInputSignature);
    useLayoutEffect(() => {
      runLayoutPipelineRef.current = runLayoutPipeline;
      layoutInputSignatureRef.current = layoutInputSignature;
      pageRendererRef.current = pageRenderer;
    }, [runLayoutPipeline, layoutInputSignature, pageRenderer]);
    /**
     * Lays out a layout-input change the initial font wait held back, once an
     * initial pass has painted and no wait is pending.
     */
    const runLayoutInputDeferredByFontWait = useCallback(() => {
      if (
        !layoutInputDeferredByFontWaitRef.current ||
        openingLayout.isPending()
      )
        return;
      layoutInputDeferredByFontWaitRef.current = false;
      const state = readLayoutState();
      // The pass that ended the wait has usually read the change already.
      if (
        state &&
        (laidOutLayoutInputSignatureRef.current !==
          layoutInputSignatureRef.current ||
          state.doc !== layoutSessionRef.current.lastPmDoc)
      )
        runLayoutPipelineRef.current(state, { reason: "layout-input" });
    }, [openingLayout, readLayoutState]);

    useLayoutEffect(() => {
      finishOpeningRef.current = () => {
        openingLayout.finish();
        if (layoutDocumentRef.current === documentIdentityRef.current) return;
        // The pages still show a replaced document whose successor has not
        // begun its wait.
        const state = readLayoutState();
        if (state) runLayoutPipelineRef.current(state, { reason: "initial" });
      };
    }, [openingLayout, readLayoutState]);
    useEffect(() => {
      const container = containerRef.current;
      return container
        ? finishBeforePageInput(container, finishOpening)
        : undefined;
    }, [finishOpening]);
    /** The page container, or `null` while it shows another document. */
    const readCurrentPages = useCallback(
      () =>
        layoutDocumentRef.current === documentIdentityRef.current
          ? pagesContainerRef.current
          : null,
      [],
    );

    const documentIORef = useRef(documentIO);
    useLayoutEffect(() => {
      documentIORef.current = documentIO;
    }, [documentIO]);
    useLayoutEffect(() => {
      runtime.commit({
        controller: {
          getEditorApi: () => hiddenPMRef.current,
          getLayout: () => layoutRef.current,
          runLayout: (state, options) =>
            runLayoutPipelineRef.current(state, options),
          getDocumentIO: () => documentIORef.current,
        },
        hyphenation: {
          relayout: () => {
            // The initial layout still to come reads the loaded dictionary.
            if (openingLayout.isPending()) return;
            const state = readLayoutState();
            if (!state) return;
            runLayoutPipelineRef.current(state, {
              reason: "hyphenation-ready",
            });
          },
          onError: (error) => onErrorRef.current?.(error),
        },
        readState: () =>
          hiddenPMRef.current?.readCurrentState() ??
          readPrecomputedInitialStateRef.current(),
        composingViews: () =>
          hiddenPMRef.current?.isCanonicalComposing()
            ? [
                noteEditorRef.current?.getActiveView() ?? null,
                activeHeaderFooterRId
                  ? (hfPMsRef.current?.getView(activeHeaderFooterRId) ?? null)
                  : null,
                hiddenPMRef.current.getView(),
              ]
            : null,
      });
    }, [runtime, openingLayout, readLayoutState, activeHeaderFooterRId]);
    const getActiveEditorStory = useCallback(
      () =>
        resolveActiveEditorStory({
          bodyView: hiddenPMRef.current?.getView() ?? null,
          headerFooterView:
            hfEditMode && activeHeaderFooterRId
              ? (hfPMsRef.current?.getView(activeHeaderFooterRId) ?? null)
              : null,
          noteView: noteEditorRef.current?.getActiveView() ?? null,
        }),
      [activeHeaderFooterRId, hfEditMode],
    );

    const getCanonicalActiveStory = useCallback((): OpStory => {
      const note = activeNoteStoryRef.current;
      if (note) return { kind: note.kind, id: note.noteId };
      if (hfEditMode && activeHeaderFooterRId)
        return { kind: hfEditMode, rId: activeHeaderFooterRId };
      return "main";
    }, [hfEditMode, activeHeaderFooterRId]);

    // Painter-level settings: changing one does not change the layout, so
    // nothing else would repaint. `pageRenderer` belongs here for the same
    // reason, and the Vue adapter watches the same three.
    const paintSettings = useMemo(
      () => ({ marginGuideColor, showMarginGuides, pageRenderer }),
      [marginGuideColor, showMarginGuides, pageRenderer],
    );
    const previousPaintSettingsRef = useRef<typeof paintSettings | null>(null);
    useEffect(() => {
      const previous = previousPaintSettingsRef.current;
      previousPaintSettingsRef.current = paintSettings;
      if (previous === null || previous === paintSettings) return;
      folioEditor.relayout();
    }, [folioEditor, paintSettings]);

    // =========================================================================
    // Coalesced Layout (rAF throttle)
    // =========================================================================

    // The "when to lay out" policy (coalesce a typing burst into one pass, with a
    // latency cap) lives in the framework-agnostic layout scheduler; this adapter
    // just feeds it transactions and points it at runLayoutPipeline.
    const [documentChangeNotifier] = useState(changeNotifiers.create);
    // A note edit moves the model as it is typed and tells the host once it
    // settles; a body notification due by then carries it instead.
    const [noteChangeNotifier] = useState(changeNotifiers.create);
    const notifiedDocumentRef = useRef(documentIdentity);
    useLayoutEffect(() => {
      if (notifiedDocumentRef.current === documentIdentity) return;
      notifiedDocumentRef.current = documentIdentity;
      // An edit still unreported is dropped: by now the host's handlers are
      // about the next document. A host that wants it reads the document
      // before it opens another.
      changeNotifiers.cancelAll();
      // Controls placed on the replaced pages hold positions in them.
      setTableInsertButton(null);
      setSelectedImageInfo(null);
    }, [
      documentIdentity,
      changeNotifiers,
      setTableInsertButton,
      setSelectedImageInfo,
    ]);
    const documentModelRef = useRef(document);
    useLayoutEffect(() => {
      documentModelRef.current = document;
    }, [document]);

    /** Read the settled model held by the canonical session. */
    const settledDocumentChange =
      useCallback((): SettledDocumentChange | null => {
        const model = hiddenPMRef.current?.readCanonicalDocument() ?? null;
        return model === null ? null : { model, forHost: hostCopyOf(model) };
      }, []);

    const notifyDocumentChange = useCallback(() => {
      const change = settledDocumentChange();
      if (!change) return;
      noteChangeNotifier.cancel();
      // Open note, header and footer editors follow every commit, a
      // peer's included, from the session's projections; the document
      // prop changes only when the host's history records a change.
      noteEditorRef.current?.sync();
      hfPMsRef.current?.sync();
      onDocumentChangeRef.current?.(change);
      folioEmitterRef.current.emitLazy("docChange", change.forHost);
    }, [settledDocumentChange, noteChangeNotifier]);

    const readCanonicalDocument = useCallback(
      () => hiddenPMRef.current?.readCanonicalDocument() ?? null,
      [],
    );

    const scheduleDocumentChangeNotification = useCallback(() => {
      documentChangeNotifier.schedule(notifyDocumentChange);
    }, [documentChangeNotifier, notifyDocumentChange]);

    // Thin adapter over the framework-agnostic scheduler. Repeated calls in the
    // coalescing window paint once for the burst.
    const scheduleLayout = useCallback(() => {
      layoutScheduler.schedule();
    }, [layoutScheduler]);

    // Clean up the pending layout pass and the change notifications on unmount.
    useEffect(
      () => () => {
        layoutScheduler.dispose();
        changeNotifiers.cancelAll();
      },
      [layoutScheduler, changeNotifiers],
    );

    /**
     * Get caret position using DOM-based measurement.
     * This uses the browser's text rendering to get precise pixel positions.
     */
    const getCaretFromDom = useCallback((pmPos: number): DomCaretResult => {
      const pagesContainer = pagesContainerRef.current;
      if (!pagesContainer) return { type: "notFound" };
      const overlay = pagesContainer.parentElement?.querySelector(
        '[data-testid="selection-overlay"]',
      );
      const scale = paintedScale(pagesContainer);
      if (!overlay || scale === undefined) return { type: "notFound" };
      const overlayRect = overlay.getBoundingClientRect();
      const result = getCaretPositionFromDom(
        pagesContainer,
        pmPos,
        overlayRect,
      );
      switch (result.type) {
        case "shown": {
          const { x, y, height, pageIndex } = result.caret;
          return {
            type: "shown",
            caret: {
              x: x / scale,
              y: y / scale,
              height: height / scale,
              pageIndex,
            },
          };
        }
        case "hidden":
          return {
            type: "hidden",
            x: result.x / scale,
            y: result.y / scale,
            pageIndex: result.pageIndex,
          };
        case "notFound":
          return result;
        default:
          result satisfies never;
          return panic("Unhandled painted caret result");
      }
    }, []);

    const refreshBodyImeCaretAnchor = useCallback(() => {
      const view = hiddenPMRef.current?.getView();
      if (!view) {
        return;
      }

      const { selection } = view.state;
      const domCaret = selection.empty
        ? getCaretFromDom(
            visibleCaretPosition(
              projectMarkupView(view.state, markupView),
              selection.head,
            ),
          )
        : null;
      const place = domCaret ? domCaretPlace(domCaret) : null;
      const overlay = pagesContainerRef.current?.parentElement?.querySelector(
        '[data-testid="selection-overlay"]',
      );
      const overlayRect = overlay?.getBoundingClientRect();
      syncImeCaretAnchor({
        hiddenHost: hiddenPMRef.current?.getHostElement(),
        editorView: view,
        visibleCaret:
          place && overlayRect
            ? {
                left: overlayRect.left + place.x * zoom,
                top: overlayRect.top + place.y * zoom,
              }
            : null,
      });
    }, [getCaretFromDom, zoom, markupView]);

    const paintRange = useCallback(
      (state: EditorState, isCurrentRequest: () => boolean) => {
        const currentLayout = layoutRef.current;
        const currentBlocks = blocksRef.current;
        const currentMeasures = measuresRef.current;
        if (!currentLayout || currentBlocks.length === 0) return;
        const { from, to } = state.selection;
        // Range selection - show highlight rectangles using DOM-based approach
        const overlay = pagesContainerRef.current?.parentElement?.querySelector(
          '[data-testid="selection-overlay"]',
        );

        const scale = pagesContainerRef.current
          ? paintedScale(pagesContainerRef.current)
          : undefined;
        if (overlay && pagesContainerRef.current && scale !== undefined) {
          const overlayRect = overlay.getBoundingClientRect();
          const pages = visibleSelectionPages(pagesContainerRef.current);
          const domRects = getSelectionRectsFromDom(
            pagesContainerRef.current,
            from,
            to,
            overlayRect,
            pages,
          ).map((rect) => ({
            pageIndex: rect.pageIndex,
            x: rect.x / scale,
            y: rect.y / scale,
            width: rect.width / scale,
            height: rect.height / scale,
          }));

          if (domRects.length > 0 || pages?.size === 0) {
            setSelectionRects(domRects);
          } else {
            // Fallback to layout-based calculation
            const firstPage =
              pagesContainerRef.current.querySelector(".layout-page");
            if (firstPage) {
              const pageRect = firstPage.getBoundingClientRect();
              const pageOffsetX = (pageRect.left - overlayRect.left) / scale;
              const pageOffsetY = (pageRect.top - overlayRect.top) / scale;
              setSelectionRects([]);
              void loadSelectionGeometry().then(
                ({ selectionToRects }) => {
                  if (!isCurrentRequest()) {
                    return undefined;
                  }

                  const rects = selectionToRects(
                    currentLayout,
                    currentBlocks,
                    currentMeasures,
                    from,
                    to,
                    pages?.keys(),
                  );
                  const adjustedRects = rects.map((rect) => ({
                    height: rect.height,
                    pageIndex: rect.pageIndex,
                    width: rect.width,
                    x: rect.x + pageOffsetX,
                    y: rect.y + pageOffsetY,
                  }));
                  setSelectionRects(adjustedRects);
                  return undefined;
                },
                () => {
                  if (isCurrentRequest()) {
                    setSelectionRects([]);
                  }
                  return undefined;
                },
              );
            } else {
              setSelectionRects([]);
            }
          }
        } else {
          setSelectionRects([]);
        }
      },
      [setSelectionRects],
    );

    /**
     * Update selection overlay from PM selection.
     */
    const updateSelectionOverlay = useCallback(
      (state: EditorState) => {
        const { from, to } = state.selection;
        const isCurrentRequest = selectionOverlayRequestGate.begin();

        // Feed the template-directives overlay the caret head so it can emphasise
        // the innermost block around it. Gated on there being directives at all,
        // so a plain (non-template) document pays no extra re-render per keystroke.
        if (directivesRef.current.length > 0) {
          setDirectiveCaretPos(state.selection.head);
        }

        // Always notify selection change (for toolbar sync) even if layout not ready
        // Use ref to avoid infinite loops when callback is unstable
        onSelectionChangeRef.current?.(from, to);
        folioEmitterRef.current.emit("selectionChange", { from, to });
        // `onSelectionTextChange` carries the resolved text
        // alongside the range so consumers (anonymisation
        // term prefill, etc.) don't need to hold a reference
        // to the editor view themselves. `textBetween` with
        // a single space for both leaf-block and block
        // separators collapses table cells, paragraphs, and
        // inline atoms into a single-line phrase.
        if (onSelectionTextChangeRef.current) {
          const text =
            from === to ? "" : state.doc.textBetween(from, to, " ", " ");
          onSelectionTextChangeRef.current({ from, to, text });
        }

        // While typing hides the overlay, the anchor stays where it is: the
        // reveal moves it to the new caret, and resetting it in between would
        // send a composition started meanwhile to the unanchored position.
        if (suppressSelectionOverlayRef.current) {
          setSelectionRects([]);
          return;
        }

        // Update visual cell selection highlighting on visible layout table cells
        if (pagesContainerRef.current) {
          // Clear previous cell highlighting
          const prevSelected = pagesContainerRef.current.querySelectorAll(
            ".layout-table-cell-selected",
          );
          for (const el of Array.from(prevSelected)) {
            el.classList.remove("layout-table-cell-selected");
          }

          // If CellSelection, highlight the corresponding visible cells
          // Use duck-typing ($anchorCell) instead of instanceof to avoid bundling issues
          const sel = state.selection as CellSelection;
          const isCellSel =
            "$anchorCell" in sel && typeof sel.forEachCell === "function";
          if (isCellSel) {
            // Collect ranges [cellStart, cellEnd) for each selected cell
            const selectedRanges: [number, number][] = [];
            sel.forEachCell((node, pos) => {
              selectedRanges.push([pos, pos + node.nodeSize]);
            });

            // Find visible layout cells whose pmStart falls inside a selected cell range
            const allCells = htmlQueryAll(
              pagesContainerRef.current,
              ".layout-table-cell",
            );
            for (const cellEl of allCells) {
              const pmPos = readPaintedStart(cellEl);
              if (pmPos !== undefined) {
                for (const [start, end] of selectedRanges) {
                  if (pmPos >= start && pmPos < end) {
                    cellEl.classList.add("layout-table-cell-selected");
                    break;
                  }
                }
              }
            }
          }
        }

        const currentLayout = layoutRef.current;
        const currentBlocks = blocksRef.current;
        const currentMeasures = measuresRef.current;
        if (!currentLayout || currentBlocks.length === 0) {
          syncImeCaretAnchor({
            hiddenHost: hiddenPMRef.current?.getHostElement(),
            editorView: hiddenPMRef.current?.getView(),
            visibleCaret: null,
          });
          return;
        }

        // Collapsed selection - show caret
        if (from === to) {
          // A caret in text the markup view does not show paints at the
          // nearest place the view shows.
          const caretPos = visibleCaretPosition(
            projectMarkupView(state, markupView),
            from,
          );
          // Use DOM-based caret positioning for accuracy
          const domCaret = getCaretFromDom(caretPos);
          const place = domCaretPlace(domCaret);
          if (place) {
            setCaretPosition(domCaret.type === "shown" ? domCaret.caret : null);
            const overlay =
              pagesContainerRef.current?.parentElement?.querySelector(
                '[data-testid="selection-overlay"]',
              );
            const overlayRect = overlay?.getBoundingClientRect();
            syncImeCaretAnchor({
              hiddenHost: hiddenPMRef.current?.getHostElement(),
              editorView: hiddenPMRef.current?.getView(),
              visibleCaret: overlayRect
                ? {
                    left: overlayRect.left + place.x * zoom,
                    top: overlayRect.top + place.y * zoom,
                  }
                : null,
            });
          } else {
            // Fallback to layout-based calculation if DOM not ready
            const overlay =
              pagesContainerRef.current?.parentElement?.querySelector(
                '[data-testid="selection-overlay"]',
              );
            const firstPage =
              pagesContainerRef.current?.querySelector(".layout-page");
            const scale = pagesContainerRef.current
              ? paintedScale(pagesContainerRef.current)
              : undefined;

            if (overlay && firstPage && scale !== undefined) {
              const overlayRect = overlay.getBoundingClientRect();
              const pageRect = firstPage.getBoundingClientRect();
              setCaretPosition(null);
              void loadSelectionGeometry().then(
                ({ getCaretPosition }) => {
                  if (!isCurrentRequest()) {
                    return undefined;
                  }

                  const result = getCaretPosition(
                    currentLayout,
                    currentBlocks,
                    currentMeasures,
                    caretPos,
                  );
                  if (result.type === "shown") {
                    const { caret } = result;
                    const fallbackCaret = {
                      ...caret,
                      x: caret.x + (pageRect.left - overlayRect.left) / scale,
                      y: caret.y + (pageRect.top - overlayRect.top) / scale,
                    };
                    setCaretPosition(fallbackCaret);
                    syncImeCaretAnchor({
                      hiddenHost: hiddenPMRef.current?.getHostElement(),
                      editorView: hiddenPMRef.current?.getView(),
                      visibleCaret: {
                        left: overlayRect.left + fallbackCaret.x * zoom,
                        top: overlayRect.top + fallbackCaret.y * zoom,
                      },
                    });
                  } else {
                    setCaretPosition(null);
                    syncImeCaretAnchor({
                      hiddenHost: hiddenPMRef.current?.getHostElement(),
                      editorView: hiddenPMRef.current?.getView(),
                      visibleCaret: null,
                    });
                  }
                  return undefined;
                },
                () => {
                  if (isCurrentRequest()) {
                    setCaretPosition(null);
                    syncImeCaretAnchor({
                      hiddenHost: hiddenPMRef.current?.getHostElement(),
                      editorView: hiddenPMRef.current?.getView(),
                      visibleCaret: null,
                    });
                  }
                  return undefined;
                },
              );
            } else {
              setCaretPosition(null);
              syncImeCaretAnchor({
                hiddenHost: hiddenPMRef.current?.getHostElement(),
                editorView: hiddenPMRef.current?.getView(),
                visibleCaret: null,
              });
            }
          }
          setSelectionRects([]);
        } else {
          syncImeCaretAnchor({
            hiddenHost: hiddenPMRef.current?.getHostElement(),
            editorView: hiddenPMRef.current?.getView(),
            visibleCaret: null,
          });
          paintRange(state, isCurrentRequest);
          setCaretPosition(null);
        }
      },
      [
        getCaretFromDom,
        paintRange,
        selectionOverlayRequestGate,
        zoom,
        markupView,
        setSelectionRects,
        setCaretPosition,
        setDirectiveCaretPos,
      ],
      // NOTE: onSelectionChange removed from dependencies - accessed via ref to prevent infinite loops
    );
    useLayoutEffect(() => {
      updateSelectionOverlayRef.current = updateSelectionOverlay;
      runtime.commitSelectionUpdate(updateSelectionOverlay);
    }, [runtime, updateSelectionOverlay]);

    useEffect(() => {
      const pagesContainer = pagesContainerRef.current;
      if (!pagesContainer) return undefined;

      let animationFrame: number | null = null;
      const cancelPending = () => {
        if (animationFrame !== null) {
          cancelAnimationFrame(animationFrame);
          animationFrame = null;
        }
      };
      cancelPendingPaintedSelectionRef.current = cancelPending;
      const repaintSelection = () => {
        cancelPending();
        animationFrame = requestAnimationFrame(() => {
          animationFrame = null;
          const state = hiddenPMRef.current?.getState();
          if (state) runtime.updateSelection(state);
        });
      };
      pagesContainer.addEventListener(PAINTER_PAINTED_EVENT, repaintSelection);
      return () => {
        cancelPending();
        if (cancelPendingPaintedSelectionRef.current === cancelPending) {
          cancelPendingPaintedSelectionRef.current = null;
        }
        pagesContainer.removeEventListener(
          PAINTER_PAINTED_EVENT,
          repaintSelection,
        );
      };
    }, [runtime]);

    // Read the highlights the editor derives from the shown text of every
    // story, tell the host when the occurrences changed, and project them
    // onto container-space rectangles: painted spans of each match's story,
    // and the layout for body text whose spans are not painted yet.
    const updateAnonymizationOverlay = useCallback(() => {
      const isCurrentRequest = anonymizationOverlayRequestGate.begin();
      // Without terms nothing is read: the host's list arrives through the
      // hidden editor, and a new list gives this callback a new identity.
      const highlights =
        anonymizationTerms === undefined
          ? NO_ANONYMIZATION_HIGHLIGHTS
          : (readInternalFolioEditor(
              folioEditor,
            )?.getAnonymizationHighlights() ?? NO_ANONYMIZATION_HIGHLIGHTS);
      if (highlights.matches !== anonymizationMatchesRef.current) {
        anonymizationMatchesRef.current = highlights.matches;
        onAnonymizationMatchesChangeRef.current?.(highlights.matches);
      }
      const pagesContainer = pagesContainerRef.current;
      if (highlights.shown.length === 0 || !pagesContainer) {
        setAnonymizationRectGroups((prev) => (prev.length === 0 ? prev : []));
        return;
      }
      void projectRangesToRects(highlights.shown, {
        pagesContainer,
        layout: layoutRef.current,
        blocks: blocksRef.current,
        measures: measuresRef.current,
      }).then(
        (projected) => {
          if (!isCurrentRequest()) return undefined;
          setAnonymizationRectGroups(
            projected.map(({ range, rects }) => ({
              rects,
              label: range.label,
              canonical: range.canonical,
            })),
          );
          return undefined;
        },
        () => undefined,
      );
    }, [
      anonymizationOverlayRequestGate,
      anonymizationTerms,
      folioEditor,
      setAnonymizationRectGroups,
    ]);

    // Project the autocomplete suggestion's anchor onto container
    // coordinates so {@link AutocompleteCaretOverlay} can paint the
    // ghost text at the cursor's pixel position. Pulls from the
    // ref so this can run from a transaction handler without
    // re-creating callbacks per render.
    const updateAutocompleteOverlay = useCallback(() => {
      const requestIsLatest = autocompleteOverlayRequestGate.begin();
      const current = autocompleteSuggestionRef.current;
      const isCurrentRequest = () =>
        requestIsLatest() &&
        autocompleteSuggestionRef.current === current &&
        current.status !== "idle" &&
        current.text.length > 0;

      if (current.status === "idle" || current.text.length === 0) {
        setAutocompleteCaret(null);
        setAutocompleteText("");
        setAutocompleteIsStreaming(false);
        return;
      }
      const currentLayout = layoutRef.current;
      const currentBlocks = blocksRef.current;
      const currentMeasures = measuresRef.current;
      if (!currentLayout || currentBlocks.length === 0) {
        return;
      }
      const anchor = hiddenPMRef.current?.autocomplete.editorAnchor() ?? null;
      if (anchor === null) {
        setAutocompleteCaret(null);
        return;
      }
      // Caret geometry is in the lazily-loaded selection-geometry chunk (kept out
      // of the initial Folio bundle), so resolve it the same way the selection
      // and anchor-position overlays do.
      void loadSelectionGeometry().then(
        ({ getCaretPosition }) => {
          if (!isCurrentRequest()) {
            return undefined;
          }

          const caret = autocompleteCaretPosition(
            getCaretPosition(
              currentLayout,
              currentBlocks,
              currentMeasures,
              anchor,
            ),
          );
          if (!isCurrentRequest()) {
            return undefined;
          }

          if (caret === null) {
            setAutocompleteCaret(null);
            return undefined;
          }
          const pagesContainer = pagesContainerRef.current;
          const overlay = pagesContainer?.parentElement?.querySelector(
            '[data-testid="selection-overlay"]',
          );
          const firstPage = pagesContainer?.querySelector(".layout-page");
          const scale = pagesContainer
            ? paintedScale(pagesContainer)
            : undefined;
          if (!overlay || !firstPage || scale === undefined) {
            setAutocompleteCaret(null);
            return undefined;
          }
          const overlayRect = overlay.getBoundingClientRect();
          const pageRect = firstPage.getBoundingClientRect();
          const pageOffsetX = (pageRect.left - overlayRect.left) / scale;
          const pageOffsetY = (pageRect.top - overlayRect.top) / scale;
          if (!isCurrentRequest()) {
            return undefined;
          }

          // Bound the ghost text to the caret's page content column so a
          // multi-line suggestion wraps inside the page instead of running
          // off the right edge. `caret.x` is page-left relative (same origin
          // as the page geometry), so the right content boundary is
          // `size.w - margins.right`; `pageOffsetX` cancels between the two.
          const caretPage = currentLayout.pages.at(caret.pageIndex);
          const maxWidth = caretPage
            ? Math.max(
                AUTOCOMPLETE_GHOST_MIN_WIDTH,
                caretPage.size.w - caretPage.margins.right - caret.x,
              )
            : undefined;

          setAutocompleteCaret({
            x: caret.x + pageOffsetX,
            y: caret.y + pageOffsetY,
            lineHeight: caret.height,
            maxWidth,
          });
          setAutocompleteText(current.text);
          setAutocompleteIsStreaming(current.status === "streaming");
          return undefined;
        },
        () => undefined,
      );
    }, [
      autocompleteOverlayRequestGate,
      setAutocompleteText,
      setAutocompleteCaret,
    ]);

    // Project template-directive ranges (kept in sync by the
    // templateDirectives plugin) onto container-space rects. Shares
    // the projection pipeline with anonymization via
    // `projectRangesToRects`.
    const updateDirectivesOverlay = useCallback(() => {
      const isCurrentRequest = directivesOverlayRequestGate.begin();
      // A marker with an active fill-preview value already reads as filled
      // (orange substituted run); suppress its blue marker tint so filled and
      // to-be-filled markers are visually disjoint.
      const previewedStarts = new Set(
        templatePreviewRef.current.entries.map((entry) => entry.from),
      );
      const ranges = directivesRef.current.filter(
        (range) =>
          !(range.kind === "placeholder" && previewedStarts.has(range.from)),
      );
      const pagesContainer = pagesContainerRef.current;
      if (ranges.length === 0 || !pagesContainer) {
        const currentRanges = directivesRef.current;
        setDirectiveProjection((prev) =>
          prev.groups.length === 0 && prev.ranges === currentRanges
            ? prev
            : { groups: [], ranges: currentRanges },
        );
        setDirectiveGutter(null);
        return;
      }
      setDirectiveGutter(measureDirectiveGutter(pagesContainer));
      void (async () => {
        const projected = await projectRangesToRects(ranges, {
          pagesContainer,
          layout: layoutRef.current,
          blocks: blocksRef.current,
          measures: measuresRef.current,
        });
        if (isCurrentRequest()) {
          setDirectiveProjection({
            groups: projected,
            ranges: directivesRef.current,
          });
        }
      })();
    }, [
      directivesOverlayRequestGate,
      setDirectiveProjection,
      setDirectiveGutter,
    ]);

    // Project pending AI suggestions (kept in sync by the
    // aiSuggestionDecorations plugin) onto container-space rects: dotted
    // severity underlines, plus the focused suggestion's in-text diff
    // (struck-through original + adjacent replacement text).
    const updateAISuggestionsOverlay = useCallback(() => {
      const isCurrentRequest = aiSuggestionsOverlayRequestGate.begin();
      const { suggestions, focusedId } = aiSuggestionsRef.current;
      const pending = suggestions.filter(
        (suggestion) =>
          suggestion.status === "pending" &&
          suggestion.range.from >= 0 &&
          suggestion.range.to > suggestion.range.from,
      );
      const pagesContainer = pagesContainerRef.current;
      if (pending.length === 0 || !pagesContainer) {
        setAiSuggestionRectGroups((prev) => (prev.length === 0 ? prev : []));
        return;
      }
      void (async () => {
        const projected = await projectRangesToRects(
          pending.map((suggestion) => ({
            from: suggestion.range.from,
            to: suggestion.range.to,
            suggestion,
          })),
          {
            pagesContainer,
            layout: layoutRef.current,
            blocks: blocksRef.current,
            measures: measuresRef.current,
          },
        );
        if (!isCurrentRequest()) {
          return;
        }
        const focused = projected.find(
          ({ range }) => range.suggestion.id === focusedId,
        );
        const fonts = collectRunFontsAtPmPositions(
          pagesContainer,
          focused ? [focused.range.from] : [],
        );
        setAiSuggestionRectGroups(
          projected.map(({ range, rects }) => ({
            suggestion: range.suggestion,
            rects,
            focused: range.suggestion.id === focusedId,
            font:
              range.suggestion.id === focusedId
                ? (fonts.get(range.from) ?? null)
                : null,
          })),
        );
      })();
    }, [aiSuggestionsOverlayRequestGate, setAiSuggestionRectGroups]);

    // Project the current passage-highlight range (held in a ref, pushed via
    // the ref method) onto container-space rects. Shares the projection pipeline
    // with the anonymization / directive / AI-suggestion overlays.
    const updatePassageHighlightOverlay = useCallback(() => {
      const isCurrentRequest = passageHighlightOverlayRequestGate.begin();
      const range = passageHighlightRangeRef.current;
      const pagesContainer = pagesContainerRef.current;
      if (range === null || !pagesContainer) {
        setPassageHighlightRects((prev) => (prev.length === 0 ? prev : []));
        return;
      }
      void (async () => {
        const projected = await projectRangesToRects([range], {
          pagesContainer,
          layout: layoutRef.current,
          blocks: blocksRef.current,
          measures: measuresRef.current,
        });
        if (!isCurrentRequest()) {
          return;
        }
        setPassageHighlightRects(projected.at(0)?.rects ?? []);
      })();
    }, [passageHighlightOverlayRequestGate, setPassageHighlightRects]);

    const setPassageHighlightImpl = useCallback(
      (range: { from: number; to: number } | null) => {
        passageHighlightRangeRef.current = range;
        if (range === null) {
          passageHighlightOverlayRequestGate.invalidate();
          setPassageHighlightRects((prev) => (prev.length === 0 ? prev : []));
          return;
        }
        updatePassageHighlightOverlay();
      },
      [
        passageHighlightOverlayRequestGate,
        updatePassageHighlightOverlay,
        setPassageHighlightRects,
      ],
    );

    const hideSelectionOverlayDuringInput = useCallback(
      (state: EditorState) => {
        selectionOverlayRequestGate.invalidate();
        suppressSelectionOverlayRef.current = true;
        hideSelectionOverlay(selectionOverlayRef.current);
        setSelectionRects([]);

        if (revealSelectionOverlayTimerRef.current !== null) {
          window.clearTimeout(revealSelectionOverlayTimerRef.current);
        }

        revealSelectionOverlayTimerRef.current = window.setTimeout(() => {
          revealSelectionOverlayTimerRef.current = null;
          suppressSelectionOverlayRef.current = false;
          updateSelectionOverlay(hiddenPMRef.current?.getState() ?? state);
        }, SELECTION_REVEAL_AFTER_INPUT_DELAY);
      },
      [selectionOverlayRequestGate, updateSelectionOverlay, setSelectionRects],
    );

    useEffect(
      () => () => {
        selectionOverlayRequestGate.invalidate();
        anonymizationOverlayRequestGate.invalidate();
        autocompleteOverlayRequestGate.invalidate();
        directivesOverlayRequestGate.invalidate();
        aiSuggestionsOverlayRequestGate.invalidate();
        passageHighlightOverlayRequestGate.invalidate();

        if (revealSelectionOverlayTimerRef.current !== null) {
          window.clearTimeout(revealSelectionOverlayTimerRef.current);
          revealSelectionOverlayTimerRef.current = null;
        }
      },
      [
        aiSuggestionsOverlayRequestGate,
        anonymizationOverlayRequestGate,
        autocompleteOverlayRequestGate,
        directivesOverlayRequestGate,
        passageHighlightOverlayRequestGate,
        selectionOverlayRequestGate,
      ],
    );

    // =========================================================================
    // Event Handlers
    // =========================================================================

    const paintCommittedCaret = useCallback(
      (node: Text, offset: number) => {
        const overlay = selectionOverlayRef.current;
        const page = node.parentElement?.closest(".layout-page");
        const scale = pagesContainerRef.current
          ? paintedScale(pagesContainerRef.current)
          : undefined;
        if (
          !overlay ||
          !page ||
          !hiddenPMRef.current?.isFocused() ||
          scale === undefined
        )
          return false;
        // The run still carries the previous layout's position range. Measure
        // the committed text boundary directly, including insertions at its end.
        const range = node.ownerDocument.createRange();
        range.setStart(node, offset);
        range.collapse(true);
        const rect = range.getBoundingClientRect();
        if (!rect.height) return false;
        const base = overlay.getBoundingClientRect();
        suppressSelectionOverlayRef.current = false;
        setCaretPosition({
          x: (rect.left - base.left) / scale,
          y: (rect.top - base.top) / scale,
          height: rect.height / scale,
          pageIndex: Number(page.getAttribute("data-page-number") || 1) - 1,
        });
        return true;
      },
      [setCaretPosition],
    );

    /**
     * Handle PM transaction - re-layout on content/selection change.
     */
    const handleTransaction = useCallback(
      (update: HiddenEditorTransactionUpdate) => {
        const { newState, docChanged } = update;
        const nextDirectives =
          templateDirectivesKey.getState(newState)?.ranges ?? [];
        if (nextDirectives !== directivesRef.current) {
          directivesRef.current = nextDirectives;
          // On a doc edit the layout is about to reflow; projecting now places
          // the new ranges against the stale (pre-reflow) layout, so the marker
          // highlights jitter sideways for a frame. Defer to the post-layout
          // effect (keyed on `updateDirectivesOverlay`), which re-projects against
          // the settled layout — the same deferral the selection overlay uses.
          // Only project inline when ranges change without a doc change (no
          // reflow pending, so the current layout is already correct).
          if (!docChanged) {
            updateDirectivesOverlay();
          }
        }

        // Template fill preview: the substituted values, and the blocks a
        // hidden conditional drops, are part of the flow blocks the painter
        // lays out, so a preview change must re-run the layout pipeline (doc
        // edits already do via scheduleLayout below). Value edits and hidden
        // spans invalidate just the affected PM ranges so the incremental
        // measure path can skip untouched blocks; a mode toggle restyles every
        // substituted run, so it takes the full pass.
        const nextPreviewState = templatePreviewValuesKey.getState(newState);
        const nextPreviewEntries =
          nextPreviewState?.entries ?? EMPTY_TEMPLATE_PREVIEW_ENTRIES;
        const nextPreviewHidden =
          nextPreviewState?.hidden ?? EMPTY_TEMPLATE_PREVIEW_HIDDEN;
        const nextPreviewMode = nextPreviewState?.preview?.mode ?? "plain";
        if (
          nextPreviewEntries !== templatePreviewRef.current.entries ||
          nextPreviewHidden !== templatePreviewRef.current.hidden ||
          nextPreviewMode !== templatePreviewRef.current.mode
        ) {
          const previousPreview = templatePreviewRef.current;
          templatePreviewRef.current = {
            entries: nextPreviewEntries,
            hidden: nextPreviewHidden,
            mode: nextPreviewMode,
          };
          if (
            !docChanged &&
            (nextPreviewMode !== previousPreview.mode ||
              templatePreviewDirtyRange(
                previousPreview,
                templatePreviewRef.current,
              ) !== null)
          ) {
            scheduleLayout();
          }
        }

        // AI suggestions: the plugin remaps its ranges through doc edits,
        // so the ref always holds projectable positions.
        const nextAiState = aiSuggestionDecorationsKey.getState(newState);
        const nextAiSuggestions =
          nextAiState?.suggestions ?? EMPTY_AI_SUGGESTIONS;
        const nextAiFocusedId = nextAiState?.focusedId ?? null;
        if (
          nextAiSuggestions !== aiSuggestionsRef.current.suggestions ||
          nextAiFocusedId !== aiSuggestionsRef.current.focusedId
        ) {
          aiSuggestionsRef.current = {
            suggestions: nextAiSuggestions,
            focusedId: nextAiFocusedId,
          };
          if (!docChanged) {
            updateAISuggestionsOverlay();
          }
        }

        if (docChanged) {
          const current = syncCoordinator.isSafeToRender();
          syncCoordinator.incrementStateSeq();

          // A passage highlight is a pointer into the pre-edit document; once
          // the user edits, drop it rather than trying to remap it (unlike the
          // plugin-driven overlays, a citation highlight should just disappear).
          if (passageHighlightRangeRef.current !== null) {
            passageHighlightRangeRef.current = null;
            passageHighlightOverlayRequestGate.invalidate();
            setPassageHighlightRects((prev) => (prev.length === 0 ? prev : []));
          }

          hideSelectionOverlayDuringInput(newState);

          layoutScheduler.schedule(
            current
              ? () =>
                  paintCommittedLine(
                    pagesContainerRef.current,
                    update,
                    paintCommittedCaret,
                  )
              : undefined,
          );

          // Convert back to the Folio document model off the keypress path.
          scheduleDocumentChangeNotification();
        }

        // Request selection update (will only execute when layout is current)
        syncCoordinator.requestRender();

        // Only update selection overlay immediately for non-doc-changing transactions
        // (e.g. arrow keys, clicks). For doc changes, the overlay will be updated
        // after layout completes via the useEffect([layout]) hook, avoiding cursor
        // flicker from stale DOM positions.
        if (!docChanged) {
          updateSelectionOverlay(newState);
        }
      },
      [
        layoutScheduler,
        scheduleLayout,
        scheduleDocumentChangeNotification,
        hideSelectionOverlayDuringInput,
        paintCommittedCaret,
        setPassageHighlightRects,
        updateSelectionOverlay,
        updateDirectivesOverlay,
        updateAISuggestionsOverlay,
        passageHighlightOverlayRequestGate,
        syncCoordinator,
      ],
      // NOTE: onDocumentChange removed from dependencies - accessed via ref to prevent infinite loops
    );

    /**
     * Lay out what the hidden view shows while a canonical composition grows
     * or after it ends, as an edit would, without reporting a document change:
     * the composition reaches the host once it commits.
     */
    const layoutCanonicalComposition = useCallback(() => {
      syncCoordinator.incrementStateSeq();
      const state = hiddenPMRef.current?.getState();
      if (state) hideSelectionOverlayDuringInput(state);
      scheduleLayout();
      syncCoordinator.requestRender();
    }, [syncCoordinator, hideSelectionOverlayDuringInput, scheduleLayout]);

    const readEmbeddedFontFamilyMap = useCallback(
      () => layoutSessionRef.current.embeddedFontFamilyMap,
      [],
    );
    /** The finished pass of the document the editor holds, never a replaced one's. */
    const readLaidOutFlow = useCallback(() => {
      finishOpening();
      return layoutDocumentRef.current === documentIdentityRef.current
        ? laidOutFlowRef.current
        : null;
    }, [finishOpening]);

    /**
     * Handle a transaction on a persistent hidden HF EditorView.
     *
     * Two responsibilities:
     *   1. Mirror the PM doc back into `Document.package.headers/footers[rId].content`
     *      so the existing save path (which reads `hf.content`) ships the latest
     *      HF content. Mutating in place matches upstream's pattern and avoids
     *      churning history on every keystroke (the persistent PM is the
     *      source of truth while loaded — same model the body PM uses).
     *   2. Re-run the layout pipeline so the painter repaints with the new
     *      HF blocks. We reuse the body PM's current state as the layout
     *      input because `scheduleLayout` derives body blocks from that
     *      state; the HF blocks are pulled from the HF PM via
     *      `renderHfFromContentOrPm` on the next layout tick.
     */
    const [hfCaretSelection, setHfCaretSelection] =
      useEqualState<HfCaretSelection | null>(null);
    const [previousHfEditMode, setPreviousHfEditMode] = useState(hfEditMode);
    if (previousHfEditMode !== hfEditMode) {
      setPreviousHfEditMode(hfEditMode);
      if (!hfEditMode) setHfCaretSelection(null);
    }
    // Page number (1-indexed) of the painted slot the user most recently
    // clicked / dispatched into. Persisted across HF PM transactions so
    // typing after a click on page 5 keeps the caret on page 5 — without
    // this, the painter would scope the caret to whichever painted instance
    // of the rId the lookup found first (page 1) on every subsequent
    // selection update (Codex #487 P2: 21:28).
    const activeHfPageNumberRef = useRef<number | null>(null);

    const handleHfPmTransaction = useCallback(
      (
        rId: string,
        kind: "header" | "footer",
        view: EditorView,
        docChanged: boolean,
        selectionChanged: boolean,
      ) => {
        // HiddenHeaderFooterPMs writes the new blocks into
        // package.headers/footers[rId].content in place inside its own
        // dispatchTransaction, so we only need to nudge the layout pipeline
        // and update HF caret + toolbar state here.
        if (docChanged) {
          // The body HiddenProseMirror view may still be deferred when the
          // user enters HF editing first (a doc opened without
          // collaboration that hasn't been clicked into yet). The HF PMs
          // are mounted unconditionally so an HF transaction can fire
          // before any body view exists; without a body state the scheduled
          // pass has nothing to lay out and the painter never repainted
          // the in-flight HF edit (Codex #487 P1: 21:59 review). The pass
          // reads the precomputed initial state when present; otherwise
          // force-create the view via `ensureHiddenEditorView` so it reads
          // the view's state.
          if (
            !hiddenPMRef.current?.getState() &&
            !readPrecomputedInitialStateRef.current()
          ) {
            ensureHiddenEditorView({ sync: true });
          }
          scheduleLayout();
          scheduleDocumentChangeNotification();
        }
        if (docChanged || selectionChanged) {
          const { from, to } = view.state.selection;
          const pageNumber = activeHfPageNumberRef.current;
          setHfCaretSelection({
            rId,
            kind,
            from,
            to,
            ...(pageNumber !== null ? { pageNumber } : {}),
          });
          // Fan the HF PM selection out the same channel the body PM uses
          // (DocxEditor's onSelectionChange handler then re-reads the
          // active view via getActiveEditorView and re-syncs FormattingBar
          // / context state to the HF surface). Without this the toolbar
          // would freeze on the previous body selection while its actions
          // dispatch on the HF view.
          onSelectionChangeRef.current?.(from, to);
          folioEmitterRef.current.emit("selectionChange", { from, to });
        }
      },
      [
        scheduleLayout,
        ensureHiddenEditorView,
        scheduleDocumentChangeNotification,
        setHfCaretSelection,
      ],
    );

    const handleNoteStoryTransaction = useCallback(
      (view: EditorView, docChanged: boolean, selectionChanged: boolean) => {
        if (docChanged) {
          scheduleLayout();
        }
        if (docChanged || selectionChanged) {
          const { from, to } = view.state.selection;
          onSelectionChangeRef.current?.(from, to);
          folioEmitterRef.current.emit("selectionChange", { from, to });
        }
      },
      [scheduleLayout],
    );

    const handleNoteDocumentChange = useCallback(
      // A note edit moves the model as it is typed; the host hears of it once
      // the edit settles, with one copy of the model as it then stands.
      (model: ReadonlyDocument) => {
        onDocumentChangeRef.current?.({ model, forHost: null });
        noteChangeNotifier.schedule(() => {
          if (documentChangeNotifier.isPending()) return;
          const settled =
            hiddenPMRef.current?.readCanonicalDocument() ??
            documentModelRef.current;
          if (!settled) return;
          const forHost = hostCopyOf(settled);
          onDocumentChangeRef.current?.({ model: null, forHost });
          folioEmitterRef.current.emitLazy("docChange", forHost);
        });
      },
      [documentChangeNotifier, noteChangeNotifier],
    );

    // Clear HF caret state + cross-surface drag state on any hfEditMode
    // transition. Without this, dragAnchorRef leftover from the previous
    // surface lets a Shift-click resolve an anchor in the wrong PM
    // (e.g. body anchor used as the HF range start, or vice versa) and
    // produces a nonsense selection.
    const dragSurfaceModeRef = useRef(hfEditMode);
    useEffect(() => {
      if (dragSurfaceModeRef.current === hfEditMode) return;
      dragSurfaceModeRef.current = hfEditMode;
      dragAnchorRef.current = null;
      activeHfDragSurfaceRef.current = null;
    }, [hfEditMode]);

    useLayoutEffect(() => {
      activeHfPageNumberRef.current = hfEditMode
        ? (activeHeaderFooterPageNumber ?? null)
        : null;
      if (
        !hfEditMode ||
        !activeHeaderFooterRId ||
        activeHeaderFooterPageNumber === undefined ||
        activeHeaderFooterPageNumber < 1
      )
        return;
      const view = hfPMsRef.current?.getView(activeHeaderFooterRId);
      if (!view) return;
      const { from, to } = view.state.selection;
      setHfCaretSelection({
        rId: activeHeaderFooterRId,
        kind: hfEditMode,
        pageNumber: activeHeaderFooterPageNumber,
        from,
        to,
      });
    }, [
      hfEditMode,
      activeHeaderFooterRId,
      activeHeaderFooterPageNumber,
      setHfCaretSelection,
    ]);

    /**
     * Handle selection change from PM.
     */
    const handleSelectionChange = useCallback(
      (state: EditorState) => {
        // Check if this is an image node selection - suppress text overlay if so
        const { selection } = state;
        if (
          selection instanceof NodeSelection &&
          selection.node.type.name === "image"
        ) {
          // Suppress text selection overlay for image selections
          setSelectionRects([]);
          setCaretPosition(null);
        } else if (syncCoordinator.isSafeToRender()) {
          // Only update overlay when layout is current. When doc changed,
          // layout is pending and DOM hasn't been updated yet — updating the
          // overlay now would position the cursor against stale geometry,
          // causing it to visibly jump. The overlay will be updated after
          // layout completes via the useEffect([layout]) hook.
          updateSelectionOverlay(state);
        }

        // Defer image selection check until after layout update
        requestAnimationFrame(() => {
          const view = hiddenPMRef.current?.getView();
          if (!view) {
            setSelectedImageInfo(null);
            return;
          }
          const { selection: sel } = view.state;
          if (sel instanceof NodeSelection && sel.node.type.name === "image") {
            const pmPos = sel.from;
            const imgEl = pagesContainerRef.current
              ? findBodyPmAnchor(pagesContainerRef.current, pmPos)
              : null;
            if (imgEl) {
              setImageOverlayRequested(true);
              setSelectedImageInfo(buildImageSelectionInfo(imgEl, pmPos));
              return;
            }
          }
          if (!isImageInteractingRef.current) {
            setSelectedImageInfo(null);
          }
        });
      },
      [
        updateSelectionOverlay,
        buildImageSelectionInfo,
        syncCoordinator,
        setSelectionRects,
        setCaretPosition,
        setSelectedImageInfo,
      ],
    );

    /**
     * Get PM position from mouse coordinates using DOM-based detection.
     * Falls back to geometry-based calculation if DOM mapping fails.
     */
    const getPositionFromMouse = useCallback(
      (clientX: number, clientY: number): number | null => {
        finishOpening();
        const pagesContainer = readCurrentPages();
        if (!pagesContainer || !layoutRef.current) {
          return null;
        }

        // Try DOM-based click mapping first (most accurate)
        const domPos = clickToPositionDom(
          pagesContainer,
          clientX,
          clientY,
          zoom,
        );
        if (domPos !== null) {
          return domPos;
        }

        // Fallback to geometry-based mapping
        const pageElements = pagesContainer.querySelectorAll(".layout-page");
        let clickedPageIndex = -1;
        let pageRect: DOMRect | null = null;

        for (let i = 0; i < pageElements.length; i++) {
          const pageEl = pageElements[i]!; // SAFETY: i < pageElements.length
          const rect = pageEl.getBoundingClientRect();
          if (
            clientX >= rect.left &&
            clientX <= rect.right &&
            clientY >= rect.top &&
            clientY <= rect.bottom
          ) {
            clickedPageIndex = i;
            pageRect = rect;
            break;
          }
        }

        const scale = paintedScale(pagesContainer);
        if (clickedPageIndex < 0 || !pageRect || scale === undefined) {
          return null;
        }

        const pageX = (clientX - pageRect.left) / scale;
        const pageY = (clientY - pageRect.top) / scale;

        const currentLayout = layoutRef.current;
        const page = currentLayout.pages[clickedPageIndex];
        if (!page) {
          return null;
        }

        const pageHit = {
          pageIndex: clickedPageIndex,
          page,
          pageY,
        };

        const currentBlocks = blocksRef.current;
        const currentMeasures = measuresRef.current;
        const fragmentHit = hitTestFragment(
          pageHit,
          currentBlocks,
          currentMeasures,
          {
            x: pageX,
            y: pageY,
          },
        );

        if (!fragmentHit) {
          return null;
        }

        // For table fragments, do cell-level hit testing
        if (fragmentHit.fragment.kind === "table") {
          const tableCellHit = hitTestTableCell(
            pageHit,
            currentBlocks,
            currentMeasures,
            {
              x: pageX,
              y: pageY,
            },
          );
          return clickToPosition(fragmentHit, tableCellHit);
        }

        return clickToPosition(fragmentHit);
      },
      [finishOpening, readCurrentPages, zoom],
    );

    /**
     * Find the table cell position in ProseMirror doc for a given PM position.
     * Returns the position just inside the cell node, suitable for CellSelection.create().
     */
    const findCellPosInDoc = useCallback(
      (doc: PMNode, pmPos: number): number | null => {
        try {
          const $pos = doc.resolve(pmPos);
          for (let d = $pos.depth; d > 0; d--) {
            const node = $pos.node(d);
            if (
              node.type.name === "tableCell" ||
              node.type.name === "tableHeader"
            ) {
              return $pos.before(d);
            }
          }
        } catch {
          // Position resolution failed
        }
        return null;
      },
      [],
    );

    const findCellPosFromPmPos = useCallback(
      (pmPos: number): number | null => {
        const state = readLayoutState();
        if (!state) {
          return null;
        }
        return findCellPosInDoc(state.doc, pmPos);
      },
      [findCellPosInDoc, readLayoutState],
    );

    /** Scroll visible pages to a ProseMirror position. */
    const scrollToPositionImpl = useCallback(
      (pmPos: number) => {
        finishOpening();
        const pageContainer = readCurrentPages();
        if (!pageContainer) {
          return;
        }
        scrollPagesToPmPosition(pageContainer, pmPos);
      },
      [finishOpening, readCurrentPages],
    );

    const scrollToPageImpl = useCallback(
      (pageNumber: number) => {
        finishOpening();
        const target = getPageScrollTarget(
          readCurrentPages() && layoutRef.current,
          pageNumber,
        );
        if (!target) {
          return;
        }
        if (target.type === "position") {
          scrollToPositionImpl(target.pmPos);
          return;
        }

        const pageContainer = pagesContainerRef.current;
        const shell = pageContainer?.querySelector<HTMLElement>(
          `[data-page-number="${String(target.pageIndex + 1)}"]`,
        );
        scrollEditorElementIntoView(shell ?? null);
      },
      [finishOpening, readCurrentPages, scrollToPositionImpl],
    );

    const scrollToParaIdImpl = useCallback(
      (paraId: string, options?: ScrollToParaIdOptions): boolean => {
        const state = hiddenPMRef.current?.getState();
        if (!state) {
          return false;
        }
        const startPos = findStartPosForParaId(state.doc, paraId);
        if (startPos == null || startPos < 0) {
          return false;
        }
        scrollToPositionImpl(startPos);
        requestAnimationFrame(() => {
          if (options?.highlight) {
            const pages = pagesContainerRef.current;
            if (pages) {
              flashParagraphFragmentsByParaId(pages, paraId, options.highlight);
            }
          }
          const targetNode = state.doc.nodeAt(startPos);
          const inner =
            targetNode?.isTextblock === true
              ? Math.min(
                  startPos + 1 + targetNode.content.size,
                  state.doc.content.size,
                )
              : Math.min(startPos + 1, state.doc.content.size);
          hiddenPMRef.current?.setSelection(inner);
          hiddenPMRef.current?.focus();
        });
        return true;
      },
      [scrollToPositionImpl],
    );

    const focusHiddenEditor = useCallback(() => {
      if (readOnly) {
        containerRef.current?.focus({ preventScroll: true });
        setIsFocused(true);
        return;
      }

      if (!hiddenPMRef.current?.getView()) {
        ensureHiddenEditorView();
      }
      hiddenPMRef.current?.focus();
      const view = hiddenPMRef.current?.getView();
      if (view) {
        updateSelectionOverlay(view.state);
      }
      setIsFocused(true);
    }, [ensureHiddenEditorView, readOnly, updateSelectionOverlay]);

    const startPointerTextSelection = useCallback(
      (clientX: number, clientY: number) => {
        const pmPos = getPositionFromMouse(clientX, clientY);

        if (pmPos !== null) {
          const cellPos = findCellPosFromPmPos(pmPos);
          cellDragAnchorPosRef.current = cellPos;
          cellDragContentEndRef.current = null;
          if (cellPos !== null) {
            const cellNode = hiddenPMRef.current
              ?.getView()
              ?.state.doc.nodeAt(cellPos);
            if (cellNode) {
              // `cellPos` is the cell's `before` position; the last cursor
              // position inside it is `cellPos + nodeSize - 2` (just before the
              // cell's closing token and its last child's closing token).
              cellDragContentEndRef.current = cellPos + cellNode.nodeSize - 2;
            }
          }
          isCellDraggingRef.current = false;
          cellDragLastPmPosRef.current = null;
          cellDragOverflowXRef.current = null;

          isDraggingRef.current = true;
          dragAnchorRef.current = pmPos;
          if (hiddenPMRef.current?.getView()) {
            hiddenPMRef.current.setSelection(pmPos);
          } else {
            queueHiddenEditorSelection({ type: "text", anchor: pmPos });
          }
        } else {
          cellDragAnchorPosRef.current = null;
          cellDragContentEndRef.current = null;
          isCellDraggingRef.current = false;
          const view = hiddenPMRef.current?.getView();
          let endPos: number;
          if (view) {
            endPos = Math.max(0, view.state.doc.content.size - 1);
            hiddenPMRef.current?.setSelection(endPos);
          } else {
            endPos = Math.max(
              0,
              (readPrecomputedInitialStateRef.current()?.doc.content.size ??
                1) - 1,
            );
            queueHiddenEditorSelection({ type: "text", anchor: endPos });
          }
          dragAnchorRef.current = endPos;
          isDraggingRef.current = true;
        }

        focusHiddenEditor();
      },
      [
        findCellPosFromPmPos,
        focusHiddenEditor,
        getPositionFromMouse,
        queueHiddenEditorSelection,
      ],
    );

    const copySelectionText = useCallback(() => {
      const view = hiddenPMRef.current?.getView();
      if (!view) {
        return false;
      }

      const { from, to } = view.state.selection;
      if (from === to) {
        return false;
      }

      const text = view.state.doc.textBetween(from, to, "\n");
      if (!text) {
        return false;
      }

      // eslint-disable-next-line typescript/no-unnecessary-condition -- Clipboard API may be unavailable in older browsers or insecure contexts.
      if (navigator.clipboard === undefined) {
        return false;
      }

      void navigator.clipboard.writeText(text).catch(() => undefined);
      return false;
    }, []);

    /**
     * Handle mousedown on pages - start selection or drag.
     */
    const handlePagesMouseDown = useCallback(
      (e: React.MouseEvent) => {
        if (!hiddenPMRef.current) {
          return;
        }

        // Right-click: prevent default to stop Firefox from resetting selection,
        // but don't process our selection logic
        if (e.button === 2) {
          e.preventDefault();
          return;
        }

        if (e.button !== 0) {
          // Non-left buttons (e.g. middle-click) can trigger a native
          // auxclick navigation on an <a> before any click-time sanitization
          // runs. Block navigation for those, matching the left-click
          // preventDefault below; everything else in this handler is
          // left-click only.
          const auxTarget = e.target instanceof HTMLElement ? e.target : null;
          if (auxTarget?.closest("a[href]") instanceof HTMLAnchorElement) {
            e.preventDefault();
          }
          return;
        } // Only handle left click

        // Hide table insert button on any mousedown
        setTableInsertButton(null);
        clearTableInsertTimer();

        const target = e.target instanceof HTMLElement ? e.target : null;
        if (!target) {
          return;
        }
        noteEditorRef.current?.close();

        // Portaled descendants (Dialog, Combobox) are filtered upstream by
        // `containedHandler(pagesContainerRef, …)` at the JSX site.

        // Prevent default browser navigation for hyperlink clicks,
        // but let the rest of the handler run for cursor placement and drag selection.
        // The popup is shown in handlePagesClick (on mouseup) instead.
        const anchorClosest = target.closest("a[href]");
        const anchorEl =
          anchorClosest instanceof HTMLAnchorElement ? anchorClosest : null;
        if (anchorEl) {
          e.preventDefault(); // Prevent navigation only
        }

        // When in HF edit mode, clicks outside header/footer area close the HF editor
        if (!readOnly && hfEditMode && onBodyClick) {
          const isInHfArea =
            findHfSlotForTarget(target) !== null ||
            target.closest(".hf-inline-editor");
          if (!isInHfArea) {
            e.preventDefault();
            e.stopPropagation();
            onBodyClick();
            return;
          }
        }

        // Resize handles must be intercepted BEFORE the HF text-routing
        // branch — otherwise the table-edge handles painted inside an HF
        // slot would be treated as a regular HF click and the user could
        // never start a resize. The resize blocks below resolve the
        // active surface (body or HF) and read the source columnWidths /
        // row height from the matching PM.
        const isResizeHandleTarget =
          !readOnly &&
          (target.classList.contains("layout-table-resize-handle") ||
            target.classList.contains("layout-table-row-resize-handle") ||
            target.classList.contains("layout-table-edge-handle-bottom") ||
            target.classList.contains("layout-table-edge-handle-right"));
        const resizeHfSlot = isResizeHandleTarget
          ? findHfSlotForTarget(target)
          : null;

        // HF edit mode + click inside a painted HF slot → route to the persistent
        // hidden HF EditorView. The painter (not PM) is the visible HF renderer,
        // so we translate the click via clickToPositionDom (which inspects the
        // painted span's data-pm-start/end markers) and dispatch the resulting
        // PM position on the matching hidden view. The drag-extend / shift-click
        // refs are populated here too so subsequent mousemove + handlePagesClick
        // dispatch on the same surface. Cell drag inside an HF table seeds
        // cellDragAnchorPosRef with the HF cell position; the mousemove path
        // dispatches CellSelection on the HF view.
        //
        // Image targets are skipped here so the later findImageElement branch
        // can dispatch NodeSelection.create on the matching HF view —
        // without this guard the generic text-click flow would silently
        // shadow the image NodeSelect path (Codex #487 P2, 20:40 review).
        const isHfImageTarget =
          !readOnly && hfEditMode && findImageElement(target) !== null;
        if (
          !readOnly &&
          hfEditMode &&
          !isResizeHandleTarget &&
          !isHfImageTarget
        ) {
          const slot = findHfSlotForTarget(target);
          if (slot) {
            const hfView = hfPMsRef.current?.getView(slot.rId);
            if (hfView) {
              e.preventDefault();
              // Stop the click from bubbling to `handleContainerMouseDown`.
              // The painted slot is `.layout-page-header` /
              // `.layout-page-footer`, which is NOT an `[data-hf-r-id]`
              // descendant; the existing container guard would miss this
              // path and `focusHiddenEditor()` would steal focus to the
              // body editor immediately after we focused the HF view
              // (Codex #487 P1: 22:16 review).
              e.stopPropagation();
              // Slot-scoped mapper so a whitespace click inside the painted
              // header / footer can't fall through to clickToPositionDom's
              // body-content nearest-span path (Codex #487 P2: 21:02).
              const pos = clickToPositionInHfSlot(
                pagesContainerRef.current ?? slot.element,
                slot.kind,
                slot.rId,
                e.clientX,
                e.clientY,
              );
              if (pos !== null) {
                const docEnd = hfView.state.doc.content.size;
                const clamped = Math.max(0, Math.min(pos, docEnd));
                // Set the page-scope ref BEFORE the dispatch — view.dispatch
                // synchronously invokes our dispatchTransaction →
                // handleHfPmTransaction, which reads
                // activeHfPageNumberRef.current to stamp on the new
                // HfCaretSelection. If we set it after the dispatch, the
                // first selection update on this click still records the
                // previous page and the caret renders on the wrong
                // painted instance until the next transaction (Codex
                // #487 P2: 22:27 review).
                const pageEl =
                  slot.element.closest<HTMLElement>(".layout-page");
                const pageNumStr = pageEl?.dataset["pageNumber"];
                activeHfPageNumberRef.current = pageNumStr
                  ? Number.parseInt(pageNumStr, 10)
                  : null;
                if (e.shiftKey && dragAnchorRef.current !== null) {
                  const $anchor = hfView.state.doc.resolve(
                    Math.max(0, Math.min(dragAnchorRef.current, docEnd)),
                  );
                  const $head = hfView.state.doc.resolve(clamped);
                  hfView.dispatch(
                    hfView.state.tr.setSelection(
                      TextSelection.between($anchor, $head),
                    ),
                  );
                } else {
                  const $pos = hfView.state.doc.resolve(clamped);
                  hfView.dispatch(
                    hfView.state.tr.setSelection(TextSelection.near($pos)),
                  );
                  dragAnchorRef.current = clamped;
                }
                const cellPos = findCellPosInDoc(hfView.state.doc, clamped);
                cellDragAnchorPosRef.current = cellPos;
                isDraggingRef.current = true;
                activeHfDragSurfaceRef.current = {
                  rId: slot.rId,
                  kind: slot.kind,
                };
              }
              hfView.focus();
              return;
            }
          }
        }

        // In normal mode, clicks in header/footer area should place cursor at
        // start of body content, not inside header/footer (matches Word/Google Docs)
        if (!readOnly && !hfEditMode) {
          const isInHfArea = findHfSlotForTarget(target) !== null;
          if (isInHfArea) {
            e.preventDefault();
            // Place cursor at start of body content
            hiddenPMRef.current.setSelection(0);
            hiddenPMRef.current.focus();
            setIsFocused(true);
            return;
          }
        }

        // A resize starts on a handle that keeps the click from the editor,
        // which still takes focus: keys pressed next go to the document.
        // Focusing the body creates its view, so the view is read after.
        if (isResizeHandleTarget) {
          if (resizeHfSlot)
            hfPMsRef.current?.getView(resizeHfSlot.rId)?.focus();
          else focusHiddenEditor();
        }
        const resizeViewForRead: EditorView | null = resizeHfSlot
          ? (hfPMsRef.current?.getView(resizeHfSlot.rId) ?? null)
          : hiddenPMRef.current.getView();

        // Column resize: intercept clicks on resize handles
        if (
          !readOnly &&
          target.classList.contains("layout-table-resize-handle")
        ) {
          e.preventDefault();
          e.stopPropagation();
          isResizingColumnRef.current = true;
          resizingHfSurfaceRef.current = resizeHfSlot
            ? { rId: resizeHfSlot.rId, kind: resizeHfSlot.kind }
            : null;
          resizeStartXRef.current = e.clientX;
          resizeHandleRef.current = target;
          resizeBidiRef.current = target.dataset["bidi"] === "true";
          target.classList.add("dragging");

          const colIndex = Number.parseInt(
            target.dataset["columnIndex"] ?? "0",
            10,
          );
          resizeColumnIndexRef.current = colIndex;
          resizeTablePmStartRef.current = readPaintedTableStart(target) ?? 0;

          const view = resizeViewForRead;
          if (view) {
            const $pos = view.state.doc.resolve(
              resizeTablePmStartRef.current + 1,
            );
            for (let d = $pos.depth; d >= 0; d--) {
              const node = $pos.node(d);
              if (node.type.name === "table") {
                const widths = node.attrs["columnWidths"] as number[] | null;
                if (
                  widths &&
                  widths[colIndex] !== undefined &&
                  widths[colIndex + 1] !== undefined
                ) {
                  resizeOrigWidthsRef.current = {
                    left: widths[colIndex]!, // SAFETY: guarded by widths[colIndex] !== undefined check above
                    right: widths[colIndex + 1]!, // SAFETY: guarded by widths[colIndex + 1] !== undefined check above
                  };
                }
                break;
              }
            }
          }
          resizeRowMinimumHeightRef.current = Math.min(
            MIN_ROW_HEIGHT_TWIPS,
            resizeRowOrigHeightRef.current,
          );
          return;
        }

        // Row resize: intercept clicks on row resize handles or bottom edge handle
        if (
          !readOnly &&
          (target.classList.contains("layout-table-row-resize-handle") ||
            target.classList.contains("layout-table-edge-handle-bottom"))
        ) {
          e.preventDefault();
          e.stopPropagation();
          isResizingRowRef.current = true;
          resizingHfSurfaceRef.current = resizeHfSlot
            ? { rId: resizeHfSlot.rId, kind: resizeHfSlot.kind }
            : null;
          resizeStartYRef.current = e.clientY;
          resizeRowHandleRef.current = target;
          resizeRowIsEdgeRef.current = target.dataset["isEdge"] === "bottom";
          target.classList.add("dragging");

          const rowIndex = Number.parseInt(
            target.dataset["rowIndex"] ?? "0",
            10,
          );
          resizeRowIndexRef.current = rowIndex;
          resizeRowTablePmStartRef.current = readPaintedTableStart(target) ?? 0;

          const view = resizeViewForRead;
          if (view) {
            const $pos = view.state.doc.resolve(
              resizeRowTablePmStartRef.current + 1,
            );
            for (let d = $pos.depth; d >= 0; d--) {
              const node = $pos.node(d);
              if (node.type.name === "table") {
                if (rowIndex < node.childCount) {
                  const rowNode = node.child(rowIndex);
                  const height = rowNode.attrs["height"] as number | null;
                  if (height) {
                    resizeRowOrigHeightRef.current = height;
                  } else {
                    // Estimate from rendered height: find the row element
                    const tableEl = target.closest(".layout-table");
                    const rowEl = tableEl?.querySelector(
                      `[data-row-index="${rowIndex}"]`,
                    );
                    const paintedZoom = frameScaleRef.current.zoom;
                    const renderedHeight =
                      rowEl instanceof HTMLElement
                        ? rowEl.getBoundingClientRect().height
                        : 30 * paintedZoom;
                    resizeRowOrigHeightRef.current = screenPixelsToTwips(
                      renderedHeight,
                      paintedZoom,
                    );
                  }
                }
                break;
              }
            }
          }
          return;
        }

        // Right edge resize: intercept clicks on right edge handle
        if (
          !readOnly &&
          target.classList.contains("layout-table-edge-handle-right")
        ) {
          e.preventDefault();
          e.stopPropagation();
          isResizingRightEdgeRef.current = true;
          resizingHfSurfaceRef.current = resizeHfSlot
            ? { rId: resizeHfSlot.rId, kind: resizeHfSlot.kind }
            : null;
          resizeRightEdgeStartXRef.current = e.clientX;
          resizeRightEdgeHandleRef.current = target;
          target.classList.add("dragging");

          const colIndex = Number.parseInt(
            target.dataset["columnIndex"] ?? "0",
            10,
          );
          resizeRightEdgeColIndexRef.current = colIndex;
          resizeRightEdgePmStartRef.current =
            readPaintedTableStart(target) ?? 0;

          // Get current last column width from ProseMirror doc
          const view = resizeViewForRead;
          if (view) {
            const $pos = view.state.doc.resolve(
              resizeRightEdgePmStartRef.current + 1,
            );
            for (let d = $pos.depth; d >= 0; d--) {
              const node = $pos.node(d);
              if (node.type.name === "table") {
                const widths = node.attrs["columnWidths"] as number[] | null;
                if (widths && widths[colIndex] !== undefined) {
                  resizeRightEdgeOrigWidthRef.current = widths[colIndex];
                }
                break;
              }
            }
          }
          return;
        }

        // Check if the click target is an image element
        const imageEl = findImageElement(target);
        if (!readOnly && imageEl) {
          e.preventDefault();
          e.stopPropagation();

          const pmStart = readPaintedStart(imageEl);
          if (pmStart !== undefined) {
            const pos = pmStart;
            // HF edit mode + image inside an HF slot: NodeSelect on the
            // matching HF PM. Otherwise selection would land on body at
            // an HF-doc position, which doesn't address a valid node and
            // silently no-ops (or worse, picks an unrelated body node).
            const hfSlot = hfEditMode ? findHfSlotForTarget(imageEl) : null;
            const hfView = hfSlot
              ? hfPMsRef.current?.getView(hfSlot.rId)
              : null;
            if (hfView) {
              try {
                hfView.dispatch(
                  hfView.state.tr.setSelection(
                    NodeSelection.create(hfView.state.doc, pos),
                  ),
                );
              } catch {
                // Pos didn't address a selectable node — fall back to a
                // near text selection so the user still gets focus.
                const $pos = hfView.state.doc.resolve(
                  Math.min(pos, hfView.state.doc.content.size),
                );
                hfView.dispatch(
                  hfView.state.tr.setSelection(TextSelection.near($pos)),
                );
              }
              hfView.focus();
              // Image selection chrome is body-only today; HF image select
              // shows browser-default selection ring. Tracked for follow-up.
            } else {
              if (hiddenPMRef.current.getView()) {
                hiddenPMRef.current.setNodeSelection(pos);
              } else {
                queueHiddenEditorSelection({ type: "node", pos });
              }
              setImageOverlayRequested(true);
              setSelectedImageInfo(buildImageSelectionInfo(imageEl, pos));
              setSelectionRects([]);
              setCaretPosition(null);
              focusHiddenEditor();
            }
          }
          return;
        }

        // Clicking outside an image clears image selection
        setSelectedImageInfo(null);

        e.preventDefault(); // Prevent native text selection

        startPointerTextSelection(e.clientX, e.clientY);
      },
      [
        readOnly,
        hfEditMode,
        onBodyClick,
        clearTableInsertTimer,
        focusHiddenEditor,
        startPointerTextSelection,
        queueHiddenEditorSelection,
        buildImageSelectionInfo,
        findCellPosInDoc,
        setSelectionRects,
        setCaretPosition,
        setSelectedImageInfo,
        setTableInsertButton,
      ],
    );

    // Drag auto-scroll: scrolls when dragging near viewport edges
    const dragAutoScrollCallbackRef = useCallback((cx: number, cy: number) => {
      dragExtendRef.current(cx, cy);
    }, []);
    const {
      updateMousePosition: updateDragScroll,
      stopAutoScroll: stopDragAutoScroll,
    } = useDragAutoScroll({
      pagesContainerRef,
      onScrollExtendSelection: dragAutoScrollCallbackRef,
    });

    // Wire up the drag-extend callback after getPositionFromMouse is available
    useLayoutEffect(() => {
      dragExtendRef.current = (cx: number, cy: number) => {
        if (!isDraggingRef.current || dragAnchorRef.current === null) {
          return;
        }
        const hfSurface = activeHfDragSurfaceRef.current;
        if (hfSurface) {
          const hfView = hfPMsRef.current?.getView(hfSurface.rId);
          if (!hfView || !pagesContainerRef.current) {
            return;
          }
          const pmPos = clickToPositionInHfSlot(
            pagesContainerRef.current,
            hfSurface.kind,
            hfSurface.rId,
            cx,
            cy,
          );
          if (pmPos === null) {
            return;
          }
          const docEnd = hfView.state.doc.content.size;
          const anchor = Math.max(0, Math.min(dragAnchorRef.current, docEnd));
          const head = Math.max(0, Math.min(pmPos, docEnd));
          const $anchor = hfView.state.doc.resolve(anchor);
          const $head = hfView.state.doc.resolve(head);
          hfView.dispatch(
            hfView.state.tr.setSelection(TextSelection.between($anchor, $head)),
          );
          return;
        }
        if (!hiddenPMRef.current) {
          return;
        }
        const pmPos = getPositionFromMouse(cx, cy);
        if (pmPos === null) {
          return;
        }
        hiddenPMRef.current.setSelection(dragAnchorRef.current, pmPos);
      };
    }, [getPositionFromMouse]);

    /**
     * Handle mousemove - extend selection during drag.
     */
    const handleMouseMove = useCallback(
      (e: MouseEvent) => {
        // Column resize drag
        if (isResizingColumnRef.current) {
          e.preventDefault();
          const { twips, offset, nextAnchor } = tableDragStep({
            anchor: resizeStartXRef.current,
            pointer: e.clientX,
            zoom: frameScaleRef.current.zoom,
          });
          // Move the handle visually
          if (resizeHandleRef.current) {
            const origLeft = Number.parseFloat(
              resizeHandleRef.current.style.left,
            );
            resizeHandleRef.current.style.left = `${origLeft + offset}px`;
            resizeStartXRef.current = nextAnchor;

            // Update stored widths
            const minWidth = 300; // ~0.2 inches minimum
            resizeOrigWidthsRef.current = resizeColumnPair(
              resizeOrigWidthsRef.current.left,
              resizeOrigWidthsRef.current.right,
              twips,
              resizeBidiRef.current,
              minWidth,
            );
          }
          return;
        }

        // Row resize drag
        if (isResizingRowRef.current) {
          e.preventDefault();
          const { twips, nextAnchor } = tableDragStep({
            anchor: resizeStartYRef.current,
            pointer: e.clientY,
            zoom: frameScaleRef.current.zoom,
          });
          if (resizeRowHandleRef.current) {
            const origTop = Number.parseFloat(
              resizeRowHandleRef.current.style.top,
            );
            const clampedDelta = clampRowResizeDelta({
              currentHeight: resizeRowOrigHeightRef.current,
              delta: twips,
              minimumHeight: resizeRowMinimumHeightRef.current,
            });
            resizeRowHandleRef.current.style.top = `${origTop + twipsToPixels(clampedDelta)}px`;
            resizeStartYRef.current = nextAnchor;

            // Update stored height
            resizeRowOrigHeightRef.current += clampedDelta;
          }
          return;
        }

        // Right edge resize drag
        if (isResizingRightEdgeRef.current) {
          e.preventDefault();
          const { twips, offset, nextAnchor } = tableDragStep({
            anchor: resizeRightEdgeStartXRef.current,
            pointer: e.clientX,
            zoom: frameScaleRef.current.zoom,
          });
          if (resizeRightEdgeHandleRef.current) {
            const origLeft = Number.parseFloat(
              resizeRightEdgeHandleRef.current.style.left,
            );
            resizeRightEdgeHandleRef.current.style.left = `${origLeft + offset}px`;
            resizeRightEdgeStartXRef.current = nextAnchor;

            // Update stored width
            const minWidth = 300; // ~0.2 inches minimum
            const newWidth = resizeRightEdgeOrigWidthRef.current + twips;
            if (newWidth >= minWidth) {
              resizeRightEdgeOrigWidthRef.current = newWidth;
            }
          }
          return;
        }

        if (!isDraggingRef.current || dragAnchorRef.current === null) {
          return;
        }
        if (!hiddenPMRef.current || !pagesContainerRef.current) {
          return;
        }

        // Auto-scroll when dragging near viewport edges
        updateDragScroll(e.clientX, e.clientY);

        // HF drag: route the rest of the mousemove through the active HF PM.
        // If the drag started inside an HF table cell, dispatch CellSelection
        // on the HF view; otherwise dragExtendRef handles text selection.
        // The painter repaints via the HF caret overlay either way.
        if (activeHfDragSurfaceRef.current) {
          const hfSurface = activeHfDragSurfaceRef.current;
          const hfView = hfPMsRef.current?.getView(hfSurface.rId);
          if (hfView && cellDragAnchorPosRef.current !== null) {
            const hfPos = clickToPositionInHfSlot(
              pagesContainerRef.current,
              hfSurface.kind,
              hfSurface.rId,
              e.clientX,
              e.clientY,
            );
            if (hfPos !== null) {
              const currentCellPos = findCellPosInDoc(hfView.state.doc, hfPos);
              if (currentCellPos !== null) {
                try {
                  hfView.dispatch(
                    hfView.state.tr.setSelection(
                      CellSelection.create(
                        hfView.state.doc,
                        cellDragAnchorPosRef.current,
                        currentCellPos,
                      ),
                    ),
                  );
                  isCellDraggingRef.current = true;
                  return;
                } catch {
                  // Cell positions weren't valid for CellSelection; fall
                  // through to text drag.
                }
              }
            }
          }
          dragExtendRef.current(e.clientX, e.clientY);
          return;
        }

        const pmPos = getPositionFromMouse(e.clientX, e.clientY);
        if (pmPos === null) {
          return;
        }

        // Dragging in table cells: text selection first, cell selection when crossing boundary
        if (cellDragAnchorPosRef.current !== null) {
          // If already in cell-drag mode, continue updating cell selection
          if (isCellDraggingRef.current) {
            const currentCellPos = findCellPosFromPmPos(pmPos);
            if (currentCellPos !== null) {
              hiddenPMRef.current.setCellSelection(
                cellDragAnchorPosRef.current,
                currentCellPos,
              );
              return;
            }
          }

          // Switch to cell selection when drag crosses into a different cell
          const currentCellPos = findCellPosFromPmPos(pmPos);
          if (
            currentCellPos !== null &&
            currentCellPos !== cellDragAnchorPosRef.current
          ) {
            isCellDraggingRef.current = true;
            hiddenPMRef.current.setCellSelection(
              cellDragAnchorPosRef.current,
              currentCellPos,
            );
            cellDragOverflowXRef.current = null;
            return;
          }

          // Escalate to a whole-cell selection only once the drag has reached the
          // cell's last text position and the user keeps dragging past it. Gating
          // on the content end is what separates "dragged past the text"
          // (intended) from the sub-glyph stickiness at the very start of any drag
          // (pmPos hasn't advanced to the next character yet) — without it, a <5px
          // nudge inside a cell grabbed the entire cell.
          const contentEnd = cellDragContentEndRef.current;
          const atContentEnd = contentEnd !== null && pmPos >= contentEnd;
          if (
            atContentEnd &&
            cellDragLastPmPosRef.current !== null &&
            pmPos === cellDragLastPmPosRef.current
          ) {
            if (cellDragOverflowXRef.current === null) {
              cellDragOverflowXRef.current = e.clientX;
            } else if (
              Math.abs(e.clientX - cellDragOverflowXRef.current) >=
              CELL_SELECT_OVERFLOW_PX
            ) {
              // Overflow threshold reached — select the entire cell
              isCellDraggingRef.current = true;
              hiddenPMRef.current.setCellSelection(
                cellDragAnchorPosRef.current,
                cellDragAnchorPosRef.current,
              );
              cellDragOverflowXRef.current = null;
              return;
            }
          } else {
            // Still selecting text within the cell — reset overflow tracking.
            cellDragOverflowXRef.current = null;
            cellDragLastPmPosRef.current = pmPos;
          }
        }

        // Regular text selection drag (within cell or outside tables)
        const anchor = dragAnchorRef.current;
        hiddenPMRef.current.setSelection(anchor, pmPos);
      },
      [
        getPositionFromMouse,
        findCellPosFromPmPos,
        findCellPosInDoc,
        updateDragScroll,
      ],
    );

    const stopSelectionDrag = useCallback(() => {
      isDraggingRef.current = false;
      isCellDraggingRef.current = false;
      cellDragLastPmPosRef.current = null;
      cellDragOverflowXRef.current = null;
      cellDragContentEndRef.current = null;
      activeHfDragSurfaceRef.current = null;
      stopDragAutoScroll();
    }, [stopDragAutoScroll]);

    const handleMouseUp = useCallback(() => {
      // A resize runs as a command in the view it started in: a header or
      // footer view directly, the body through the editor, which applies it
      // in the session that owns the document.
      const runTableResize = (command: Command): void => {
        const surface = resizingHfSurfaceRef.current;
        resizingHfSurfaceRef.current = null;
        if (surface) {
          const view = hfPMsRef.current?.getView(surface.rId);
          if (view) executeEditorCommand(view, command);
          return;
        }
        hiddenPMRef.current?.executeCommand(command);
      };
      // Commit column resize
      if (isResizingColumnRef.current) {
        isResizingColumnRef.current = false;
        if (resizeHandleRef.current) {
          resizeHandleRef.current.classList.remove("dragging");
          resizeHandleRef.current = null;
        }

        // Update the document with the new column widths, in the HF view
        // if the resize started inside an HF slot, else in the body.
        const { left: newLeft, right: newRight } = resizeOrigWidthsRef.current;
        runTableResize(
          columnResizeCommand({
            pmStart: resizeTablePmStartRef.current,
            colIdx: resizeColumnIndexRef.current,
            newLeft,
            newRight,
          }),
        );
        return;
      }

      // Commit row resize
      if (isResizingRowRef.current) {
        isResizingRowRef.current = false;
        if (resizeRowHandleRef.current) {
          resizeRowHandleRef.current.classList.remove("dragging");
          resizeRowHandleRef.current = null;
        }

        runTableResize(
          rowResizeCommand({
            pmStart: resizeRowTablePmStartRef.current,
            rowIdx: resizeRowIndexRef.current,
            newHeight: resizeRowOrigHeightRef.current,
          }),
        );
        return;
      }

      // Commit right edge resize
      if (isResizingRightEdgeRef.current) {
        isResizingRightEdgeRef.current = false;
        if (resizeRightEdgeHandleRef.current) {
          resizeRightEdgeHandleRef.current.classList.remove("dragging");
          resizeRightEdgeHandleRef.current = null;
        }

        runTableResize(
          rightEdgeResizeCommand({
            pmStart: resizeRightEdgePmStartRef.current,
            colIdx: resizeRightEdgeColIndexRef.current,
            newWidth: resizeRightEdgeOrigWidthRef.current,
          }),
        );
        return;
      }

      // Preserve the anchor for shift-click extension after an ordinary drag.
      stopSelectionDrag();
    }, [stopSelectionDrag]);

    // Add global mouse event listeners for drag selection
    useEffect(() => {
      window.addEventListener("mousemove", handleMouseMove);
      window.addEventListener("mouseup", handleMouseUp);

      return () => {
        window.removeEventListener("mousemove", handleMouseMove);
        window.removeEventListener("mouseup", handleMouseUp);
      };
    }, [handleMouseMove, handleMouseUp]);

    // Mouse back/forward buttons (3 = back, 4 = forward) navigate browser history
    // by default, which would yank the user out of the document mid-edit. While
    // this editor is focused, repurpose them as undo / redo and suppress the
    // navigation. preventDefault on mousedown drives the action; mouseup +
    // auxclick also preventDefault since which event triggers the navigation
    // varies across Chromium builds.
    useEffect(() => {
      if (readOnly) {
        return;
      }
      const handleHistoryButton = (event: MouseEvent) => {
        if (event.button !== 3 && event.button !== 4) {
          return;
        }
        if (!hiddenPMRef.current?.isFocused()) {
          return;
        }
        event.preventDefault();
        event.stopPropagation();
        if (event.type !== "mousedown") {
          return;
        }
        if (event.button === 3) {
          hiddenPMRef.current.undo();
        } else {
          hiddenPMRef.current.redo();
        }
      };
      const options = { capture: true } as const;
      window.addEventListener("mousedown", handleHistoryButton, options);
      window.addEventListener("mouseup", handleHistoryButton, options);
      window.addEventListener("auxclick", handleHistoryButton, options);
      return () => {
        window.removeEventListener("mousedown", handleHistoryButton, options);
        window.removeEventListener("mouseup", handleHistoryButton, options);
        window.removeEventListener("auxclick", handleHistoryButton, options);
      };
    }, [readOnly]);

    /**
     * Handle mousemove on pages to show table row/column insert buttons.
     * Detects proximity to table row/column boundaries and shows a floating "+" button.
     */
    const handlePagesMouseMove = useCallback(
      (e: React.MouseEvent) => {
        // Skip during drags / resizes
        if (
          readOnly ||
          isDraggingRef.current ||
          isResizingColumnRef.current ||
          isResizingRowRef.current ||
          isResizingRightEdgeRef.current ||
          isCellDraggingRef.current
        ) {
          return;
        }

        // The button keeps a position, which a replaced document's pages
        // cannot give. A pointer move does not end the opening for it.
        const pagesEl = readCurrentPages();
        if (!pagesEl) {
          return;
        }

        const mouseX = e.clientX;
        const mouseY = e.clientY;

        // Find the table — either directly under the cursor or nearby (for edge hover)
        const eventTarget = e.target instanceof HTMLElement ? e.target : null;
        let tableEl = eventTarget
          ? closestHtmlElement(eventTarget, ".layout-table")
          : null;
        if (!tableEl) {
          // Mouse may be in the margin area near a table — check all tables
          const tables = htmlQueryAll(pagesEl, ".layout-table");
          for (const t of tables) {
            const r = t.getBoundingClientRect();
            const nearLeft =
              mouseX >= r.left - TABLE_INSERT_EDGE_PROXIMITY && mouseX < r.left;
            const nearTop =
              mouseY >= r.top - TABLE_INSERT_EDGE_PROXIMITY && mouseY < r.top;
            const withinX =
              mouseX >= r.left - TABLE_INSERT_EDGE_PROXIMITY &&
              mouseX <= r.right;
            const withinY =
              mouseY >= r.top - TABLE_INSERT_EDGE_PROXIMITY &&
              mouseY <= r.bottom;
            if ((nearLeft && withinY) || (nearTop && withinX)) {
              tableEl = t;
              break;
            }
          }
        }

        if (!tableEl) {
          setTableInsertButton(null);
          return;
        }

        const tableRect = tableEl.getBoundingClientRect();

        const nearLeftEdge =
          mouseX < tableRect.left + TABLE_INSERT_EDGE_PROXIMITY &&
          mouseX >= tableRect.left - TABLE_INSERT_EDGE_PROXIMITY;
        const nearTopEdge =
          mouseY < tableRect.top + TABLE_INSERT_EDGE_PROXIMITY &&
          mouseY >= tableRect.top - TABLE_INSERT_EDGE_PROXIMITY;

        if (!nearLeftEdge && !nearTopEdge) {
          setTableInsertButton(null);
          return;
        }

        const rows = tableEl.querySelectorAll(":scope > .layout-table-row");
        if (rows.length === 0) {
          setTableInsertButton(null);
          return;
        }

        const viewportEl = pagesEl.parentElement;
        if (!viewportEl) {
          return;
        }
        const viewportRect = viewportEl.getBoundingClientRect();

        /** Extract PM position from a cell element */
        const getCellPmPos = (el: HTMLElement | null): number =>
          el ? readPaintedStart(el) || 0 : 0;

        // Show button centered on the hovered row (left edge hover)
        if (nearLeftEdge) {
          for (const row of rows) {
            const rowRect = row.getBoundingClientRect();
            if (mouseY >= rowRect.top && mouseY <= rowRect.bottom) {
              const cell = queryHtmlElement(row, ".layout-table-cell");
              const pmPos = getCellPmPos(cell);
              if (!pmPos) {
                break;
              }
              const rowCenterY = rowRect.top + rowRect.height / 2;
              setTableInsertButton({
                type: "row",
                x: tableInsertButtonOffset(
                  tableRect.left,
                  viewportRect.left,
                  zoom,
                  24,
                ),
                y: tableInsertButtonOffset(
                  rowCenterY,
                  viewportRect.top,
                  zoom,
                  10,
                ),
                cellPmPos: pmPos,
              });
              clearTableInsertTimer();
              return;
            }
          }
        }

        // Show button centered on the hovered column (top edge hover)
        if (nearTopEdge && rows[0]) {
          const cells = htmlQueryAll(rows[0], ":scope > .layout-table-cell");
          for (const cellEl of cells) {
            const cellRect = cellEl.getBoundingClientRect();
            if (mouseX >= cellRect.left && mouseX <= cellRect.right) {
              const pmPos = getCellPmPos(cellEl);
              if (!pmPos) {
                break;
              }
              const cellCenterX = cellRect.left + cellRect.width / 2;
              setTableInsertButton({
                type: "column",
                x: tableInsertButtonOffset(
                  cellCenterX,
                  viewportRect.left,
                  zoom,
                  10,
                ),
                y: tableInsertButtonOffset(
                  tableRect.top,
                  viewportRect.top,
                  zoom,
                  24,
                ),
                cellPmPos: pmPos,
              });
              clearTableInsertTimer();
              return;
            }
          }
        }

        // Not over any row/column — schedule hide with a small delay
        if (!tableInsertHideTimerRef.current) {
          tableInsertHideTimerRef.current = setTimeout(() => {
            setTableInsertButton(null);
            tableInsertHideTimerRef.current = null;
          }, TABLE_INSERT_HIDE_DELAY);
        }
      },
      [
        readOnly,
        clearTableInsertTimer,
        zoom,
        setTableInsertButton,
        readCurrentPages,
      ],
    );

    /**
     * Handle table insert button click — set selection to target cell, then insert.
     */
    const handleTableInsertClick = useCallback(
      (e: React.MouseEvent) => {
        e.preventDefault();
        e.stopPropagation();
        if (!tableInsertButton || !hiddenPMRef.current) {
          return;
        }

        const view = hiddenPMRef.current.getView();
        if (!view) {
          return;
        }

        const { type, cellPmPos } = tableInsertButton;

        // Set selection inside the target cell
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, cellPmPos + 1),
          ),
        );

        const commands = extensionManager ?? singletonManager;
        executeEditorCommand(
          view,
          commands.requireCommand(
            type === "row" ? "addRowBelow" : "addColumnRight",
          )(),
        );

        setTableInsertButton(null);
        hiddenPMRef.current.focus();
      },
      [tableInsertButton, setTableInsertButton, extensionManager],
    );

    /**
     * Handle click on pages container (for double-click word selection).
     */
    const handlePagesClick = useCallback(
      (e: React.MouseEvent) => {
        const target = e.target instanceof HTMLElement ? e.target : null;
        if (!target) {
          return;
        }
        if (!readOnly && e.detail === 2) {
          const story = findNoteStoryForTarget(target);
          if (story) {
            e.preventDefault();
            e.stopPropagation();
            noteEditorRef.current?.open(story);
            return;
          }
        }
        // Portaled descendants (Dialog, Combobox) are filtered upstream by
        // `containedHandler(pagesContainerRef, …)` at the JSX site.
        // Handle hyperlink clicks (single-click only, not drag-to-select)
        const anchorClosest = target.closest("a[href]");
        const anchorEl =
          anchorClosest instanceof HTMLAnchorElement ? anchorClosest : null;
        if (anchorEl) {
          e.preventDefault();
          const href = anchorEl.getAttribute("href") || "";
          if (href.startsWith("#")) {
            const editor = hiddenPMRef.current;
            const view = editor?.getView();
            if (editor && view) {
              const caret = bookmarkCaret(view.state.doc, href.slice(1));
              if (caret !== null) {
                stopSelectionDrag();
                dragAnchorRef.current = null;
                cellDragAnchorPosRef.current = null;
                editor.setSelection(caret);
                scrollToPositionImpl(caret);
              }
            }
          } else if (onHyperlinkClick) {
            // External hyperlink — show popup only if not a drag-to-select.
            // Check the active surface's selection: when the user is editing
            // an HF and clicks a link inside that slot, we read HF PM
            // selection state, not body. Without this fix, a single-click
            // on an HF hyperlink while a body range was selected would
            // incorrectly suppress the popup.
            const hfSlot = hfEditMode ? findHfSlotForTarget(target) : null;
            const surfaceView =
              (hfSlot ? hfPMsRef.current?.getView(hfSlot.rId) : null) ??
              hiddenPMRef.current?.getView();
            const hasRangeSelection =
              surfaceView &&
              surfaceView.state.selection.from !==
                surfaceView.state.selection.to;
            if (!hasRangeSelection) {
              // The whole link's text, never the clicked fragment's.
              const displayText = surfaceView
                ? (linkTextAtCursor(surfaceView.state, href) ?? "")
                : "";
              const tooltip = anchorEl.getAttribute("title") || undefined;
              const clickData: Parameters<
                NonNullable<typeof onHyperlinkClick>
              >[0] = {
                href,
                displayText,
                anchorEl,
              };
              if (tooltip) {
                clickData.tooltip = tooltip;
              }
              onHyperlinkClick(clickData);
            }
          }
          // External links: already handled by mousedown, just prevent default
          return;
        }

        // Double-click on header/footer area enters editing mode. Gate on
        // `!hfEditMode` so a double-click *while already editing* falls
        // through to the active-HF word/paragraph-select branch below
        // instead of pointlessly re-firing `onHeaderFooterDoubleClick`
        // (Codex #487 P2: 21:49 review).
        if (
          !readOnly &&
          !hfEditMode &&
          e.detail === 2 &&
          onHeaderFooterDoubleClick
        ) {
          // Kind-only, not `findHfSlotForTarget`: an empty header/footer box has
          // no `data-rid` yet, so the rId-gated resolver misses it and adding a
          // header via double-click never fires. Entering edit mode to create one
          // needs only the kind (the handler mints the part).
          const slot = findHfSlotKindForTarget(target);
          if (slot) {
            const pageEl = closestHtmlElement(target, "[data-page-number]");
            const pageNum = pageEl ? Number(pageEl.dataset["pageNumber"]) : 1;
            // Seed the HF caret overlay's page scope so the very first
            // transaction after entering edit mode draws on the page the
            // user double-clicked, not the first painted instance of the
            // shared rId.
            activeHfPageNumberRef.current = pageNum;
            e.preventDefault();
            e.stopPropagation();
            onHeaderFooterDoubleClick(slot.kind, pageNum);
            return;
          }
        }

        // Double / triple-click inside an active HF slot routes word /
        // paragraph selection to the matching hidden HF EditorView instead of
        // the body PM. We re-resolve the slot from the target so the
        // selection lands on the right surface even when this handler fires
        // before any prior HF click set drag state.
        if (
          !readOnly &&
          hfEditMode &&
          (e.detail === 2 || e.detail === 3) &&
          hfPMsRef.current
        ) {
          const slot = findHfSlotForTarget(target);
          if (slot) {
            const hfView = hfPMsRef.current.getView(slot.rId);
            if (hfView) {
              const pos = clickToPositionInHfSlot(
                pagesContainerRef.current ?? slot.element,
                slot.kind,
                slot.rId,
                e.clientX,
                e.clientY,
              );
              if (pos !== null) {
                const docEnd = hfView.state.doc.content.size;
                const clamped = Math.max(0, Math.min(pos, docEnd));
                const $pos = hfView.state.doc.resolve(clamped);
                const parent = $pos.parent;
                // Set page scope BEFORE the dispatch — view.dispatch
                // synchronously fires handleHfPmTransaction, which reads
                // activeHfPageNumberRef.current to stamp the new
                // HfCaretSelection. Without this, double / triple-click
                // word / paragraph selection on a later page would
                // render the highlight on the first matching painted
                // instance (Codex #487 P2: 23:09 review).
                const pageEl =
                  slot.element.closest<HTMLElement>(".layout-page");
                const pageNumStr = pageEl?.dataset["pageNumber"];
                activeHfPageNumberRef.current = pageNumStr
                  ? Number.parseInt(pageNumStr, 10)
                  : null;
                if (e.detail === 3) {
                  const start = $pos.start($pos.depth);
                  const end = $pos.end($pos.depth);
                  hfView.dispatch(
                    hfView.state.tr.setSelection(
                      TextSelection.create(hfView.state.doc, start, end),
                    ),
                  );
                } else if (parent.isTextblock) {
                  const pmAlignedParts: string[] = [];
                  for (let i = 0; i < parent.content.childCount; i++) {
                    const node = parent.content.child(i);
                    pmAlignedParts.push(
                      node.isText
                        ? (node.text ?? "")
                        : " ".repeat(node.nodeSize),
                    );
                  }
                  const pmAlignedText = pmAlignedParts.join("");
                  const offset = $pos.parentOffset;
                  let start = offset;
                  while (
                    start > 0 &&
                    /\w/u.test(pmAlignedText[start - 1]!) // SAFETY: start > 0
                  ) {
                    start--;
                  }
                  let end = offset;
                  while (
                    end < pmAlignedText.length &&
                    /\w/u.test(pmAlignedText[end]!) // SAFETY: end < pmAlignedText.length
                  ) {
                    end++;
                  }
                  const absStart = $pos.start() + start;
                  const absEnd = $pos.start() + end;
                  if (absStart < absEnd) {
                    hfView.dispatch(
                      hfView.state.tr.setSelection(
                        TextSelection.create(
                          hfView.state.doc,
                          absStart,
                          absEnd,
                        ),
                      ),
                    );
                  }
                }
                hfView.focus();
                e.preventDefault();
                e.stopPropagation();
              }
              return;
            }
          }
        }

        // Double-click: select the word under the cursor. Inside a table this
        // still selects the word (matching Word / Google Docs), not the whole
        // cell — cell selection is reachable by dragging across cells.
        if (e.detail === 2 && hiddenPMRef.current) {
          const pmPos = getPositionFromMouse(e.clientX, e.clientY);
          if (pmPos !== null) {
            const view = hiddenPMRef.current.getView();
            if (view) {
              const { doc } = view.state;
              const $pos = doc.resolve(pmPos);
              const parent = $pos.parent;

              // Find word boundaries.
              if (parent.isTextblock) {
                // Build a string aligned 1-to-1 with PM
                // offsets inside the parent. Atom inline
                // nodes (tab, hard_break, image) take 1 PM
                // position but don't appear in
                // `textContent`, so a tab at offset 0 +
                // text "(a)" + tab at offset 4 + text
                // "Equity Financing" has parentSize 21
                // but textContent length 19. Walking
                // word boundaries on `textContent` and
                // then writing back via `$pos.start() +
                // offset` shifts the resulting selection
                // by one PM position per atom skipped —
                // double-clicking "Financing" in such a
                // paragraph selected "y Financin"
                // instead. Padding atom nodes with a
                // non-word character keeps every offset
                // in PM-position space.
                const pmAlignedParts: string[] = [];
                for (let i = 0; i < parent.content.childCount; i++) {
                  const node = parent.content.child(i);
                  pmAlignedParts.push(
                    node.isText ? (node.text ?? "") : " ".repeat(node.nodeSize),
                  );
                }
                const pmAlignedText = pmAlignedParts.join("");
                const offset = $pos.parentOffset;

                // A word character is any Unicode letter, number, combining mark
                // (so decomposed accents stay attached) or underscore. Plain
                // `\w` — even with the `u` flag — is ASCII-only, so it split
                // "Gdańsk" at the "ń" and double-click selected just "Gda".
                const wordChar = /[\p{L}\p{N}\p{M}_]/u;

                // Find word start (go back until whitespace/punctuation)
                let start = offset;
                while (start > 0 && wordChar.test(pmAlignedText[start - 1]!)) {
                  // SAFETY: start > 0
                  start--;
                }

                // Find word end (go forward until whitespace/punctuation)
                let end = offset;
                while (
                  end < pmAlignedText.length &&
                  wordChar.test(pmAlignedText[end]!)
                ) {
                  // SAFETY: end < pmAlignedText.length
                  end++;
                }

                // Convert to absolute positions
                const absStart = $pos.start() + start;
                const absEnd = $pos.start() + end;

                if (absStart < absEnd) {
                  hiddenPMRef.current.setSelection(absStart, absEnd);
                }
              }
            }
          }
        }
        // Triple-click for paragraph selection
        if (e.detail === 3 && hiddenPMRef.current) {
          const pmPos = getPositionFromMouse(e.clientX, e.clientY);
          if (pmPos !== null) {
            const view = hiddenPMRef.current.getView();
            if (view) {
              const { doc } = view.state;
              const $pos = doc.resolve(pmPos);

              // Find paragraph start and end
              const paragraphStart = $pos.start($pos.depth);
              const paragraphEnd = $pos.end($pos.depth);

              hiddenPMRef.current.setSelection(paragraphStart, paragraphEnd);
            }
          }
        }
      },
      [
        getPositionFromMouse,
        onHeaderFooterDoubleClick,
        onHyperlinkClick,
        stopSelectionDrag,
        readOnly,
        hfEditMode,
        scrollToPositionImpl,
      ],
    );

    /**
     * Handle right-click on pages — set/preserve selection and show context menu.
     */
    const handlePagesContextMenu = useCallback(
      (e: React.MouseEvent) => {
        if (!onContextMenu) {
          return;
        } // No handler, let browser default

        e.preventDefault();

        // HF edit mode: route the right-click to the matching HF PM so the
        // context menu reads HF selection state. Without this the menu would
        // act on body PM state — wrong "has selection" flag and any caret
        // move on right-click would land in the body.
        const target = e.target instanceof HTMLElement ? e.target : null;
        if (!readOnly && hfEditMode && target) {
          const slot = findHfSlotForTarget(target);
          if (slot) {
            const hfView = hfPMsRef.current?.getView(slot.rId);
            if (hfView) {
              const { from, to } = hfView.state.selection;
              const pmPos = clickToPositionInHfSlot(
                pagesContainerRef.current ?? slot.element,
                slot.kind,
                slot.rId,
                e.clientX,
                e.clientY,
              );
              if (
                pmPos !== null &&
                (from === to || pmPos < from || pmPos > to)
              ) {
                const docEnd = hfView.state.doc.content.size;
                const clamped = Math.max(0, Math.min(pmPos, docEnd));
                const $pos = hfView.state.doc.resolve(clamped);
                hfView.dispatch(
                  hfView.state.tr.setSelection(TextSelection.near($pos)),
                );
                hfView.focus();
              }
              const after = hfView.state.selection;
              onContextMenu({
                x: e.clientX,
                y: e.clientY,
                hasSelection: after.from !== after.to,
                position:
                  pmPos === null
                    ? null
                    : Math.max(
                        0,
                        Math.min(pmPos, hfView.state.doc.content.size),
                      ),
              });
              return;
            }
          }
        }

        const view = hiddenPMRef.current?.getView();
        if (!view) {
          return;
        }

        const { from, to } = view.state.selection;
        const pmPos = getPositionFromMouse(e.clientX, e.clientY);

        if (pmPos !== null && (from === to || pmPos < from || pmPos > to)) {
          hiddenPMRef.current?.setSelection(pmPos);
          hiddenPMRef.current?.focus();
          setIsFocused(true);
        }

        const updatedState = hiddenPMRef.current?.getState();
        const hasSelection = updatedState
          ? updatedState.selection.from !== updatedState.selection.to
          : false;

        onContextMenu({
          x: e.clientX,
          y: e.clientY,
          hasSelection,
          position: pmPos,
        });
      },
      [hfEditMode, onContextMenu, getPositionFromMouse, readOnly],
    );

    /**
     * Handle focus on container - redirect to hidden PM.
     */
    const handleContainerFocus = useCallback(
      (e: React.FocusEvent) => {
        // Don't steal focus from sidebar inputs (textareas, inputs, buttons)
        if (
          e.target instanceof HTMLElement &&
          e.target.closest(".docx-comments-sidebar")
        ) {
          return;
        }
        // Don't steal focus from a persistent hidden HF EditorView. The
        // HF host marks each view's mount node with `data-hf-r-id`; once
        // an HF view holds focus, the body PM redirect would immediately
        // bounce keystrokes off it (Codex #487 P1).
        if (
          e.target instanceof HTMLElement &&
          e.target.closest("[data-hf-r-id], [data-note-kind][data-note-id]")
        ) {
          return;
        }
        // The body host holds the focus between two documents' views: the
        // next view takes it over when it mounts.
        if (e.target === hiddenPMRef.current?.getHostElement()) return;
        // Portaled descendants (Dialog, Combobox) are filtered upstream
        // by `containedHandler(containerRef, …)` at the JSX site.
        focusHiddenEditor();
      },
      [focusHiddenEditor],
    );

    /**
     * Handle blur from container.
     */
    const handleContainerBlur = useCallback((e: React.FocusEvent) => {
      // Check if focus is moving to hidden PM or staying within container
      const relatedTarget =
        e.relatedTarget instanceof HTMLElement ? e.relatedTarget : null;
      if (relatedTarget && containerRef.current?.contains(relatedTarget)) {
        return; // Focus staying within editor
      }
      // Keep selection visible when focus moves to the editor's own
      // formatting toolbar or dropdown portals. Use `[data-folio-toolbar]`
      // (not `[role="toolbar"]`) so the AI chat composer — which uses
      // `role="toolbar"` for accessibility — does NOT count as "still in
      // the editor" and the caret correctly hides when typing in chat.
      if (
        relatedTarget?.closest(
          '[data-folio-toolbar="true"], [data-radix-popper-content-wrapper], [data-radix-select-content], .docx-table-options-dropdown',
        )
      ) {
        return;
      }
      setIsFocused(false);
    }, []);

    /**
     * Handle image resize from the overlay.
     */
    const handleImageResize = useCallback(
      (
        pmPos: number,
        newWidth: number,
        newHeight: number,
      ): PictureCommitOutcome => {
        const view = hiddenPMRef.current?.getView();
        if (!view) return refuseWithoutEditor(DOCUMENT_EDIT_KIND.pictureLayout);

        // Commit through the shared helper so a drawing whose raw XML says more
        // than the model (a preserved drawing, a rasterized group) is refused
        // here rather than edited into a save that cannot reproduce it.
        const committed = commitImageResize(view, pmPos, newWidth, newHeight);
        if (committed.type === "applied")
          hiddenPMRef.current?.setNodeSelection(committed.select);
        return committed;
      },
      [],
    );

    /**
     * Handle image resize start - prevent text selection during resize.
     */
    const handleImageResizeStart = useCallback(() => {
      isImageInteractingRef.current = true;
    }, []);

    /**
     * Handle image resize end.
     */
    const handleImageResizeEnd = useCallback(() => {
      isImageInteractingRef.current = false;
    }, []);

    /**
     * Handle image drag-to-move: move image node from its current position
     * to the drop position determined by mouse coordinates.
     */
    const handleImageDragMove = useCallback(
      (
        pmPos: number,
        clientX: number,
        clientY: number,
      ): PictureCommitOutcome => {
        const view = hiddenPMRef.current?.getView();
        if (!view) return refuseWithoutEditor(DOCUMENT_EDIT_KIND.pictureLayout);

        const node = editableImageAt(view, pmPos);
        if (!node)
          return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);

        let committed: PictureCommitOutcome;
        if (isFloatingImage(node)) {
          // For floating images: update position attributes so the image
          // moves to the drop point while staying floating.
          // Find the page under the drop point
          const pages =
            pagesContainerRef.current?.querySelectorAll(".layout-page");
          const scale = pagesContainerRef.current
            ? paintedScale(pagesContainerRef.current)
            : undefined;
          // A drop on no page, or on pages not laid out, moves nothing.
          if (!pages || pages.length === 0 || scale === undefined)
            return { type: "unchanged" };

          let contentEl: HTMLElement | null = null;
          for (const page of pages) {
            const rect = page.getBoundingClientRect();
            if (clientY >= rect.top && clientY <= rect.bottom) {
              contentEl = queryHtmlElement(page, ".layout-page-content");
              break;
            }
          }
          if (!contentEl) {
            // Fallback to last page if below all pages
            const lastPage = Array.from(pages).at(-1);
            contentEl = lastPage
              ? queryHtmlElement(lastPage, ".layout-page-content")
              : null;
          }
          if (!contentEl) return { type: "unchanged" };

          const contentRect = contentEl.getBoundingClientRect();
          // Convert drop coordinates to content-area-relative pixels
          const dropX = (clientX - contentRect.left) / scale;
          const dropY = (clientY - contentRect.top) / scale;
          // Pixels to EMU: px * 914400 / 96
          const PIXELS_TO_EMU = 914_400 / 96;
          const hOffsetEmu = Math.round(dropX * PIXELS_TO_EMU);
          const vOffsetEmu = Math.round(dropY * PIXELS_TO_EMU);

          committed = commitImageFloatMove(view, pmPos, hOffsetEmu, vOffsetEmu);
        } else {
          // For inline images: move to the drop text position
          const dropPos = getPositionFromMouse(clientX, clientY);
          if (dropPos === null) return { type: "unchanged" };

          committed = commitImageInlineMove(view, pmPos, dropPos);
        }

        if (committed.type === "applied")
          hiddenPMRef.current?.setNodeSelection(committed.select);
        return committed;
      },
      [getPositionFromMouse],
    );

    const handleImageDragStart = useCallback(() => {
      isImageInteractingRef.current = true;
    }, []);

    const handleImageDragEnd = useCallback(() => {
      isImageInteractingRef.current = false;
    }, []);

    /**
     * Handle keyboard events on container.
     * Most keyboard handling is done by ProseMirror, but we intercept
     * specific keys for navigation and ensure focus stays on hidden PM.
     */
    const handleKeyDown = useCallback(
      (e: React.KeyboardEvent) => {
        if (
          readOnly &&
          (e.metaKey || e.ctrlKey) &&
          e.key.toLowerCase() === "c"
        ) {
          copySelectionText();
          return;
        }

        if (readOnly) {
          if (isReadOnlySelectionKey(e)) {
            const view = hiddenPMRef.current?.getView();
            const handled =
              view?.someProp("handleKeyDown", (handler) =>
                handler(view, e.nativeEvent),
              ) ?? false;
            if (handled) {
              e.preventDefault();
              return;
            }
          }
          if (isReadOnlyEditKey(e)) {
            refuseReadOnlyKey(e, () => onReadOnlyEditAttempt?.());
          }
          return;
        }

        // Don't take over keydown events that originated inside a persistent
        // hidden HF EditorView — the HF PM has its own native handlers, and
        // the body-PM routing below would steal focus + dispatch into the
        // body editor (e.g. Space scrolling to the body, the first typed key
        // landing under the cursor in the document instead of the active
        // HF). Mirrors the focus / mousedown guards in handleContainerFocus
        // and handleContainerMouseDown (Codex #487 P1: 21:12 review).
        if (
          e.target instanceof HTMLElement &&
          e.target.closest("[data-hf-r-id], [data-note-kind][data-note-id]")
        ) {
          return;
        }

        let view = hiddenPMRef.current?.getView();
        if (!view) {
          ensureHiddenEditorView({ sync: true });
          view = hiddenPMRef.current?.getView();

          if (view) {
            if (isPlainTextInputEvent(e)) {
              e.preventDefault();
              queueHiddenEditorTextInput(e.key);
              return;
            }

            if (isDeferredEditorKeyDown(e)) {
              e.preventDefault();
              queueHiddenEditorKeyDown(e);
              return;
            }
          }

          if (isPlainTextInputEvent(e)) {
            queueHiddenEditorTextInput(e.key);
            e.preventDefault();
            return;
          }

          if (isDeferredEditorKeyDown(e)) {
            queueHiddenEditorKeyDown(e);
            e.preventDefault();
          }
          return;
        }

        if (hiddenPMRef.current?.mountedBy(e.nativeEvent)) {
          forwardMountKeyDown({
            view,
            event: e.nativeEvent,
            applyPendingSelection: () => applyPendingHiddenEditorInput(view),
          });
          return;
        }

        if (
          pendingHiddenEditorSelectionRef.current ||
          queuedInputBeforeHiddenEditorRef.current.length > 0
        ) {
          applyPendingHiddenEditorInput(view);
        }

        // Ensure hidden PM is focused if user types
        if (!hiddenPMRef.current?.isFocused()) {
          focusHiddenEditor();
        }

        // PageUp/PageDown - let container handle scrolling
        if (
          ["PageUp", "PageDown"].includes(e.key) &&
          !e.metaKey &&
          !e.ctrlKey
        ) {
          // Let PM handle the cursor movement first
          // If PM doesn't handle it (at bounds), the container will scroll
        }

        // Cmd/Ctrl+Home - scroll to top and move cursor to start
        if (e.key === "Home" && (e.metaKey || e.ctrlKey)) {
          const sc = getScrollContainer();
          if (sc) {
            scrollEditorTo(sc, { top: 0, behavior: "instant" });
          }
        }

        // Cmd/Ctrl+End - scroll to bottom and move cursor to end
        if (e.key === "End" && (e.metaKey || e.ctrlKey)) {
          const sc = getScrollContainer();
          if (sc) {
            scrollEditorTo(sc, { top: sc.scrollHeight, behavior: "instant" });
          }
        }
      },
      [
        copySelectionText,
        applyPendingHiddenEditorInput,
        ensureHiddenEditorView,
        focusHiddenEditor,
        getScrollContainer,
        onReadOnlyEditAttempt,
        queueHiddenEditorKeyDown,
        queueHiddenEditorTextInput,
        readOnly,
      ],
    );

    /**
     * Handle mousedown on container (outside pages).
     */
    const handleContainerMouseDown = useCallback(
      (e: React.MouseEvent) => {
        // Don't steal focus from sidebar inputs
        if (
          e.target instanceof HTMLElement &&
          e.target.closest(".docx-comments-sidebar")
        ) {
          return;
        }
        // Don't steal focus from the persistent hidden HF EditorView host
        // — see handleContainerFocus for the same guard rationale.
        if (
          e.target instanceof HTMLElement &&
          e.target.closest("[data-hf-r-id], [data-note-kind][data-note-id]")
        ) {
          return;
        }
        // Focus hidden PM if clicking outside pages area. Wrapped via
        // `containedHandler(containerRef, …)` at the JSX site to skip
        // events bubbled in from portaled descendants (Dialog, Combobox).
        if (!hiddenPMRef.current?.isFocused()) {
          focusHiddenEditor();
        }
      },
      [focusHiddenEditor],
    );

    // =========================================================================
    // Initial Layout
    // =========================================================================

    // Keep initial state creation passive so the hidden view can reuse the
    // seed. Only cancellation needs to precede a replacement's first paint.
    const pendingOpening = useRef<
      { identity: string; cancel: () => void } | undefined
    >(undefined);
    useLayoutEffect(() => {
      if (!document || shouldCreateHiddenEditorView) return undefined;
      return () => {
        const opening = pendingOpening.current;
        if (opening?.identity === documentIdentity) opening.cancel();
      };
    }, [document, documentIdentity, shouldCreateHiddenEditorView]);

    useEffect(() => {
      if (
        !shouldCreateHiddenEditorView &&
        preHiddenInitialLayoutDoneRef.current &&
        precomputedInitialDocumentRef.current !== document
      ) {
        preHiddenInitialLayoutDoneRef.current = false;
        precomputedInitialDocumentRef.current = null;
      }

      if (
        shouldCreateHiddenEditorView ||
        preHiddenInitialLayoutDoneRef.current
      ) {
        return undefined;
      }

      if (!document) {
        return undefined;
      }

      // A document already laid out, or about to be, does not open again when
      // the host echoes an edit. Equal content does not tell: page setup and
      // headers are outside it, so another document can share it.
      const view = hiddenPMRef.current?.getView();
      if (
        view &&
        (layoutDocumentRef.current === documentIdentity ||
          openingLayout.waitsFor(documentIdentity))
      ) {
        return undefined;
      }
      // A view that stays across the replacement still waits for the old one.
      cancelViewOpening.current?.();
      const preparedState = view
        ? null
        : (hiddenPMRef.current?.prepareSession() ?? null);
      hfPMsRef.current?.sync();
      noteEditorRef.current?.sync();
      const initialState =
        view?.state ?? preparedState ?? readPrecomputedInitialState();
      if (!initialState) return undefined;
      precomputedInitialDocumentRef.current = document;
      directivesRef.current =
        templateDirectivesKey.getState(initialState)?.ranges ?? [];

      const markLaidOut = () => {
        preHiddenInitialLayoutDoneRef.current = true;
      };
      // A view mounted meanwhile has its own wait.
      const viewTookOver = () =>
        !view && Boolean(hiddenPMRef.current?.getView());
      const fontWaitStartedAt = performance.now();
      const cancel = openingLayout.open({
        documentIdentity,
        fonts: waitForInitialLayoutFonts(document, initialState.doc),
        preview: (finish) => {
          const show = openingRef.current;
          if (
            !show ||
            view ||
            viewTookOver() ||
            initialState.doc.childCount < 2
          )
            return null;
          return stageOpening({
            show,
            run: (compute) => runLayoutPipeline(initialState, {}, compute),
            finish,
            error: (error) => onErrorRef.current?.(error),
          });
        },
        layout: (stage) => {
          if (viewTookOver()) return;
          markLaidOut();
          recordLayoutPhase(
            "initial",
            "initial-fonts",
            performance.now() - fontWaitStartedAt,
          );
          resetCanvasContext();
          clearAllCaches();
          runLayoutPipeline(initialState, {
            reason: "initial",
            firstPaintStage: stage,
          });
          if (!hiddenPMRef.current?.getState()) {
            updateSelectionOverlay(initialState);
          }
          runLayoutInputDeferredByFontWait();
        },
        onSettled: () => {
          markLaidOut();
          queueMicrotask(runLayoutInputDeferredByFontWait);
        },
      });
      pendingOpening.current = { identity: documentIdentity, cancel };

      return () => {
        cancel();
        pendingOpening.current = undefined;
        // A wait started again (or the body view's) takes the held change
        // over; with none in flight it runs now.
        queueMicrotask(runLayoutInputDeferredByFontWait);
      };
    }, [
      document,
      documentIdentity,
      openingLayout,
      readPrecomputedInitialState,
      runLayoutPipeline,
      runLayoutInputDeferredByFontWait,
      shouldCreateHiddenEditorView,
      updateSelectionOverlay,
    ]);

    /**
     * Run initial layout when document or view changes.
     */
    const handleEditorViewReady = useCallback(
      (view: EditorView) => {
        hfPMsRef.current?.sync();
        noteEditorRef.current?.sync();
        onEditorViewReadyRef.current?.(view);
        const suggestion = folioEditor.autocomplete.get();
        autocompleteSuggestionRef.current = suggestion;
        notifyAutocompleteChange(suggestion);
        updateAutocompleteOverlay();
        directivesRef.current =
          templateDirectivesKey.getState(view.state)?.ranges ?? [];
        const previewState = templatePreviewValuesKey.getState(view.state);
        templatePreviewRef.current = {
          entries: previewState?.entries ?? EMPTY_TEMPLATE_PREVIEW_ENTRIES,
          hidden: previewState?.hidden ?? EMPTY_TEMPLATE_PREVIEW_HIDDEN,
          mode: previewState?.preview?.mode ?? "plain",
        };
        const aiState = aiSuggestionDecorationsKey.getState(view.state);
        aiSuggestionsRef.current = {
          suggestions: aiState?.suggestions ?? EMPTY_AI_SUGGESTIONS,
          focusedId: aiState?.focusedId ?? null,
        };

        const focusReadyView = () => {
          if (readOnly || !shouldFocusHiddenEditorOnReadyRef.current) {
            return;
          }

          requestAnimationFrame(() => {
            if (hiddenPMRef.current?.getView() !== view) {
              return;
            }

            applyPendingHiddenEditorInput(view);
            // A view the creating click already focused may hold a caret a
            // key just moved, which ProseMirror reads from a later
            // `selectionchange`: focusing again would put its older
            // selection back over it.
            if (!view.hasFocus()) view.focus();
            refreshBodyImeCaretAnchor();
            setIsFocused(true);
          });
        };

        if (
          layoutDocumentRef.current === documentIdentityRef.current &&
          layoutSessionRef.current.lastPmDoc?.eq(view.state.doc) &&
          layoutSessionRef.current.lastMeasureInputs?.markupView ===
            markupView &&
          layoutSessionRef.current.lastMeasureInputs?.showCommentHighlights ===
            (showCommentHighlights &&
              markupView !== "no-markup" &&
              markupView !== "original")
        ) {
          // The doc is already laid out, but the painted pages may carry a
          // fill preview the fresh view's plugin no longer holds (or vice
          // versa) — the substituted values live in the flow blocks, so a
          // mismatch needs a pipeline re-run, not just overlay repaints.
          const lastPreview = layoutSessionRef.current.lastTemplatePreview;
          if (
            templatePreviewRef.current.mode !== lastPreview.mode ||
            templatePreviewDirtyRange(
              lastPreview,
              templatePreviewRef.current,
            ) !== null
          ) {
            runLayoutPipeline(view.state, { reason: "manual" });
          }
          updateSelectionOverlay(view.state);
          updateAnonymizationOverlay();
          updateDirectivesOverlay();
          updateAISuggestionsOverlay();
          runLayoutInputDeferredByFontWait();
          focusReadyView();
          return;
        }

        const fontWaitStartedAt = performance.now();
        const isCurrent = () => hiddenPMRef.current?.getView() === view;
        cancelViewOpening.current?.();
        cancelViewOpening.current = openingLayout.open({
          documentIdentity: documentIdentityRef.current,
          fonts: waitForInitialLayoutFonts(document, view.state.doc),
          preview: (finish) => {
            const show = openingRef.current;
            if (!show || !isCurrent() || view.state.doc.childCount < 2)
              return null;
            return stageOpening({
              show,
              run: (compute) =>
                runLayoutPipelineRef.current(view.state, {}, compute),
              finish,
              error: (error) => onErrorRef.current?.(error),
            });
          },
          layout: () => {
            if (!isCurrent()) {
              runLayoutInputDeferredByFontWait();
              return;
            }
            recordLayoutPhase(
              "initial",
              "initial-fonts",
              performance.now() - fontWaitStartedAt,
            );
            resetCanvasContext();
            clearAllCaches();
            // Read the latest committed inputs after the font wait. This pass
            // includes any change the layout-input effect deferred meanwhile.
            layoutInputDeferredByFontWaitRef.current = false;
            runLayoutPipelineRef.current(view.state, { reason: "initial" });
            runLayoutInputDeferredByFontWait();
          },
          onSettled: () => queueMicrotask(runLayoutInputDeferredByFontWait),
        });

        // Auto-focus the editor so the user can start typing immediately
        focusReadyView();
      },
      [
        applyPendingHiddenEditorInput,
        runLayoutPipeline,
        runLayoutInputDeferredByFontWait,
        updateSelectionOverlay,
        updateAnonymizationOverlay,
        updateDirectivesOverlay,
        updateAISuggestionsOverlay,
        document,
        folioEditor,
        openingLayout,
        updateAutocompleteOverlay,
        notifyAutocompleteChange,
        readOnly,
        refreshBodyImeCaretAnchor,
        markupView,
        showCommentHighlights,
      ],
    );

    const handleEditorViewDestroy = useCallback(() => {
      cancelViewOpening.current?.();
      cancelViewOpening.current = undefined;
      queueMicrotask(runLayoutInputDeferredByFontWait);
      // Focus, selection and input asked of this view are not the next one's.
      shouldFocusHiddenEditorOnReadyRef.current = false;
      pendingHiddenEditorSelectionRef.current = null;
      queuedInputBeforeHiddenEditorRef.current = [];
      onEditorViewReadyRef.current?.(null);
    }, [runLayoutInputDeferredByFontWait]);

    // Re-paint anonymization overlay whenever a fresh layout lands;
    // selectionToRects needs the latest layout/blocks/measures to
    // place rectangles correctly after a doc edit. A zoom scales them with
    // the pages.
    useEffect(() => {
      updateAnonymizationOverlay();
      return folioEmitterRef.current.on(
        "layoutComplete",
        updateAnonymizationOverlay,
      );
    }, [updateAnonymizationOverlay]);

    // Re-paint the template-directive overlay on every fresh layout
    // (initial paint, doc edit) so chips track the markers.
    useEffect(() => {
      updateDirectivesOverlay();
      return folioEmitterRef.current.on(
        "layoutComplete",
        updateDirectivesOverlay,
      );
    }, [updateDirectivesOverlay]);

    // Re-paint the AI suggestion underlines + focused in-text diff on
    // every fresh layout.
    useEffect(() => {
      updateAISuggestionsOverlay();
      return folioEmitterRef.current.on(
        "layoutComplete",
        updateAISuggestionsOverlay,
      );
    }, [updateAISuggestionsOverlay]);

    // Re-project the passage highlight on every fresh layout so it tracks
    // reflow while it is set.
    useEffect(() => {
      updatePassageHighlightOverlay();
      return folioEmitterRef.current.on(
        "layoutComplete",
        updatePassageHighlightOverlay,
      );
    }, [updatePassageHighlightOverlay]);

    // Compute anchor Y positions for comments/revisions sidebar from the current
    // layout artifacts. Opening the sidebar or switching anchor modes does not
    // change page geometry, so this intentionally avoids a full layout pass.
    useEffect(() => {
      if (!onAnchorPositionsChange) {
        return undefined;
      }

      let cancelled = false;
      let generation = 0;
      const refresh = () => {
        const currentLayout = layoutRef.current;
        if (!currentLayout) return;
        const currentBlocks = blocksRef.current;
        const currentMeasures = measuresRef.current;
        const ticket = ++generation;
        void loadSelectionGeometry().then(
          ({ readLayoutPositions }) => {
            if (cancelled || ticket !== generation) {
              return undefined;
            }

            try {
              const positions = computeAnchorPositions(
                layoutSessionRef.current.lastEditorState,
                currentLayout,
                currentBlocks,
                currentMeasures,
                pageGap,
                {
                  includeRevisions:
                    anchorPositionMode === "comments-and-revisions",
                },
                readLayoutPositions,
              );
              onAnchorPositionsChange(positions);
            } catch {
              // Keep the previous anchor positions if layout measurement fails.
            }
            return undefined;
          },
          () => undefined,
        );
      };

      refresh();
      const unsubscribe = folioEmitterRef.current.on("layoutComplete", refresh);
      return () => {
        cancelled = true;
        unsubscribe();
      };
    }, [anchorPositionMode, onAnchorPositionsChange, pageGap]);

    // Same dependency on layout for the autocomplete caret — when
    // pages re-flow (content edit), the anchor's pixel
    // position changes and the ghost text needs to move with it.
    useEffect(() => {
      updateAutocompleteOverlay();
      return folioEmitterRef.current.on(
        "layoutComplete",
        updateAutocompleteOverlay,
      );
    }, [updateAutocompleteOverlay]);

    // Re-measure DOM-projected overlays and the native IME caret anchor after
    // React commits a viewport width change (e.g. portrait <-> landscape) or zoom.
    const prevViewportGeomRef = useRef<{
      widestPageWidth: number | undefined;
      zoom: number;
    }>({ widestPageWidth: pageExtent?.widestPageWidth, zoom });
    useEffect(() => {
      const prev = prevViewportGeomRef.current;
      const nextWidth = pageExtent?.widestPageWidth;
      const widthChanged = prev.widestPageWidth !== nextWidth;
      const zoomChanged = prev.zoom !== zoom;
      prevViewportGeomRef.current = { widestPageWidth: nextWidth, zoom };
      if (!widthChanged && !zoomChanged) return;
      if (widthChanged) {
        updateAnonymizationOverlay();
        updateDirectivesOverlay();
        updateAISuggestionsOverlay();
        updatePassageHighlightOverlay();
        updateAutocompleteOverlay();
      }
      refreshBodyImeCaretAnchor();
    }, [
      pageExtent?.widestPageWidth,
      zoom,
      updateAnonymizationOverlay,
      updateDirectivesOverlay,
      updateAISuggestionsOverlay,
      updatePassageHighlightOverlay,
      updateAutocompleteOverlay,
      refreshBodyImeCaretAnchor,
    ]);

    // Follow the stable manager, replaying any suggestion started before binding.
    useEffect(() => {
      const owner = hiddenPMRef.current?.autocomplete;
      if (owner === undefined) return;
      const changed = (state: FolioAutocompleteState) => {
        autocompleteSuggestionRef.current = state;
        notifyAutocompleteChange(state);
        updateAutocompleteOverlay();
      };
      const off = owner.subscribe(changed);
      changed(owner.get());
      return off;
    }, [notifyAutocompleteChange, updateAutocompleteOverlay]);
    useEffect(() => {
      if (onAutocompleteChange !== undefined)
        notifyAutocompleteChange(
          hiddenPMRef.current?.autocomplete.get() ?? IDLE_AUTOCOMPLETE,
        );
    }, [onAutocompleteChange, notifyAutocompleteChange]);

    // Re-layout when a face loads that the committed layout measured without:
    // a `unicode-range` subset fetched once painted text first needed it, or
    // any face the initial wait timed out on. The pipeline drops measurements
    // taken in the previous font set itself.
    useEffect(
      () =>
        watchLayoutFontLoads({
          measuredFontSet: () =>
            layoutSessionRef.current.lastMeasureInputs?.fontSet ?? null,
          relayout: () => {
            // The initial layout still to come measures in the current set.
            if (openingLayout.isPending()) {
              return;
            }
            // Before the hidden view exists the pages come from a pre-view
            // layout; re-run that state, as the hyphenation follow-up does.
            const state = readLayoutState();
            if (!state) {
              return;
            }
            runLayoutPipelineRef.current(state, { reason: "font-ready" });
            if (hiddenPMRef.current?.getView()) {
              runtime.updateSelection(state);
            }
          },
        }),
      [runtime, openingLayout, readLayoutState],
    );

    // Register the document's embedded fonts (obfuscated `word/fonts/*.odttf`) as
    // `@font-face`s so text renders in its authored fonts instead of fallbacks,
    // then re-layout once they load so glyph advances use the real metrics. Keyed
    // on the source buffer: registration happens per loaded document, and the
    // cleanup unregisters the faces so one document's family cannot bleed into the
    // next. These faces are added already loaded, which fires no `loadingdone`,
    // and they change how families resolve, so this path relays out explicitly.
    const embeddedFontBuffer = document?.originalBuffer ?? null;
    useEffect(() => {
      if (!embeddedFontBuffer) {
        return undefined;
      }
      let cancelled = false;
      let registered: FontFace[] = [];
      void loadEmbeddedFontFaces(embeddedFontBuffer).then(
        ({ faces, familyMap }) => {
          if (cancelled) {
            removeFontFaces(faces);
            return undefined;
          }
          registered = faces;
          if (faces.length === 0 && familyMap.size === 0) {
            return undefined;
          }
          // Activate this document's original→scoped embedded-font family map
          // before invalidating the resolved-font cache, so every run that
          // resolves after this point (measurement + paint) picks up the
          // scoped family instead of the raw DOCX name — which is never
          // registered on `document.fonts` (see `fonts/embeddedFonts.ts`).
          layoutSessionRef.current.embeddedFontFamilyMap = new Map(familyMap);
          hiddenPMRef.current?.refreshFonts();
          // The initial layout still to come measures in the current set.
          if (openingLayout.isPending()) {
            return undefined;
          }
          const state = readLayoutState();
          if (!state) {
            return undefined;
          }
          resetCanvasContext();
          clearAllCaches();
          runLayoutPipelineRef.current(state, { reason: "font-ready" });
          runtime.updateSelection(state);
          return undefined;
        },
      );
      return () => {
        cancelled = true;
        removeFontFaces(registered);
        delete layoutSessionRef.current.embeddedFontFamilyMap;
      };
    }, [embeddedFontBuffer, runtime, openingLayout, readLayoutState]);

    const hostFontLifecycleRef = useRef<FontFaceLifecycle<FontFace> | null>(
      null,
    );
    useEffect(() => {
      const lifecycle = new FontFaceLifecycle(removeFontFaces);
      hostFontLifecycleRef.current = lifecycle;
      const remeasureForFontChange = () => {
        // The initial layout still to come measures in the current set.
        if (openingLayout.isPending()) {
          return;
        }
        const state = readLayoutState();
        if (!state) {
          return;
        }
        resetCanvasContext();
        clearAllCaches();
        runLayoutPipelineRef.current(state, { reason: "font-ready" });
        runtime.updateSelection(state);
      };

      const unsubscribe = lifecycle.subscribe(remeasureForFontChange);
      return () => {
        unsubscribe();
        lifecycle.destroy();
        hostFontLifecycleRef.current = null;
      };
    }, [runtime, openingLayout, readLayoutState]);

    useEffect(() => {
      const lifecycle = hostFontLifecycleRef.current;
      if (!lifecycle) panic("Host font lifecycle is not initialized.");
      if (!hostFonts || hostFonts.length === 0) {
        lifecycle.clear();
        return;
      }
      const commit = lifecycle.beginReplacement();
      void import("./hostFonts")
        .then(({ loadHostFontFaces }) => loadHostFontFaces(hostFonts))
        .then(commit, (error: unknown) => {
          commit([]);
          onErrorRef.current?.(
            error instanceof Error
              ? error
              : new Error("Cannot load host fonts", { cause: error }),
          );
        });
    }, [hostFonts]);

    // Re-layout when non-document layout inputs change (e.g., after HF editor save
    // or parent-driven page setup/theme updates).
    // runLayoutPipeline includes these values in its deps, but it
    // only runs when explicitly called — this effect triggers it.
    const layoutInputEpochRef = useRef(0);
    useEffect(() => {
      // Skip the initial render — handleEditorViewReady already does the first layout
      if (layoutInputEpochRef.current === 0) {
        layoutInputEpochRef.current = 1;
        return;
      }
      // Until the hidden view is created the pages show the precomputed initial
      // state, which is the last state laid out; an input change must relayout
      // that state too, or the pages keep the old inputs until the view exists.
      const state =
        hiddenPMRef.current?.getView()?.state ??
        (preHiddenInitialLayoutDoneRef.current &&
        precomputedInitialDocumentRef.current === document
          ? layoutSessionRef.current.lastEditorState
          : null);
      if (state) {
        // Compared with what the committed layout was laid out with, not with
        // the inputs this effect last saw: an input that changed and changed
        // back before this effect ran may have been laid out in between.
        if (
          laidOutLayoutInputSignatureRef.current === layoutInputSignature &&
          state.doc === layoutSessionRef.current.lastPmDoc
        ) {
          return;
        }
        // The initial font wait lays out the inputs current when it ends.
        if (openingLayout.isPending()) {
          layoutInputDeferredByFontWaitRef.current = true;
          return;
        }
        runLayoutPipelineRef.current(state, { reason: "layout-input" });
      }
    }, [document, layoutInputSignature, openingLayout]);

    // Re-compute selection overlay when the container resizes.
    // Page elements shift during window resize (centering, scrollbar changes),
    // causing caret/selection coordinates to become stale.
    useEffect(() => {
      const container = containerRef.current;
      if (!container) {
        return;
      }

      const observer = new ResizeObserver(() => {
        const state = hiddenPMRef.current?.getState();
        if (state) {
          updateSelectionOverlay(state);
        }
      });

      observer.observe(container);
      const root = getScrollContainer();
      if (root && root !== container) observer.observe(root);
      return () => observer.disconnect();
    }, [getScrollContainer, updateSelectionOverlay]);

    // Native IME UI follows the focused contenteditable in viewport space.
    // Focus and scrolling can move that anchor without a PM transaction.
    useEffect(() => {
      const hiddenHost = hiddenPMRef.current?.getHostElement();
      if (!hiddenHost) {
        return;
      }

      let animationFrame: number | null = null;
      const scheduleRefresh = () => {
        if (animationFrame !== null) {
          cancelAnimationFrame(animationFrame);
        }
        animationFrame = requestAnimationFrame(() => {
          animationFrame = null;
          const state = hiddenPMRef.current?.getState();
          if (
            state &&
            !state.selection.empty &&
            !suppressSelectionOverlayRef.current
          ) {
            // Moving the viewport changes paint, not the host selection.
            paintRange(state, selectionOverlayRequestGate.begin());
          } else {
            refreshBodyImeCaretAnchor();
          }
        });
      };
      const refreshOnFocus = () => refreshBodyImeCaretAnchor();

      hiddenHost.addEventListener("focusin", refreshOnFocus);
      hiddenHost.addEventListener("compositionend", scheduleRefresh);
      window.addEventListener("scroll", scheduleRefresh, true);
      return () => {
        if (animationFrame !== null) {
          cancelAnimationFrame(animationFrame);
        }
        hiddenHost.removeEventListener("focusin", refreshOnFocus);
        hiddenHost.removeEventListener("compositionend", scheduleRefresh);
        window.removeEventListener("scroll", scheduleRefresh, true);
      };
    }, [paintRange, refreshBodyImeCaretAnchor, selectionOverlayRequestGate]);

    // =========================================================================
    // Imperative Handle
    // =========================================================================

    useImperativeHandle(
      ref,
      () =>
        bindRefWithViewPolicy(
          {
            getEditor() {
              return folioEditor;
            },
            readDocumentModel() {
              return hiddenPMRef.current?.readCanonicalDocument() ?? null;
            },
            getDocument() {
              // A write-back still pending may owe the notes a restore or a
              // deletion: write it back now, and read the notes it wrote even
              // before the host hands the document back.
              documentChangeNotifier.flush();
              return folioEditor.getDocument();
            },
            getState() {
              return folioEditor.getState();
            },
            getView() {
              return folioEditor.getView();
            },
            getActiveView() {
              return getActiveEditorStory().view;
            },
            closeNoteStory() {
              noteEditorRef.current?.close();
            },
            insertHeaderFooterPageField(rId: string, field: PageField) {
              return hfPMsRef.current?.insertPageField(rId, field) ?? false;
            },
            getHfView(rId: string) {
              return hfPMsRef.current?.getView(rId) ?? null;
            },
            ensureView(options?: { focus?: boolean }) {
              // Async (no flushSync) so this is safe to call from a consumer's
              // useEffect during a concurrent render — flushSync inside a
              // commit-phase effect throws "flushSync was called from inside
              // a lifecycle method". The state setter still schedules a
              // re-render that runs createView in the next layout effect;
              // callers that need the view immediately can poll.
              ensureHiddenEditorView(options);
            },
            focus() {
              const target = getActiveEditorStory();
              target.view?.focus();
              if (target.type === "body") {
                refreshBodyImeCaretAnchor();
              }
              setIsFocused(true);
            },
            blur() {
              const view = getActiveEditorStory().view;
              if (view?.hasFocus() && view.dom instanceof HTMLElement)
                view.dom.blur();
              setIsFocused(false);
            },
            isFocused() {
              return getActiveEditorStory().view?.hasFocus() ?? false;
            },
            undo() {
              const target = getActiveEditorStory();
              if (target.type === "none") return false;
              return (
                hiddenPMRef.current?.applyCanonicalStoryHistory({
                  view: target.view,
                  story: getCanonicalActiveStory(),
                  direction: "undo",
                }) ?? false
              );
            },
            redo() {
              const target = getActiveEditorStory();
              if (target.type === "none") return false;
              return (
                hiddenPMRef.current?.applyCanonicalStoryHistory({
                  view: target.view,
                  story: getCanonicalActiveStory(),
                  direction: "redo",
                }) ?? false
              );
            },
            canUndo() {
              const target = getActiveEditorStory();
              if (target.type === "none") return false;
              return hiddenPMRef.current?.canUndo() ?? false;
            },
            canRedo() {
              const target = getActiveEditorStory();
              if (target.type === "none") return false;
              return hiddenPMRef.current?.canRedo() ?? false;
            },
            setSelection(anchor: number, head?: number) {
              folioEditor.setSelection(anchor, head);
            },
            getLayout() {
              return folioEditor.getLayout();
            },
            relayout() {
              folioEditor.relayout();
            },
            scrollToPosition: scrollToPositionImpl,
            scrollToPage: scrollToPageImpl,
            scrollToParaId: scrollToParaIdImpl,
            setPassageHighlight: setPassageHighlightImpl,
            getBlockRect(blockId) {
              const state = folioEditor.getState();
              const pagesContainer = readCurrentPages();
              const scrollRoot = getScrollContainer();
              if (!state || !pagesContainer || !scrollRoot) {
                return null;
              }
              return (
                readBlockRects({
                  blockIds: [blockId],
                  snapshot: createFolioAIEditSnapshot(state.doc),
                  pagesContainer,
                  scrollRoot,
                }).get(blockId) ?? null
              );
            },
            getBlockRects(blockIds) {
              const state = folioEditor.getState();
              const pagesContainer = readCurrentPages();
              const scrollRoot = getScrollContainer();
              if (!state || !pagesContainer || !scrollRoot) {
                return new Map();
              }
              return readBlockRects({
                blockIds,
                snapshot: createFolioAIEditSnapshot(state.doc),
                pagesContainer,
                scrollRoot,
              });
            },
            getScrollRoot: getScrollContainer,
            onLayoutChange(listener) {
              const pagesContainer = pagesContainerRef.current;
              return pagesContainer
                ? onPaintedLayoutChange(pagesContainer, listener)
                : () => {};
            },
          },
          PAGED_EDITOR_REF_NO_VIEW_KEYS,
          () => hiddenPMRef.current?.ensureViewIfLoaded(),
        ),
      [
        ensureHiddenEditorView,
        documentChangeNotifier,
        folioEditor,
        getActiveEditorStory,
        getCanonicalActiveStory,
        getScrollContainer,
        readCurrentPages,
        refreshBodyImeCaretAnchor,
        scrollToPageImpl,
        scrollToParaIdImpl,
        scrollToPositionImpl,
        setPassageHighlightImpl,
      ],
    );

    // =========================================================================
    // Render
    // =========================================================================

    // The layout pass writes the same sizes when it paints.
    const frame = useMemo(
      () =>
        pagesFrame({
          pageCount: pageExtent?.pageCount ?? 1,
          widestPageWidth: pageExtent?.widestPageWidth ?? pageSize.w,
          pageHeight: pageExtent ? pageSize.h : DEFAULT_PAGE_HEIGHT_PX,
          pageGap,
          zoom,
          pageEndGutter,
        }),
      [pageExtent, pageSize, pageGap, zoom, pageEndGutter],
    );
    const viewportExtentStyle: CSSProperties = {
      position: "relative",
      ...frame.extent,
      backgroundColor: "transparent",
      // The page keeps its unscaled width and is shrunk via `transform: scale()`,
      // which doesn't shrink the layout box — so at zoom < 1 the unscaled page
      // overflows this extent and creates phantom horizontal scroll. Clip it: the
      // visible (scaled) page already fits, and at zoom >= 1 the extent is wide
      // enough that nothing is clipped. `clip` (not `hidden`) avoids forcing a
      // vertical scroll context.
      overflowX: "clip",
    };
    const scaledViewportStyle: CSSProperties = {
      ...viewportStyles,
      position: "absolute",
      top: 0,
      ...frame.viewport,
      transform: (() => {
        const parts: string[] = [];
        if (zoom !== 1) {
          parts.push(`scale(${zoom})`);
        }
        return parts.length > 0 ? parts.join(" ") : undefined;
      })(),
      transformOrigin: "top left",
    };

    const handleContainedFocus = useCallback(
      (event: React.FocusEvent<HTMLDivElement>) =>
        containedHandler(handleContainerFocus)(event),
      [handleContainerFocus],
    );
    const handleContainedContainerMouseDown = useCallback(
      (event: React.MouseEvent<HTMLDivElement>) =>
        containedHandler(handleContainerMouseDown)(event),
      [handleContainerMouseDown],
    );
    const handleContainedPagesMouseDown = useCallback(
      (event: React.MouseEvent<HTMLDivElement>) =>
        containedHandler(handlePagesMouseDown)(event),
      [handlePagesMouseDown],
    );
    const handleContainedPagesClick = useCallback(
      (event: React.MouseEvent<HTMLDivElement>) =>
        containedHandler(handlePagesClick)(event),
      [handlePagesClick],
    );
    const readInteractionContainer = useCallback(
      () => getInteractionContainer?.() ?? containerRef.current,
      [getInteractionContainer],
    );

    return (
      <div
        ref={containerRef}
        data-folio-scroll={
          scrollContainerRefProp && typeof scrollContainerRefProp === "object"
            ? undefined
            : ""
        }
        className={`folio-root paged-editor ${className ?? ""}`}
        style={{ ...containerStyles, ...style }}
        tabIndex={0}
        role={readOnly ? "document" : "textbox"}
        aria-label={accessibleName}
        aria-multiline={readOnly ? undefined : true}
        onFocus={handleContainedFocus}
        onBlur={handleContainerBlur}
        onKeyDown={handleKeyDown}
        onMouseDown={handleContainedContainerMouseDown}
      >
        {/* Hidden ProseMirror for keyboard input — mounted before secondary
          story editors so its syncExternalDocument() prepares the canonical
          session before header/footer and note editors sync. */}
        <HiddenProseMirror
          ref={hiddenPMRef}
          anonymizationTerms={anonymizationTerms}
          derivedFields={derivedFields}
          document={document}
          documentIdentity={documentIdentity}
          {...(historyShortcuts === undefined ? {} : { historyShortcuts })}
          {...(onCanonicalHistory === undefined ? {} : { onCanonicalHistory })}
          {...(onCanonicalHistoryDrop === undefined
            ? {}
            : { onCanonicalHistoryDrop })}
          {...(onCanonicalPasteWarnings === undefined
            ? {}
            : { onCanonicalPasteWarnings })}
          onSessionRefusal={handleSessionRefusal}
          {...(suggestionAuthor !== undefined ? { suggestionAuthor } : {})}
          suggestionModeActive={suggestionModeActive}
          widthPx={contentWidth}
          readOnly={readOnly}
          onTransaction={handleTransaction}
          onCanonicalCompositionLayout={layoutCanonicalComposition}
          getEmbeddedFontFamilyMap={readEmbeddedFontFamilyMap}
          getLaidOutFlow={readLaidOutFlow}
          onSelectionChange={handleSelectionChange}
          onRemoteSelectionsChange={setRemoteSelections}
          onEditorViewReady={handleEditorViewReady}
          onEditorViewDestroy={handleEditorViewDestroy}
          onKeyDown={handleHiddenEditorKeyDown}
          {...(onCopy !== undefined ? { onCopy } : {})}
          {...(onCut !== undefined ? { onCut } : {})}
          {...(onPaste !== undefined ? { onPaste } : {})}
          {...(styles !== undefined ? { styles } : {})}
          externalPlugins={externalPlugins}
          deferView={
            canonicalRoom === undefined && !shouldCreateHiddenEditorView
          }
          getInteractionContainer={readInteractionContainer}
          {...(canonicalRoom !== undefined ? { canonicalRoom } : {})}
          {...(extensionManager !== undefined ? { extensionManager } : {})}
          {...(onReadOnlyEditAttempt !== undefined
            ? { onReadOnlyEditAttempt }
            : {})}
        />

        {/* Persistent off-screen ProseMirror per HF rId — the painter reads
          from these views when a slot's view exists (see HF unification port,
          eigenpal#611). Currently shadow instances: the inline overlay still
          owns user input. Switching the layout pipeline to source from these
          views is the next phase. */}
        <HiddenHeaderFooterPMs
          ref={hfPMsRef}
          document={document}
          readOnly={readOnly}
          onTransaction={handleHfPmTransaction}
          getCanonicalApi={getCanonicalApi}
          readCanonicalDocument={readCanonicalDocument}
          onSessionRefusal={handleSessionRefusal}
          {...(styles !== undefined ? { styles } : {})}
        />

        <NoteStoryEditor
          ref={noteEditorRef}
          document={document}
          readOnly={readOnly}
          onActiveChange={handleActiveNoteStoryChange}
          getCanonicalApi={getCanonicalApi}
          readCanonicalDocument={readCanonicalDocument}
          onSessionRefusal={handleSessionRefusal}
          onDocumentChange={handleNoteDocumentChange}
          onStoryChange={handleNoteStoryTransaction}
          {...(styles !== undefined ? { styles } : {})}
        />

        {/* Viewport for visible pages */}
        <div
          ref={pagesExtentRef}
          className="paged-editor__viewport-extent"
          style={viewportExtentStyle}
        >
          <div
            ref={pagesViewportRef}
            className="paged-editor__viewport"
            style={scaledViewportStyle}
          >
            {/* Pages container */}
            <div
              ref={pagesContainerRef}
              className={`${PAGES_CONTAINER_CLASS}${readOnly ? " paged-editor--readonly" : ""}${hfEditMode ? ` paged-editor--hf-editing paged-editor--editing-${hfEditMode}` : ""}`}
              style={pagesContainerStyles}
              onMouseDown={handleContainedPagesMouseDown}
              onMouseMove={handlePagesMouseMove}
              onClick={handleContainedPagesClick}
              onContextMenu={handlePagesContextMenu}
              aria-hidden="true" // Visual only, PM provides semantic content
            />

            {/* Anonymization highlights — paints on top of the
                rendered pages so PII spans the wasm pipeline would
                redact are visible inline. Keep the cycle position across
                repaints while the host supplies terms. */}
            {anonymizationTerms !== undefined && (
              <Suspense fallback={null}>
                <AnonymizationRectsOverlay
                  groups={anonymizationRectGroups}
                  onTermClick={onAnonymizationTermClick}
                  selectedCanonical={selectedAnonymizationCanonical}
                  selectionSeq={anonymizationSelectionSeq}
                />
              </Suspense>
            )}

            {/* Passage highlight — a persistent translucent wash over the
                passage a consumer opened the document at (citation chip,
                find-in-document, agent tool). Ephemeral view state pushed in
                via the ref. */}
            {passageHighlightRects.length > 0 && (
              <Suspense fallback={null}>
                <PassageHighlightOverlay rects={passageHighlightRects} />
              </Suspense>
            )}

            {/* The hidden editor owns the autocomplete state; paint it
              over the paged canvas at the anchor's container coordinates. */}
            {autocompleteCaret && autocompleteText.length > 0 && (
              <Suspense fallback={null}>
                <AutocompleteCaretOverlay
                  caret={autocompleteCaret}
                  text={autocompleteText}
                  isStreaming={autocompleteIsStreaming}
                />
              </Suspense>
            )}

            {/* AI suggestion review — dotted severity underlines for
              pending suggestions plus the focused suggestion's in-text
              diff. */}
            {aiSuggestionRectGroups.length > 0 && (
              <Suspense fallback={null}>
                <AISuggestionRectsOverlay groups={aiSuggestionRectGroups} />
              </Suspense>
            )}

            {/* Template-directive widgets — rich chips over {{...}}
              markers in the template editor. Renders nothing when
              the directives plugin isn't installed. */}
            {showTemplateDirectives && directiveRectGroups.length > 0 && (
              <Suspense fallback={null}>
                <TemplateDirectivesOverlay
                  gutter={directiveGutter}
                  groups={directiveRectGroups}
                  caretPos={directiveCaretPos}
                  ranges={directiveProjection.ranges}
                />
              </Suspense>
            )}

            {/* Template fill preview needs no overlay: the layout pipeline
              substitutes the typed values into the flow blocks, so the
              painter lays out and paints them (with the accent chip in
              highlighted mode) as part of the pages themselves. */}

            {/* Selection overlay. In HF edit mode the body caret/selection is
              suppressed so it does not linger beside the HF caret — the
              HfCaretOverlay below owns the caret while a header/footer is
              being edited. */}
            <SelectionOverlay
              selectionRects={
                hfEditMode || noteStoryActive
                  ? EMPTY_SELECTION_RECTS
                  : selectionRects
              }
              caretPosition={
                hfEditMode || noteStoryActive ? null : caretPosition
              }
              isFocused={isFocused}
              pageGap={pageGap}
              markCaretRect
              overlayRef={selectionOverlayRef}
            />
            {/* HF caret overlay — draws the caret + selection rects for the
              focused persistent hidden HF EditorView. Painted DOM is the
              source of truth: we walk findHfPmAnchor markers under
              .layout-page-header[data-rid] / .layout-page-footer[data-rid]
              and project the rects relative to the pages container. The
              `painter:painted` and `hfCaretSelection` change events both
              re-run the lookup. */}
            {hfCaretSelection &&
              (!readOnly || hfCaretSelection.from !== hfCaretSelection.to) && (
                <HfCaretOverlay
                  selection={hfCaretSelection}
                  getSurface={getHeaderFooterSurface}
                  zoom={zoom}
                />
              )}
            {pageExtent && remoteSelections.length > 0 && (
              <Suspense fallback={null}>
                <RemoteSelectionOverlays
                  getLayoutArtifacts={getLayoutArtifacts}
                  subscribeLayout={subscribeLayout}
                  getPagesContainer={getPagesContainer}
                  remoteSelections={remoteSelections}
                />
              </Suspense>
            )}

            {/* Image selection overlay */}
            {!readOnly && imageOverlayRequested && (
              <Suspense fallback={null}>
                <ImageSelectionOverlay
                  imageInfo={selectedImageInfo}
                  isFocused={isFocused}
                  onResize={handleImageResize}
                  onResizeStart={handleImageResizeStart}
                  onResizeEnd={handleImageResizeEnd}
                  onDragMove={handleImageDragMove}
                  onDragStart={handleImageDragStart}
                  onDragEnd={handleImageDragEnd}
                />
              </Suspense>
            )}

            {/* Table quick action insert button */}
            {tableInsertButton && (
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                }}
                onClick={handleTableInsertClick}
                onMouseEnter={clearTableInsertTimer}
                onMouseLeave={() => setTableInsertButton(null)}
                style={{
                  position: "absolute",
                  left: tableInsertButton.x,
                  top: tableInsertButton.y,
                  width: 20,
                  height: 20,
                  borderRadius: "4px",
                  border: "1px solid var(--doc-border, #dadce0)",
                  backgroundColor: "var(--doc-bg, #f8f9fa)",
                  color: "var(--doc-text-muted, #5f6368)",
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center",
                  cursor: "pointer",
                  // Keep this editor overlay below the app's popover/modal layer
                  // (z-50) so it can't bleed through an open popover over a table.
                  zIndex: 40,
                  padding: 0,
                  boxShadow: "none",
                }}
                title={
                  tableInsertButton.type === "row"
                    ? "Insert row below"
                    : "Insert column to the right"
                }
                aria-label={
                  tableInsertButton.type === "row"
                    ? "Insert row below"
                    : "Insert column to the right"
                }
              >
                <svg width="12" height="12" viewBox="0 0 12 12" fill="none">
                  <path
                    d="M6 1v10M1 6h10"
                    stroke="currentColor"
                    strokeWidth="1.5"
                    strokeLinecap="round"
                  />
                </svg>
              </button>
            )}
          </div>
        </div>

        {/* Sidebar overlay — inside scroll container, scrolls with document */}
        {sidebarOverlay}
      </div>
    );
  },
);
