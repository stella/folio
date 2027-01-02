import {
  forwardRef,
  lazy,
  Suspense,
  useCallback,
  useEffect,
  useEffectEvent,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import type {
  CSSProperties,
  ForwardRefExoticComponent,
  RefAttributes,
  RefObject,
} from "react";

import { panic, Result } from "better-result";
/**
 * DocxEditor Component
 *
 * Main component integrating all editor features:
 * - Toolbar for formatting
 * - ProseMirror-based editor for content editing
 * - Zoom control
 * - Error boundary
 * - Loading states
 */
// Paginated editor
import type { EditorView } from "prosemirror-view";
import { useTranslations } from "use-intl";

import {
  assertSupportedFolioDocumentOperationVersion,
  createFolioAIEditSnapshot,
  createPendingSuggestionSourceSnapshot,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperationResult,
  type FolioDocumentOperationStatus,
  type FolioDocumentOperationUndoResult,
  FolioPendingSuggestionRegistry,
  getCommentAnchorsFromDoc,
  getFolioDocumentOperationIssues,
  getTrackedChangesFromDoc,
} from "@stll/folio-core/ai-edits";
import {
  clampRangeToDocSize,
  resolveFolioAIBlockRange,
  resolveFolioAITextRange,
  resolvePassageRange,
} from "@stll/folio-core/ai-edits/blockRange";
import {
  type ActiveEditorStoryTarget,
  resolveActiveEditorStory,
} from "@stll/folio-core/controller/activeEditorStory";
import { NO_ANONYMIZATION_HIGHLIGHTS } from "@stll/folio-core/controller/anonymizationHighlights";
import { afterCanonicalCompositionSettles } from "@stll/folio-core/controller/canonicalInputTimer";
import {
  canonicalReviewHeldRevisionIds,
  resolveCanonicalReviewRange,
  type ReviewRange,
} from "@stll/folio-core/controller/canonicalReview";
import { CanonicalSessionRefusalError } from "@stll/folio-core/controller/canonicalSessionRefusalError";
import { createControlledComments } from "@stll/folio-core/controller/controlledComments";
import {
  callHost,
  createDocumentChangeNotifiers,
} from "@stll/folio-core/controller/documentChangeNotification";
import {
  FOLIO_DOCX_SERIALIZATION_MODE,
  type FolioGetDocxOptions,
  type FolioSaveOptions,
  type InternalFolioEditor,
  OP_STORIES,
  type OpStory,
  readInternalFolioEditor,
} from "@stll/folio-core/controller/folioEditor";
import type { PageField } from "@stll/folio-core/controller/headerFooterEditorManager";
import {
  delegateAutocomplete,
  NO_AUTOCOMPLETE,
} from "@stll/folio-core/controller/hiddenEditorApi";
import {
  captureBodyCommentSelection,
  captureMenuTarget,
  currentCommentRange,
  hostHandlesExternalLink,
} from "@stll/folio-core/controller/hostActions";
import { browserClock } from "@stll/folio-core/controller/layoutScheduler";
import type { NoteStoryKey } from "@stll/folio-core/controller/noteEditorManager";
import { readReviewState } from "@stll/folio-core/controller/readReviewState";
import {
  bindRefWithViewPolicy,
  DOCX_EDITOR_REF_NO_VIEW_KEYS,
} from "@stll/folio-core/controller/refViewPolicy";
import { commentThreads } from "@stll/folio-core/docx/commentThreads";
import { cloneDocumentWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import {
  type DocxEncryptionError,
  isDocxEncryptionError,
} from "@stll/folio-core/docx/encryption/errors";
import { getCachedNumberingMap } from "@stll/folio-core/docx/numberingParser";
import { isProtectedDocument } from "@stll/folio-core/docx/protectedDocument";
import {
  findHeaderFooterOnPage,
  headerFooterPageSelector,
} from "@stll/folio-core/layout-bridge/dom/findHfPmSpans";
import { findPageNumberAtEditorPosition } from "@stll/folio-core/layout-engine/pmPageIndex";
import type { Layout } from "@stll/folio-core/layout-engine/types";
import { requestDocumentPrint } from "@stll/folio-core/layout-painter/requestDocumentPrint";
import { visibleCustomContextMenuItems } from "@stll/folio-core/managers/customContextMenuItems";
import {
  DEFAULT_KEYBOARD_SHORTCUT_SCOPE,
  historyShortcutOwner,
} from "@stll/folio-core/managers/editorShortcuts";
import { scrollEditorTo } from "@stll/folio-core/paged-layout/editorScrollRoot";
import { getPageTextFromLayout } from "@stll/folio-core/paged-layout/pageText";
import type { ScrollToParaIdOptions } from "@stll/folio-core/paged-layout/paragraphFlash";
import { getPageSize } from "@stll/folio-core/paged-layout/sectionGeometry";
import { outlinePanelRequest } from "@stll/folio-core/panel-layout";
// ProseMirror editor
import {
  applyFormatMarks,
  applyStyle,
  captureFormatMarks,
  clearFormatting,
  clearTextColor,
  continueNumbering,
  createStyleResolver,
  extractSelectionState,
  getDocumentBuiltInStyles,
  getSelectedText,
  getTableContext,
  restartNumbering,
  setAlignment,
  setFontFamily,
  setFontSize,
  setHighlight,
  setLineSpacing,
  setLtr,
  setNumberingValue,
  setRtl,
  setTableProperties,
  setTextColor,
  TextSelection,
  toggleBidi,
  toggleBold,
  toggleBulletList,
  toggleItalic,
  toggleNumberedList,
  toggleStrike,
  toggleSubscript,
  toggleSuperscript,
  toggleUnderline,
} from "@stll/folio-core/prosemirror";
import type {
  CapturedTextFormatting,
  SelectionState,
  TableBorderCommandSpec,
  TableContextInfo,
} from "@stll/folio-core/prosemirror";
import { expectTableAttrs } from "@stll/folio-core/prosemirror/attrs";
import {
  removeContentControlEdit,
  setContentControlContentEdit,
  setContentControlValueEdit,
} from "@stll/folio-core/prosemirror/commands/contentControlEdits";
import {
  blockSdtAttrsToSdtProperties,
  findBlockSdtMatch,
  findBlockSdtMatches,
} from "@stll/folio-core/prosemirror/commands/contentControls";
import { applyIndentStep } from "@stll/folio-core/prosemirror/commands/indentStep";
import { replaceSelectionWithSymbol } from "@stll/folio-core/prosemirror/commands/insertSymbol";
import { insertPageBreak } from "@stll/folio-core/prosemirror/commands/pageBreak";
import {
  buildPlainTextSlice,
  CLIPBOARD_READ_ERROR_EVENT,
  pastePlainTextSlice,
} from "@stll/folio-core/prosemirror/commands/pastePlainText";
import { replaceRangeText } from "@stll/folio-core/prosemirror/commands/replaceRangeText";
import {
  applyRulerParagraphEdit,
  type RulerParagraphEdit,
} from "@stll/folio-core/prosemirror/commands/rulerParagraph";
import {
  commentTextSelection,
  resolveCommentCreationRange,
} from "@stll/folio-core/prosemirror/commentSelection";
import {
  type DocumentEditOutcome,
  refuseWithoutEditor,
} from "@stll/folio-core/prosemirror/documentEdit";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import { ExtensionManager } from "@stll/folio-core/prosemirror/extensions/ExtensionManager";
// Extension system
import { createStarterKit } from "@stll/folio-core/prosemirror/extensions/StarterKit";
import { projectMarkupView } from "@stll/folio-core/prosemirror/markupViewProjection";
import { createAICitationDecorationsPlugin } from "@stll/folio-core/prosemirror/plugins/aiCitationDecorations";
import { createAISuggestionDecorationsPlugin } from "@stll/folio-core/prosemirror/plugins/aiSuggestionDecorations";
import { createTemplateDirectivesPlugin } from "@stll/folio-core/prosemirror/plugins/templateDirectives";
import { createTemplatePreviewValuesPlugin } from "@stll/folio-core/prosemirror/plugins/templatePreviewValues";
import { templateSlashMenuPlugin } from "@stll/folio-core/prosemirror/plugins/templateSlashMenu";
import {
  findNextChange,
  findPreviousChange,
} from "@stll/folio-core/prosemirror/projectionReview";
import { findAIEditRevisionRange } from "@stll/folio-core/prosemirror/revisionRangeQueries";
import {
  findSuggestionRange,
  getSuggestions,
} from "@stll/folio-core/prosemirror/suggestionQueries";
import { getFolioParaIdFromBlockId } from "@stll/folio-core/types/block-id";
import {
  CANONICAL_CONDITION,
  canonicalRefusalNotice,
} from "@stll/folio-core/types/canonicalCapabilities";
import type { CanonicalCommentRequest } from "@stll/folio-core/types/canonicalComments";
import type { Comment } from "@stll/folio-core/types/content";
import type {
  Document,
  EndnoteProperties,
  FootnoteProperties,
  SectionProperties,
} from "@stll/folio-core/types/document";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";
import {
  readModel,
  type ReadonlyDocument,
} from "@stll/folio-core/types/documentModel";
import { resolveColor } from "@stll/folio-core/utils/colorResolver";
import { queryHtmlElement } from "@stll/folio-core/utils/domGuards";
import { onFontsLoaded } from "@stll/folio-core/utils/fontLoader";
import type { HeadingInfo } from "@stll/folio-core/utils/headingCollector";
import { collectHeadings } from "@stll/folio-core/utils/headingCollector";
import {
  DEFAULT_OUTLINE_DEPTH,
  filterHeadingsByDepth,
} from "@stll/folio-core/utils/outlineDepth";
import type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";
import { resolveOutlineHeadings } from "@stll/folio-core/utils/outlineHeadings";
import { paintedStartSelector } from "@stll/folio-core/utils/paintedPositions";
import { HORIZONTAL_RULER_HEIGHT_PX } from "@stll/folio-core/utils/rulerControl";
import type { TableAction } from "@stll/folio-core/utils/tableOperations";
import { readBlobText } from "@stll/folio-core/utils/textEncoding";
import {
  pointsToHalfPoints,
  twipsToPixels,
} from "@stll/folio-core/utils/units";

import { useEqualState } from "../hooks/keepEqual";
import { useDocumentHistory } from "../hooks/useHistory";
import { useTableSelection } from "../hooks/useTableSelection";
import { useWheelZoom } from "../hooks/useWheelZoom";
import { PagedEditor, VIEWPORT_PADDING_TOP } from "../paged-editor/PagedEditor";
import type {
  DocumentChange,
  PagedEditorRef,
} from "../paged-editor/PagedEditor";
import { FolioUIOverridesProvider } from "../ui/folio-ui-context";
import { preloadDefaultPrimitives } from "../ui/lazy-defaults";
import { containedHandler } from "../utils/contained-handler";
import { toolbarSelectionToRestore } from "./commentAnchors";
import {
  countOpenCommentThreads,
  EMPTY_ANCHOR_POSITIONS,
  findSelectionYPosition,
  getCommentAuthorKey,
  getFallbackCommentYPosition,
} from "./commentsHelpers";
import type { TrackedChangeEntry } from "./CommentsSidebar";
import { DeferredToolbar } from "./DeferredToolbar";
// Dialog hooks and utilities (static imports — lightweight, no UI)
import { readFindSelectionSeed } from "./dialogs/findReplaceSelectionSeed";
import type { FindMatch } from "./dialogs/findReplaceUtils";
import { createDefaultFindOptions } from "./dialogs/findReplaceUtils";
import type { ImagePropertiesData } from "./dialogs/ImagePropertiesDialog";
import { useFindReplace as useFindReplaceState } from "./dialogs/useFindReplace";
import type {
  DocxEditorProps,
  DocxEditorRef,
  EditorState,
} from "./DocxEditor.props";
import { DocxEditorDialogs } from "./DocxEditorDialogs";
import {
  DefaultLoadingIndicator,
  DefaultPlaceholder,
  ParseError,
} from "./DocxEditorHelpers";
import type { DocxEditorToolbarProps } from "./DocxEditorToolbar";
import { SquarePenIcon } from "./editorIcons";
import { ErrorBoundary, ErrorProvider } from "./ErrorBoundary";
import { useActiveHeading } from "./hooks/useActiveHeading";
import { useContextMenu } from "./hooks/useContextMenu";
import type {
  DocumentLoadState,
  DocumentSource,
} from "./hooks/useDocumentLoader";
import { useDocumentLoader } from "./hooks/useDocumentLoader";
import type { DisplayMode } from "./hooks/useEditorMode";
import { DISPLAY_MODES, useEditorMode } from "./hooks/useEditorMode";
import { useFindReplace } from "./hooks/useFindReplace";
import { useHeaderFooterEditor } from "./hooks/useHeaderFooterEditor";
import { useHyperlinkHandlers } from "./hooks/useHyperlinkHandlers";
import { useImageHandlers } from "./hooks/useImageHandlers";
import { useKeyboardShortcuts } from "./hooks/useKeyboardShortcuts";
import { usePanelLayout } from "./hooks/usePanelLayout";
import { useZoomAndPageInfo } from "./hooks/useZoomAndPageInfo";
import { InlineHeaderFooterEditor } from "./InlineHeaderFooterEditor";
import type { InlineHeaderFooterEditorRef } from "./InlineHeaderFooterEditor";
import { PanelScrim } from "./panelDrawer";
import {
  detectActiveTrackedChange,
  detectImageContext,
} from "./selectionDetection";
import { buildSelectionFormatting } from "./selectionFormattingBuilder";
import type { TextContextAction, TextContextMenuItem } from "./TextContextMenu";
import { toast } from "./toast";
import type { FormattingAction } from "./Toolbar";
import {
  areSelectionFormattingEqual,
  mapHexToHighlightName,
} from "./toolbarUtils";
import { Tooltip } from "./ui/Tooltip";
import { useFolioComments } from "./useFolioComments";
import { useFormattingShortcuts } from "./useFormattingShortcuts";

/** No headings to track while the outline is not shown. */
const NO_HEADINGS: readonly HeadingInfo[] = [];

/** A document built outside the paged editor's notification: the new model. */
type BuiltDocumentChange = {
  built: ReadonlyDocument;
  /** For a change still in progress: the host is told once it settles. */
  settles?: "later";
};

type PasswordDialogComponent =
  (typeof import("./dialogs/PasswordDialog"))["default"];
let loadedPasswordDialog: PasswordDialogComponent | null = null;
const HorizontalRuler = lazy(() =>
  import("./ui/HorizontalRuler").then(({ HorizontalRuler: Ruler }) => ({
    default: Ruler,
  })),
);
const VerticalRuler = lazy(() =>
  import("./ui/VerticalRuler").then(({ VerticalRuler: Ruler }) => ({
    default: Ruler,
  })),
);
const horizontalRulerPlaceholder = (
  <div aria-hidden="true" style={{ height: HORIZONTAL_RULER_HEIGHT_PX }} />
);

const CommentsSidebar = lazy(() =>
  import("./CommentsSidebar").then((m) => ({
    default: m.CommentsSidebar,
  })),
);

const HyperlinkPopup = lazy(() =>
  import("./ui/HyperlinkPopup").then((m) => ({
    default: m.HyperlinkPopup,
  })),
);

const DocumentOutline = lazy(() =>
  import("./DocumentOutline").then((m) => ({
    default: m.DocumentOutline,
  })),
);

const TextContextMenu = lazy(() =>
  import("./TextContextMenu").then((m) => ({
    default: m.TextContextMenu,
  })),
);

const ContentControlWidgetsOverlay = lazy(() =>
  import("./ContentControlWidgetsOverlay").then((m) => ({
    default: m.ContentControlWidgetsOverlay,
  })),
);

// Dialog tree (lazy-loaded internally) lives in ./DocxEditorDialogs.

// ============================================================================
// TYPES — `DocxEditorProps` / `DocxEditorRef` live in `./DocxEditor.props`,
// `EditorMode` / `DisplayMode` in `./hooks/useEditorMode`. The package barrel
// (`src/index.ts`) imports them from those canonical homes directly; no
// re-export shim here.
// ============================================================================

/** Translation key for each display mode's label (trigger and popup). */
const DISPLAY_MODE_LABEL_KEYS = {
  "all-markup": "markupView.allMarkup",
  "simple-markup": "markupView.simple",
  "no-markup": "markupView.noMarkup",
  original: "markupView.original",
} as const satisfies Record<DisplayMode, string>;

function isDisplayMode(value: unknown): value is DisplayMode {
  return (
    typeof value === "string" && DISPLAY_MODES.some((mode) => mode === value)
  );
}

// ============================================================================
// MAIN COMPONENT
// ============================================================================

// Comment helpers live in ./commentsHelpers; comment ids are per document (useFolioComments).

/** What a paste from the context menu reads from the clipboard. */
type MenuClipboard =
  { type: "rich"; html: string; text: string } | { type: "text"; text: string };

/**
 * Read the clipboard for a paste from the context menu: its rich content, or
 * only its text where the browser reads no more. Rejects when neither reads.
 */
const readMenuClipboard = async (): Promise<MenuClipboard> => {
  let items: ClipboardItems;
  try {
    items = await navigator.clipboard.read();
  } catch {
    return { type: "text", text: await navigator.clipboard.readText() };
  }
  let html = "";
  let text = "";
  for (const item of items) {
    if (item.types.includes("text/html")) {
      // oxlint-disable-next-line no-await-in-loop -- sequential reads from a shared clipboard item; html accumulates into one outer variable
      html = await readBlobText(await item.getType("text/html"));
    }
    if (item.types.includes("text/plain")) {
      // oxlint-disable-next-line no-await-in-loop -- sequential reads from a shared clipboard item; text accumulates into one outer variable
      text = await readBlobText(await item.getType("text/plain"));
    }
  }
  return { type: "rich", html, text };
};

function buildImagePropertiesData(
  ctx: EditorState["pmImageContext"],
): ImagePropertiesData | undefined {
  if (!ctx) {
    return undefined;
  }
  const data: ImagePropertiesData = {};
  if (ctx.alt != null) {
    data.alt = ctx.alt;
  }
  if (ctx.borderWidth != null) {
    data.borderWidth = ctx.borderWidth;
  }
  if (ctx.borderColor != null) {
    data.borderColor = ctx.borderColor;
  }
  if (ctx.borderStyle != null) {
    data.borderStyle = ctx.borderStyle;
  }
  return data;
}

/**
 * Shared empty formatting object for selections that carry no formatting
 * (e.g. no active selection). Reusing one reference lets the selection
 * `setState` bail out instead of allocating a fresh `{}` each time.
 */
const EMPTY_SELECTION_FORMATTING: EditorState["selectionFormatting"] = {};

/**
 * Structural equality for the ProseMirror table context. `getTableContext`
 * returns a fresh object on every selection change; comparing by value lets
 * the selection `setState` preserve the previous reference and skip a render.
 */
function areTableContextsEqual(
  a: EditorState["pmTableContext"],
  b: EditorState["pmTableContext"],
): boolean {
  if (a === b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return (
    a.isInTable === b.isInTable &&
    // Only the table's attributes are read (the properties dialog): typing in
    // a cell makes a new table node with the same attributes.
    a.table?.attrs === b.table?.attrs &&
    a.tablePos === b.tablePos &&
    a.rowIndex === b.rowIndex &&
    a.columnIndex === b.columnIndex &&
    a.rowCount === b.rowCount &&
    a.columnCount === b.columnCount &&
    a.hasMultiCellSelection === b.hasMultiCellSelection &&
    a.canSplitCell === b.canSplitCell &&
    a.cellBorderColor === b.cellBorderColor &&
    a.cellBackgroundColor === b.cellBackgroundColor
  );
}

/** Structural equality for the image context surfaced to the toolbar. */
function areImageContextsEqual(
  a: EditorState["pmImageContext"],
  b: EditorState["pmImageContext"],
): boolean {
  if (a === b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return (
    a.pos === b.pos &&
    a.wrapType === b.wrapType &&
    a.displayMode === b.displayMode &&
    a.cssFloat === b.cssFloat &&
    a.transform === b.transform &&
    a.alt === b.alt &&
    a.borderWidth === b.borderWidth &&
    a.borderColor === b.borderColor &&
    a.borderStyle === b.borderStyle
  );
}

/** Structural equality for the active tracked-change context. */
function areActiveTrackedChangesEqual(
  a: EditorState["activeTrackedChange"],
  b: EditorState["activeTrackedChange"],
): boolean {
  if (a === b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return (
    a.type === b.type &&
    a.author === b.author &&
    a.date === b.date &&
    a.heldByLock.accept === b.heldByLock.accept &&
    a.heldByLock.reject === b.heldByLock.reject
  );
}

// Mutable handles belong to their attachment/event owner. Render receives only
// the stable binding, never a callback that reads a React ref during construction.
const assignRef = <Value,>(ref: RefObject<Value>, value: Value) => {
  ref.current = value;
};

const createCallbackSlot = <Args extends unknown[], Value>(
  initial: ((...args: Args) => Value) | undefined,
) => {
  let callback = initial;
  return {
    commit: (next: typeof initial) => {
      callback = next;
    },
    invoke: (...args: Args) => callback?.(...args),
  };
};

const createRequiredCallbackSlot = <Args extends unknown[], Value>(
  initial: (...args: Args) => Value,
) => {
  let callback = initial;
  return {
    commit: (next: typeof initial) => {
      callback = next;
    },
    invoke: (...args: Args) => callback(...args),
  };
};

const createPagedEditorBinding = () => {
  let editor: PagedEditorRef | null = null;
  return {
    attach: (next: PagedEditorRef | null) => {
      editor = next;
    },
    getCanonicalApi: () => editor?.getEditor() ?? null,
    getHfView: (rId: string) => editor?.getHfView(rId) ?? null,
  };
};

type InitialScrollState =
  | { status: "waiting" }
  | { status: "scheduled"; cancel: () => void }
  | { status: "applied" };

/* eslint-disable prefer-arrow-callback -- preserve the component name in React DevTools without reindenting this large component. */
const DocxEditorComponent = forwardRef<DocxEditorRef, DocxEditorProps>(
  function DocxEditor(
    {
      accessibleName,
      documentBuffer,
      password,
      requestPassword,
      document: initialDocument,
      onSave,
      author = "User",
      onChange,
      onUnreportedChange,
      onFindResultChange,
      onSelectionChange,
      onSelectionTextChange,
      onError,
      onFontsLoaded: onFontsLoadedCallback,
      fontFamilies,
      fonts,
      theme,
      showToolbar = true,
      showZoomControl = true,
      showReviewControls = true,
      showHeaderFooterEditing = true,
      pageRenderer,
      onOpeningPreview,
      showMarginGuides = false,
      marginGuideColor,
      showRuler: showRulerProp = false,
      onShowRulerChange,
      rulerUnit = "inch",
      initialZoom = 1,
      enableWheelZoom = true,
      keyboardShortcuts = DEFAULT_KEYBOARD_SHORTCUT_SCOPE,
      hostShortcuts: hostShortcutsProp,
      readOnly: hostReadOnly = false,
      reviewDisplayMode,
      showCommentHighlights = true,
      autoOpenReviewSidebar = true,
      components,
      toolbarExtra,
      className = "",
      style,
      placeholder,
      loadingIndicator,
      preserveDocumentWhileLoading = false,
      initialScrollTop,
      onScrollTopChange,
      onPagesChange,
      showOutline: showOutlineProp = true,
      outlinePresentation,
      outlineDepth: outlineDepthProp,
      onOutlineDepthChange,
      onPrint,
      onInsertImage,
      onInsertTable,
      showTableInsert = true,
      onInsertPageBreak,
      onInsertTOC,
      onCopy,
      onCut,
      onPaste,
      mode: modeProp,
      onModeChange,
      onReadonlyEditAttempt,
      onCompatibilityChange,
      onEditorViewReady,
      onCanonicalHistory,
      onCanonicalHistoryDrop,
      onCanonicalPasteWarnings,
      anonymizationTerms,
      onAnonymizationMatchesChange,
      onAnonymizationTermClick,
      derivedFields,
      onAutocompleteChange,
      selectedAnonymizationCanonical = null,
      anonymizationSelectionSeq,
      showTemplateDirectives = false,
      onSlashMenuChange,
      onSlashMenuKeyAction,
      onExternalLink,
      onContextMenuRequest,
      customContextMenuItems,
      onCustomContextAction,
      comments: commentsProp,
      onCommentsPanelOpenChange,
      onCommentsChange,
      onCommentSubmitted,
      collaboration,
      plugins,
      featureFlags,
      onSelectiveSaveTripwire,
    }: DocxEditorProps,
    ref,
  ) {
    // History hook for undo/redo - start with null document
    const history = useDocumentHistory<ReadonlyDocument | null>(
      initialDocument || null,
      {
        maxEntries: 100,
        groupingInterval: 500,
        enableKeyboardShortcuts: false,
      },
    );

    const protectedView =
      history.state !== null && isProtectedDocument(history.state);
    const readOnlyProp = hostReadOnly || protectedView;
    const canonicalRoom = protectedView ? undefined : collaboration;
    const pagedEditorRef = useRef<PagedEditorRef>(null);
    const [pagedEditorBinding] = useState(createPagedEditorBinding);
    const scrollContainerRef = useRef<HTMLDivElement>(null);
    const initialScrollRef = useRef<InitialScrollState>({ status: "waiting" });
    const t = useTranslations("folio");
    const [outlineDepthState, setOutlineDepthState] = useState<OutlineDepth>(
      DEFAULT_OUTLINE_DEPTH,
    );
    const outlineDepth = outlineDepthProp ?? outlineDepthState;
    const handleOutlineDepthChange = useCallback(
      (depth: OutlineDepth) => {
        if (outlineDepthProp === undefined) setOutlineDepthState(depth);
        onOutlineDepthChange?.(depth);
      },
      [onOutlineDepthChange, outlineDepthProp],
    );

    // Surface a failed clipboard read behind the "paste without formatting"
    // keystroke: the core command owns no UI and emits a bubbling event instead.
    useEffect(() => {
      const onClipboardReadError = (): void => {
        toast(t("clipboardReadFailed"));
      };
      document.addEventListener(
        CLIPBOARD_READ_ERROR_EVENT,
        onClipboardReadError,
      );
      return () => {
        document.removeEventListener(
          CLIPBOARD_READ_ERROR_EVENT,
          onClipboardReadError,
        );
      };
    }, [t]);

    // State
    const [state, setState] = useState<EditorState>({
      documentLoad: documentBuffer
        ? { status: "loading" }
        : { status: "ready" },
      selectionFormatting: {},
      paragraphIndentLeft: 0,
      paragraphIndentRight: 0,
      paragraphFirstLineIndent: 0,
      paragraphHangingIndent: false,
      paragraphTabs: null,
      pmTableContext: null,
      pmImageContext: null,
      activeTrackedChange: null,
    });

    // Table properties dialog state
    const [tablePropsOpen, setTablePropsOpen] = useState(false);
    // Footnote properties dialog state
    const [footnotePropsOpen, setFootnotePropsOpen] = useState(false);
    // Insert-symbol dialog state
    const [showInsertSymbol, setShowInsertSymbol] = useState(false);
    // Set-numbering-value dialog state
    const [numberingValueDialogOpen, setNumberingValueDialogOpen] =
      useState(false);
    const [localRuler, setRulerVisible] = useState(showRulerProp);
    const rulerVisible = onShowRulerChange ? showRulerProp : localRuler;
    const toggleRuler = useCallback(() => {
      if (onShowRulerChange) onShowRulerChange(!showRulerProp);
      else setRulerVisible((current) => !current);
    }, [onShowRulerChange, showRulerProp]);
    // Document outline sidebar state
    const [showOutline, setShowOutline] = useState(showOutlineProp);
    const [outlineHeadings, setHeadingInfos] = useEqualState<HeadingInfo[]>([]);

    const [, setTrackedChangeEntries] = useEqualState<TrackedChangeEntry[]>([]);
    const [hasTrackedChanges, setHasTrackedChanges] = useState(false);
    // Mirrors the tracked-change entries so the sidebar accept/reject handlers
    // can resolve a specific `revisionId` from a (from, to) range without
    // subscribing to the state value (avoids extra re-renders / dep churn).
    const trackedChangesRef = useRef<TrackedChangeEntry[]>([]);
    const setTrackedChanges = useCallback(
      (entries: TrackedChangeEntry[]) => {
        trackedChangesRef.current = entries;
        setTrackedChangeEntries(entries);
      },
      [setTrackedChangeEntries],
    );
    const [anchorPositions, setAnchorPositions] = useEqualState<
      Map<string, number>
    >(EMPTY_ANCHOR_POSITIONS);

    const {
      editingMode,
      readOnly,
      readOnlyReason,
      trackChangesOn,
      toggleTrackChanges,
      displayMode,
      setDisplayMode,
    } = useEditorMode({
      modeProp,
      onModeChange,
      readOnlyProp,
      ...(reviewDisplayMode === undefined ? {} : { reviewDisplayMode }),
    });

    const [internalEditor, setInternalEditor] =
      useState<InternalFolioEditor | null>(null);
    const internalEditorRef = useRef<InternalFolioEditor | null>(null);

    const syncCanonicalMode = useCallback(() => {
      internalEditorRef.current?.setCanonicalMode(
        editingMode === "suggesting"
          ? { type: "suggesting", author }
          : { type: "editing" },
      );
    }, [editingMode, author]);
    useEffect(() => {
      syncCanonicalMode();
    }, [syncCanonicalMode]);

    // Debounce timer for extractTrackedChanges (avoid full doc walk on every keystroke)
    const extractTrackedChangesTimerRef = useRef<ReturnType<
      typeof setTimeout
    > | null>(null);

    // Extract tracked changes from ProseMirror state (mounted view or prepared
    // session state during the pre-mount gap).
    const extractTrackedChanges = useCallback(() => {
      const editorState = internalEditorRef.current?.readCurrentState() ?? null;
      if (!editorState) {
        return;
      }
      const { doc, schema } = editorState;
      const insertionType = schema.marks["insertion"];
      const deletionType = schema.marks["deletion"];
      if (!insertionType && !deletionType) {
        return;
      }

      const raw: TrackedChangeEntry[] = [];
      // What the "next change" tool can reach: inserted and deleted content,
      // pictures included.
      let isAnyReachable = false;
      doc.descendants((node, pos) => {
        if (!node.isInline) {
          return;
        }
        for (const mark of node.marks) {
          if (mark.type === insertionType || mark.type === deletionType) {
            isAnyReachable = true;
            if (!node.isText) continue;
            const entry: TrackedChangeEntry = {
              type: mark.type === insertionType ? "insertion" : "deletion",
              text: node.text || "",
              author: (mark.attrs["author"] as string) || "",
              from: pos,
              to: pos + node.nodeSize,
              revisionId: mark.attrs["revisionId"] as number,
            };
            if (mark.attrs["date"]) {
              entry.date = mark.attrs["date"] as string;
            }
            raw.push(entry);
          }
        }
      });

      // Merge adjacent entries with the same revisionId and type into one
      const merged: TrackedChangeEntry[] = [];
      for (const entry of raw) {
        const last = merged.at(-1);
        if (
          last &&
          last.revisionId === entry.revisionId &&
          last.type === entry.type &&
          last.to === entry.from
        ) {
          last.text += entry.text;
          last.to = entry.to;
        } else {
          merged.push({ ...entry });
        }
      }
      setTrackedChanges(merged);
      setHasTrackedChanges(isAnyReachable);
    }, [setTrackedChanges]);

    // Clean up debounce timers on unmount
    useEffect(
      () => () => {
        if (extractTrackedChangesTimerRef.current) {
          clearTimeout(extractTrackedChangesTimerRef.current);
        }
      },
      [],
    );

    const [previousShowOutlineProp, setPreviousShowOutlineProp] =
      useState(showOutlineProp);
    if (previousShowOutlineProp !== showOutlineProp) {
      setPreviousShowOutlineProp(showOutlineProp);
      setShowOutline(showOutlineProp);
    }

    // Read once: the extension manager below binds the undo keys when it is built.
    const [hostShortcuts] = useState(() => hostShortcutsProp ?? []);
    const historyShortcuts = historyShortcutOwner(hostShortcuts);

    // Before the editor holds a session, a section change has nowhere to go.
    const refuseSectionChangeBeforeReady = useCallback(() => {
      const error = new CanonicalSessionRefusalError({
        ground: { condition: CANONICAL_CONDITION.notReady },
        message: "The editor is not ready for section changes.",
      });
      toast(canonicalRefusalNotice(error.ground, t, error.edit));
      onError?.(error);
    }, [onError, t]);

    // Extension manager — built once, provides schema + plugins + commands
    const extensionManager = useMemo(() => {
      const mgr = new ExtensionManager(createStarterKit({ historyShortcuts }));
      mgr.buildSchema();
      mgr.initializeRuntime();
      return mgr;
    }, [historyShortcuts]);

    // AI suggestion decorations — non-mutating overlay for the review
    // queue. Always present; the plugin renders nothing until
    // suggestions are pushed in.
    const aiSuggestionPlugin = useMemo(
      () => createAISuggestionDecorationsPlugin(),
      [],
    );
    // AI citation decorations — pointers from chat answers / extraction
    // justifications back to source ranges. Distinct visual from
    // suggestions; renders nothing until citations are pushed in.
    const aiCitationPlugin = useMemo(
      () => createAICitationDecorationsPlugin(),
      [],
    );
    // Template-directive widgets. Installed only for the template
    // editor (`showTemplateDirectives`); scans the doc for {{...}}
    // markers and exposes their ranges for the paged overlay.
    const templateDirectivesPlugin = useMemo(
      () => createTemplateDirectivesPlugin(),
      [],
    );
    // Slash-command trigger for the template editor. Owns only the
    // `/`-trigger state and the open-menu keyboard contract; the host
    // (template-studio) renders the menu and performs the insertion.
    const [slashChangeCallback] = useState(() =>
      createCallbackSlot(onSlashMenuChange),
    );
    const [slashKeyCallback] = useState(() =>
      createCallbackSlot(onSlashMenuKeyAction),
    );
    useLayoutEffect(() => {
      slashChangeCallback.commit(onSlashMenuChange);
      slashKeyCallback.commit(onSlashMenuKeyAction);
    });
    const [templateSlashMenu] = useState(() =>
      templateSlashMenuPlugin({
        onChange: slashChangeCallback.invoke,
        onKeyAction: (action) => slashKeyCallback.invoke(action) ?? false,
      }),
    );
    // Inert until a host pushes preview values (template fill preview).
    const templatePreviewPlugin = useMemo(
      () => createTemplatePreviewValuesPlugin(),
      [],
    );
    const [hostPlugins] = useState(() => plugins ?? []);
    const editorPlugins = useMemo(
      () => [
        ...hostPlugins,
        aiSuggestionPlugin,
        aiCitationPlugin,
        ...(showTemplateDirectives
          ? [templateDirectivesPlugin, templateSlashMenu]
          : []),
        templatePreviewPlugin,
      ],
      [
        hostPlugins,
        aiSuggestionPlugin,
        aiCitationPlugin,
        showTemplateDirectives,
        templateDirectivesPlugin,
        templateSlashMenu,
        templatePreviewPlugin,
      ],
    );

    // Surface the live PM view to the host for AI overlay wiring.
    // PagedEditor reports the exact create/destroy lifecycle; the
    // history-state pass catches document replacements that swap the
    // view under the same host component.

    const lastReportedViewRef = useRef<EditorView | null>(null);
    const reportEditorViewReady = useCallback(
      (view: EditorView | null) => {
        if (!onEditorViewReady) {
          return;
        }
        if (lastReportedViewRef.current === view) {
          return;
        }
        lastReportedViewRef.current = view;
        if (view && initialScrollTop !== undefined) {
          const initialScroll = initialScrollRef.current;
          switch (initialScroll.status) {
            case "scheduled":
              initialScroll.cancel();
              scrollEditorTo(scrollContainerRef.current, {
                top: initialScrollTop,
                behavior: "instant",
              });
              assignRef(initialScrollRef, { status: "applied" });
              break;
            case "waiting":
              scrollEditorTo(scrollContainerRef.current, {
                top: initialScrollTop,
                behavior: "instant",
              });
              assignRef(initialScrollRef, { status: "applied" });
              break;
            case "applied":
              break;
            default: {
              const exhaustive: never = initialScroll;
              return exhaustive;
            }
          }
        }
        onEditorViewReady(view);
      },
      [onEditorViewReady, initialScrollTop],
    );
    // The body view is created lazily (first click or `ensureEditorView`), after
    // the document loads; readers of its state, such as the outline's heading
    // collection, re-run when it appears.
    const [bodyViewEpoch, setBodyViewEpoch] = useState(0);
    const [bodyEditorView, setBodyEditorView] = useState<EditorView | null>(
      null,
    );
    const bodyEditorViewRef = useRef<EditorView | null>(null);
    useLayoutEffect(() => {
      if (!onEditorViewReady) {
        return;
      }
      // A replaced document's view goes within the commit that brings the new
      // document; the state still names it until the next render.
      const view =
        history.state && bodyEditorView?.isDestroyed === false
          ? bodyEditorView
          : null;
      reportEditorViewReady(view);
    }, [
      onEditorViewReady,
      reportEditorViewReady,
      history.state,
      bodyEditorView,
    ]);
    useEffect(() => {
      if (!onEditorViewReady) {
        return;
      }
      return () => {
        reportEditorViewReady(null);
      };
    }, [onEditorViewReady, reportEditorViewReady]);
    const handleBodyViewReady = useCallback(
      (view: EditorView | null) => {
        if (view) {
          syncCanonicalMode();
          // A canonical session holds its own copy of the loaded document:
          // hold that copy as the model from the start, so the document state
          // (and the styles layout reads from it) is the session's from the
          // first pass rather than from the first settled edit.
          const model = pagedEditorRef.current?.readDocumentModel();
          if (model && model !== history.state) {
            history.reset(model);
          }
        }
        bodyEditorViewRef.current = view;
        reportEditorViewReady(view);
        setBodyEditorView(view);
        setBodyViewEpoch((epoch) => epoch + 1);
      },
      [history, reportEditorViewReady, syncCanonicalMode],
    );

    // Outline headings follow completed layouts: each pass collects the
    // headings of the document just laid out and places them on its pages, so
    // an edit never lists a heading without its page number, and an edit that
    // moves no heading leaves the list (and every entry) as it was.
    useEffect(() => {
      const internal = internalEditor;
      if (!showOutline || !internal) {
        return undefined;
      }
      let collectedDoc: EditorView["state"]["doc"] | null = null;
      let collected: HeadingInfo[] = [];
      const refresh = (layout: Layout | null) => {
        const editorState = internal.readCurrentState();
        if (!editorState) {
          return;
        }
        if (editorState.doc !== collectedDoc) {
          collectedDoc = editorState.doc;
          collected = collectHeadings(
            editorState.doc,
            getDocumentBuiltInStyles(editorState),
          );
        }
        setHeadingInfos((previous) =>
          resolveOutlineHeadings({ collected, layout, previous }),
        );
      };
      refresh(internal.getLayout());
      return internal.on("layoutComplete", refresh);
    }, [showOutline, internalEditor, setHeadingInfos]);

    // Refs

    const attachPagedEditor = useCallback(
      (editor: PagedEditorRef | null) => {
        assignRef(pagedEditorRef, editor);
        pagedEditorBinding.attach(editor);
        // The handle is rebuilt as layout/selection change; publish only its
        // stable non-ensuring internal accessor.
        const internal = readInternalFolioEditor(editor?.getEditor());
        if (internal) {
          internalEditorRef.current = internal;
          setInternalEditor(internal);
          return;
        }
        // Handle replacement detaches and reattaches in one commit. Clear only a
        // real detach so selection updates never publish a transient null controller.
        queueMicrotask(() => {
          if (pagedEditorRef.current === null) {
            internalEditorRef.current = null;
            setInternalEditor(null);
          }
        });
      },
      [pagedEditorBinding],
    );
    const hfEditorRef = useRef<InlineHeaderFooterEditorRef>(null);
    const containerRef = useRef<HTMLDivElement>(null);
    // Roots that scope page-level shortcuts to this editor. Everything the editor
    // renders, dialogs included, lives under the container element.
    const shortcutRoots = useMemo(() => [containerRef], []);
    // Save the last known selection for restoring after toolbar interactions
    const lastSelectionRef = useRef<TextSelection | null>(null);
    const [contextComment, setContextComment] =
      useEqualState<TextSelection | null>(null);
    const imageInputRef = useRef<HTMLInputElement>(null);
    const editorContentRef = useRef<HTMLDivElement>(null);
    const toolbarFrameRef = useRef<HTMLDivElement>(null);
    const [editorContentElement, setEditorContentElement] =
      useState<HTMLDivElement | null>(null);
    const attachEditorContent = useCallback(
      (element: HTMLDivElement | null) => {
        assignRef(editorContentRef, element);
        setEditorContentElement(element);
      },
      [],
    );

    const [scrollContainer, setScrollContainer] =
      useState<HTMLDivElement | null>(null);
    const attachScrollContainer = useCallback(
      (element: HTMLDivElement | null) => {
        assignRef(scrollContainerRef, element);
        setScrollContainer(element);
      },
      [],
    );
    const [widestLaidOutPageWidth, setWidestLaidOutPageWidth] = useState<
      number | null
    >(null);
    const hasDocument = history.state !== null;
    useEffect(() => {
      const internal = internalEditorRef.current;
      if (
        !internal ||
        !hasDocument ||
        (state.documentLoad.status !== "ready" && !preserveDocumentWhileLoading)
      ) {
        setWidestLaidOutPageWidth(null);
        return undefined;
      }
      const updatePageWidth = () => {
        const pages = internal.getLayout()?.pages;
        if (!pages) {
          setWidestLaidOutPageWidth(null);
          return;
        }
        let width = 0;
        for (const page of pages) {
          width = Math.max(width, page.size.w);
        }
        setWidestLaidOutPageWidth(width);
      };
      updatePageWidth();
      // Painter notifications precede publication of the new layout. Read only
      // after the controller commits it, including later document replacements.
      return internal.on("layoutComplete", updatePageWidth);
    }, [state.documentLoad.status, hasDocument, preserveDocumentWhileLoading]);

    // Format painter: "armed" paints the next selection once then disarms;
    // "sticky" keeps painting until Esc or the button is toggled off. The ref
    // mirrors the mode for the imperative mouseup/keydown listeners (which fire
    // outside React render); the captured marks live in a ref so they survive
    // between the copy and the paint.
    const [formatPainterMode, setFormatPainterModeState] = useState<
      "off" | "armed" | "sticky"
    >("off");
    const formatPainterModeRef = useRef<"off" | "armed" | "sticky">("off");
    const capturedFormatMarksRef = useRef<CapturedTextFormatting | null>(null);
    const setFormatPainterMode = useCallback(
      (next: "off" | "armed" | "sticky") => {
        formatPainterModeRef.current = next;
        setFormatPainterModeState(next);
      },
      [],
    );

    const {
      contextMenu,
      openMenu: openBuiltInMenu,
      closeMenu: closeContextMenu,
    } = useContextMenu();
    const menuTarget = useRef<ReturnType<typeof captureMenuTarget> | null>(
      null,
    );
    // Keep history.state accessible in stable callbacks without stale closures
    const resetFindResultRef = useRef<(() => void) | null>(null);
    const historyStateRef = useRef(history.state);
    useLayoutEffect(() => {
      historyStateRef.current = history.state;
    });
    // Track current border color/width for border presets
    const borderSpecRef = useRef<TableBorderCommandSpec>({
      style: "single",
      size: 4,
      color: { rgb: "000000" },
    });
    const canonicalCommentApi = history.state ? internalEditor : null;
    const canonicalCommentsVersion =
      canonicalCommentApi?.getCanonicalCommittedVersion() ?? null;
    const canonicalComments = useMemo(
      () =>
        canonicalCommentsVersion === null
          ? null
          : (canonicalCommentApi?.getCanonicalComments() ?? null),
      [canonicalCommentApi, canonicalCommentsVersion],
    );
    const canonicalCommentsSerialized = useMemo(
      () =>
        canonicalComments === null ? null : JSON.stringify(canonicalComments),
      [canonicalComments],
    );
    const canonicalCommentsSnapshotRef = useRef<string | null>(
      canonicalCommentsSerialized,
    );
    const [controlledCommentsState] = useState(createControlledComments);

    const {
      comments: legacyComments,
      commentsRef,
      getCommentsDirty,
      setCommentsDirty,
      resetLoadedComments,
      resetComments,
      showCommentsSidebar,
      setShowCommentsSidebar,
      setVisibleCommentAuthors,
      activeCommentId,
      setActiveCommentId,
      isAddingComment,
      setIsAddingComment,
      commentSelectionRange,
      setCommentSelectionRange,
      addCommentYPosition,
      setAddCommentYPosition,
      floatingCommentBtn,
      setFloatingCommentBtn,
      commentAuthors,
      visibleCommentAuthorSet,
      visibleComments,
      syncCommentHighlightStyles,
    } = useFolioComments({
      doc: canonicalComments === null ? history.state : null,
      autoOpenReviewSidebar,
      anchorPositions,
      editorContentRef,
      commentsProp,
      onCommentsChange,
      committedComments: canonicalComments,
      bodyView: bodyEditorView,
    });
    const comments = canonicalComments ?? legacyComments;
    const pendingSuggestionRegistryRef = useRef(
      new FolioPendingSuggestionRegistry(),
    );
    // Cache style resolver to avoid recreating on every selection change
    const styleResolverCacheRef = useRef<{
      styles: unknown;
      resolver: ReturnType<typeof createStyleResolver>;
    } | null>(null);
    const getCachedStyleResolver = useCallback(
      (styles: Parameters<typeof createStyleResolver>[0]) => {
        const cached = styleResolverCacheRef.current;
        if (cached && cached.styles === styles) {
          return cached.resolver;
        }
        const resolver = createStyleResolver(styles);
        styleResolverCacheRef.current = { styles, resolver };
        return resolver;
      },
      [],
    );

    const {
      zoom,
      isInitialFitPending,
      zoomRef,
      setZoomWithViewportAnchor,
      scrollPageInfo,
      handlePagesLayout,
    } = useZoomAndPageInfo({
      onPagesChange,
      scrollContainerRef,
      scrollContainer,
      pagedEditorRef,
      editorController: internalEditor,
      initialZoom,
    });

    // Ctrl/Cmd+wheel and trackpad-pinch zoom. Controlled by DocxEditor's
    // viewport-anchored zoom (a single source of truth): the hook reads the live
    // value and emits the next one through setZoomWithViewportAnchor, so it never
    // diverges from the toolbar control or the imperative setZoom. The zoom keys
    // stay unbound here whatever `keyboardShortcuts` says, so Cmd/Ctrl+0/+/- keeps
    // reaching the browser instead of clashing with the editor's own Ctrl chords.
    useWheelZoom({
      containerRef: scrollContainerRef,
      enabled: enableWheelZoom,
      getCurrentZoom: () => zoomRef.current,
      onZoomChange: setZoomWithViewportAnchor,
      keyboardShortcuts: "none",
    });
    const [bodyHistoryAvailability, setBodyHistoryAvailability] =
      useEqualState<{
        canRedo: boolean;
        canUndo: boolean;
      }>({
        canRedo: false,
        canUndo: false,
      });
    const [activeNoteStory, setActiveNoteStory] = useState<NoteStoryKey | null>(
      null,
    );
    const canEditHeaderFooter = showHeaderFooterEditing;
    const getCanonicalApi = pagedEditorBinding.getCanonicalApi;

    const pushDocument = useCallback(
      (document: ReadonlyDocument) => {
        history.push(document);
        return document;
      },
      [history],
    );

    const refreshBodyHistoryAvailability = useCallback(() => {
      const canUndo = internalEditorRef.current?.canUndo() ?? false;
      const canRedo = internalEditorRef.current?.canRedo() ?? false;
      setBodyHistoryAvailability((prev) =>
        prev.canUndo === canUndo && prev.canRedo === canRedo
          ? prev
          : { canUndo, canRedo },
      );
    }, [setBodyHistoryAvailability]);

    // Header/footer editing state + content resolution + mutation callbacks
    const {
      hfEditPosition,
      setHfEditPosition,
      hfEditIsFirstPage,
      hfEditPageNumber,
      headerContent,
      footerContent,
      firstPageHeaderContent,
      firstPageFooterContent,
      activeHeaderRId,
      activeFooterRId,
      activeFirstHeaderRId,
      activeFirstFooterRId,
      hasTitlePg,
      effectiveSectionProperties,
      handleHeaderFooterDoubleClick,
      handleBodyClick,
      handleRemoveHeaderFooter,
    } = useHeaderFooterEditor({ history, getCanonicalApi });
    useLayoutEffect(() => {
      if (readOnly && hfEditPosition) handleBodyClick();
    }, [readOnly, hfEditPosition, handleBodyClick]);
    let activeHfRId = hfEditIsFirstPage
      ? activeFirstFooterRId
      : activeFooterRId;
    if (hfEditPosition === "header") {
      activeHfRId = hfEditIsFirstPage ? activeFirstHeaderRId : activeHeaderRId;
    }

    const visibleOutlineHeadings = useMemo(
      () => filterHeadingsByDepth(outlineHeadings, outlineDepth),
      [outlineDepth, outlineHeadings],
    );

    // Side panels: the page is centred between the outline track and the
    // comments; the width the row has decides how each is shown.
    const {
      rowRef: attachPanelsRow,
      layout: panelLayout,
      overlay: panelOverlay,
      setOverlay: setPanelOverlay,
      layoutWithCommentsOpen,
    } = usePanelLayout({
      pageWidth:
        (widestLaidOutPageWidth ?? getPageSize(effectiveSectionProperties).w) *
        zoom,
      outline: outlinePanelRequest(
        showOutline,
        outlineHeadings.length,
        outlinePresentation,
      ),
      comments: showCommentsSidebar ? "open" : "closed",
      scrollContainer,
    });
    const outlinePlaceholder = useMemo(
      () => (
        <div
          aria-hidden="true"
          style={{ width: panelLayout.outlineTrackWidth, flexShrink: 0 }}
        />
      ),
      [panelLayout.outlineTrackWidth],
    );
    const commentsSurface = ((): "column" | "drawer" | null => {
      if (panelLayout.comments === "column") return "column";
      if (panelLayout.comments === "drawer" && panelOverlay === "comments")
        return "drawer";
      return null;
    })();
    const commentsOpen = commentsSurface !== null;
    const reportCommentsPanel = useEffectEvent((open: boolean) =>
      onCommentsPanelOpenChange?.(open),
    );
    useEffect(() => {
      reportCommentsPanel(commentsOpen);
    }, [commentsOpen]);
    const [commentsPanel] = useState(() =>
      createRequiredCallbackSlot<[boolean], void>(() => {}),
    );
    const { activeId: activeHeadingId, markJumped: markHeadingJumped } =
      useActiveHeading(
        scrollContainer,
        panelLayout.outline === "none" ? NO_HEADINGS : visibleOutlineHeadings,
      );
    const closePanelOverlay = useCallback(
      () => setPanelOverlay("none"),
      [setPanelOverlay],
    );
    const toggleOutlineOverlay = useCallback(
      () => setPanelOverlay(panelOverlay === "outline" ? "none" : "outline"),
      [panelOverlay, setPanelOverlay],
    );

    const isInMainText = !hfEditPosition && !activeNoteStory;
    const readActiveEditorStory = useCallback(() => {
      const bodyView = bodyEditorViewRef.current;
      return resolveActiveEditorStory({
        bodyView,
        headerFooterView:
          hfEditPosition && hfEditorRef.current
            ? hfEditorRef.current.getView()
            : null,
        noteView: activeNoteStory
          ? (pagedEditorRef.current?.getActiveView() ?? null)
          : null,
      });
    }, [activeNoteStory, hfEditPosition]);

    const [activeStoryCallback] = useState(() =>
      createRequiredCallbackSlot(() =>
        resolveActiveEditorStory({
          bodyView: null,
          headerFooterView: null,
          noteView: null,
        }),
      ),
    );
    useLayoutEffect(() => {
      activeStoryCallback.commit(readActiveEditorStory);
    });
    const getActiveEditorStory = activeStoryCallback.invoke;

    const getActiveEditorView = useCallback(
      () => getActiveEditorStory().view,
      [getActiveEditorStory],
    );
    const readCanonicalStory = useCallback(
      (activeStory: ActiveEditorStoryTarget): OpStory | null => {
        if (activeStory.type === "note" && activeNoteStory) {
          return { kind: activeNoteStory.kind, id: activeNoteStory.noteId };
        }
        if (
          activeStory.type === "headerFooter" &&
          hfEditPosition &&
          activeHfRId
        ) {
          return { kind: hfEditPosition, rId: activeHfRId };
        }
        // While a non-body view is mounting, never redirect its edit to the body.
        return activeStory.type === "body" &&
          !hfEditPosition &&
          !activeNoteStory
          ? OP_STORIES.MAIN
          : null;
      },
      [activeHfRId, activeNoteStory, hfEditPosition],
    );
    const [canonicalStoryCallback] = useState(() =>
      createRequiredCallbackSlot(readCanonicalStory),
    );
    useLayoutEffect(() => {
      canonicalStoryCallback.commit(readCanonicalStory);
    }, [canonicalStoryCallback, readCanonicalStory]);
    const canonicalStoryFor = canonicalStoryCallback.invoke;
    const readStoryReviewLocks = useCallback(
      (activeStory: ActiveEditorStoryTarget, selection: ReviewRange) => {
        if (!activeStory.view) return;
        const story = canonicalStoryFor(activeStory);
        if (story === null) return;
        const held = canonicalReviewHeldRevisionIds({
          editor: internalEditorRef.current,
          state: activeStory.view.state,
          story,
          target: { type: "range", selection },
        });
        return { accept: held.accept.size > 0, reject: held.reject.size > 0 };
      },
      [canonicalStoryFor],
    );

    // Helper to focus the active editor
    const focusCurrentEditor = useCallback(() => {
      if (
        getActiveEditorStory().type === "headerFooter" &&
        hfEditorRef.current
      ) {
        hfEditorRef.current.focus();
      } else {
        pagedEditorRef.current?.focus();
      }
    }, [getActiveEditorStory]);

    const [focusCallback] = useState(() =>
      createRequiredCallbackSlot(() => {}),
    );
    useLayoutEffect(() => {
      focusCallback.commit(focusCurrentEditor);
    });
    const focusActiveEditor = focusCallback.invoke;

    // Helper to undo in the active editor
    const undoActiveEditor = useCallback(() => {
      pagedEditorRef.current?.undo();
      requestAnimationFrame(refreshBodyHistoryAvailability);
    }, [refreshBodyHistoryAvailability]);

    // Helper to redo in the active editor
    const redoActiveEditor = useCallback(() => {
      pagedEditorRef.current?.redo();
      requestAnimationFrame(refreshBodyHistoryAvailability);
    }, [refreshBodyHistoryAvailability]);

    const handleActiveNoteStoryChange = useCallback(
      (story: NoteStoryKey | null) => {
        setActiveNoteStory(story);
        requestAnimationFrame(refreshBodyHistoryAvailability);
        if (story && hfEditPosition) {
          handleBodyClick();
        }
      },
      [handleBodyClick, hfEditPosition, refreshBodyHistoryAvailability],
    );

    const handleHeaderFooterStoryOpen = useCallback(
      (position: "header" | "footer", pageNumber?: number) => {
        pagedEditorRef.current?.closeNoteStory();
        handleHeaderFooterDoubleClick(position, pageNumber);
      },
      [handleHeaderFooterDoubleClick],
    );

    const openHeaderFooter: DocxEditorRef["openHeaderFooter"] = (
      position,
      pageNumber,
    ) => {
      if (!canEditHeaderFooter || readOnly) return false;
      const slot = findHeaderFooterOnPage(
        editorContentRef.current,
        position,
        pageNumber,
      );
      if (!slot || !pagedEditorRef.current?.getHfView(slot.rId)) return false;
      // The inline editor currently owns only first/default parts. Never
      // open a different section's part for an even or unlinked page.
      const first = hasTitlePg && pageNumber === 1;
      const header = first ? activeFirstHeaderRId : activeHeaderRId;
      const footer = first ? activeFirstFooterRId : activeFooterRId;
      if (slot.rId !== (position === "header" ? header : footer)) return false;
      handleHeaderFooterStoryOpen(position, pageNumber);
      return true;
    };
    const [headerFooterCallback] = useState(() =>
      createRequiredCallbackSlot<
        Parameters<DocxEditorRef["openHeaderFooter"]>,
        boolean
      >(() => false),
    );
    useLayoutEffect(() => {
      headerFooterCallback.commit(openHeaderFooter);
    });

    // Find/Replace hook
    const findReplace = useFindReplaceState();
    const { openFind, openReplace } = findReplace;

    // Page setup dialog state
    const [showPageSetup, setShowPageSetup] = useState(false);

    const getCommands = useCallback(
      () => extensionManager.getCommands(),
      [extensionManager],
    );

    // Hyperlink handlers (popup state, navigation, etc.)
    const {
      hyperlinkPopupData,
      handleHyperlinkClick: openHyperlinkPopup,
      handleHyperlinkPopupNavigate,
      handleHyperlinkPopupCopy,
      handleHyperlinkPopupEdit,
      handleHyperlinkPopupRemove,
      handleHyperlinkPopupClose,
      openLinkDialog,
      linkDialog,
    } = useHyperlinkHandlers({
      getActiveEditorView,
      focusActiveEditor,
      getCommands,
    });

    const handleHyperlinkClick = useCallback<typeof openHyperlinkPopup>(
      (data) => {
        if (hostHandlesExternalLink(data, onExternalLink)) {
          handleHyperlinkPopupClose();
          return;
        }
        openHyperlinkPopup(data);
      },
      [onExternalLink, handleHyperlinkPopupClose, openHyperlinkPopup],
    );

    const {
      imagePositionOpen,
      setImagePositionOpen,
      imagePropsOpen,
      setImagePropsOpen,
      handleImageFileChange,
      handleImageWrapType,
      handleImageTransform,
      handleApplyImagePosition,
      handleOpenImageProperties,
      handleApplyImageProperties,
    } = useImageHandlers({
      getActiveEditorView,
      focusActiveEditor,
      pmImageContext: state.pmImageContext,
      onError,
    });

    // A built change still in progress (a margin drag) tells the host once it
    // settles; a later notification, or a load, drops it.
    const [builtChangeNotifier] = useState(() =>
      createDocumentChangeNotifiers({
        clock: browserClock,
        // The built document is at hand: nothing is read from the session.
        composingViews: () => null,
      }).create(),
    );
    const onChangeRef = useRef(onChange);
    useLayoutEffect(() => {
      onChangeRef.current = onChange;
    }, [onChange]);
    useEffect(() => () => builtChangeNotifier.cancel(), [builtChangeNotifier]);

    const takeUnreportedRef = useRef<() => ReadonlyDocument | null>(null);
    const unreportedRef = useRef({ onUnreportedChange, onError });
    useLayoutEffect(() => {
      unreportedRef.current = { onUnreportedChange, onError };
    }, [onUnreportedChange, onError]);
    const tellUnreported = useCallback(
      (model: ReadonlyDocument, source: DocumentSource) => {
        const latest = unreportedRef.current;
        callHost(
          () =>
            latest.onUnreportedChange?.({
              document: cloneDocumentWithParagraphPropertySources(model),
              source,
            }),
          (error) => latest.onError?.(error),
        );
      },
      [],
    );

    // Document loading (parse buffer, reset UI, keep original buffer for save)
    const [openingError, setOpeningError] = useState<DocxEncryptionError>();
    const documentLoader = useDocumentLoader({
      documentBuffer: documentBuffer ?? null,
      initialDocument: initialDocument ?? null,
      password,
      requestPassword,
      clearPrompt: () => setOpeningError(undefined),
      history,
      onError: (error) => {
        setOpeningError(
          !requestPassword && isDocxEncryptionError(error) ? error : undefined,
        );
        onError?.(error);
      },
      onCompatibilityChange,
      onLeaveDocument: useCallback(
        (source: DocumentSource) => {
          if (!unreportedRef.current.onUnreportedChange) return;
          const model = takeUnreportedRef.current?.();
          if (model) tellUnreported(model, source);
        },
        [tellUnreported],
      ),
      onReset: useCallback(() => {
        setOpeningError(undefined);
        const initialScroll = initialScrollRef.current;
        if (initialScroll.status === "scheduled") initialScroll.cancel();
        assignRef(initialScrollRef, { status: "waiting" });
        if (scrollContainerRef.current) {
          scrollEditorTo(scrollContainerRef.current, {
            top: 0,
            left: 0,
            behavior: "instant",
          });
        }
        setCommentsDirty(false);
        resetLoadedComments();
        resetComments();
        setTrackedChanges([]);
        setVisibleCommentAuthors(null);
        setActiveCommentId(null);
        setHeadingInfos([]);
        setShowCommentsSidebar(false);
        setIsAddingComment(false);
        setCommentSelectionRange(null);
        setAddCommentYPosition(null);
        setFloatingCommentBtn(null);
        setHfEditPosition(null);
        setAnchorPositions(EMPTY_ANCHOR_POSITIONS);
        builtChangeNotifier.cancel();
        resetFindResultRef.current?.();
        if (extractTrackedChangesTimerRef.current) {
          clearTimeout(extractTrackedChangesTimerRef.current);
          extractTrackedChangesTimerRef.current = null;
        }
      }, [
        setCommentsDirty,
        resetLoadedComments,
        resetComments,
        setActiveCommentId,
        setAddCommentYPosition,
        setCommentSelectionRange,
        setTrackedChanges,
        setFloatingCommentBtn,
        setHfEditPosition,
        setIsAddingComment,
        setShowCommentsSidebar,
        setVisibleCommentAuthors,
        setHeadingInfos,
        setAnchorPositions,
        builtChangeNotifier,
      ]),
      setDocumentLoadState: useCallback((documentLoad: DocumentLoadState) => {
        setState((prev) => ({ ...prev, documentLoad }));
      }, []),
      // After a failed load no document is shown. In a room the edits come
      // back from its journal, which starts at the source.
      isReopenedWhenShown:
        canonicalRoom !== undefined || state.documentLoad.status === "error",
    });
    const {
      loadBuffer: loadWithOptions,
      loadParsedDocument,
      openedSource,
      loadedDocumentIdentity,
    } = documentLoader;
    const loadBuffer = useCallback(
      (input: Parameters<typeof loadWithOptions>[0]) => {
        setOpeningError(undefined);
        return loadWithOptions(input, { password });
      },
      [loadWithOptions, password],
    );
    const handleUnreportedChange = useCallback(
      (model: ReadonlyDocument) => {
        const source = openedSource();
        if (!unreportedRef.current.onUnreportedChange || source === null)
          return false;
        tellUnreported(model, source);
        return true;
      },
      [openedSource, tellUnreported],
    );

    // Extract tracked changes once PM view is ready (after loading completes).
    // They do not open the review sidebar: it lists comments only (tracked
    // changes are painted inline), so opening it for them showed an empty panel.
    useEffect(() => {
      if (state.documentLoad.status === "ready" && history.state) {
        const timer = setTimeout(extractTrackedChanges, 200);
        return () => clearTimeout(timer);
      }
      return undefined;
    }, [state.documentLoad.status, history.state, extractTrackedChanges]);

    useEffect(() => {
      if (
        initialScrollTop === undefined ||
        loadedDocumentIdentity === "0" ||
        state.documentLoad.status !== "ready" ||
        initialScrollRef.current.status !== "waiting"
      ) {
        return undefined;
      }

      let pendingFrame: number | null = requestAnimationFrame(() => {
        pendingFrame = null;
        assignRef(initialScrollRef, { status: "applied" });
        scrollEditorTo(scrollContainerRef.current, {
          top: initialScrollTop,
          behavior: "instant",
        });
      });
      const cancelPendingFrame = () => {
        if (pendingFrame === null) return;
        cancelAnimationFrame(pendingFrame);
        pendingFrame = null;
      };
      assignRef(initialScrollRef, {
        status: "scheduled",
        cancel: cancelPendingFrame,
      });

      return () => {
        if (pendingFrame === null) return;
        cancelPendingFrame();
        assignRef(initialScrollRef, { status: "waiting" });
      };
    }, [initialScrollTop, loadedDocumentIdentity, state.documentLoad.status]);

    // Listen for font loading
    useEffect(() => {
      const cleanup = onFontsLoaded(() => {
        onFontsLoadedCallback?.();
      });
      return cleanup;
    }, [onFontsLoadedCallback]);

    // Find needs notification, not ownership of a full document copy.
    const scheduleFindOnChange = useRef<(() => void) | null>(null);

    /**
     * Take a change: hold the editor's document model as the document state
     * and hand the host one copy of it it owns. A document built outside the
     * paged editor's notification arrives as `built` and is the model; the
     * host gets its copy now or, for a change still in progress, once the
     * change settles.
     */
    const applyDocumentChange = useCallback(
      (change: DocumentChange | BuiltDocumentChange) => {
        if ("built" in change) {
          const built = change.built;
          pushDocument(built);
          if (change.settles === "later") {
            builtChangeNotifier.schedule(() => {
              onChangeRef.current?.(
                cloneDocumentWithParagraphPropertySources(built),
              );
            });
          } else {
            builtChangeNotifier.cancel();
            onChange?.(cloneDocumentWithParagraphPropertySources(built));
          }
        } else {
          if (change.model) pushDocument(change.model);
          if (change.forHost) {
            builtChangeNotifier.cancel();
            onChange?.(change.forHost());
            scheduleFindOnChange.current?.();
          }
          if (!change.model) return;
        }
        // Re-extract tracked changes after document change (debounced to avoid
        // full-document walk on every keystroke in suggestion mode)
        if (extractTrackedChangesTimerRef.current) {
          clearTimeout(extractTrackedChangesTimerRef.current);
        }
        extractTrackedChangesTimerRef.current = setTimeout(
          extractTrackedChanges,
          300,
        );
        requestAnimationFrame(refreshBodyHistoryAvailability);
      },
      [
        onChange,
        pushDocument,
        extractTrackedChanges,
        refreshBodyHistoryAvailability,
        builtChangeNotifier,
      ],
    );
    /** A document changed outside the paged editor's own notification. */
    const handleDocumentChange = useCallback(
      (newDocument: Document) => applyDocumentChange({ built: newDocument }),
      [applyDocumentChange],
    );

    const buildCurrentDocument = useCallback(() => {
      // A handle held across a load still reads the committed document: the
      // live view is that document's, so its package must be too.
      const committed = historyStateRef.current;
      if (!committed) {
        return null;
      }

      return pagedEditorRef.current?.getEditor().getCanonicalDocument() ?? null;
    }, []);

    const applyCanonicalComment = useCallback(
      (request: CanonicalCommentRequest) => {
        return getCanonicalApi()?.applyCanonicalComment(request) ?? null;
      },
      [getCanonicalApi],
    );

    const replaceComments = useCallback(
      (nextComments: Comment[]) => {
        // The session holds the comments; without one there is nothing to change.
        applyCanonicalComment({ type: "replace", comments: nextComments });
      },
      [applyCanonicalComment],
    );

    const updateComments = useCallback(
      (updater: (comments: Comment[]) => Comment[]) => {
        replaceComments(updater(commentsRef.current));
      },
      [commentsRef, replaceComments],
    );

    const [controlledCommentsRetry, setControlledCommentsRetry] = useState(0);
    const synchronizeControlledComments = useEffectEvent(
      (inputs: {
        commentsProp: typeof commentsProp;
        canonicalComments: typeof canonicalComments;
        legacyComments: typeof legacyComments;
        canonicalCommentsSerialized: typeof canonicalCommentsSerialized;
        canonicalCommentsVersion: typeof canonicalCommentsVersion;
        retry: number;
      }) => {
        const {
          commentsProp: controlledComments,
          canonicalComments: currentCanonicalComments,
          legacyComments: requestedComments,
          canonicalCommentsSerialized: currentCanonicalSerialized,
          canonicalCommentsVersion: committedVersion,
        } = inputs;
        // In a canonical room the comments are the room's: the prop only
        // reports them, and is never read back into the session.
        if (
          currentCanonicalComments === null ||
          currentCanonicalSerialized === null ||
          committedVersion === null ||
          canonicalRoom !== undefined
        ) {
          controlledCommentsState.reset();
          return;
        }
        if (controlledComments === undefined) {
          controlledCommentsState.absent();
          return;
        }
        const requested = JSON.stringify(requestedComments);
        const step = controlledCommentsState.next({
          committedVersion,
          current: currentCanonicalSerialized,
          requested,
        });
        if (step.type === "unchanged") return;
        if (step.type === "report") {
          // Reported here, so the change report below has nothing to add.
          canonicalCommentsSnapshotRef.current = currentCanonicalSerialized;
          onCommentsChange?.(structuredClone(currentCanonicalComments));
          return;
        }
        const result = applyCanonicalComment({
          type: "replace",
          comments: requestedComments,
        });
        // Only an applied value is handled; a value deferred by composition retries.
        if (result?.status === "applied") {
          controlledCommentsState.written(requested);
          return;
        }
        if (result?.status !== "refused" || result.retry !== "afterComposition")
          return;
        const view = getCanonicalApi()?.getView();
        if (!view) return;
        return afterCanonicalCompositionSettles(view, () =>
          setControlledCommentsRetry((attempt) => attempt + 1),
        );
      },
    );
    useEffect(
      () =>
        synchronizeControlledComments({
          commentsProp,
          canonicalComments,
          legacyComments,
          canonicalCommentsSerialized,
          canonicalCommentsVersion,
          retry: controlledCommentsRetry,
        }),
      [
        commentsProp,
        controlledCommentsRetry,
        legacyComments,
        canonicalCommentsSerialized,
        canonicalCommentsVersion,
        canonicalComments,
      ],
    );

    useEffect(() => {
      if (canonicalComments === null) return;
      const nextComments = canonicalComments;
      const serialized = canonicalCommentsSerialized;
      if (canonicalCommentsSnapshotRef.current === null) {
        canonicalCommentsSnapshotRef.current = serialized;
        return;
      }
      if (canonicalCommentsSnapshotRef.current === serialized) return;
      canonicalCommentsSnapshotRef.current = serialized;
      onCommentsChange?.(structuredClone(nextComments));
    }, [canonicalComments, canonicalCommentsSerialized, onCommentsChange]);

    const selectFindMatch = useCallback(
      (match: FindMatch): boolean => {
        if (match.commentId !== undefined) {
          setVisibleCommentAuthors(null);
          setShowCommentsSidebar(true);
          setActiveCommentId(
            commentThreads(commentsRef.current).threadIdOf(match.commentId) ??
              match.commentId,
          );
          return true;
        }
        return false;
      },
      [
        setActiveCommentId,
        setVisibleCommentAuthors,
        setShowCommentsSidebar,
        commentsRef,
      ],
    );
    const getFindEditorView = useCallback(() => {
      pagedEditorRef.current?.ensureView({ focus: false });
      return pagedEditorRef.current?.getView() ?? null;
    }, []);
    const getFindEditorState = useCallback(
      () => getFindEditorView()?.state ?? null,
      [getFindEditorView],
    );
    const getFindBodyDoc = useCallback(
      () => getFindEditorState()?.doc,
      [getFindEditorState],
    );
    const getFindLayout = useCallback(
      () => pagedEditorRef.current?.getLayout() ?? null,
      [],
    );

    const notifyReadonlyEditAttempt = useCallback(() => {
      if (readOnlyReason) onReadonlyEditAttempt?.(readOnlyReason);
    }, [readOnlyReason, onReadonlyEditAttempt]);
    const toolbarReadOnly = useMemo(
      () =>
        readOnlyReason === null
          ? null
          : {
              reason: readOnlyReason,
              onEditAttempt: notifyReadonlyEditAttempt,
            },
      [readOnlyReason, notifyReadonlyEditAttempt],
    );

    // Find/Replace handlers
    const {
      currentSearch: currentFindSearch,
      resetFindResult,
      handleFind,
      handleQueryChange,
      handleFindNext,
      handleFindPrevious,
      handleReplace,
      handleReplaceAll,
      getFindResult,
      refreshFind,
    } = useFindReplace({
      documentState: history.state,
      getDocumentState: buildCurrentDocument,
      getEditorState: getFindEditorState,
      getEditorView: getFindEditorView,
      containerRef,
      findReplace,
      selectMatch: selectFindMatch,
      getBodyDoc: getFindBodyDoc,
      getLayout: getFindLayout,
      displayMode,
      onFindResultChange,
      readOnlyReason,
      onReadonlyEditAttempt,
    });
    const refreshFindRef = useRef(refreshFind);
    useLayoutEffect(() => {
      refreshFindRef.current = refreshFind;
    }, [refreshFind]);
    useEffect(() => {
      if (bodyViewEpoch === 0) return;
      const editor = pagedEditorRef.current?.getEditor();
      if (!editor) return;
      let timer: ReturnType<typeof setTimeout> | null = null;
      const schedule = () => {
        if (timer !== null) clearTimeout(timer);
        timer = setTimeout(() => refreshFindRef.current(), 200);
      };
      scheduleFindOnChange.current = schedule;
      const unsubscribeLayout = editor.on("layoutComplete", schedule);
      return () => {
        scheduleFindOnChange.current = null;
        unsubscribeLayout();
        if (timer !== null) clearTimeout(timer);
      };
    }, [bodyViewEpoch]);
    useEffect(() => {
      const snapshot = comments;
      const timer = setTimeout(() => {
        if (commentsRef.current === snapshot) refreshFindRef.current();
      }, 200);
      return () => clearTimeout(timer);
    }, [comments, commentsRef]);

    useLayoutEffect(() => {
      resetFindResultRef.current = resetFindResult;
    }, [resetFindResult]);

    // Handle selection changes from ProseMirror
    const handleSelectionChange = useCallback(
      (selectionState: SelectionState | null) => {
        // Save selection for restoring after toolbar interactions
        const activeStory = getActiveEditorStory();
        const { view } = activeStory;
        const bodySelection =
          activeStory.type === "body" ? view?.state.selection : null;
        lastSelectionRef.current =
          bodySelection instanceof TextSelection && !bodySelection.empty
            ? bodySelection
            : null;

        // Also check table context from ProseMirror
        let pmTableCtx: TableContextInfo | null = null;
        if (view) {
          pmTableCtx = getTableContext(view.state);
          if (!pmTableCtx.isInTable) {
            pmTableCtx = null;
          }
        }

        // Sync borderSpecRef with the current cell's actual border color
        if (pmTableCtx?.cellBorderColor) {
          const colorVal = pmTableCtx.cellBorderColor;
          // Resolve theme/auto colors to hex
          let rgb = colorVal.rgb;
          if (!rgb || rgb === "auto") {
            const resolved = resolveColor(colorVal, theme);
            rgb = resolved.replace(/^#/u, "");
          }
          borderSpecRef.current = {
            ...borderSpecRef.current,
            color: { rgb },
          };
        }

        // Image context (when the selection is a NodeSelection of an image)
        // and active tracked-change at the cursor live in pure helpers so the
        // logic is unit-tested without spinning up a real component.
        const pmImageCtx = view ? detectImageContext(view.state) : null;
        const detectedChange = view
          ? detectActiveTrackedChange(view.state, () =>
              readStoryReviewLocks(activeStory, view.state.selection),
            )
          : null;
        const trackedChange: EditorState["activeTrackedChange"] =
          detectedChange === null
            ? null
            : {
                type: detectedChange.type,
                author: detectedChange.author,
                date: detectedChange.date,
                heldByLock: detectedChange.heldByLock,
              };

        if (!selectionState) {
          setFloatingCommentBtn(null);
          setState((prev) => {
            const selectionFormatting = areSelectionFormattingEqual(
              prev.selectionFormatting,
              EMPTY_SELECTION_FORMATTING,
            )
              ? prev.selectionFormatting
              : EMPTY_SELECTION_FORMATTING;
            const pmTableContext = areTableContextsEqual(
              prev.pmTableContext,
              pmTableCtx,
            )
              ? prev.pmTableContext
              : pmTableCtx;
            const pmImageContext = areImageContextsEqual(
              prev.pmImageContext,
              pmImageCtx,
            )
              ? prev.pmImageContext
              : pmImageCtx;
            const activeTrackedChange = areActiveTrackedChangesEqual(
              prev.activeTrackedChange,
              trackedChange,
            )
              ? prev.activeTrackedChange
              : trackedChange;
            if (
              selectionFormatting === prev.selectionFormatting &&
              pmTableContext === prev.pmTableContext &&
              pmImageContext === prev.pmImageContext &&
              activeTrackedChange === prev.activeTrackedChange
            ) {
              return prev;
            }
            return {
              ...prev,
              selectionFormatting,
              pmTableContext,
              pmImageContext,
              activeTrackedChange,
            };
          });
          return;
        }

        // Update toolbar formatting from ProseMirror selection
        const { textFormatting, paragraphFormatting } = selectionState;

        // Extract font family (prefer ascii, fall back to hAnsi)
        let fontFamily =
          textFormatting.fontFamily?.ascii || textFormatting.fontFamily?.hAnsi;
        let fontSize = textFormatting.fontSize;

        // If no explicit font/size marks, resolve from paragraph style or document defaults
        if (!fontFamily || !fontSize) {
          const committed = historyStateRef.current;
          const currentDoc = committed && readModel(committed);
          const paraStyleId = selectionState.styleId;
          if (currentDoc?.package.styles && paraStyleId) {
            const resolver = getCachedStyleResolver(currentDoc.package.styles);
            const resolved = resolver.resolveParagraphStyle(paraStyleId);
            if (!fontFamily && resolved.runFormatting?.fontFamily) {
              fontFamily =
                resolved.runFormatting.fontFamily.ascii ||
                resolved.runFormatting.fontFamily.hAnsi;
            }
            if (!fontSize && resolved.runFormatting?.fontSize) {
              fontSize = resolved.runFormatting.fontSize;
            }
          }
        }

        // Extract text color as hex string
        const textColor = textFormatting.color?.rgb
          ? `#${textFormatting.color.rgb}`
          : undefined;

        const formatting = buildSelectionFormatting({
          selectionState,
          fontFamily,
          fontSize,
          textColor,
          listState: selectionState.listState,
        });
        setState((prev) => {
          const selectionFormatting = areSelectionFormattingEqual(
            prev.selectionFormatting,
            formatting,
          )
            ? prev.selectionFormatting
            : formatting;
          const pmTableContext = areTableContextsEqual(
            prev.pmTableContext,
            pmTableCtx,
          )
            ? prev.pmTableContext
            : pmTableCtx;
          const pmImageContext = areImageContextsEqual(
            prev.pmImageContext,
            pmImageCtx,
          )
            ? prev.pmImageContext
            : pmImageCtx;
          const activeTrackedChange = areActiveTrackedChangesEqual(
            prev.activeTrackedChange,
            trackedChange,
          )
            ? prev.activeTrackedChange
            : trackedChange;
          const paragraphIndentLeft = paragraphFormatting.indentLeft ?? 0;
          const paragraphIndentRight = paragraphFormatting.indentRight ?? 0;
          const paragraphFirstLineIndent =
            paragraphFormatting.indentFirstLine ?? 0;
          const paragraphHangingIndent =
            paragraphFormatting.hangingIndent ?? false;
          const paragraphTabs = paragraphFormatting.tabs ?? null;
          if (
            selectionFormatting === prev.selectionFormatting &&
            pmTableContext === prev.pmTableContext &&
            pmImageContext === prev.pmImageContext &&
            activeTrackedChange === prev.activeTrackedChange &&
            paragraphIndentLeft === prev.paragraphIndentLeft &&
            paragraphIndentRight === prev.paragraphIndentRight &&
            paragraphFirstLineIndent === prev.paragraphFirstLineIndent &&
            paragraphHangingIndent === prev.paragraphHangingIndent &&
            paragraphTabs === prev.paragraphTabs
          ) {
            return prev;
          }
          return {
            ...prev,
            selectionFormatting,
            paragraphIndentLeft,
            paragraphIndentRight,
            paragraphFirstLineIndent,
            paragraphHangingIndent,
            paragraphTabs,
            pmTableContext,
            pmImageContext,
            activeTrackedChange,
          };
        });

        // The comment session currently anchors selections in the body only.
        const commentSelection =
          bodySelection && commentTextSelection(bodySelection);
        if (
          commentSelection &&
          selectionState.hasSelection &&
          !isAddingComment &&
          !readOnly
        ) {
          const container = scrollContainerRef.current;
          const parentEl = editorContentRef.current;
          const { from: selFrom } = commentSelection;
          const top = findSelectionYPosition(container, parentEl, selFrom);
          if (top !== null && container && parentEl) {
            const pagesEl = container.querySelector(".paged-editor__pages");
            const pageEl =
              pagesEl instanceof Element
                ? queryHtmlElement(pagesEl, ".layout-page")
                : null;
            const parentRect = parentEl.getBoundingClientRect();
            const rawLeft = pageEl
              ? pageEl.getBoundingClientRect().right - parentRect.left + 12
              : parentRect.width / 2 + 408;
            const left = Math.max(16, Math.min(rawLeft, parentRect.width - 16));
            const { from, to } = commentSelection;
            setFloatingCommentBtn({ top, left, from, to });
          } else {
            setFloatingCommentBtn(null);
          }
        } else {
          setFloatingCommentBtn(null);
        }

        // Notify parent
        onSelectionChange?.(selectionState);
      },
      [
        getActiveEditorStory,
        getCachedStyleResolver,
        isAddingComment,
        onSelectionChange,
        readOnly,
        readStoryReviewLocks,
        setFloatingCommentBtn,
        theme,
      ],
    );

    // Table selection hook
    const tableSelection = useTableSelection({
      document: history.state,
      onChange: handleDocumentChange,
      onSelectionChange: (_context) => {
        // Could notify parent of table selection changes
      },
    });

    const handleDirectPrint = useCallback(() => {
      if (onPrint) {
        onPrint();
        return;
      }

      const pages = containerRef.current?.querySelector<HTMLElement>(
        ".paged-editor__pages",
      );
      const editor = pagedEditorRef.current?.getEditor();
      requestDocumentPrint({
        pages,
        getLayout: () =>
          state.documentLoad.status === "ready" &&
          editor === pagedEditorRef.current?.getEditor()
            ? pagedEditorRef.current?.getLayout()
            : null,
        onFailure: () => toast(t("printRedirect")),
      });
    }, [onPrint, state.documentLoad.status, t]);

    useKeyboardShortcuts({
      pagedEditorRef,
      findReplace,
      tableSelection,
      onDirectPrint: handleDirectPrint,
      scope: keyboardShortcuts,
      hostShortcuts,
      // The find/replace dialog renders inside the editor root, so the root alone
      // scopes a press with the caret in the dialog to this editor.
      roots: shortcutRoots,
    });

    // Handle footnote/endnote properties update
    const handleApplyFootnoteProperties = useCallback(
      (footnotePr: FootnoteProperties, endnotePr: EndnoteProperties) => {
        const api = getCanonicalApi();
        if (!api) {
          refuseSectionChangeBeforeReady();
          return;
        }
        const result = api.applyCanonicalSectionProperties({
          footnotePr,
          endnotePr,
        });
        if (result === null) refuseSectionChangeBeforeReady();
      },
      [getCanonicalApi, refuseSectionChangeBeforeReady],
    );

    // Handle table action from Toolbar - use ProseMirror commands
    const handleTableAction = useCallback(
      (action: TableAction) => {
        const view = getActiveEditorView();
        if (!view) {
          return;
        }
        // Every table action runs the registry's command through the view's
        // command owner, so a canonical session takes it as its own intent.
        const commands = extensionManager;
        const run = (command: Parameters<typeof executeEditorCommand>[1]) =>
          executeEditorCommand(view, command);

        switch (action) {
          case "addRowAbove":
            run(commands.requireCommand("addRowAbove")());
            break;
          case "addRowBelow":
            run(commands.requireCommand("addRowBelow")());
            break;
          case "addColumnLeft":
            run(commands.requireCommand("addColumnLeft")());
            break;
          case "addColumnRight":
            run(commands.requireCommand("addColumnRight")());
            break;
          case "deleteRow":
            run(commands.requireCommand("deleteRow")());
            break;
          case "deleteColumn":
            run(commands.requireCommand("deleteColumn")());
            break;
          case "deleteTable":
            run(commands.requireCommand("deleteTable")());
            break;
          case "selectTable":
            run(commands.requireCommand("selectTable")());
            break;
          case "selectRow":
            run(commands.requireCommand("selectRow")());
            break;
          case "selectColumn":
            run(commands.requireCommand("selectColumn")());
            break;
          case "mergeCells":
            run(commands.requireCommand("mergeCells")());
            break;
          case "splitCell":
            run(commands.requireCommand("splitCell")());
            break;
          // Border actions — use current border spec from toolbar
          case "borderAll":
            run(
              commands.requireCommand("setAllTableBorders")(
                borderSpecRef.current,
              ),
            );
            break;
          case "borderOutside":
            run(
              commands.requireCommand("setOutsideTableBorders")(
                borderSpecRef.current,
              ),
            );
            break;
          case "borderInside":
            run(
              commands.requireCommand("setInsideTableBorders")(
                borderSpecRef.current,
              ),
            );
            break;
          case "borderNone":
            run(commands.requireCommand("removeTableBorders")());
            break;
          // Per-side border actions (use current border spec)
          case "borderTop":
            run(
              commands.requireCommand("setCellBorder")(
                "top",
                borderSpecRef.current,
                true,
              ),
            );
            break;
          case "borderBottom":
            run(
              commands.requireCommand("setCellBorder")(
                "bottom",
                borderSpecRef.current,
                true,
              ),
            );
            break;
          case "borderLeft":
            run(
              commands.requireCommand("setCellBorder")(
                "left",
                borderSpecRef.current,
                true,
              ),
            );
            break;
          case "borderRight":
            run(
              commands.requireCommand("setCellBorder")(
                "right",
                borderSpecRef.current,
                true,
              ),
            );
            break;
          default:
            // Handle complex actions (with parameters)
            if (typeof action === "object") {
              if (action.type === "cellFillColor") {
                run(commands.requireCommand("setCellFillColor")(action.color));
              } else if (action.type === "borderColor") {
                const rgb = action.color.replace(/^#/u, "");
                borderSpecRef.current = {
                  ...borderSpecRef.current,
                  color: { rgb },
                };
                run(
                  commands.requireCommand("setTableBorderColor")(action.color),
                );
              } else if (action.type === "borderWidth") {
                borderSpecRef.current = {
                  ...borderSpecRef.current,
                  size: action.size,
                };
                run(
                  commands.requireCommand("setTableBorderWidth")(action.size),
                );
              } else if (action.type === "cellBorder") {
                run(
                  commands.requireCommand("setCellBorder")(action.side, {
                    style: action.style,
                    size: action.size,
                    color: { rgb: action.color.replace(/^#/u, "") },
                  }),
                );
              } else if (action.type === "cellVerticalAlign") {
                run(
                  commands.requireCommand("setCellVerticalAlign")(action.align),
                );
              } else if (action.type === "cellMargins") {
                run(commands.requireCommand("setCellMargins")(action.margins));
              } else if (action.type === "cellTextDirection") {
                run(
                  commands.requireCommand("setCellTextDirection")(
                    action.direction,
                  ),
                );
              } else if (action.type === "toggleNoWrap") {
                run(commands.requireCommand("toggleNoWrap")());
              } else if (action.type === "rowHeight") {
                run(
                  commands.requireCommand("setRowHeight")(
                    action.height,
                    action.rule,
                  ),
                );
              } else if (action.type === "toggleHeaderRow") {
                run(commands.requireCommand("toggleHeaderRow")());
              } else if (action.type === "distributeColumns") {
                run(commands.requireCommand("distributeColumns")());
              } else if (action.type === "autoFitContents") {
                run(commands.requireCommand("autoFitContents")());
              } else if (action.type === "openTableProperties") {
                setTablePropsOpen(true);
              } else if (action.type === "tableProperties") {
                run(
                  commands.requireCommand("setTableProperties")(action.props),
                );
              } else {
                run(
                  commands.requireCommand("applyTableStyle")({
                    styleId: action.styleId,
                  }),
                );
              }
            } else {
              // Fallback to legacy table selection handler for other actions
              tableSelection.handleAction(action);
            }
        }

        focusActiveEditor();
      },
      [
        tableSelection,
        extensionManager,
        getActiveEditorView,
        focusActiveEditor,
      ],
    );

    const captureContextComment = useCallback(() => {
      const active = getActiveEditorStory();
      setContextComment(
        active.type === "body" && !readOnly
          ? commentTextSelection(active.view.state.selection)
          : null,
      );
    }, [getActiveEditorStory, readOnly, setContextComment]);
    const openContextMenu = useCallback<
      (
        anchor: Parameters<typeof openBuiltInMenu>[0],
        options: Parameters<typeof openBuiltInMenu>[1],
      ) => void
    >(
      (anchor, options) => {
        const { type, view } = getActiveEditorStory();
        const opening = view?.state ?? null;
        menuTarget.current = view ? captureMenuTarget(view, type) : null;
        if (onContextMenuRequest) {
          const selection = view?.state.selection;
          if (
            onContextMenuRequest({
              x: anchor.x,
              y: anchor.y,
              position: options.pointer?.position ?? null,
              story: type,
              readOnly,
              selection:
                selection instanceof TextSelection &&
                !selection.empty &&
                options.hasSelectionOverride !== false
                  ? { from: selection.from, to: selection.to }
                  : null,
            }) === "handled"
          ) {
            menuTarget.current = null;
            closeContextMenu();
            return;
          }
        }
        openBuiltInMenu(anchor, options, opening);
      },
      [
        onContextMenuRequest,
        getActiveEditorStory,
        readOnly,
        closeContextMenu,
        openBuiltInMenu,
      ],
    );

    // Context menu handler
    const handleEditorContextMenu = useCallback(
      (e: React.MouseEvent) => {
        // The pages opened the menu with the position under the pointer.
        if (e.defaultPrevented) return;
        e.preventDefault();
        e.stopPropagation();
        captureContextComment();
        openContextMenu({ x: e.clientX, y: e.clientY }, { pointer: null });
      },
      [captureContextComment, openContextMenu],
    );

    // Handle formatting action from toolbar
    const handleFormat = useCallback(
      (action: FormattingAction) => {
        const view = getActiveEditorView();
        if (!view) {
          return;
        }

        const wasFocused = view.hasFocus();
        const saved = lastSelectionRef.current;
        view.focus();
        if (view === pagedEditorRef.current?.getView()) {
          const restore = toolbarSelectionToRestore(
            view.state,
            saved,
            wasFocused,
          );
          if (restore) view.dispatch(view.state.tr.setSelection(restore));
        }

        // Handle simple toggle actions
        if (action === "bold") {
          executeEditorCommand(view, toggleBold);
          return;
        }
        if (action === "italic") {
          executeEditorCommand(view, toggleItalic);
          return;
        }
        if (action === "underline") {
          executeEditorCommand(view, toggleUnderline);
          return;
        }
        if (action === "strikethrough") {
          executeEditorCommand(view, toggleStrike);
          return;
        }
        if (action === "superscript") {
          executeEditorCommand(view, toggleSuperscript);
          return;
        }
        if (action === "subscript") {
          executeEditorCommand(view, toggleSubscript);
          return;
        }
        if (action === "bulletList") {
          executeEditorCommand(view, toggleBulletList);
          return;
        }
        if (action === "numberedList") {
          executeEditorCommand(view, toggleNumberedList);
          return;
        }
        if (action === "indent") {
          applyIndentStep(view, "increase");
          return;
        }
        if (action === "outdent") {
          applyIndentStep(view, "decrease");
          return;
        }
        if (action === "clearFormatting") {
          executeEditorCommand(view, clearFormatting);
          return;
        }
        if (action === "setRtl") {
          executeEditorCommand(view, setRtl);
          return;
        }
        if (action === "setLtr") {
          executeEditorCommand(view, setLtr);
          return;
        }
        if (action === "insertPageBreak") {
          executeEditorCommand(view, insertPageBreak);
          return;
        }

        // Handle object-based actions
        if (typeof action === "object") {
          switch (action.type) {
            case "alignment":
              executeEditorCommand(view, setAlignment(action.value));
              break;
            case "toggleDirection":
              executeEditorCommand(view, toggleBidi);
              break;
            case "textColor": {
              // action.value can be a ColorValue object or a string like "#FF0000"
              const colorVal = action.value;
              if (typeof colorVal === "string") {
                executeEditorCommand(
                  view,
                  setTextColor({ rgb: colorVal.replace("#", "") }),
                );
              } else if (colorVal.auto) {
                // "Automatic" — remove text color
                executeEditorCommand(view, clearTextColor);
              } else {
                // The mark attr carries a schema token only; a picker cannot
                // produce one outside `ST_ThemeColor`.
                const themeColor =
                  typeof colorVal.themeColor === "string"
                    ? colorVal.themeColor
                    : undefined;
                executeEditorCommand(
                  view,
                  setTextColor({
                    ...(colorVal.rgb === undefined
                      ? {}
                      : { rgb: colorVal.rgb }),
                    ...(themeColor ? { themeColor } : {}),
                    ...(colorVal.themeTint === undefined
                      ? {}
                      : { themeTint: colorVal.themeTint }),
                    ...(colorVal.themeShade === undefined
                      ? {}
                      : { themeShade: colorVal.themeShade }),
                  }),
                );
              }
              break;
            }
            case "highlightColor": {
              // Convert hex to OOXML named highlight value (e.g., 'FFFF00' → 'yellow')
              const highlightName = action.value
                ? mapHexToHighlightName(action.value)
                : "";
              executeEditorCommand(
                view,
                setHighlight(highlightName || action.value),
              );
              break;
            }
            case "fontSize":
              // Convert points to half-points (OOXML uses half-points for font sizes)
              executeEditorCommand(
                view,
                setFontSize(pointsToHalfPoints(action.value)),
              );
              break;
            case "fontFamily":
              executeEditorCommand(view, setFontFamily(action.value));
              break;
            case "lineSpacing":
              executeEditorCommand(view, setLineSpacing(action.value));
              break;
            case "applyStyle": {
              // Resolve style to get its formatting properties
              // Use ref to avoid stale closure (handleFormat does not depend on
              // the live document)
              const committed = historyStateRef.current;
              const currentDoc = committed && readModel(committed);
              const styleResolver = currentDoc?.package.styles
                ? getCachedStyleResolver(currentDoc.package.styles)
                : null;

              if (styleResolver) {
                const resolved = styleResolver.resolveParagraphStyle(
                  action.value,
                );
                const styleAttrs: Parameters<typeof applyStyle>[1] = {};
                if (resolved.paragraphFormatting) {
                  styleAttrs.paragraphFormatting = resolved.paragraphFormatting;
                }
                if (resolved.runFormatting) {
                  styleAttrs.runFormatting = resolved.runFormatting;
                }
                const styleName = styleResolver.getStyle(action.value)?.name;
                if (styleName) {
                  styleAttrs.styleName = styleName;
                }
                styleAttrs.numbering = currentDoc?.package.numbering
                  ? getCachedNumberingMap(currentDoc.package.numbering)
                  : null;
                executeEditorCommand(
                  view,
                  applyStyle(action.value, styleAttrs),
                );
              } else {
                // No styles available, just set the styleId
                executeEditorCommand(view, applyStyle(action.value));
              }
              break;
            }
            default:
              break;
          }
        }
      },
      [getActiveEditorView, getCachedStyleResolver],
    );

    // Capture the current selection's character formatting into the buffer used
    // by the paint step (toolbar mouseup / Ctrl+Shift+V).
    const captureFormatPainter = useCallback(() => {
      const view = getActiveEditorView();
      capturedFormatMarksRef.current = view
        ? captureFormatMarks(view.state)
        : null;
    }, [getActiveEditorView]);

    // Paint the captured formatting onto the current selection. Returns whether a
    // paint actually happened (nothing captured / collapsed selection ⇒ false).
    const paintFormatToSelection = useCallback((): boolean => {
      const view = getActiveEditorView();
      if (!view) {
        return false;
      }
      const applied = executeEditorCommand(
        view,
        applyFormatMarks(capturedFormatMarksRef.current),
      );
      if (applied) {
        requestAnimationFrame(() => view.focus());
      }
      return applied;
    }, [getActiveEditorView]);

    // Toolbar button: single click (sticky=false) arms a one-shot paint,
    // double-click (sticky=true) keeps it on. Clicking while armed toggles off.
    const handleFormatPainter = useCallback(
      (sticky: boolean) => {
        if (formatPainterModeRef.current !== "off") {
          capturedFormatMarksRef.current = null;
          setFormatPainterMode("off");
          return;
        }
        captureFormatPainter();
        setFormatPainterMode(sticky ? "sticky" : "armed");
      },
      [captureFormatPainter, setFormatPainterMode],
    );

    // Paint on the mouseup that completes a new selection. A one-shot arm disarms
    // after a successful paint; sticky stays armed.
    useEffect(() => {
      const handleMouseUp = (event: MouseEvent) => {
        if (formatPainterModeRef.current === "off") {
          return;
        }
        // Paint on any release except one on the toolbar: a drag often ends on the
        // scrollbar, ruler, or page margin rather than strictly inside the editor
        // content. The toolbar guard keeps the arming click from self-painting.
        const target = event.target;
        if (
          target instanceof Element &&
          target.closest("[data-folio-toolbar]")
        ) {
          return;
        }
        // Defer so ProseMirror's own mouseup selection sync settles first.
        requestAnimationFrame(() => {
          const painted = paintFormatToSelection();
          if (painted && formatPainterModeRef.current === "armed") {
            setFormatPainterMode("off");
          }
        });
      };

      document.addEventListener("mouseup", handleMouseUp);
      return () => document.removeEventListener("mouseup", handleMouseUp);
    }, [paintFormatToSelection, setFormatPainterMode]);

    useFormattingShortcuts({
      isEnabled: showToolbar && !readOnlyProp,
      editorRef: editorContentRef,
      barRef: toolbarFrameRef,
      readOnly: toolbarReadOnly,
      onFormat: handleFormat,
    });

    // Keyboard: Ctrl/Cmd+Shift+C copies formatting, Ctrl/Cmd+Shift+V paints it,
    // Esc disarms. Both chords belong to the format painter (the word-processor
    // convention); painting with nothing copied is simply a no-op.
    useEffect(() => {
      const handleKeyDown = (event: KeyboardEvent) => {
        if (event.key === "Escape") {
          const armed = formatPainterModeRef.current !== "off";
          const hasCopiedFormat = capturedFormatMarksRef.current !== null;
          // Nothing to cancel — let Esc bubble so it can close a parent modal etc.
          if (!armed && !hasCopiedFormat) {
            return;
          }
          // Esc disarms and clears the copied format; claim it so the same
          // keystroke does not also bubble up to close a parent modal or sidebar.
          event.preventDefault();
          event.stopPropagation();
          capturedFormatMarksRef.current = null;
          if (armed) {
            setFormatPainterMode("off");
          }
          return;
        }

        const isCtrl = event.ctrlKey || event.metaKey;
        if (!isCtrl || !event.shiftKey || event.altKey) {
          return;
        }

        const target = event.target;
        const withinEditor =
          target instanceof Node &&
          editorContentRef.current?.contains(target) === true;
        if (!withinEditor) {
          return;
        }

        const key = event.key.toLowerCase();
        if (key === "c") {
          event.preventDefault();
          event.stopImmediatePropagation();
          captureFormatPainter();
          return;
        }
        if (key === "v") {
          event.preventDefault();
          event.stopImmediatePropagation();
          paintFormatToSelection();
        }
      };

      document.addEventListener("keydown", handleKeyDown, true);
      return () => document.removeEventListener("keydown", handleKeyDown, true);
    }, [captureFormatPainter, paintFormatToSelection, setFormatPainterMode]);

    const handleContextMenu = useCallback(
      (data: {
        x: number;
        y: number;
        hasSelection: boolean;
        position: number | null;
      }) => {
        const activeStory = getActiveEditorStory();
        const { view } = activeStory;
        captureContextComment();
        openContextMenu(
          { x: data.x, y: data.y },
          {
            hasSelectionOverride: data.hasSelection,
            pointer:
              view && data.position !== null
                ? {
                    state: view.state,
                    position: data.position,
                    readLocks: (range) =>
                      readStoryReviewLocks(activeStory, range),
                  }
                : null,
          },
        );
      },
      [
        captureContextComment,
        getActiveEditorStory,
        openContextMenu,
        readStoryReviewLocks,
      ],
    );

    const handleContextMenuClose = useCallback(() => {
      menuTarget.current = null;
      setContextComment(null);
      closeContextMenu();
    }, [closeContextMenu, setContextComment]);

    const contextMenuItems = useMemo((): TextContextMenuItem[] => {
      const isMac =
        typeof navigator !== "undefined" && navigator.platform.includes("Mac");
      const mod = isMac ? "⌘" : "Ctrl";
      const items: TextContextMenuItem[] = [];
      // Host-provided entries lead the menu — they're the surface-specific
      // primary actions (e.g. the Template Studio's "Make field").
      const custom = visibleCustomContextMenuItems(customContextMenuItems, {
        isOpen: contextMenu.isOpen,
        hasSelection: contextMenu.hasSelection,
        readOnly,
        selectionRange: contextMenu.selectionRange,
      });
      for (const [index, item] of custom.entries()) {
        items.push({
          action: `custom:${item.id}`,
          label: item.label,
          emphasis: true,
          ...(item.icon === undefined ? {} : { icon: item.icon }),
          dividerAfter: index === custom.length - 1,
        });
      }
      if (readOnly) {
        return [
          ...items,
          { action: "copy", label: t("copy"), shortcut: `${mod}+C` },
          {
            action: "selectAll",
            label: t("selectAll"),
            shortcut: `${mod}+A`,
          },
        ];
      }
      items.push(
        { action: "cut", label: t("cut"), shortcut: `${mod}+X` },
        { action: "copy", label: t("copy"), shortcut: `${mod}+C` },
        { action: "paste", label: t("paste"), shortcut: `${mod}+V` },
        {
          action: "pasteAsPlainText",
          label: t("pasteUnformatted"),
          shortcut: `${mod}+Alt+V`,
          dividerAfter: true,
        },
        {
          action: "delete",
          label: t("delete"),
          shortcut: "Del",
          dividerAfter: !contextMenu.hasSelection && !contextMenu.cursorInTable,
        },
      );
      if (contextComment && contextMenu.hasSelection) {
        items.push({
          action: "addComment",
          label: t("comment"),
          dividerAfter: !contextMenu.cursorInTable,
        });
      }
      if (contextMenu.cursorInTable) {
        items.push(
          { action: "addRowAbove", label: t("insertRowAbove") },
          { action: "addRowBelow", label: t("insertRowBelow") },
          { action: "deleteRow", label: t("deleteRow"), dividerAfter: true },
          { action: "addColumnLeft", label: t("insertColumnLeft") },
          { action: "addColumnRight", label: t("insertColumnRight") },
          {
            action: "deleteColumn",
            label: t("deleteColumn"),
            dividerAfter: true,
          },
          { action: "tableBordersAll", label: t("tableBordersAll") },
          {
            action: "tableBordersNone",
            label: t("tableBordersNone"),
            dividerAfter: true,
          },
        );
      }
      if (contextMenu.trackedChange) {
        // The change under the pointer, which the actions resolve.
        const held = isInMainText
          ? contextMenu.trackedChange.heldByLock
          : { accept: true, reject: true };
        const reason = t(
          isInMainText
            ? "trackedChanges.heldByLock"
            : "trackedChanges.mainTextOnly",
        );
        items.push(
          {
            action: "acceptChange",
            label: t("acceptChange"),
            ...(held.accept && { disabled: true, disabledReason: reason }),
          },
          {
            action: "rejectChange",
            label: t("rejectChange"),
            dividerAfter: true,
            ...(held.reject && { disabled: true, disabledReason: reason }),
          },
        );
      }
      if (contextMenu.listNumbering.type === "listItem") {
        items.push(
          {
            action: "restartNumbering",
            label: t("contextMenu.restartNumbering"),
          },
          {
            action: "continueNumbering",
            label: t("contextMenu.continueNumbering"),
            disabled: !contextMenu.listNumbering.canContinue,
          },
          {
            action: "setNumberingValue",
            label: t("contextMenu.setNumberingValue"),
            dividerAfter: true,
          },
        );
      }
      items.push({
        action: "selectAll",
        label: t("selectAll"),
        shortcut: `${mod}+A`,
      });
      return items;
    }, [
      contextComment,
      contextMenu.isOpen,
      contextMenu.selectionRange,
      contextMenu.hasSelection,
      contextMenu.cursorInTable,
      contextMenu.trackedChange,
      isInMainText,
      contextMenu.listNumbering,
      customContextMenuItems,
      readOnly,
      t,
    ]);

    const { from: contextSelectionFrom, to: contextSelectionTo } =
      contextMenu.selectionRange;
    const contextTrackedChange = contextMenu.trackedChange;
    const startCommentDraft = useCallback(
      (range: { from: number; to: number }, fallbackY?: number) => {
        if (
          readOnly ||
          isAddingComment ||
          getActiveEditorStory().type !== "body"
        )
          return false;
        const y = findSelectionYPosition(
          scrollContainerRef.current,
          editorContentRef.current,
          range.from,
        );
        setCommentSelectionRange(range);
        setAddCommentYPosition(
          y ??
            fallbackY ??
            getFallbackCommentYPosition(scrollContainerRef.current),
        );
        setShowCommentsSidebar(true);
        setIsAddingComment(true);
        setFloatingCommentBtn(null);
        return true;
      },
      [
        readOnly,
        isAddingComment,
        getActiveEditorStory,
        setCommentSelectionRange,
        setAddCommentYPosition,
        setShowCommentsSidebar,
        setIsAddingComment,
        setFloatingCommentBtn,
      ],
    );
    const [composer] = useState(() => createRequiredCallbackSlot(() => false));
    useLayoutEffect(() => {
      composer.commit(() => {
        const active = getActiveEditorStory();
        if (active.type !== "body" || hfEditPosition || activeNoteStory)
          return false;
        const range = currentCommentRange(active.view);
        return range !== null && startCommentDraft(range);
      });
    });
    const handleContextMenuAction = useCallback(
      async (action: TextContextAction) => {
        const { view, type } = getActiveEditorStory();
        if (!view || !menuTarget.current?.(view, type)) {
          return;
        }

        // Focus the hidden PM so clipboard operations target the right element
        focusActiveEditor();

        if (
          readOnly &&
          action !== "copy" &&
          action !== "selectAll" &&
          !action.startsWith("custom:")
        ) {
          return;
        }

        if (action.startsWith("custom:")) {
          if (!contextMenuItems.some((item) => item.action === action)) return;
          const { from, to } =
            contextSelectionFrom !== contextSelectionTo
              ? { from: contextSelectionFrom, to: contextSelectionTo }
              : view.state.selection;
          onCustomContextAction?.(action.slice("custom:".length), { from, to });
          return;
        }

        switch (action) {
          case "cut": {
            if (readOnly) {
              return;
            }
            // Copy selected text to clipboard, then delete selection
            const { from, to } = view.state.selection;
            const text = view.state.doc.textBetween(from, to, "\n");
            void navigator.clipboard.writeText(text).catch(() => undefined);
            executeEditorCommand(
              view,
              replaceRangeText({ from, to, text: "" }),
            );
            onCut?.();
            break;
          }
          case "copy": {
            const { from: cf, to: ct } = view.state.selection;
            const copied = view.state.doc.textBetween(cf, ct, "\n");
            void navigator.clipboard.writeText(copied).catch(() => undefined);
            onCopy?.();
            break;
          }
          case "paste": {
            if (readOnly) {
              return;
            }
            // Only a failed read is reported here; a failed paste propagates.
            const read = await Result.tryPromise({
              try: readMenuClipboard,
              catch: (error: unknown) => error,
            });
            if (read.isErr()) {
              toast(t("clipboardReadFailed"));
              break;
            }
            // The read is async: the editor may have gone while it ran.
            if (view.isDestroyed) break;
            const payload = read.value;
            switch (payload.type) {
              case "rich": {
                const dt = new DataTransfer();
                if (payload.html) dt.items.add(payload.html, "text/html");
                if (payload.text) dt.items.add(payload.text, "text/plain");
                view.dom.dispatchEvent(
                  new ClipboardEvent("paste", {
                    clipboardData: dt,
                    bubbles: true,
                    cancelable: true,
                  }),
                );
                break;
              }
              case "text":
                if (
                  payload.text &&
                  pastePlainTextSlice(
                    view,
                    buildPlainTextSlice(payload.text, view.state.schema),
                  ).type === "applied"
                )
                  onPaste?.();
                break;
              default:
                payload satisfies never;
                panic("Unknown clipboard payload");
            }
            break;
          }
          case "pasteAsPlainText": {
            const read = await Result.tryPromise({
              try: () => navigator.clipboard.readText(),
              catch: (error: unknown) => error,
            });
            if (read.isErr()) {
              toast(t("clipboardReadFailed"));
              break;
            }
            // replaceSelection with a paragraph slice preserves line breaks;
            // insertText would flatten them into one paragraph.
            if (
              read.value &&
              !view.isDestroyed &&
              pastePlainTextSlice(
                view,
                buildPlainTextSlice(read.value, view.state.schema),
              ).type === "applied"
            )
              onPaste?.();
            break;
          }
          case "delete": {
            const { from, to } = view.state.selection;
            if (from !== to)
              executeEditorCommand(
                view,
                replaceRangeText({ from, to, text: "" }),
              );
            break;
          }
          case "selectAll":
            view.dispatch(
              view.state.tr.setSelection(
                TextSelection.create(
                  view.state.doc,
                  0,
                  view.state.doc.content.size,
                ),
              ),
            );
            break;
          // Table operations
          case "addRowAbove":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("addRowAbove")(),
            );
            break;
          case "addRowBelow":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("addRowBelow")(),
            );
            break;
          case "deleteRow":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("deleteRow")(),
            );
            break;
          case "addColumnLeft":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("addColumnLeft")(),
            );
            break;
          case "addColumnRight":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("addColumnRight")(),
            );
            break;
          case "deleteColumn":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("deleteColumn")(),
            );
            break;
          case "tableBordersAll":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("setTableBorderPreset")("all"),
            );
            break;
          case "tableBordersNone":
            executeEditorCommand(
              view,
              extensionManager.requireCommand("setTableBorderPreset")("none"),
            );
            break;
          // Comment — same flow as floating comment button
          case "addComment": {
            if (
              !contextComment ||
              view !== pagedEditorRef.current?.getView() ||
              contextComment.$from.doc !== view.state.doc
            )
              break;
            startCommentDraft({
              from: contextComment.from,
              to: contextComment.to,
            });
            break;
          }
          case "acceptChange": {
            const range = contextTrackedChange;
            if (!range || !isInMainText) break;
            resolveCanonicalReviewRange({
              editor: pagedEditorRef.current?.getEditor(),
              ...range,
              resolution: "accept",
            });
            break;
          }
          case "rejectChange": {
            const range = contextTrackedChange;
            if (!range || !isInMainText) break;
            resolveCanonicalReviewRange({
              editor: pagedEditorRef.current?.getEditor(),
              ...range,
              resolution: "reject",
            });
            break;
          }
          case "restartNumbering":
            executeEditorCommand(view, restartNumbering);
            break;
          case "continueNumbering":
            executeEditorCommand(view, continueNumbering);
            break;
          case "setNumberingValue":
            setNumberingValueDialogOpen(true);
            break;
          case "separator":
            // Separators are visual dividers in the menu, never
            // emitted as an actual user action.
            break;
        }
        // TextContextMenu calls onClose after onAction, so no need to close here
      },
      [
        getActiveEditorStory,
        extensionManager,
        focusActiveEditor,
        contextMenuItems,
        contextComment,
        onCustomContextAction,
        onCopy,
        onCut,
        onPaste,
        readOnly,
        contextSelectionFrom,
        contextSelectionTo,
        contextTrackedChange,
        isInMainText,
        startCommentDraft,
        t,
      ],
    );

    // Page setup apply handler
    const handlePageSetupApply = useCallback(
      (props: Partial<SectionProperties>) => {
        if (readOnly) return;
        const api = getCanonicalApi();
        if (!api) {
          refuseSectionChangeBeforeReady();
          return;
        }
        const result = api.applyCanonicalSectionProperties(props);
        if (result === null) refuseSectionChangeBeforeReady();
      },
      [readOnly, getCanonicalApi, refuseSectionChangeBeforeReady],
    );

    // Ruler drag handlers. Page-margin drags go through the section-properties
    // updater so they land in undo/redo; paragraph indent and tab-stop changes
    // dispatch through the active editor view (ported from docx-editor's
    // usePageSetupControls).
    const handleLeftMarginChange = useCallback(
      (twips: number) => handlePageSetupApply({ marginLeft: twips }),
      [handlePageSetupApply],
    );
    const handleRightMarginChange = useCallback(
      (twips: number) => handlePageSetupApply({ marginRight: twips }),
      [handlePageSetupApply],
    );
    const handleTopMarginChange = useCallback(
      (twips: number) => handlePageSetupApply({ marginTop: twips }),
      [handlePageSetupApply],
    );
    const handleBottomMarginChange = useCallback(
      (twips: number) => handlePageSetupApply({ marginBottom: twips }),
      [handlePageSetupApply],
    );
    const applyRulerEdit = useCallback(
      (edit: RulerParagraphEdit) => {
        const view = getActiveEditorView();
        if (!view) return;
        applyRulerParagraphEdit(view, edit);
      },
      [getActiveEditorView],
    );
    const handleIndentLeftChange = useCallback(
      (twips: number) => applyRulerEdit({ type: "indentLeft", twips }),
      [applyRulerEdit],
    );
    const handleIndentRightChange = useCallback(
      (twips: number) => applyRulerEdit({ type: "indentRight", twips }),
      [applyRulerEdit],
    );
    const handleFirstLineIndentChange = useCallback(
      (twips: number) => applyRulerEdit({ type: "indentFirstLine", twips }),
      [applyRulerEdit],
    );
    const handleTabStopRemove = useCallback(
      (position: number) => applyRulerEdit({ type: "removeTabStop", position }),
      [applyRulerEdit],
    );

    const serializeCurrentDocx = useCallback(
      async (
        options: FolioGetDocxOptions | undefined,
        purpose: "export" | "save",
      ): Promise<ArrayBuffer | null> => {
        let tripwireResult:
          Parameters<NonNullable<typeof onSelectiveSaveTripwire>>[0] | null =
          null;
        let savedBuffer: ArrayBuffer | null = null;

        try {
          const editor = pagedEditorRef.current?.getEditor();
          const snapshot = editor?.captureCanonicalSave();
          if (snapshot && editor) {
            const view = editor.getView();
            const editorState = view?.state;
            const { canonicalSaveDiagnosticError, serializeCanonicalSave } =
              await import("@stll/folio-core/docx/canonicalSave");
            const result = await serializeCanonicalSave({
              snapshot,
              options,
              featureFlags,
            });
            for (const diagnostic of result.diagnostics) {
              if (!options?.onDiagnostic)
                onError?.(canonicalSaveDiagnosticError(diagnostic));
            }
            tripwireResult = result.tripwireResult;
            // The saved package becomes the session's save baseline: later
            // saves patch it and count changes from this version.
            if (
              purpose === "save" &&
              view &&
              pagedEditorRef.current?.getEditor() === editor &&
              editor.getView() === view &&
              view.state.doc === editorState?.doc &&
              editor.isCanonicalSaveCurrent(snapshot.version)
            ) {
              editor.markCanonicalSaved(snapshot.version, result);
            }
            savedBuffer = result.buffer;
          } else {
            return null;
          }
        } catch (error) {
          onError?.(
            error instanceof Error
              ? error
              : new Error("Failed to save document"),
          );
          return null;
        }

        if (tripwireResult && onSelectiveSaveTripwire) {
          onSelectiveSaveTripwire(tripwireResult);
        }
        return savedBuffer;
      },
      [onError, featureFlags, onSelectiveSaveTripwire],
    );

    // Host-facing save keeps callback and dirty-state policy outside the
    // framework-neutral controller's side-effect-free serialization method.
    const handleSave = useCallback(
      async (options?: FolioSaveOptions): Promise<ArrayBuffer | null> => {
        const serializationOptions = {
          onDiagnostic: options?.onDiagnostic,
          onSelectiveDecline: options?.onSelectiveDecline,
          onSerializationPath: options?.onSerializationPath,
          mode:
            options?.selective === false
              ? FOLIO_DOCX_SERIALIZATION_MODE.full
              : FOLIO_DOCX_SERIALIZATION_MODE.preferSelective,
        } as const satisfies FolioGetDocxOptions;
        const buffer = await serializeCurrentDocx(serializationOptions, "save");
        if (!buffer) {
          return null;
        }
        setCommentsDirty(false);
        onSave?.(buffer);
        return buffer;
      },
      [setCommentsDirty, onSave, serializeCurrentDocx],
    );

    const documentIO = useMemo(
      () => ({
        getDocx: (options?: FolioGetDocxOptions) =>
          serializeCurrentDocx(options, "export"),
        loadDocument: loadParsedDocument,
        loadDocx: loadBuffer,
      }),
      [loadBuffer, loadParsedDocument, serializeCurrentDocx],
    );

    // Handle error from editor
    const handleEditorError = useCallback(
      (error: Error) => {
        if (CanonicalSessionRefusalError.is(error))
          // The user reads the catalog's message; the error goes to onError.
          toast(canonicalRefusalNotice(error.ground, t, error.edit));
        onError?.(error);
      },
      [onError, t],
    );

    // Expose ref methods
    useImperativeHandle(ref, () => {
      const raw: DocxEditorRef = {
        getReadOnlyReason: () => readOnlyReason,
        getDocument: () => buildCurrentDocument(),
        find: (searchText, options) =>
          handleFind(searchText, {
            ...createDefaultFindOptions(),
            ...options,
          }),
        findNext: handleFindNext,
        findPrevious: handleFindPrevious,
        getFindResult,
        clearFind: resetFindResult,
        hasPendingChanges: () => {
          if (getCommentsDirty()) {
            return true;
          }
          // The canonical session's journal is the document's dirty signal,
          // both during the pre-mount gap and after EditorView mounts.
          return (
            internalEditorRef.current?.hasCanonicalPendingChanges() === true
          );
        },
        getEditorRef: () => pagedEditorRef.current,
        getEditor: () => pagedEditorRef.current?.getEditor() ?? null,
        observeCanonicalSaves: (mirror, onAcknowledged) =>
          pagedEditorRef.current
            ?.getEditor()
            .observeCanonicalSaves(mirror, () => {
              setCommentsDirty(false);
              onAcknowledged?.();
            }) ?? null,
        save: handleSave,
        setZoom: setZoomWithViewportAnchor,
        getZoom: () => zoomRef.current,
        focus: () => {
          pagedEditorRef.current?.focus();
        },
        getCurrentPage: () => scrollPageInfo.currentPage,
        getTotalPages: () => scrollPageInfo.totalPages,
        scrollToPage: (pageNumber: number) => {
          pagedEditorRef.current?.scrollToPage(pageNumber);
        },
        scrollToParaId: (paraId: string, options?: ScrollToParaIdOptions) =>
          pagedEditorRef.current?.scrollToParaId(paraId, options) ?? false,
        openPrintPreview: handleDirectPrint,
        print: handleDirectPrint,
        preparePrint: async (choice) =>
          (await pagedEditorRef.current?.preparePrint(choice)) ?? null,
        getReviewState: () => {
          const model =
            pagedEditorRef.current?.readDocumentModel() ??
            historyStateRef.current;
          return model ? readReviewState(model, displayMode) : null;
        },
        openFind: () => {
          openFind(readFindSelectionSeed());
        },
        openReplace: () => {
          if (readOnlyReason) {
            notifyReadonlyEditAttempt();
            return;
          }
          openReplace(readFindSelectionSeed());
        },
        loadDocument: (document) => {
          pendingSuggestionRegistryRef.current.clear();
          const editor = pagedEditorRef.current?.getEditor();
          if (editor) {
            editor.loadDocument(document);
            return;
          }
          loadParsedDocument(document);
        },
        loadDocumentBuffer: (buffer) => {
          pendingSuggestionRegistryRef.current.clear();
          return (
            pagedEditorRef.current?.getEditor().loadDocx(buffer) ??
            loadBuffer(buffer)
          );
        },
        ensureEditorView: (options?: { focus?: boolean }) => {
          pagedEditorRef.current?.ensureView(options);
        },
        createAIEditSnapshot: () => {
          const view = pagedEditorRef.current?.getView();
          return view ? createFolioAIEditSnapshot(view.state.doc) : null;
        },
        applyDocumentOperations: ({
          undefinedReferences,
          snapshot,
          batch,
          author: operationAuthor = author,
        }) => {
          assertSupportedFolioDocumentOperationVersion(batch.version);
          // Without a view or a canonical session nothing applies.
          const unapplied = (): FolioDocumentOperationResult => {
            let status: FolioDocumentOperationStatus = "committed";
            if (batch.dryRun === true) {
              status = "previewed";
            } else if (batch.atomic === true) {
              status = "rejected";
            }
            const skipped = batch.operations.map((operation) => ({
              id: operation.id,
              reason: "unsupportedBlock" as const,
            }));
            return {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              paragraphs: [],
              status,
              applied: [],
              skipped,
              issues: getFolioDocumentOperationIssues(
                batch.operations,
                skipped,
              ),
              receipts: [],
              undoHandle: null,
            };
          };
          const view = pagedEditorRef.current?.getView();
          if (!view) return unapplied();

          // Suggestions already pending before the batch, as the default
          // path reads them, so the registry records only the new ones.
          const activeBeforeCanonical = new Set(
            getSuggestions(view.state).map((s) => s.suggestionId),
          );
          const canonical = getCanonicalApi()?.applyCanonicalDocumentOperations(
            {
              undefinedReferences,
              snapshot,
              batch,
              author: operationAuthor,
            },
          );
          if (canonical) {
            // A canonical session's suggestions are pending suggestions the
            // host can export and restore like any other.
            if (batch.mode === "suggested" && canonical.status === "committed")
              pendingSuggestionRegistryRef.current.recordApplied({
                snapshot,
                story: { type: "main" },
                operations: batch.operations,
                applied: canonical.applied,
                author: operationAuthor,
                activeSuggestionIds: activeBeforeCanonical,
              });
            return canonical;
          }
          return unapplied();
        },
        undoDocumentOperations: (
          undoHandle,
        ): FolioDocumentOperationUndoResult => {
          return (
            getCanonicalApi()?.undoCanonicalDocumentOperations(undoHandle) ?? {
              status: "rejected",
              undoHandle,
              reason: "unknownHandle",
            }
          );
        },
        applyAIEditOperations: ({
          undefinedReferences,
          snapshot,
          operations,
          mode = "tracked-changes",
          author: operationAuthor = author,
        }) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return {
              applied: [],
              skipped: operations.map((operation) => ({
                id: operation.id,
                reason: "unsupportedBlock",
              })),
            };
          }

          const activeSuggestionIds = new Set(
            getSuggestions(view.state).map((s) => s.suggestionId),
          );
          const canonical = getCanonicalApi()?.applyCanonicalDocumentOperations(
            {
              undefinedReferences,
              snapshot,
              batch: {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                operations,
                mode,
              },
              author: operationAuthor,
            },
          );
          if (canonical) {
            // A canonical session's suggestions are pending suggestions the
            // host can export and restore like any other.
            if (mode === "suggested" && canonical.status === "committed")
              pendingSuggestionRegistryRef.current.recordApplied({
                snapshot,
                story: { type: "main" },
                operations,
                applied: canonical.applied,
                author: operationAuthor,
                activeSuggestionIds,
              });
            return canonical;
          }
          return {
            applied: [],
            skipped: operations.map((operation) => ({
              id: operation.id,
              reason: "unsupportedBlock",
            })),
          };
        },
        acceptAIEditOperation: (revisionId) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const editor = pagedEditorRef.current?.getEditor();
          if (!editor?.getCanonicalDocument()) return false;
          return editor.resolveCanonicalRevisions(
            typeof revisionId === "number" ? [revisionId] : revisionId,
            "accept",
          );
        },
        rejectAIEditOperation: (revisionId) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const editor = pagedEditorRef.current?.getEditor();
          if (!editor?.getCanonicalDocument()) return false;
          return editor.resolveCanonicalRevisions(
            typeof revisionId === "number" ? [revisionId] : revisionId,
            "reject",
          );
        },
        // In-place undo/redo of the last history-recorded edit (e.g. an
        // accept/reject resolution), routed to the active surface — the inline
        // header/footer editor when one is being edited, otherwise the body.
        // Mirrors `undoActiveEditor`/`redoActiveEditor` but returns the
        // prosemirror-history result so a host can tell whether anything was
        // reversed. Notes take precedence during the brief transition that
        // saves and closes an active header/footer. Ports upstream docx-editor
        // ff971a7b.
        undo: () => {
          const undone = pagedEditorRef.current?.undo() ?? false;
          requestAnimationFrame(refreshBodyHistoryAvailability);
          return undone;
        },
        redo: () => {
          const redone = pagedEditorRef.current?.redo() ?? false;
          requestAnimationFrame(refreshBodyHistoryAvailability);
          return redone;
        },
        scrollToAIEditOperation: (revisionId) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const range = findAIEditRevisionRange(view.state, revisionId);
          if (!range) {
            return false;
          }
          // `TextSelection.between` clamps to the nearest valid inline
          // position; `create` throws "endpoint not pointing into a node
          // with inline content" when from/to land on a block boundary,
          // which is exactly what happens for marks that wrap an entire
          // paragraph. `clampRangeToDocSize` is a defensive guard against
          // a revision range whose endpoints fell past the doc end after
          // concurrent edits.
          const { from, to } = clampRangeToDocSize(
            view.state.doc.content.size,
            range,
          );
          const $from = view.state.doc.resolve(from);
          const $to = view.state.doc.resolve(to);
          view.dispatch(
            view.state.tr.setSelection(TextSelection.between($from, $to)),
          );
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(from);
          });
          return true;
        },
        scrollToBlock: (blockId, snapshot) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          // ParaId-backed ids resolve against the live document so
          // queued suggestions still navigate correctly after earlier
          // accepts insert or delete paragraphs above them. `seq-*`
          // fallback ids keep using the snapshot the AI saw.
          const range = resolveFolioAIBlockRange({
            blockId,
            doc: view.state.doc,
            snapshot,
          });
          if (range === null) {
            return false;
          }
          const { from, to } = range;
          const $from = view.state.doc.resolve(from);
          const $to = view.state.doc.resolve(to);
          view.dispatch(
            view.state.tr.setSelection(TextSelection.between($from, $to)),
          );
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(from);
          });
          return true;
        },
        highlightPassage: ({ blockId, text, snapshot }) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return "none";
          }
          const passageRange = resolvePassageRange({
            blockId,
            text,
            doc: view.state.doc,
            snapshot,
          });
          if (passageRange !== null) {
            // Passage matched: paint the range and scroll to it, but do NOT move
            // the PM selection (unlike scrollToBlock) so the persistent highlight
            // is not confused with a live selection.
            pagedEditorRef.current?.setPassageHighlight(passageRange);
            requestAnimationFrame(() => {
              pagedEditorRef.current?.scrollToPosition(passageRange.from);
            });
            return "passage";
          }
          // Text did not match. Drop any prior passage highlight and fall back to
          // the scroll-to-block behavior (scroll + whole-paragraph flash where a
          // paraId exists), matching `scrollToBlock`.
          pagedEditorRef.current?.setPassageHighlight(null);
          const blockRange = resolveFolioAIBlockRange({
            blockId,
            doc: view.state.doc,
            snapshot,
          });
          if (blockRange === null) {
            return "none";
          }
          const paraId = getFolioParaIdFromBlockId(blockId);
          if (
            paraId !== null &&
            pagedEditorRef.current?.scrollToParaId(paraId, {
              highlight: {},
            })
          ) {
            return "block";
          }
          // A `seq-*` id (or a paraId no longer in the live doc) has no paragraph
          // to flash; scroll to the resolved block without a flash.
          const { from, to } = blockRange;
          const $from = view.state.doc.resolve(from);
          const $to = view.state.doc.resolve(to);
          view.dispatch(
            view.state.tr.setSelection(TextSelection.between($from, $to)),
          );
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(from);
          });
          return "block";
        },
        clearPassageHighlight: () => {
          pagedEditorRef.current?.setPassageHighlight(null);
        },
        showInDocument: (target, snapshot) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const range =
            target.type === "textRange"
              ? resolveFolioAITextRange({
                  range: target,
                  doc: view.state.doc,
                  snapshot,
                })
              : resolveFolioAIBlockRange({
                  blockId: target.blockId,
                  doc: view.state.doc,
                  snapshot,
                });
          if (range === null) {
            return false;
          }
          const { from, to } = range;
          const $from = view.state.doc.resolve(from);
          const $to = view.state.doc.resolve(to);
          view.dispatch(
            view.state.tr.setSelection(TextSelection.between($from, $to)),
          );
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(from);
          });
          return true;
        },
        getSuggestions: () => {
          const view = pagedEditorRef.current?.getView();
          return view ? getSuggestions(view.state) : [];
        },
        exportPendingSuggestions: () => {
          const editor = getCanonicalApi();
          const view = editor?.getView();
          if (
            !editor ||
            !view ||
            !editor.getCanonicalStoryProjection(OP_STORIES.MAIN)
          )
            return [];
          const activeIds = new Set(
            getSuggestions(view.state).map((s) => s.suggestionId),
          );
          return pendingSuggestionRegistryRef.current.exportPendingSuggestions({
            activeSuggestionIds: activeIds,
            snapshotForStory: (story, commentIds) => {
              if (story.type !== "main") return null;
              const saved = editor.captureCanonicalSave();
              return saved
                ? createPendingSuggestionSourceSnapshot(
                    saved.document,
                    commentIds,
                  )
                : null;
            },
          });
        },
        loadPendingSuggestions: (records) =>
          pendingSuggestionRegistryRef.current.loadPendingSuggestions({
            records,
            snapshotForStory: (story) => {
              const view = pagedEditorRef.current?.getView();
              return story.type === "main" && view
                ? createFolioAIEditSnapshot(view.state.doc)
                : null;
            },
            sourceSnapshotForStory: (story, commentIds) => {
              const editor = getCanonicalApi();
              if (
                story.type !== "main" ||
                !editor?.getCanonicalStoryProjection(OP_STORIES.MAIN)
              )
                return null;
              const saved = editor.captureCanonicalSave();
              return saved
                ? createPendingSuggestionSourceSnapshot(
                    saved.document,
                    commentIds,
                  )
                : null;
            },
            apply: (record, snapshot) => {
              const view = pagedEditorRef.current?.getView();
              if (!view) return { applied: [], skipped: [] };
              const canonical =
                getCanonicalApi()?.applyCanonicalDocumentOperations({
                  undefinedReferences: "refuse",
                  snapshot,
                  batch: {
                    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                    operations: [record.operation],
                    mode: "suggested",
                  },
                  author: record.author,
                });
              return canonical ?? { applied: [], skipped: [] };
            },
            activeSuggestionIds: () => {
              const view = pagedEditorRef.current?.getView();
              return new Set(
                view
                  ? getSuggestions(view.state).map((s) => s.suggestionId)
                  : [],
              );
            },
          }),
        acceptSuggestion: (suggestionId, options) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return { accepted: false, appliedAs: null };
          }
          // Read how the suggestion applies (tracked vs direct) before it is
          // resolved away, so the host can message the outcome.
          const appliedAs =
            getSuggestions(view.state).find(
              (s) => s.suggestionId === suggestionId,
            )?.appliedAs ?? null;
          // A canonical session journals the acceptance itself.
          const editor = pagedEditorRef.current?.getEditor();
          const accepted = editor?.getCanonicalDocument()
            ? editor.resolveCanonicalSuggestion(
                suggestionId,
                "accept",
                options?.author ?? author,
              )
            : false;
          return { accepted, appliedAs: accepted ? appliedAs : null };
        },
        rejectSuggestion: (suggestionId) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const editor = pagedEditorRef.current?.getEditor();
          if (!editor?.getCanonicalDocument()) return false;
          return editor.resolveCanonicalSuggestion(
            suggestionId,
            "reject",
            author,
          );
        },
        scrollToSuggestion: (suggestionId) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const range = findSuggestionRange(view.state, suggestionId);
          if (!range) {
            return false;
          }
          // Reuse the revision scroll plumbing: clamp defensively, select the
          // range, then scroll on the next frame (see scrollToAIEditOperation).
          const { from, to } = clampRangeToDocSize(
            view.state.doc.content.size,
            range,
          );
          const $from = view.state.doc.resolve(from);
          const $to = view.state.doc.resolve(to);
          view.dispatch(
            view.state.tr.setSelection(TextSelection.between($from, $to)),
          );
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(from);
          });
          return true;
        },
        getTrackedChanges: () => {
          const view = pagedEditorRef.current?.getView();
          return view ? getTrackedChangesFromDoc(view.state.doc) : [];
        },
        setCommentsPanelOpen: commentsPanel.invoke,
        openCommentComposer: composer.invoke,
        replyToComment: (parentId, { author: replyAuthor, text }) =>
          applyCanonicalComment({
            type: "create",
            text,
            author: replyAuthor,
            anchor: { kind: "reply", parentId },
          }) ?? { status: "unmounted" },
        captureCommentSelection: () =>
          captureBodyCommentSelection({
            author,
            getEditor: getCanonicalApi,
            getActiveBody: () => {
              const active = getActiveEditorStory();
              return readOnlyReason === null && active.type === "body"
                ? active.view
                : null;
            },
          }),
        getCommentAnchors: () => {
          const view = pagedEditorRef.current?.getView();
          return view ? getCommentAnchorsFromDoc(view.state.doc) : [];
        },
        getSelectionText: () => {
          const view = pagedEditorRef.current?.getView();
          return view ? getSelectedText(view.state) : "";
        },
        getPageText: (page: number) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return null;
          }
          const layout =
            pagedEditorRef.current?.getEditor()?.getLayout() ?? null;
          return getPageTextFromLayout({
            layout,
            doc: view.state.doc,
            page,
            projection: projectMarkupView(view.state, displayMode),
          });
        },
        getTargetPage: (target, snapshot) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return null;
          }
          const range =
            target.type === "textRange"
              ? resolveFolioAITextRange({
                  range: target,
                  doc: view.state.doc,
                  snapshot,
                })
              : resolveFolioAIBlockRange({
                  blockId: target.blockId,
                  doc: view.state.doc,
                  snapshot,
                });
          const layout =
            pagedEditorRef.current?.getEditor()?.getLayout() ?? null;
          if (range === null || layout === null) {
            return null;
          }
          return findPageNumberAtEditorPosition(layout, range.from);
        },
        getPositionPage: (position) =>
          pagedEditorRef.current?.getEditor()?.getPositionPage(position) ??
          null,
        autocomplete: delegateAutocomplete(
          () =>
            pagedEditorRef.current?.getEditor()?.autocomplete ??
            NO_AUTOCOMPLETE,
        ),
        getAnonymizationMatches: () =>
          pagedEditorRef.current?.getEditor()?.getAnonymizationHighlights()
            .matches ?? NO_ANONYMIZATION_HIGHLIGHTS.matches,
        openHeaderFooter: headerFooterCallback.invoke,
        insertField: (field, options) => {
          const editor = pagedEditorRef.current?.getEditor();
          const active = getActiveEditorStory();
          const story = canonicalStoryFor(active);
          if (!editor || story === null || !active.view) return false;
          if (story === OP_STORIES.MAIN) return editor.insertField(field);
          return (
            options?.target === "active" &&
            editor.insertField(field, { story, view: active.view })
          );
        },
        updateFields: () =>
          pagedEditorRef.current?.getEditor().updateFields() ??
          Promise.resolve(false),
        getBlockRect: (blockId) =>
          pagedEditorRef.current?.getBlockRect(blockId) ?? null,
        getBlockRects: (blockIds) =>
          pagedEditorRef.current?.getBlockRects(blockIds) ?? new Map(),
        getScrollRoot: () => pagedEditorRef.current?.getScrollRoot() ?? null,
        onLayoutChange: (listener) =>
          pagedEditorRef.current?.onLayoutChange(listener) ?? (() => {}),
        getContentControls: (filter = {}) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return [];
          }
          return findBlockSdtMatches(view.state.doc, filter).map((match) => ({
            properties: blockSdtAttrsToSdtProperties(match.node),
            path: match.path,
            pmPos: match.pos,
          }));
        },
        scrollToContentControl: (filter) => {
          const view = pagedEditorRef.current?.getView();
          if (!view) {
            return false;
          }
          const match = findBlockSdtMatch(view.state.doc, filter);
          if (!match) {
            return false;
          }
          // Place selection just inside the SDT (after its opening token).
          const inside = match.pos + 1;
          const $pos = view.state.doc.resolve(inside);
          view.dispatch(view.state.tr.setSelection(TextSelection.near($pos)));
          requestAnimationFrame(() => {
            pagedEditorRef.current?.scrollToPosition(inside);
          });
          return true;
        },
        setContentControlContent: (filter, input, options = {}) => {
          const view = pagedEditorRef.current?.getView();
          if (!view)
            return refuseWithoutEditor(
              DOCUMENT_EDIT_KIND.contentControlContent,
            );
          return setContentControlContentEdit(view, filter, input, options);
        },
        setContentControlValue: (filter, input, options = {}) => {
          const view = pagedEditorRef.current?.getView();
          if (!view)
            return refuseWithoutEditor(DOCUMENT_EDIT_KIND.contentControlValue);
          return setContentControlValueEdit(view, filter, input, options);
        },
        removeContentControl: (filter, options = {}) => {
          const view = pagedEditorRef.current?.getView();
          if (!view)
            return refuseWithoutEditor(
              DOCUMENT_EDIT_KIND.contentControlRemoval,
            );
          return removeContentControlEdit(view, filter, options);
        },
      };
      return bindRefWithViewPolicy(raw, DOCX_EDITOR_REF_NO_VIEW_KEYS, () =>
        pagedEditorRef.current?.getEditor().ensureViewIfLoaded(),
      );
    }, [
      author,
      buildCurrentDocument,
      displayMode,
      readOnlyReason,
      notifyReadonlyEditAttempt,
      scrollPageInfo,
      handleFind,
      handleFindNext,
      handleFindPrevious,
      getFindResult,
      resetFindResult,
      handleSave,
      setZoomWithViewportAnchor,
      zoomRef,
      handleDirectPrint,
      openFind,
      openReplace,
      getCanonicalApi,
      commentsPanel,
      composer,
      author,
      loadParsedDocument,
      loadBuffer,
      updateComments,
      replaceComments,
      applyCanonicalComment,
      commentsRef,
      getCommentsDirty,
      setCommentsDirty,
      getActiveEditorStory,
      canonicalStoryFor,
      headerFooterCallback,
      refreshBodyHistoryAvailability,
    ]);

    // The display-mode Select derives its trigger label from `items` (Base UI),
    // so feed it the same translated labels the popup renders. Memoized per
    // locale (`t` is stable until the locale changes): the toolbar re-renders on
    // every editor state change, and a fresh inline array would churn the Select
    // subtree's props identity each time.
    const displayModeItems = useMemo(
      () =>
        DISPLAY_MODES.map((mode) => ({
          value: mode,
          label: t(DISPLAY_MODE_LABEL_KEYS[mode]),
        })),
      [t],
    );
    const activeHistoryAvailability = bodyHistoryAvailability;

    const toolbarChildren = toolbarExtra ?? null;
    const visibleCommentAuthorCount = commentAuthors.filter((commentAuthor) =>
      visibleCommentAuthorSet.has(commentAuthor),
    ).length;
    const allCommentAuthorsVisible =
      commentAuthors.length > 0 &&
      showCommentsSidebar &&
      visibleCommentAuthorCount === commentAuthors.length;
    const commentVisibilityLabel =
      visibleCommentAuthorCount === commentAuthors.length
        ? t("comments.showAll")
        : `${visibleCommentAuthorCount}/${commentAuthors.length}`;

    const showAllCommentAuthors = useCallback(() => {
      setVisibleCommentAuthors(null);
      setShowCommentsSidebar(true);
    }, [setShowCommentsSidebar, setVisibleCommentAuthors]);
    const hideAllCommentAuthors = useCallback(() => {
      setVisibleCommentAuthors(new Set());
      setShowCommentsSidebar(false);
      setActiveCommentId(null);
    }, [setActiveCommentId, setShowCommentsSidebar, setVisibleCommentAuthors]);
    const setCommentAuthorVisible = useCallback(
      (commentAuthor: string, visible: boolean) => {
        const next = new Set(visibleCommentAuthorSet);
        if (visible) {
          next.add(commentAuthor);
        } else {
          next.delete(commentAuthor);
        }
        setVisibleCommentAuthors(next);
        setShowCommentsSidebar(next.size > 0);
        if (next.size === 0) {
          setActiveCommentId(null);
        }
      },
      [
        setActiveCommentId,
        setShowCommentsSidebar,
        setVisibleCommentAuthors,
        visibleCommentAuthorSet,
      ],
    );
    const handleAllCommentAuthorsCheckedChange = useCallback(
      (checked: boolean) => {
        if (checked) {
          showAllCommentAuthors();
          return;
        }
        hideAllCommentAuthors();
      },
      [hideAllCommentAuthors, showAllCommentAuthors],
    );
    const handleDisplayModeChange = useCallback(
      (value: unknown) => {
        if (isDisplayMode(value)) {
          setDisplayMode(value);
        }
      },
      [setDisplayMode],
    );
    // Review acts on the main text; from a header, footer or note it would
    // settle a change the person does not see.
    const getReviewView = useCallback(() => {
      const active = getActiveEditorStory();
      return canonicalStoryFor(active) === OP_STORIES.MAIN ? active.view : null;
    }, [canonicalStoryFor, getActiveEditorStory]);
    const handleAcceptActiveChange = useCallback(() => {
      const view = getReviewView();
      if (!view) {
        return;
      }
      resolveCanonicalReviewRange({
        editor: pagedEditorRef.current?.getEditor(),
        selection: view.state.selection,
        resolution: "accept",
      });
    }, [getReviewView]);
    const handleRejectActiveChange = useCallback(() => {
      const view = getReviewView();
      if (!view) {
        return;
      }
      resolveCanonicalReviewRange({
        editor: pagedEditorRef.current?.getEditor(),
        selection: view.state.selection,
        resolution: "reject",
      });
    }, [getReviewView]);
    const handlePreviousChange = useCallback(() => {
      const view = getReviewView();
      if (!view) {
        return;
      }
      const { from } = view.state.selection;
      const change = findPreviousChange(view.state, from);
      if (!change) {
        return;
      }
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, change.from, change.to),
        ),
      );
      requestAnimationFrame(() => {
        pagedEditorRef.current?.scrollToPosition(change.from);
      });
    }, [getReviewView]);
    const handleNextChange = useCallback(() => {
      const view = getReviewView();
      if (!view) {
        return;
      }
      const { to } = view.state.selection;
      const change = findNextChange(view.state, to);
      if (!change) {
        return;
      }
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, change.from, change.to),
        ),
      );
      requestAnimationFrame(() => {
        pagedEditorRef.current?.scrollToPosition(change.from);
      });
    }, [getReviewView]);
    const handleToolbarComment = useCallback(() => {
      composer.invoke();
    }, [composer]);
    const handleOpenInsertSymbol = useCallback(
      () => setShowInsertSymbol(true),
      [],
    );

    const handleEditorScroll = useCallback(
      (event: React.UIEvent<HTMLDivElement>) => {
        onScrollTopChange?.(event.currentTarget.scrollTop);
        requestAnimationFrame(syncCommentHighlightStyles);
      },
      [onScrollTopChange, syncCommentHighlightStyles],
    );
    const handlePagedSelectionChange = useCallback(
      (_from: number, _to: number) => {
        // Extract full selection state from whichever PM is active. When the
        // user is editing HF the persistent hidden HF view owns the selection;
        // reading body PM here would leave the toolbar showing stale body state.
        const view = getActiveEditorView() ?? bodyEditorViewRef.current;
        handleSelectionChange(view ? extractSelectionState(view.state) : null);
      },
      [getActiveEditorView, handleSelectionChange],
    );
    const handleCommentClick = useCallback(
      (id: number | null) => setActiveCommentId(id),
      [setActiveCommentId],
    );
    const handleCommentResolve = useCallback(
      (id: number) => {
        if (
          applyCanonicalComment({ type: "resolve", id, status: "resolved" }) !==
          null
        )
          return;
        // Without a canonical session the document is not editable.
        notifyReadonlyEditAttempt();
      },
      [applyCanonicalComment, notifyReadonlyEditAttempt],
    );
    const handleCommentDelete = useCallback(
      (id: number) => {
        const result = applyCanonicalComment({ type: "delete", id });
        if (result === null) {
          notifyReadonlyEditAttempt();
          return;
        }
        if (result.status === "applied" && activeCommentId === id)
          setActiveCommentId(null);
      },
      [
        activeCommentId,
        applyCanonicalComment,
        notifyReadonlyEditAttempt,
        setActiveCommentId,
      ],
    );
    // A host observer cannot undo the edit. Report its failure separately so
    // both composers still finish their successful submission.
    const notifyCommentSubmitted = useCallback(
      (commentId: number, text: string) => {
        if (!onCommentSubmitted) return;
        const notified = Result.try(() =>
          onCommentSubmitted({ commentId, text }),
        );
        if (Result.isError(notified)) {
          const { cause } = notified.error;
          const error = cause instanceof Error ? cause : notified.error;
          queueMicrotask(() => {
            if (onError) onError(error);
            else globalThis.reportError(error);
          });
        }
      },
      [onCommentSubmitted, onError],
    );
    const handleCommentReply = useCallback(
      (id: number, text: string) => {
        const result = applyCanonicalComment({
          type: "create",
          text,
          author,
          anchor: { kind: "reply", parentId: id },
        });
        if (result === null) {
          notifyReadonlyEditAttempt();
          return false;
        }
        if (result.status !== "applied") return false;
        if (result.commentId !== undefined) {
          notifyCommentSubmitted(result.commentId, text);
        }
        return true;
      },
      [
        applyCanonicalComment,
        author,
        notifyReadonlyEditAttempt,
        notifyCommentSubmitted,
      ],
    );
    const handleAddComment = useCallback(
      (addText: string) => {
        const view = pagedEditorRef.current?.getView();
        if (!view || !commentSelectionRange) {
          return false;
        }
        const result = applyCanonicalComment({
          type: "create",
          text: addText,
          author,
          anchor: {
            kind: "selection",
            ...commentSelectionRange,
            story: "main",
          },
        });
        if (result !== null) {
          if (result?.status !== "applied") return false;
          setVisibleCommentAuthors((current) => {
            if (current === null) return null;
            const next = new Set(current);
            const created = result.comments.find(
              ({ id }) => id === result.commentId,
            );
            if (created) next.add(getCommentAuthorKey(created.author));
            return next;
          });
          if (result.commentId !== undefined) {
            setActiveCommentId(result.commentId);
            notifyCommentSubmitted(result.commentId, addText);
          }
          setIsAddingComment(false);
          setCommentSelectionRange(null);
          setAddCommentYPosition(null);
          return true;
        }
        notifyReadonlyEditAttempt();
        return false;
      },
      [
        author,
        applyCanonicalComment,
        commentSelectionRange,
        notifyReadonlyEditAttempt,
        notifyCommentSubmitted,
        setActiveCommentId,
        setAddCommentYPosition,
        setCommentSelectionRange,
        setIsAddingComment,
        setVisibleCommentAuthors,
      ],
    );
    const handleTrackedChangeReply = useCallback(
      (revisionId: number, text: string) => {
        if (
          applyCanonicalComment({
            type: "create",
            text,
            author,
            anchor: { kind: "revision", story: "main", revisionId },
          }) !== null
        )
          return;
        notifyReadonlyEditAttempt();
      },
      [applyCanonicalComment, author, notifyReadonlyEditAttempt],
    );
    const handleCancelAddComment = useCallback(() => {
      setIsAddingComment(false);
      setCommentSelectionRange(null);
      setAddCommentYPosition(null);
    }, [setAddCommentYPosition, setCommentSelectionRange, setIsAddingComment]);
    // Resolve the specific tracked-change `revisionId` for a (from, to) range
    // reported by the sidebar. The 2-arg acceptChange/rejectChange commands
    // treat a missing revisionId as "match every mark in range", which would
    // also resolve an unrelated collaborator's tracked change sharing the same
    // paragraph/row span — so callers below always resolve a revisionId first
    // and go through the revision-scoped command instead.
    const resolveSidebarChangeRevisionId = useCallback(
      (from: number, to: number) => {
        const entry = trackedChangesRef.current.find((candidate) => {
          return candidate.from === from && candidate.to === to;
        });
        return entry?.revisionId ?? null;
      },
      [],
    );
    const handleSidebarAcceptChange = useCallback(
      (from: number, to: number) => {
        const view = pagedEditorRef.current?.getView();
        if (!view) {
          return;
        }
        const revisionId = resolveSidebarChangeRevisionId(from, to);
        if (revisionId === null) {
          return;
        }
        const editor = pagedEditorRef.current?.getEditor();
        if (editor?.getCanonicalDocument())
          editor.resolveCanonicalRevisions([revisionId], "accept");
        extractTrackedChanges();
      },
      [extractTrackedChanges, resolveSidebarChangeRevisionId],
    );
    const handleSidebarRejectChange = useCallback(
      (from: number, to: number) => {
        const view = pagedEditorRef.current?.getView();
        if (!view) {
          return;
        }
        const revisionId = resolveSidebarChangeRevisionId(from, to);
        if (revisionId === null) {
          return;
        }
        const editor = pagedEditorRef.current?.getEditor();
        if (editor?.getCanonicalDocument())
          editor.resolveCanonicalRevisions([revisionId], "reject");
        extractTrackedChanges();
      },
      [extractTrackedChanges, resolveSidebarChangeRevisionId],
    );
    const commentsPageWidth =
      history.state?.package.document.finalSectionProperties?.pageWidth;
    // A comments drawer closed while a new comment is pending drops the pending
    // comment, as Escape in its input does.
    const dismissCommentsDrawer = useCallback(() => {
      if (isAddingComment) {
        handleCancelAddComment();
      }
      setPanelOverlay("none");
      setShowCommentsSidebar(false);
      setActiveCommentId(null);
    }, [
      handleCancelAddComment,
      isAddingComment,
      setActiveCommentId,
      setPanelOverlay,
      setShowCommentsSidebar,
    ]);
    // Starting a comment where the comments are a drawer opens the drawer.
    useEffect(() => {
      if (isAddingComment && panelLayout.comments === "drawer") {
        setPanelOverlay("comments");
      }
    }, [isAddingComment, panelLayout.comments, setPanelOverlay]);
    const toggleComments = useCallback(() => {
      if (commentsSurface === "drawer") {
        dismissCommentsDrawer();
        return;
      }
      if (commentsSurface === "column") {
        setShowCommentsSidebar(false);
        setActiveCommentId(null);
        return;
      }
      if (visibleCommentAuthorSet.size === 0) {
        setVisibleCommentAuthors(null);
      }
      setShowCommentsSidebar(true);
      if (layoutWithCommentsOpen().comments === "drawer") {
        setPanelOverlay("comments");
      }
    }, [
      commentsSurface,
      dismissCommentsDrawer,
      layoutWithCommentsOpen,
      setActiveCommentId,
      setPanelOverlay,
      setShowCommentsSidebar,
      setVisibleCommentAuthors,
      visibleCommentAuthorSet.size,
    ]);
    useLayoutEffect(() => {
      commentsPanel.commit((open) => {
        if (open !== commentsOpen) toggleComments();
      });
    });
    const openCommentThreadCount = useMemo(
      () => countOpenCommentThreads(comments),
      [comments],
    );
    const outlineToggle = ((): DocxEditorToolbarProps["outlineToggle"] => {
      if (
        panelLayout.outline !== "drawer" &&
        panelLayout.outline !== "expanded"
      ) {
        return "absent";
      }
      return panelOverlay === "outline" ? "open" : "closed";
    })();

    const commentsSidebarOverlay = useMemo(() => {
      if (commentsSurface === null) {
        return undefined;
      }
      return (
        <Suspense fallback={null}>
          <CommentsSidebar
            surface={commentsSurface}
            onDismiss={dismissCommentsDrawer}
            activeCommentId={activeCommentId}
            comments={visibleComments}
            anchorPositions={anchorPositions}
            pageWidth={
              commentsPageWidth ? Math.round(commentsPageWidth / 15) : 816
            }
            columnStart={panelLayout.commentsColumnStart}
            scrollContainer={scrollContainer}
            onCommentClick={handleCommentClick}
            onCommentResolve={handleCommentResolve}
            onCommentDelete={handleCommentDelete}
            onCommentReply={handleCommentReply}
            onAddComment={handleAddComment}
            onTrackedChangeReply={handleTrackedChangeReply}
            onCancelAddComment={handleCancelAddComment}
            onAcceptChange={handleSidebarAcceptChange}
            onRejectChange={handleSidebarRejectChange}
            isAddingComment={isAddingComment}
            addCommentYPosition={addCommentYPosition}
            topOffset={0}
            zoom={zoom}
          />
        </Suspense>
      );
    }, [
      activeCommentId,
      addCommentYPosition,
      anchorPositions,
      commentsPageWidth,
      handleAddComment,
      handleCancelAddComment,
      handleCommentClick,
      handleCommentDelete,
      handleCommentReply,
      handleCommentResolve,
      handleSidebarAcceptChange,
      handleSidebarRejectChange,
      handleTrackedChangeReply,
      isAddingComment,
      commentsSurface,
      dismissCommentsDrawer,
      panelLayout.commentsColumnStart,
      scrollContainer,
      visibleComments,
      zoom,
    ]);
    const getActiveHfView = useCallback(
      () =>
        activeHfRId
          ? (pagedEditorRef.current?.getHfView(activeHfRId) ?? null)
          : null,
      [activeHfRId],
    );
    const insertActivePageField = useCallback(
      (field: PageField) => {
        if (!activeHfRId) return false;
        return (
          pagedEditorRef.current?.insertHeaderFooterPageField(
            activeHfRId,
            field,
          ) ?? false
        );
      },
      [activeHfRId],
    );
    const handleCanvasMouseDown = useCallback(
      (event: React.MouseEvent<HTMLDivElement>) => {
        containedHandler((e: React.MouseEvent<HTMLDivElement>) => {
          if (e.target !== e.currentTarget) return;
          e.preventDefault();
          pagedEditorRef.current?.focus();
        })(event);
      },
      [],
    );
    const handleOutlineHeadingClick = useCallback((pmPos: number) => {
      pagedEditorRef.current?.scrollToPosition(pmPos);
      let attempts = 0;
      const flash = () => {
        attempts++;
        const container = scrollContainerRef.current;
        if (!container) {
          return;
        }
        const element = container.querySelector<HTMLElement>(
          `.layout-page-content ${paintedStartSelector(pmPos)}`,
        );
        if (element) {
          delete element.dataset["folioOutlineFlash"];
          void element.offsetWidth;
          element.dataset["folioOutlineFlash"] = "";
          return;
        }
        if (attempts < 30) {
          requestAnimationFrame(flash);
        }
      };
      requestAnimationFrame(flash);
    }, []);
    const handleOutlineJump = useCallback(
      ({ id, pmPos }: HeadingInfo) => {
        markHeadingJumped(id);
        handleOutlineHeadingClick(pmPos);
      },
      [handleOutlineHeadingClick, markHeadingJumped],
    );
    const handleTextContextAction = useCallback(
      (action: TextContextAction) => {
        void handleContextMenuAction(action);
      },
      [handleContextMenuAction],
    );
    const getBodyEditorView = useCallback(() => bodyEditorViewRef.current, []);
    const getInteractionContainer = useCallback(() => containerRef.current, []);
    const getContentControlEventRoot = useCallback(() => {
      if (readOnly) {
        return null;
      }
      const root = containerRef.current?.querySelector(".paged-editor__pages");
      return root instanceof HTMLElement ? root : null;
    }, [readOnly]);

    const closeTableProperties = useCallback(
      () => setTablePropsOpen(false),
      [],
    );
    const applyTableProperties = useCallback(
      (props: Parameters<typeof setTableProperties>[0]) => {
        const view = getActiveEditorView();
        if (view) {
          executeEditorCommand(view, setTableProperties(props));
        }
      },
      [getActiveEditorView],
    );
    const closeImagePosition = useCallback(
      () => setImagePositionOpen(false),
      [setImagePositionOpen],
    );
    const closeImageProperties = useCallback(
      () => setImagePropsOpen(false),
      [setImagePropsOpen],
    );
    const closePageSetup = useCallback(() => setShowPageSetup(false), []);
    const closeFootnoteProperties = useCallback(
      () => setFootnotePropsOpen(false),
      [],
    );
    const closeInsertSymbol = useCallback(() => setShowInsertSymbol(false), []);
    const insertSymbol = useCallback(
      (symbol: string): DocumentEditOutcome => {
        const view = getActiveEditorView();
        if (!view) return refuseWithoutEditor(DOCUMENT_EDIT_KIND.insertSymbol);
        return replaceSelectionWithSymbol(view, symbol);
      },
      [getActiveEditorView],
    );
    const imagePropertiesCurrentData = useMemo(
      () => buildImagePropertiesData(state.pmImageContext),
      [state.pmImageContext],
    );
    const { close: closeFindDialog } = findReplace;
    const findReplaceDialog = useMemo(
      () => ({
        state: findReplace.state,
        onClose: () => {
          closeFindDialog();
          resetFindResult();
        },
        onFind: handleFind,
        onQueryChange: handleQueryChange,
        onFindNext: handleFindNext,
        onFindPrevious: handleFindPrevious,
        onReplace: handleReplace,
        onReplaceAll: handleReplaceAll,
        currentSearch: currentFindSearch,
        readOnly,
      }),
      [
        currentFindSearch,
        readOnly,
        closeFindDialog,
        findReplace.state,
        handleFind,
        handleQueryChange,
        handleFindNext,
        handleFindPrevious,
        handleReplace,
        handleReplaceAll,
        resetFindResult,
      ],
    );
    const tablePropertiesDialog = useMemo(() => {
      const table = state.pmTableContext?.table;
      return {
        isOpen: tablePropsOpen,
        onClose: closeTableProperties,
        onApply: applyTableProperties,
        currentProps: table ? expectTableAttrs(table) : undefined,
      };
    }, [
      applyTableProperties,
      closeTableProperties,
      state.pmTableContext,
      tablePropsOpen,
    ]);
    const imagePositionDialog = useMemo(
      () => ({
        isOpen: imagePositionOpen,
        onClose: closeImagePosition,
        onApply: handleApplyImagePosition,
      }),
      [closeImagePosition, handleApplyImagePosition, imagePositionOpen],
    );
    const imagePropertiesDialog = useMemo(
      () => ({
        isOpen: imagePropsOpen,
        onClose: closeImageProperties,
        onApply: handleApplyImageProperties,
        currentData: imagePropertiesCurrentData,
      }),
      [
        closeImageProperties,
        handleApplyImageProperties,
        imagePropertiesCurrentData,
        imagePropsOpen,
      ],
    );
    const finalSectionProperties =
      history.state?.package.document.finalSectionProperties;
    const pageSetupDialog = useMemo(
      () => ({
        isOpen: showPageSetup,
        onClose: closePageSetup,
        onApply: handlePageSetupApply,
        currentProps: finalSectionProperties,
      }),
      [
        closePageSetup,
        finalSectionProperties,
        handlePageSetupApply,
        showPageSetup,
      ],
    );
    const footnotePropertiesDialog = useMemo(
      () => ({
        isOpen: footnotePropsOpen,
        onClose: closeFootnoteProperties,
        onApply: handleApplyFootnoteProperties,
        footnotePr: finalSectionProperties?.footnotePr,
        endnotePr: finalSectionProperties?.endnotePr,
      }),
      [
        closeFootnoteProperties,
        finalSectionProperties,
        footnotePropsOpen,
        handleApplyFootnoteProperties,
      ],
    );
    const closeNumberingValueDialog = useCallback(
      () => setNumberingValueDialogOpen(false),
      [],
    );
    const applyNumberingValue = useCallback(
      (value: number) => {
        const view = getActiveEditorView();
        if (view) {
          executeEditorCommand(view, setNumberingValue(value));
        }
      },
      [getActiveEditorView],
    );
    const numberingValueDialog = useMemo(
      () => ({
        isOpen: numberingValueDialogOpen,
        onClose: closeNumberingValueDialog,
        onApply: applyNumberingValue,
      }),
      [
        applyNumberingValue,
        closeNumberingValueDialog,
        numberingValueDialogOpen,
      ],
    );
    const insertSymbolDialog = useMemo(
      () => ({
        isOpen: showInsertSymbol,
        onClose: closeInsertSymbol,
        onInsert: insertSymbol,
      }),
      [closeInsertSymbol, insertSymbol, showInsertSymbol],
    );

    // Container styles - using overflow: auto so sticky toolbar works
    const containerStyle: CSSProperties = {
      position: "relative",
      display: "flex",
      flexDirection: "column",
      height: "100%",
      width: "100%",
      backgroundColor: "var(--muted)",
      ...style,
    };

    const mainContentStyle: CSSProperties = {
      display: "flex",
      flex: 1,
      minHeight: 0, // Allow flex item to shrink below content size
      minWidth: 0, // Allow flex item to shrink below content width on narrow viewports
      flexDirection: "row",
    };

    // Positioned so the drawers and their scrim cover exactly this row.
    const panelsRowStyle: CSSProperties = {
      position: "relative",
      display: "flex",
      flex: 1,
      minHeight: 0,
      minWidth: 0,
    };

    const editorContainerStyle: CSSProperties = {
      flex: 1,
      minHeight: 0,
      minWidth: 0, // Allow flex item to shrink below content width on narrow viewports
      overflow: "auto", // Sole scroll container — PagedEditor sizes to content
      position: "relative",
    };

    // The toolbar renders the built-in selects and popovers: load them with
    // it, so its placeholder gives way to both at once.
    if (showToolbar && !readOnlyProp) preloadDefaultPrimitives(components);

    const [dialogStatus, setDialogStatus] = useState<
      "idle" | "loaded" | "failed"
    >(() => (loadedPasswordDialog ? "loaded" : "idle"));
    useEffect(() => {
      if (!openingError || loadedPasswordDialog || dialogStatus !== "idle")
        return undefined;
      let active = true;
      void import("./dialogs/PasswordDialog").then(
        ({ default: Dialog }) => {
          loadedPasswordDialog = Dialog;
          if (active) setDialogStatus("loaded");
          return undefined;
        },
        () => {
          if (active) setDialogStatus("failed");
          return undefined;
        },
      );
      return () => {
        active = false;
      };
    }, [openingError, dialogStatus]);
    const retryPasswordLoad = useCallback(() => {
      setDialogStatus("idle");
      const source = documentLoader.manager.passwords.waiting;
      if (source) void documentLoader.manager.loadBuffer(source);
    }, [documentLoader.manager]);
    const closePasswordLoad = useCallback(() => {
      documentLoader.manager.passwords.cancel();
      setOpeningError(undefined);
      setDialogStatus("idle");
    }, [documentLoader.manager]);

    let prompt: React.ReactNode = null;
    const isPasswordDialogLoading =
      Boolean(openingError) && !loadedPasswordDialog && dialogStatus === "idle";
    if (openingError) {
      const Dialog = loadedPasswordDialog;
      if (Dialog) {
        prompt = (
          <Dialog
            error={openingError}
            manager={documentLoader.manager}
            prior={!!history.state}
          />
        );
      } else if (dialogStatus === "failed") {
        prompt = (
          <div role="alert" className="folio-root">
            {t("loadDocumentFailedTitle")}{" "}
            <button type="button" onClick={retryPasswordLoad}>
              {t("tryAgain")}
            </button>{" "}
            <button type="button" onClick={closePasswordLoad}>
              {t("common.closeDialog")}
            </button>
          </div>
        );
      }
    }
    if (prompt && !history.state) return prompt;
    // Render loading state. An open document stays mounted while its
    // successor still needs a password.
    if (
      (state.documentLoad.status === "loading" &&
        (!preserveDocumentWhileLoading || !history.state)) ||
      (isPasswordDialogLoading && !history.state)
    ) {
      return (
        <FolioUIOverridesProvider components={components}>
          <div
            className={`folio-root folio-editor folio-editor-loading ${className}`}
            style={containerStyle}
            data-testid="folio-editor"
          >
            {loadingIndicator || <DefaultLoadingIndicator />}
          </div>
        </FolioUIOverridesProvider>
      );
    }

    // Render error state
    if (state.documentLoad.status === "error") {
      return (
        <FolioUIOverridesProvider components={components}>
          <div
            className={`folio-root folio-editor folio-editor-error ${className}`}
            style={containerStyle}
            data-testid="folio-editor"
          >
            <ParseError message={state.documentLoad.message} />
          </div>
        </FolioUIOverridesProvider>
      );
    }

    // Render placeholder when no document
    if (!history.state) {
      return (
        <FolioUIOverridesProvider components={components}>
          <div
            className={`folio-root folio-editor folio-editor-empty ${className}`}
            style={containerStyle}
            data-testid="folio-editor"
          >
            {placeholder || <DefaultPlaceholder />}
          </div>
        </FolioUIOverridesProvider>
      );
    }

    return (
      <FolioUIOverridesProvider components={components}>
        <ErrorProvider>
          <ErrorBoundary onError={handleEditorError}>
            <div
              ref={containerRef}
              className={`folio-root folio-editor${displayMode !== "all-markup" ? ` folio-root--${displayMode}` : ""}${canEditHeaderFooter ? "" : " folio-no-hf-edit"} ${className}`}
              style={containerStyle}
              data-testid="folio-editor"
              data-folio-format-painter={
                formatPainterMode !== "off" ? "armed" : undefined
              }
            >
              {prompt}
              {protectedView && (
                <div role="status">{t("readOnlyReason.hostReadOnly")}</div>
              )}
              {/* Main content area */}
              <div
                inert={isInitialFitPending}
                style={
                  isInitialFitPending
                    ? { ...mainContentStyle, visibility: "hidden" }
                    : mainContentStyle
                }
              >
                {/* Wrapper for toolbar + scroll container + outline overlay */}
                <div
                  style={{
                    position: "relative",
                    flex: 1,
                    minHeight: 0,
                    minWidth: 0,
                    display: "flex",
                    flexDirection: "column",
                  }}
                >
                  {/* Toolbar - above the scroll container so scrollbar doesn't extend behind it */}
                  {/* Hide toolbar only when readOnly prop is explicitly set (not from viewing mode) */}
                  {showToolbar && !readOnlyProp && (
                    <div
                      ref={toolbarFrameRef}
                      className="z-50 shrink-0 p-2 [background:var(--doc-canvas-surface)]"
                    >
                      <DeferredToolbar
                        components={components}
                        enableShortcuts={false}
                        currentFormatting={state.selectionFormatting}
                        onFormat={handleFormat}
                        onUndo={undoActiveEditor}
                        onRedo={redoActiveEditor}
                        canUndo={activeHistoryAvailability.canUndo}
                        canRedo={activeHistoryAvailability.canRedo}
                        theme={history.state.package.theme || theme || null}
                        fontFamilies={fontFamilies}
                        showZoomControl={showZoomControl}
                        zoom={zoom}
                        onZoomChange={setZoomWithViewportAnchor}
                        rulerVisible={rulerVisible}
                        onToggleRuler={toggleRuler}
                        editorRef={editorContentRef}
                        onRefocusEditor={focusActiveEditor}
                        formatPainterActive={formatPainterMode !== "off"}
                        onFormatPainter={handleFormatPainter}
                        onImageWrapType={handleImageWrapType}
                        onImageTransform={handleImageTransform}
                        onOpenImageProperties={handleOpenImageProperties}
                        onTableAction={handleTableAction}
                        onInsertImage={onInsertImage}
                        onInsertTable={onInsertTable}
                        showTableInsert={showTableInsert}
                        onInsertPageBreak={onInsertPageBreak}
                        onInsertTOC={onInsertTOC}
                        onInsertSymbol={handleOpenInsertSymbol}
                        onInsertLink={openLinkDialog}
                        onAddComment={handleToolbarComment}
                        canAddComment={floatingCommentBtn !== null}
                        outlineToggle={outlineToggle}
                        onToggleOutline={toggleOutlineOverlay}
                        commentsShown={commentsSurface !== null}
                        commentCount={openCommentThreadCount}
                        onToggleComments={toggleComments}
                        showReviewControls={showReviewControls}
                        readOnly={toolbarReadOnly}
                        trackChangesOn={trackChangesOn}
                        toggleTrackChanges={toggleTrackChanges}
                        displayMode={displayMode}
                        displayModeItems={displayModeItems}
                        handleDisplayModeChange={handleDisplayModeChange}
                        commentsCount={comments.length}
                        showCommentsSidebar={showCommentsSidebar}
                        commentVisibilityLabel={commentVisibilityLabel}
                        allCommentAuthorsVisible={allCommentAuthorsVisible}
                        handleAllCommentAuthorsCheckedChange={
                          handleAllCommentAuthorsCheckedChange
                        }
                        hideAllCommentAuthors={hideAllCommentAuthors}
                        commentAuthors={commentAuthors}
                        visibleCommentAuthorSet={visibleCommentAuthorSet}
                        setCommentAuthorVisible={setCommentAuthorVisible}
                        hasTrackedChanges={hasTrackedChanges}
                        activeTrackedChange={state.activeTrackedChange}
                        isInMainText={isInMainText}
                        handleAcceptActiveChange={handleAcceptActiveChange}
                        handleRejectActiveChange={handleRejectActiveChange}
                        handlePreviousChange={handlePreviousChange}
                        handleNextChange={handleNextChange}
                        {...(history.state.package.styles?.styles
                          ? {
                              documentStyles:
                                history.state.package.styles.styles,
                            }
                          : {})}
                        {...(state.pmImageContext
                          ? { imageContext: state.pmImageContext }
                          : {})}
                        {...(state.pmTableContext
                          ? { tableContext: state.pmTableContext }
                          : {})}
                      >
                        {toolbarChildren}
                      </DeferredToolbar>
                    </div>
                  )}

                  {/* Panels row: the outline track, then the scroll container
                    (page + comments gutter). Drawers open over it. */}
                  <div
                    ref={attachPanelsRow}
                    className="folio-panels-row"
                    style={panelsRowStyle}
                    data-folio-panel-tier={panelLayout.tier}
                    data-folio-outline={panelLayout.outline}
                    data-folio-comments={panelLayout.comments}
                  >
                    {panelLayout.outline !== "none" &&
                      panelLayout.outline !== "drawer" && (
                        <Suspense fallback={outlinePlaceholder}>
                          <DocumentOutline
                            headings={visibleOutlineHeadings}
                            available
                            outlineDepth={outlineDepth}
                            onOutlineDepthChange={handleOutlineDepthChange}
                            scrollContainerRef={scrollContainerRef}
                            docSize={
                              internalEditor?.readCurrentState()?.doc.content
                                .size ?? 0
                            }
                            activeId={activeHeadingId}
                            onJump={handleOutlineJump}
                            surface={panelLayout.outline}
                            width={panelLayout.outlineTrackWidth}
                            expanded={panelOverlay === "outline"}
                            onExpand={toggleOutlineOverlay}
                            {...(panelLayout.outline === "expanded"
                              ? { onClose: closePanelOverlay }
                              : {})}
                          />
                        </Suspense>
                      )}
                    {/* Editor container - this is the scroll container (toolbar is above, not inside) */}
                    <div
                      ref={attachScrollContainer}
                      style={editorContainerStyle}
                      data-folio-scroll=""
                      onScroll={handleEditorScroll}
                    >
                      {/* Horizontal ruler — sticky-top, centered over the page so it
                      scrolls horizontally with the document. paddingRight biases
                      the centered ruler left by the comments gutter the panel
                      layout reserved, so it tracks the page it shifts. */}
                      {rulerVisible && !readOnly && (
                        <div
                          data-testid="folio-horizontal-ruler"
                          style={{
                            position: "sticky",
                            top: 0,
                            zIndex: 20,
                            display: "flex",
                            justifyContent: "center",
                            flexShrink: 0,
                            paddingBlock: 4,
                            paddingLeft: 20,
                            paddingRight: 20 + panelLayout.commentsGutter,
                            minWidth:
                              twipsToPixels(
                                effectiveSectionProperties?.pageWidth ?? 12240,
                              ) *
                                zoom +
                              40 +
                              panelLayout.commentsGutter,
                            background: "var(--doc-canvas-surface)",
                            transition: "padding 0.2s ease",
                          }}
                        >
                          <Suspense fallback={horizontalRulerPlaceholder}>
                            <HorizontalRuler
                              sectionProps={effectiveSectionProperties ?? null}
                              zoom={zoom}
                              unit={rulerUnit}
                              editable={!readOnly}
                              onLeftMarginChange={handleLeftMarginChange}
                              onRightMarginChange={handleRightMarginChange}
                              indentLeft={state.paragraphIndentLeft}
                              indentRight={state.paragraphIndentRight}
                              onIndentLeftChange={handleIndentLeftChange}
                              onIndentRightChange={handleIndentRightChange}
                              firstLineIndent={state.paragraphFirstLineIndent}
                              hangingIndent={state.paragraphHangingIndent}
                              onFirstLineIndentChange={
                                handleFirstLineIndentChange
                              }
                              tabStops={state.paragraphTabs}
                              onTabStopRemove={handleTabStopRemove}
                            />
                          </Suspense>
                        </div>
                      )}
                      {/* Editor content wrapper */}
                      <div
                        style={{
                          display: "flex",
                          flex: 1,
                          minHeight: 0,
                          position: "relative",
                        }}
                      >
                        {/* Editor content area */}
                        {/* oxlint-disable-next-line jsx-a11y/no-static-element-interactions -- editor canvas; mouse handlers delegate focus to the child contenteditable, not an interactive control */}
                        <div
                          ref={attachEditorContent}
                          style={{ position: "relative", flex: 1, minWidth: 0 }}
                          onMouseDown={handleCanvasMouseDown}
                          onContextMenu={handleEditorContextMenu}
                        >
                          {/* Vertical ruler — sits at the editor content's left edge
                          (left:0), in the far-left gutter clear of the centered
                          page; it deliberately does not track page-centering, per
                          the word-processor gutter convention. paddingTop keeps the
                          ruler's zero aligned with the first page's top edge across
                          zoom levels. */}
                          {rulerVisible && !readOnly && (
                            <div
                              style={{
                                position: "absolute",
                                left: 0,
                                top: 0,
                                zIndex: 20,
                                paddingTop: VIEWPORT_PADDING_TOP * zoom,
                              }}
                            >
                              <Suspense fallback={null}>
                                <VerticalRuler
                                  sectionProps={
                                    effectiveSectionProperties ?? null
                                  }
                                  zoom={zoom}
                                  unit={rulerUnit}
                                  editable={!readOnly}
                                  onTopMarginChange={handleTopMarginChange}
                                  onBottomMarginChange={
                                    handleBottomMarginChange
                                  }
                                />
                              </Suspense>
                            </div>
                          )}
                          <PagedEditor
                            accessibleName={accessibleName}
                            ref={attachPagedEditor}
                            document={history.state}
                            historyShortcuts={historyShortcuts}
                            {...(onCanonicalHistory === undefined
                              ? {}
                              : { onCanonicalHistory })}
                            {...(onCanonicalHistoryDrop === undefined
                              ? {}
                              : { onCanonicalHistoryDrop })}
                            {...(onCanonicalPasteWarnings === undefined
                              ? {}
                              : { onCanonicalPasteWarnings })}
                            documentIO={documentIO}
                            documentIdentity={loadedDocumentIdentity}
                            markupView={displayMode}
                            showCommentHighlights={showCommentHighlights}
                            altChunkMarkerText={t("contentNotDisplayed")}
                            {...(fonts !== undefined ? { fonts } : {})}
                            theme={history.state.package.theme || theme || null}
                            hasTitlePg={hasTitlePg}
                            headerContent={headerContent}
                            footerContent={footerContent}
                            firstPageHeaderContent={firstPageHeaderContent}
                            firstPageFooterContent={firstPageFooterContent}
                            headerContentRId={activeHeaderRId}
                            footerContentRId={activeFooterRId}
                            firstPageHeaderContentRId={activeFirstHeaderRId}
                            firstPageFooterContentRId={activeFirstFooterRId}
                            onHeaderFooterDoubleClick={
                              handleHeaderFooterStoryOpen
                            }
                            hfEditMode={
                              canEditHeaderFooter ? hfEditPosition : null
                            }
                            activeHeaderFooterPageNumber={hfEditPageNumber}
                            activeHeaderFooterRId={
                              canEditHeaderFooter ? activeHfRId : null
                            }
                            onBodyClick={handleBodyClick}
                            onActiveNoteStoryChange={
                              handleActiveNoteStoryChange
                            }
                            zoom={zoom}
                            {...(pageRenderer === undefined
                              ? {}
                              : { pageRenderer })}
                            showMarginGuides={showMarginGuides}
                            {...(marginGuideColor !== undefined
                              ? { marginGuideColor }
                              : {})}
                            readOnly={readOnly}
                            onDocumentChange={applyDocumentChange}
                            onUnreportedChange={handleUnreportedChange}
                            takeUnreportedRef={takeUnreportedRef}
                            extensionManager={extensionManager}
                            suggestionModeActive={editingMode === "suggesting"}
                            suggestionAuthor={author}
                            {...(onCopy !== undefined ? { onCopy } : {})}
                            {...(onCut !== undefined ? { onCut } : {})}
                            {...(onPaste !== undefined ? { onPaste } : {})}
                            {...(onReadonlyEditAttempt !== undefined
                              ? {
                                  onReadOnlyEditAttempt:
                                    notifyReadonlyEditAttempt,
                                }
                              : {})}
                            onSelectionChange={handlePagedSelectionChange}
                            {...(onSelectionTextChange !== undefined
                              ? { onSelectionTextChange }
                              : {})}
                            {...(onOpeningPreview ? { onOpeningPreview } : {})}
                            onEditorViewReady={handleBodyViewReady}
                            getInteractionContainer={getInteractionContainer}
                            externalPlugins={editorPlugins}
                            showTemplateDirectives={showTemplateDirectives}
                            {...(canonicalRoom !== undefined
                              ? { canonicalRoom }
                              : {})}
                            onHyperlinkClick={handleHyperlinkClick}
                            onContextMenu={handleContextMenu}
                            pageEndGutter={panelLayout.commentsGutter}
                            anchorPositionMode="comments"
                            anonymizationTerms={anonymizationTerms}
                            derivedFields={derivedFields}
                            onAnonymizationMatchesChange={
                              onAnonymizationMatchesChange
                            }
                            onAnonymizationTermClick={onAnonymizationTermClick}
                            onAutocompleteChange={onAutocompleteChange}
                            selectedAnonymizationCanonical={
                              selectedAnonymizationCanonical
                            }
                            anonymizationSelectionSeq={
                              anonymizationSelectionSeq
                            }
                            {...(showCommentsSidebar
                              ? { onAnchorPositionsChange: setAnchorPositions }
                              : {})}
                            onPagesLayout={handlePagesLayout}
                            onError={handleEditorError}
                            scrollContainerRef={scrollContainerRef}
                            sidebarOverlay={commentsSidebarOverlay}
                          />

                          {/* Floating "add comment" button — appears on right edge of page at selection */}
                          {floatingCommentBtn !== null &&
                            !hfEditPosition &&
                            !activeNoteStory &&
                            !isAddingComment &&
                            !readOnly && (
                              <Tooltip
                                content="Add comment"
                                side="bottom"
                                delayMs={300}
                              >
                                <button
                                  type="button"
                                  aria-label="Add comment"
                                  // Cancelling mousedown keeps the selection
                                  // the comment anchors to; the action runs
                                  // on click so Enter, Space and assistive
                                  // technology reach it too.
                                  onMouseDown={(e) => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                  }}
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    const view =
                                      pagedEditorRef.current?.getView();
                                    const safeRange =
                                      view && view === getActiveEditorView()
                                        ? resolveCommentCreationRange(
                                            view.state.selection,
                                            floatingCommentBtn,
                                          )
                                        : null;
                                    if (!safeRange) {
                                      setCommentSelectionRange(null);
                                      setFloatingCommentBtn(null);
                                      return;
                                    }
                                    startCommentDraft(
                                      safeRange,
                                      floatingCommentBtn.top,
                                    );
                                  }}
                                  style={{
                                    position: "absolute",
                                    top: floatingCommentBtn.top,
                                    left: floatingCommentBtn.left,
                                    transform: "translate(-50%, -50%)",
                                    zIndex: 50,
                                    width: 28,
                                    height: 28,
                                    borderRadius: 6,
                                    border: "1px solid var(--doc-border)",
                                    backgroundColor: "var(--doc-page)",
                                    color: "var(--doc-text-muted)",
                                    cursor: "pointer",
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    boxShadow: "0 2px 8px var(--doc-border)",
                                    transition:
                                      "background-color 0.15s, box-shadow 0.15s",
                                  }}
                                  onMouseOver={(e) => {
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.backgroundColor =
                                      "rgba(26, 115, 232, 0.08)";
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.boxShadow =
                                      "0 1px 4px rgba(26, 115, 232, 0.3)";
                                  }}
                                  onFocus={(e) => {
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.backgroundColor =
                                      "rgba(26, 115, 232, 0.08)";
                                  }}
                                  onMouseOut={(e) => {
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.backgroundColor =
                                      "var(--doc-canvas, #fff)";
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.boxShadow =
                                      "0 1px 3px rgba(60,64,67,0.2)";
                                  }}
                                  onBlur={(e) => {
                                    (
                                      e.currentTarget as HTMLButtonElement
                                    ).style.backgroundColor =
                                      "var(--doc-canvas, #fff)";
                                  }}
                                >
                                  <SquarePenIcon size={16} />
                                </button>
                              </Tooltip>
                            )}

                          {/* Inline Header/Footer Editor — positioned over the target area */}
                          {canEditHeaderFooter &&
                            hfEditPosition &&
                            (() => {
                              const activeHf = (() => {
                                if (hfEditIsFirstPage) {
                                  return (() => {
                                    if (hfEditPosition === "header") {
                                      return firstPageHeaderContent;
                                    }
                                    return firstPageFooterContent;
                                  })();
                                }
                                if (hfEditPosition === "header") {
                                  return headerContent;
                                }
                                return footerContent;
                              })();
                              if (!activeHf) {
                                return null;
                              }
                              const parentEl = editorContentElement;
                              if (!parentEl) {
                                return null;
                              }
                              return (
                                <InlineHeaderFooterEditor
                                  ref={hfEditorRef}
                                  position={hfEditPosition}
                                  targetSelector={headerFooterPageSelector(
                                    hfEditPosition,
                                    hfEditPageNumber,
                                  )}
                                  parentElement={parentEl}
                                  getActiveView={getActiveHfView}
                                  insertField={insertActivePageField}
                                  onClose={handleBodyClick}
                                  onRemove={handleRemoveHeaderFooter}
                                />
                              );
                            })()}
                        </div>
                      </div>
                      {/* end editor flex wrapper */}
                    </div>
                    {/* end scroll container */}

                    {commentsSurface === "drawer" && (
                      <PanelScrim onDismiss={dismissCommentsDrawer} />
                    )}
                  </div>
                  {/* end panels row */}

                  {/* Page indicator — next to scrollbar while scrolling */}
                  {scrollPageInfo.totalPages > 1 && (
                    <div
                      style={{
                        position: "absolute",
                        right: 24,
                        top: "50%",
                        transform: "translateY(-50%)",
                        backgroundColor: "var(--doc-text)",
                        color: "var(--doc-page)",
                        padding: "6px 12px",
                        borderRadius: "4px",
                        fontSize: "12px",
                        fontWeight: 500,
                        whiteSpace: "nowrap",
                        pointerEvents: "none",
                        zIndex: 1000,
                        opacity: scrollPageInfo.visible ? 1 : 0,
                        transition: "opacity 0.3s ease",
                        userSelect: "none",
                      }}
                      aria-live="polite"
                      role="status"
                    >
                      {t("viewer.pageOfTotal", {
                        current: String(scrollPageInfo.currentPage),
                        total: String(scrollPageInfo.totalPages),
                      })}
                    </div>
                  )}
                </div>
                {/* end wrapper for scroll container + outline */}
              </div>
              {isInitialFitPending && (
                <div
                  style={{
                    position: "absolute",
                    inset: 0,
                    display: "flex",
                    flexDirection: "column",
                  }}
                >
                  {loadingIndicator || <DefaultLoadingIndicator />}
                </div>
              )}

              {/* Hyperlink popup */}
              {hyperlinkPopupData && (
                <Suspense fallback={null}>
                  <HyperlinkPopup
                    data={hyperlinkPopupData}
                    onNavigate={handleHyperlinkPopupNavigate}
                    onCopy={handleHyperlinkPopupCopy}
                    onEdit={handleHyperlinkPopupEdit}
                    onRemove={handleHyperlinkPopupRemove}
                    onClose={handleHyperlinkPopupClose}
                    readOnly={readOnly}
                  />
                </Suspense>
              )}

              {/* Right-click context menu */}
              {contextMenu.isOpen && (
                <Suspense fallback={null}>
                  <TextContextMenu
                    isOpen={contextMenu.isOpen}
                    position={contextMenu.position}
                    hasSelection={contextMenu.hasSelection}
                    isEditable={!readOnly}
                    items={contextMenuItems}
                    onAction={handleTextContextAction}
                    onClose={handleContextMenuClose}
                  />
                </Suspense>
              )}

              {/* Dropdown / date pickers for content controls */}
              <Suspense fallback={null}>
                <ContentControlWidgetsOverlay
                  getEventRoot={getContentControlEventRoot}
                  getEditorView={getBodyEditorView}
                />
              </Suspense>

              {/* Toast notifications */}
              {/* Toast notifications provided by host app */}

              <DocxEditorDialogs
                findReplace={findReplaceDialog}
                tableProperties={tablePropertiesDialog}
                imagePosition={imagePositionDialog}
                imageProperties={imagePropertiesDialog}
                pageSetup={pageSetupDialog}
                footnoteProperties={footnotePropertiesDialog}
                insertSymbol={insertSymbolDialog}
                insertLink={linkDialog}
                setNumberingValue={numberingValueDialog}
              />
              {/* InlineHeaderFooterEditor is rendered inside the editor content area (position:relative div) */}
              {/* Hidden file input for image insertion */}
              <input
                ref={imageInputRef}
                type="file"
                accept="image/*"
                style={{ display: "none" }}
                onChange={handleImageFileChange}
              />
            </div>
          </ErrorBoundary>
        </ErrorProvider>
      </FolioUIOverridesProvider>
    );
  },
);
/* eslint-enable prefer-arrow-callback */

/**
 * DocxEditor - Complete DOCX editor component
 */
export const DocxEditor: ForwardRefExoticComponent<
  DocxEditorProps & RefAttributes<DocxEditorRef>
> = DocxEditorComponent;

// ============================================================================
// EXPORTS
// ============================================================================
