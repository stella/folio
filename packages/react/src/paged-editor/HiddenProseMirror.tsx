import {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
} from "react";
import type {
  CSSProperties,
  ForwardRefExoticComponent,
  RefAttributes,
} from "react";

/**
 * HiddenProseMirror Component
 *
 * Off-screen ProseMirror instance that owns all keyboard input and state
 * while the paginated layout engine handles visual output. Responsibilities:
 *
 * - Keyboard input handling
 * - Selection state management
 * - Accessibility (semantic document structure for screen readers)
 * - ProseMirror transaction processing
 *
 * Visibility approach: The editor is moved off-viewport with position:fixed
 * and rendered transparent so it can still receive focus and remain part of
 * the accessibility tree. Content width is kept in sync with the document
 * so that ProseMirror's internal measurements stay valid.
 */
import type { EditorState, Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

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
import type { HiddenEditorApi } from "@stll/folio-core/controller/hiddenEditorApi";
import {
  createHiddenEditorManager,
  type HiddenEditorManager,
  type HiddenEditorTransactionUpdate,
  type HiddenProseMirrorRemoteSelection,
} from "@stll/folio-core/controller/hiddenEditorManager";
import type { LaidOutFlow } from "@stll/folio-core/fields/flowPlaces";
import { HIDDEN_EDITOR_WRAPPER_CLASS } from "@stll/folio-core/layout-bridge/dom/imeCaretAnchor";
import type { HistoryShortcutOwner } from "@stll/folio-core/prosemirror/extensions/core/historyCommands";
import type { ExtensionManager } from "@stll/folio-core/prosemirror/extensions/ExtensionManager";
import type { CanonicalRefusalGround } from "@stll/folio-core/types/canonicalCapabilities";
import type { StyleDefinitions, Theme } from "@stll/folio-core/types/document";
import type {
  DeepReadonly,
  ReadonlyDocument,
} from "@stll/folio-core/types/documentModel";
import type { FolioDerivedFields } from "@stll/folio-core/types/fields";
// Import ProseMirror CSS
import "prosemirror-view/style/prosemirror.css";

import "../styles/prosemirror-layer.css";

export type { HiddenProseMirrorRemoteSelection } from "@stll/folio-core/controller/hiddenEditorManager";
export { createHiddenEditorState } from "@stll/folio-core/controller/hiddenEditorManager";

const EMPTY_EXTERNAL_PLUGINS: Plugin[] = [];

// ============================================================================
// TYPES
// ============================================================================

export type HiddenProseMirrorProps = {
  /** The document model to edit; the editor reads it and never writes it. */
  document: ReadonlyDocument | null;
  /** Who answers the undo and redo keys; the editor when unset. */
  historyShortcuts?: HistoryShortcutOwner;
  suggestionModeActive?: boolean;
  suggestionAuthor?: string;
  onSessionRefusal?: (
    reason: string,
    ground: CanonicalRefusalGround,
    error?: Error,
  ) => void;
  /**
   * Identity of the loaded document (same across internal edits, distinct per
   * load); a change means an external load and resets the editor state.
   */
  documentIdentity: string;
  /** Document styles for style resolution */
  styles?: DeepReadonly<StyleDefinitions> | null;
  /** Theme for styling */
  theme?: DeepReadonly<Theme> | null;
  /** Width in pixels (should match document content width) */
  widthPx?: number;
  /** Whether the editor is read-only */
  readOnly?: boolean;
  /** Callback when document changes via transaction */
  onTransaction?: (update: HiddenEditorTransactionUpdate) => void;
  /**
   * A canonical composition changed what the view shows without a document
   * change (its provisional text, or its end): lay the live view out again.
   */
  onCanonicalCompositionLayout?: () => void;
  /** The embedded-font families the painter resolves runs with. */
  getEmbeddedFontFamilyMap?: () => ReadonlyMap<string, string> | undefined;
  /** Latest finished layout for page-dependent field updates. */
  getLaidOutFlow?: () => LaidOutFlow | null;
  /** Fields whose display text the host derives. */
  derivedFields?: FolioDerivedFields | undefined;
  /** Callback when selection changes */
  onSelectionChange?: (state: EditorState) => void;
  /** External ProseMirror plugins */
  externalPlugins?: Plugin[];
  /** Terms the editor highlights in the shown text. */
  anonymizationTerms?: readonly FolioAnonymizationTerm[] | undefined;
  /** The room the session joins. */
  canonicalRoom?: CanonicalRoomCollaboration | undefined;
  onRemoteSelectionsChange?:
    ((selections: HiddenProseMirrorRemoteSelection[]) => void) | undefined;
  /** Extension manager for plugins/schema/commands (optional — falls back to default) */
  extensionManager?: ExtensionManager;
  /** Callback when EditorView is ready */
  onEditorViewReady?: (view: EditorView) => void;
  /** A canonical commit was published, with what it did to the undo history. */
  onCanonicalHistory?: (effect: CanonicalHistoryEffect) => void;
  /** A peer's edit dropped local history steps. */
  onCanonicalHistoryDrop?: (drop: CanonicalHistoryDrop) => void;
  /** A paste put something else in place of content it could not keep. */
  onCanonicalPasteWarnings?: (
    warnings: readonly CanonicalPasteWarning[],
  ) => void;
  /** Callback when EditorView is destroyed */
  onEditorViewDestroy?: () => void;
  /** Intercept key events before ProseMirror processes them. Return true to prevent PM handling. */
  onKeyDown?: (view: EditorView, event: KeyboardEvent) => boolean;
  /** Fires when the editor receives a copy event. */
  onCopy?: () => void;
  /** Fires when an editable editor receives a cut event. */
  onCut?: () => void;
  /** Fires when an editable editor receives a paste event. */
  onPaste?: () => void;
  /** Callback when a readonly user action would mutate the document. */
  onReadOnlyEditAttempt?: () => void;
  /**
   * When true (and no canonicalRoom is active), external document syncs defer
   * `new EditorView` until `ensureView()` is called; pre-paint layout calls
   * `prepareSession()` and `ensureView()` reuses that seeded session and state.
   */
  deferView?: boolean;
  /** Outer editor container for capture-phase deferred view mount listeners. */
  getInteractionContainer?: () => EventTarget | null;
};

export type HiddenProseMirrorRef = HiddenEditorApi & {
  /** Internal composition availability for deferred document notifications. */
  isCanonicalComposing: () => boolean;
  /** Draw the view's text again with the painter's current font context. */
  refreshFonts: () => void;
  /** The canonical session's own document, read without a copy. */
  readCanonicalDocument: () => ReadonlyDocument | null;
  /** The same without a word still being composed, which the other refuses. */
  readCommittedDocument: () => ReadonlyDocument | null;
  /** Seed the canonical session and initial EditorState without mounting EditorView. */
  prepareSession: () => EditorState | null;
  /** Signal that the first painted page is committed. */
  notifyFirstPaint: (stage: FirstPaintStage) => void;
  /** Signal that initial layout failed so the deferred view mounts immediately. */
  notifyLayoutFailed: () => void;
  /** Get the off-screen host element. */
  getHostElement: () => HTMLElement | null;
};

// ============================================================================
// STYLES
// ============================================================================

/**
 * Hidden wrapper styles - visually hidden, focus-safe scroll isolation.
 *
 * The focused ProseMirror contenteditable can ask the browser to reveal its
 * caret. Keeping it inside a tiny overflow-hidden fixed wrapper confines that
 * native scroll work to the wrapper instead of the visible document viewport.
 */
const HIDDEN_WRAPPER_STYLES: CSSProperties = {
  position: "fixed",
  left: "-9999px",
  top: "0",
  width: "1px",
  height: "1px",
  overflow: "hidden",
  opacity: 0,
  zIndex: -1,
  pointerEvents: "none",
  contain: "layout paint",
  overflowAnchor: "none",
  // Don't set aria-hidden - the inner editor remains the accessible document.
};

/**
 * Hidden host styles - full document-width PM mount inside the isolated wrapper.
 */
const HIDDEN_HOST_STYLES: CSSProperties = {
  position: "absolute",
  left: "0",
  top: "0",
  userSelect: "none",
  overflowAnchor: "none",
  // Don't use visibility:hidden - the editor must remain focusable.
};

// ============================================================================
// COMPONENT
// ============================================================================

/**
 * HiddenProseMirror - Off-screen ProseMirror editor for keyboard input
 */
export const HiddenProseMirror: ForwardRefExoticComponent<
  HiddenProseMirrorProps & RefAttributes<HiddenProseMirrorRef>
> = forwardRef<HiddenProseMirrorRef, HiddenProseMirrorProps>((props, ref) => {
  const {
    document,
    documentIdentity,
    historyShortcuts = "editor",
    suggestionModeActive = false,
    suggestionAuthor = "User",
    onSessionRefusal,
    styles,
    theme: _theme,
    widthPx = 612, // Default Letter width at 72dpi
    readOnly = false,
    onTransaction,
    onCanonicalCompositionLayout,
    getEmbeddedFontFamilyMap,
    getLaidOutFlow,
    onSelectionChange,
    externalPlugins = EMPTY_EXTERNAL_PLUGINS,
    anonymizationTerms,
    derivedFields,
    canonicalRoom,
    extensionManager,
    onEditorViewReady,
    onCanonicalHistory,
    onCanonicalHistoryDrop,
    onCanonicalPasteWarnings,
    onEditorViewDestroy,
    onKeyDown,
    onCopy,
    onCut,
    onPaste,
    onReadOnlyEditAttempt,
    onRemoteSelectionsChange,
    deferView = false,
    getInteractionContainer,
  } = props;

  // Refs
  const hostRef = useRef<HTMLDivElement>(null);
  // Manager-input refs: the framework-agnostic view manager reads these via
  // accessor functions, so it always sees the latest committed value.
  const readOnlyRef = useRef(readOnly);
  const historyShortcutsRef = useRef(historyShortcuts);
  const suggestionModeActiveRef = useRef(suggestionModeActive);
  const suggestionAuthorRef = useRef(suggestionAuthor);
  const onSessionRefusalRef = useRef(onSessionRefusal);
  const documentRef = useRef(document);
  const documentIdentityRef = useRef(documentIdentity);
  const stylesRef = useRef(styles);
  const extensionManagerRef = useRef(extensionManager);
  const externalPluginsRef = useRef(externalPlugins);
  const anonymizationTermsRef = useRef(anonymizationTerms);
  const derivedFieldsRef = useRef(derivedFields);
  const canonicalRoomRef = useRef(canonicalRoom);
  const deferViewRef = useRef(deferView);
  const getInteractionContainerRef = useRef(getInteractionContainer);

  // Store callbacks in refs to avoid dependency array issues that cause infinite loops
  // when the parent component passes unstable callback references
  const onTransactionRef = useRef(onTransaction);
  const onCanonicalCompositionLayoutRef = useRef(onCanonicalCompositionLayout);
  const getEmbeddedFontFamilyMapRef = useRef(getEmbeddedFontFamilyMap);
  const getLaidOutFlowRef = useRef(getLaidOutFlow);
  const onSelectionChangeRef = useRef(onSelectionChange);
  const onEditorViewReadyRef = useRef(onEditorViewReady);
  const onCanonicalHistoryRef = useRef(onCanonicalHistory);
  const onCanonicalHistoryDropRef = useRef(onCanonicalHistoryDrop);
  const onCanonicalPasteWarningsRef = useRef(onCanonicalPasteWarnings);
  const onEditorViewDestroyRef = useRef(onEditorViewDestroy);
  const onKeyDownRef = useRef(onKeyDown);
  const onCopyRef = useRef(onCopy);
  const onCutRef = useRef(onCut);
  const onPasteRef = useRef(onPaste);
  const onReadOnlyEditAttemptRef = useRef(onReadOnlyEditAttempt);
  const onRemoteSelectionsChangeRef = useRef(onRemoteSelectionsChange);

  // The off-screen EditorView lifecycle (create/destroy, editorProps, and the
  // external-document / editable sync) lives in the framework-agnostic manager;
  // this component keeps the input refs and its effects (which decide *when* to
  // act) and drives the manager through its methods. Created once, like the
  // layout scheduler in PagedEditor.
  const managerRef = useRef<HiddenEditorManager | null>(null);
  useLayoutEffect(() => {
    // Keep refs in sync
    readOnlyRef.current = readOnly;
    historyShortcutsRef.current = historyShortcuts;
    suggestionModeActiveRef.current = suggestionModeActive;
    suggestionAuthorRef.current = suggestionAuthor;
    onSessionRefusalRef.current = onSessionRefusal;
    stylesRef.current = styles;
    extensionManagerRef.current = extensionManager;
    externalPluginsRef.current = externalPlugins;
    anonymizationTermsRef.current = anonymizationTerms;
    derivedFieldsRef.current = derivedFields;
    onTransactionRef.current = onTransaction;
    onCanonicalCompositionLayoutRef.current = onCanonicalCompositionLayout;
    getEmbeddedFontFamilyMapRef.current = getEmbeddedFontFamilyMap;
    getLaidOutFlowRef.current = getLaidOutFlow;
    onSelectionChangeRef.current = onSelectionChange;
    onEditorViewReadyRef.current = onEditorViewReady;
    onCanonicalHistoryRef.current = onCanonicalHistory;
    onCanonicalHistoryDropRef.current = onCanonicalHistoryDrop;
    onCanonicalPasteWarningsRef.current = onCanonicalPasteWarnings;
    onEditorViewDestroyRef.current = onEditorViewDestroy;
    onKeyDownRef.current = onKeyDown;
    onCopyRef.current = onCopy;
    onCutRef.current = onCut;
    onPasteRef.current = onPaste;
    onReadOnlyEditAttemptRef.current = onReadOnlyEditAttempt;
    onRemoteSelectionsChangeRef.current = onRemoteSelectionsChange;
    canonicalRoomRef.current = canonicalRoom;
    deferViewRef.current = deferView;
    getInteractionContainerRef.current = getInteractionContainer;

    // Keep document ref in sync
    documentRef.current = document;
    documentIdentityRef.current = documentIdentity;
    if (managerRef.current === null) {
      managerRef.current = createHiddenEditorManager({
        getHost: () => hostRef.current,
        getDocument: () => documentRef.current,
        getStyles: () => stylesRef.current,
        getExtensionManager: () => extensionManagerRef.current,
        getExternalPlugins: () => externalPluginsRef.current,
        getAnonymizationTerms: () =>
          anonymizationTermsRef.current ?? NO_ANONYMIZATION_TERMS,
        getDerivedFields: () => derivedFieldsRef.current,
        getCanonicalRoom: () => canonicalRoomRef.current,
        getReadOnly: () => readOnlyRef.current,
        getHistoryShortcuts: () => historyShortcutsRef.current,
        onCanonicalHistory: (effect) => onCanonicalHistoryRef.current?.(effect),
        onCanonicalHistoryDrop: (drop) =>
          onCanonicalHistoryDropRef.current?.(drop),
        onCanonicalPasteWarnings: (warnings) =>
          onCanonicalPasteWarningsRef.current?.(warnings),
        getEditingMode: () =>
          suggestionModeActiveRef.current ? "suggesting" : "editing",
        getSuggestionAuthor: () => suggestionAuthorRef.current,
        onSessionRefusal: (reason, ground, error) =>
          onSessionRefusalRef.current?.(reason, ground, error),
        getDocumentIdentity: () => documentIdentityRef.current,
        getDocumentContext: () => documentRef.current,
        onTransaction: (update) => onTransactionRef.current?.(update),
        onCanonicalCompositionLayout: () =>
          onCanonicalCompositionLayoutRef.current?.(),
        getEmbeddedFontFamilyMap: () => getEmbeddedFontFamilyMapRef.current?.(),
        getLaidOutFlow: () => getLaidOutFlowRef.current?.() ?? null,
        onSelectionChange: (state) => onSelectionChangeRef.current?.(state),
        onKeyDown: (view, event) =>
          onKeyDownRef.current?.(view, event) ?? false,
        onCopy: () => onCopyRef.current?.(),
        onCut: () => onCutRef.current?.(),
        onPaste: () => onPasteRef.current?.(),
        onReadOnlyEditAttempt: () => onReadOnlyEditAttemptRef.current?.(),
        onEditorViewReady: (view) => onEditorViewReadyRef.current?.(view),
        onEditorViewDestroy: () => onEditorViewDestroyRef.current?.(),
        onRemoteSelectionsChange: (selections) =>
          onRemoteSelectionsChangeRef.current?.(selections),
        deferView: () => deferViewRef.current,
        getInteractionContainer: () =>
          getInteractionContainerRef.current?.() ?? null,
      });
    }
    managerRef.current.retireReplacedView();
  });

  // View creation and external state sync stay passive: ancestor layout
  // effects publish committed callbacks before readiness/selection events.
  useEffect(() => {
    managerRef.current?.retryViewCreation();
    managerRef.current?.syncExternalDocument();
    managerRef.current?.syncEditable();
  });

  // ========================================================================
  // EditorView Lifecycle
  // ========================================================================

  // Stable wrapper so the unmount effect keeps `destroyView` in its dependency
  // array; the teardown body lives in the manager.
  const destroyView = useCallback(() => {
    managerRef.current?.destroyView();
  }, []);

  useEffect(() => () => destroyView(), [destroyView]);

  // ========================================================================
  // Imperative Handle
  // ========================================================================

  useImperativeHandle(
    ref,
    () => ({
      ...managerRef.current!.api,
      getHostElement: () => hostRef.current,
      isCanonicalComposing: () =>
        managerRef.current?.isCanonicalComposing() ?? false,
      refreshFonts: () => managerRef.current?.refreshFonts(),
      readCanonicalDocument: () =>
        managerRef.current?.readCanonicalDocument() ?? null,
      readCommittedDocument: () =>
        managerRef.current?.readCommittedDocument() ?? null,
      prepareSession: () => managerRef.current?.prepareSession() ?? null,
      notifyFirstPaint: (stage) => managerRef.current?.notifyFirstPaint(stage),
      notifyLayoutFailed: () => managerRef.current?.notifyLayoutFailed(),
    }),
    [],
  );

  // ========================================================================
  // Render
  // ========================================================================

  return (
    <div className={HIDDEN_EDITOR_WRAPPER_CLASS} style={HIDDEN_WRAPPER_STYLES}>
      <div
        ref={hostRef}
        className="paged-editor__hidden-pm"
        style={{
          ...HIDDEN_HOST_STYLES,
          width: widthPx > 0 ? `${widthPx}px` : undefined,
        }}
        // DO NOT set aria-hidden - this editor provides semantic structure
      />
    </div>
  );
});
