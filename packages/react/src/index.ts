export { DocxEditor } from "./components/DocxEditor";
export {
  renderAsync,
  type DocxEditorHandle,
  type EditorHandle,
  type RenderAsyncOptions,
} from "./renderAsync";
export type {
  DocxEditorApplyDocumentOperationsOptions,
  DocxEditorCollaboration,
  DocxEditorProps,
  DocxEditorRef,
  HighlightPassageOptions,
  HighlightPassageResult,
} from "./components/DocxEditor.props";
export type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";
export type { KeyboardShortcutScope } from "@stll/folio-core/managers/editorShortcuts";
export type { ScrollToParaIdOptions } from "@stll/folio-core/paged-layout/paragraphFlash";
export type { BlockRect } from "@stll/folio-core/paged-layout/blockGeometry";
export type { EditorMode } from "./components/hooks/useEditorMode";
export type {
  FolioSuggestion,
  SuggestionKind,
  SuggestionAppliedAs,
} from "@stll/folio-core/prosemirror/suggestionQueries";
// Custom-font prop types: `fontFamilies` (picker list) + `fonts` (FontFace registration).
export type { FontOption } from "./components/ui/FontPicker";
export type { FontDefinition } from "./paged-editor/hostFonts";
export type {
  ColorPreset,
  FolioButtonProps,
  FolioCommentComposerInputProps,
  FolioUIComponents,
  OutlineItem,
} from "./ui/folio-ui";
// Consumers rendering folio chrome (e.g. FormattingBar) outside DocxEditor wrap
// it in this provider to inject their own UI components.
export { FolioUIProvider } from "./ui/folio-ui";
export {
  FormattingBar,
  type FormattingBarProps,
} from "./components/FormattingBar";
// Dialogs are public from the `./dialogs` subpath only. A root re-export would
// keep the editor's lazily loaded dialogs in a bundler's startup chunk.
// View-level insert operations — consumers wire these into the toolbar's
// `onInsert*` handlers (the Insert group renders only when a handler is passed).
export {
  insertImageFromFile,
  insertPageBreakInView,
  insertTableInView,
  insertTableOfContentsInView,
} from "@stll/folio-core/prosemirror";
export {
  getDocumentWatermark,
  setDocumentWatermark,
  type PictureWatermark,
  type TextWatermark,
  type Watermark,
} from "@stll/folio-core/watermark";
export {
  ZoomControl,
  type ZoomControlProps,
  type ZoomLevel,
} from "./components/ui/ZoomControl";
export {
  clampZoom,
  formatZoom,
  parseZoom,
  useWheelZoom,
  ZOOM_PRESETS,
  type UseWheelZoomOptions,
  type UseWheelZoomReturn,
} from "./hooks/useWheelZoom";
export {
  createEmptyDocument,
  type CreateEmptyDocumentOptions,
} from "@stll/folio-core/utils/createDocument";
export {
  extractDocumentStyleSet,
  extractDocumentStyleSetFromDocx,
  inspectDocumentStyles,
  inspectDocumentStylesFromDocx,
  type DocumentStyleCatalog,
  type DocumentStyleCatalogEntry,
  type ExtractDocumentStyleSetOptions,
} from "@stll/folio-core/style-sets/extract";
export {
  createStellaStyleDocumentPreset,
  createStellaStyleSet,
  STELLA_STYLE_SET_NAME,
} from "@stll/folio-core/style-sets/stellaStyle";
export {
  DOCUMENT_PRESET_VERSION,
  DOCUMENT_STYLE_SET_VERSION,
  type DocumentPreset,
  type DocumentStyleSet,
} from "@stll/folio-core/style-sets/types";
export { createDocx } from "@stll/folio-core/docx/createDocx";
export type { Document } from "@stll/folio-core/types/document";
export type { DocxCompatibility } from "@stll/folio-core/docx/compatibility";
export {
  deriveBlockId,
  getFolioParaIdFromBlockId,
  isFolioBlockId,
  isSequentialFolioBlockId,
  type DeriveBlockIdInput,
  type FolioBlockId,
} from "@stll/folio-core/types/block-id";

// AI suggestion primitives — types, conflict resolution, apply, and
// the prosemirror decoration plugin. The bar/panel UI itself lives in
// apps/web; folio only ships the headless pieces.
export {
  DEFAULT_AI_SUGGESTION_PRESETS,
  type AICitation,
  type AICitationSource,
  type AIChatMode,
  type AISuggestion,
  type AISuggestionApplyMode,
  type AISuggestionPreset,
  type AISuggestionSeverity,
  type AISuggestionStatus,
  type AIBarStatus,
  type AIGenerateInput,
} from "@stll/folio-core/ai-suggestions/types";
export {
  SUGGESTION_STALE_REASON,
  suggestionOperations,
  type StaleSuggestion,
  type SuggestionOperations,
  type SuggestionStaleReason,
} from "@stll/folio-core/ai-suggestions/operations";
export {
  createFolioAIEditSnapshot,
  diffWordSegments,
  hashFolioAIBlockText,
  normalizeFolioAIBlockText,
  type WordDiffSegment,
  type FolioAIBlock,
  type FolioAIBlockAnchor,
  type FolioAIBlockKind,
  type FolioAIBlockPreviewRun,
  type FolioAIComment,
  type FolioAIEditAppliedOperation,
  type FolioAIEditParagraphIdentity,
  type FolioAIEditApplyMode,
  type FolioAIEditApplyResult,
  type FolioAIEditOperation,
  type FolioAIEditReviewMeta,
  type FolioAIEditSeverity,
  type FolioAIEditSkipReason,
  type FolioAIEditSkippedOperation,
  type FolioAIEditSnapshot,
  type FolioAISignatureParty,
} from "@stll/folio-core/ai-edits";
export {
  resolveSuggestionAnchor,
  isSuggestionStale,
  type ResolvedAnchor,
} from "@stll/folio-core/ai-suggestions/conflict";
export {
  buildPositionalText,
  type PositionalText,
} from "@stll/folio-core/ai-suggestions/text-positions";
export {
  setAISuggestionsMeta,
  setFocusedSuggestionMeta,
} from "@stll/folio-core/prosemirror/plugins/aiSuggestionDecorations";
export { scrollFolioPositionIntoView } from "@stll/folio-core/paged-layout/scrollToPmPosition";
export {
  getFolioCaretViewportRect,
  getFolioSelectionViewportRect,
} from "@stll/folio-core/paged-layout/selectionViewportRect";
export {
  createAICitationDecorationsPlugin,
  setAICitationsMeta,
  setActiveCitationMeta,
  type AICitationRange,
} from "@stll/folio-core/prosemirror/plugins/aiCitationDecorations";
export type {
  FolioAnonymizationMatch,
  FolioAnonymizationTerm,
} from "@stll/folio-core/controller/anonymizationHighlights";
export type {
  FolioDerivedFields,
  FolioFieldInsertion,
} from "@stll/folio-core/types/fields";
export {
  getTemplateDirectives,
  scanDirectives,
  type DirectiveKind,
  type DirectiveRange,
} from "@stll/folio-core/prosemirror/plugins/templateDirectives";
export {
  setTemplatePreviewValues,
  type TemplatePreviewHiddenRange,
  type TemplatePreviewSpan,
  type TemplatePreviewValue,
  type TemplatePreviewValues,
} from "@stll/folio-core/prosemirror/plugins/templatePreviewValues";
export {
  clearTemplateSlashMenu,
  consumeTemplateSlashQuery,
  getTemplateSlashMenu,
  resetTemplateSlashQuery,
  templateSlashMenuKey,
  type TemplateSlashMenuKeyAction,
  type TemplateSlashMenuState,
} from "@stll/folio-core/prosemirror/plugins/templateSlashMenu";
export type {
  FolioAutocompleteApi,
  FolioAutocompleteState,
} from "@stll/folio-core/controller/autocompleteSuggestion";
export {
  AutocompleteCaretOverlay,
  type AutocompleteCaretOverlayProps,
  type AutocompleteCaretRect,
} from "./paged-editor/AutocompleteCaretOverlay";

// How TIFF images are decoded for display (hosts that cannot load the
// decoding worker hand the decoder over).
export {
  configureTiffDecoding,
  type TiffDecoder,
  type TiffDecodingOptions,
} from "@stll/folio-core/tiff-decoding";
// Where automatic hyphenation gets its dictionaries (offline hosts, a strict
// Content Security Policy, single-file bundles).
export {
  configureHyphenationAssets,
  HYPHENATION_DICTIONARY_IDS,
  HyphenationDictionaryError,
  preloadHyphenationDictionaries,
  type HyphenationAssetOptions,
  type HyphenationDictionaryId,
  type HyphenationPatterns,
} from "@stll/folio-core/hyphenation";
// Where translated UI catalogs come from; English stays in the eager bundle.
export {
  configureFolioMessageAssets,
  FolioMessageCatalogError,
  loadFolioMessages,
  preloadFolioMessages,
  type FolioMessageAssetOptions,
} from "@stll/folio-core/i18n/messages";

// DOCX-document ↔ Markdown bridge (also available at `@stll/folio/markdown`).
export {
  fromMarkdown,
  toMarkdown,
  toMarkdownResult,
  type ImageMeta,
  type ImageRef,
  type MarkdownOptions,
  type MarkdownResult,
} from "@stll/folio-core/markdown";

export type {
  FindMatch,
  FindOptions,
  FindResult,
  ReplaceEligibility,
  ReplaceAllSummary,
} from "@stll/folio-core/utils/findReplace";

export type { ReviewDisplayMode } from "@stll/folio-core/managers/reviewDisplayMode";
export type {
  PreparedPrint,
  PrintChoice,
} from "@stll/folio-core/controller/preparePrint";
export type { ReviewState } from "@stll/folio-core/controller/readReviewState";

export type { EditorReadOnlyReason } from "@stll/folio-core/managers/EditorModeManager";
