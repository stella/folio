/**
 * `@stll/folio-vue`
 *
 * Root entry for the Vue 3 editor. Mirrors the React adapter's public surface
 * (`packages/react/src/index.ts`): every framework-neutral symbol re-exports the
 * SAME `@stll/folio-core/*` binding React ships, and the framework-specific
 * pieces (the editor component, `renderAsync`, i18n runtime) resolve to their Vue
 * equivalents. A parity CI gate diffs this against the React index.
 *
 * Advanced surfaces stay public through explicit subpaths:
 * `./ui`, `./composables`, `./dialogs`, `./plugin-api`, `./styles`, `./messages`.
 *
 * @packageDocumentation
 * @public
 */

// ─── Editor component + imperative API (Vue-specific) ───────────────────────
export { default as DocxEditor } from "./components/DocxEditor.vue";
export { default as AutocompleteCaretOverlay } from "./components/AutocompleteCaretOverlay.vue";
export type {
  AutocompleteCaretOverlayProps,
  AutocompleteCaretRect,
} from "./components/AutocompleteCaretOverlay.types";
// Standalone chrome components (mirror React's index): a host can render these
// outside DocxEditor. Both are controlled — they own no editor view.
export { default as FormattingBar } from "./components/FormattingBar.vue";
export type { FormattingBarProps } from "./components/FormattingBar.types";
// Dialogs are public from the `./dialogs` subpath only. A root re-export would
// keep the editor's lazily loaded dialogs in a bundler's startup chunk.
export { default as ZoomControl } from "./components/ui/ZoomControl.vue";
export type {
  ZoomControlProps,
  ZoomLevel,
} from "./components/ui/ZoomControl.types";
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
  EditorMode,
  HighlightPassageOptions,
  HighlightPassageResult,
} from "./components/DocxEditor/types";
export type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";
export type { KeyboardShortcutScope } from "@stll/folio-core/managers/editorShortcuts";
export type { ScrollToParaIdOptions } from "@stll/folio-core/paged-layout/paragraphFlash";
export type { BlockRect } from "@stll/folio-core/paged-layout/blockGeometry";
export type {
  FolioSuggestion,
  SuggestionKind,
  SuggestionAppliedAs,
} from "@stll/folio-core/prosemirror/suggestionQueries";
// Custom-font prop types: `fontFamilies` (picker list) + `fonts` (FontFace registration).
export type { FontOption } from "./utils/fontOptions";
export type { FontDefinition } from "./components/DocxEditor/types";
// Consumer UI-injection contract (mirrors React's `FolioUIComponents`). The Vue
// adapter injects overrides through `DocxEditor`'s `components` prop; the chrome
// resolves primitives via the FolioUI provider. `FolioUIProvider` is a Vue
// component (defined in the `.ts` module so Nuxt's `tsc` typecheck resolves the
// named export). See the parity report for the primitives without a Vue default.
export { FolioUIProvider } from "./ui/folio-ui";
export type {
  ColorPreset,
  FolioButtonProps,
  FolioUIComponents,
  OutlineItem,
} from "./ui/folio-ui";

// i18n runtime (Vue-specific — React consumes `use-intl` directly). Locale-string
// types live in the shared catalog; import them from `@stll/folio-core` if needed.
export {
  defaultLocale,
  i18nPlugin,
  provideLocale,
  useTranslation,
} from "./i18n";
export {
  colorModePlugin,
  defaultColorMode,
  provideColorMode,
  useColorMode,
  type ColorMode,
} from "./composables/useColorMode";

// Wheel/keyboard zoom composable (Vue equivalent of React's `useWheelZoom` hook).
export { useWheelZoom } from "./composables/useWheelZoom";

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

// ─── Framework-neutral core re-exports (identical to React's index) ─────────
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

// DOCX-document ↔ Markdown bridge (also available at `@stll/folio-vue/markdown`).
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
