import type { EditorState } from "prosemirror-state";

import type { NoteFieldInputs } from "../fields/resolveFieldValues";
import type {
  ListCounterOptionKey,
  ToFlowBlocksOptions,
} from "../layout-bridge/convert/flowConversionShared";
import type {
  CachedFootnoteEntry,
  CachedFootnoteSeparatorBand,
} from "../layout-bridge/convert/footnoteLayout";
import { ParagraphBlockCache } from "../layout-bridge/convert/paragraphBlockCache";
import { templatePreviewDirtyRange } from "../layout-bridge/convert/templatePreviewFlow";
import type { ResolvedFlowBlock } from "../layout-engine/paragraphSpacing";
import type { FieldTextValues, Layout, Measure } from "../layout-engine/types";
import type { DisplayMode } from "../managers/EditorModeManager";
import type {
  TemplatePreviewEntry,
  TemplatePreviewHiddenRange,
  TemplatePreviewValues,
} from "../prosemirror/plugins/templatePreviewValues";
import { templatePreviewValuesKey } from "../prosemirror/plugins/templatePreviewValues";
import type { NumberingDefinitions } from "../types/document";

export type PaginationPass = {
  layout: Layout;
  optionsKey: string;
  measures: Measure[];
  fields: FieldTextValues;
};

export type LayoutArtifacts = {
  blocks: ResolvedFlowBlock[];
  blockWidths: number[];
  measures: Measure[];
  pagination?: {
    layout: Layout;
    optionsKey: string;
    passes?: PaginationPass[];
  };
};

export type LayoutTemplatePreview = {
  entries: readonly TemplatePreviewEntry[];
  hidden: readonly TemplatePreviewHiddenRange[];
  mode: TemplatePreviewValues["mode"];
};

export const NO_TEMPLATE_PREVIEW: LayoutTemplatePreview = {
  entries: [],
  hidden: [],
  mode: "plain",
};

/** The template preview a state shows: `previous` itself while it is the same. */
export const templatePreviewOf = (
  state: EditorState,
  previous: LayoutTemplatePreview,
): LayoutTemplatePreview => {
  const shown = templatePreviewValuesKey.getState(state);
  const {
    entries = NO_TEMPLATE_PREVIEW.entries,
    hidden = NO_TEMPLATE_PREVIEW.hidden,
  } = shown ?? {};
  const mode = shown?.preview?.mode ?? NO_TEMPLATE_PREVIEW.mode;
  return entries === previous.entries &&
    hidden === previous.hidden &&
    mode === previous.mode
    ? previous
    : { entries, hidden, mode };
};

/**
 * Whether a preview needs other pages than the painted one: values and hidden
 * blocks are laid out as text.
 */
export const needsTemplatePreviewLayout = (
  painted: LayoutTemplatePreview,
  next: LayoutTemplatePreview,
): boolean =>
  painted !== next &&
  (painted.mode !== next.mode ||
    templatePreviewDirtyRange(painted, next) !== null);

/**
 * The inputs besides the ProseMirror document and block widths that a block's
 * measure depends on. An incremental pass keeps committed measures only when
 * these are the ones they were computed with. The `Document` model itself is
 * not among them: adapters hand back a new one after every edit, while a load
 * that changes how text measures brings new styles or font alternates.
 */
export type LayoutMeasureInputs = Omit<
  ToFlowBlocksOptions,
  ListCounterOptionKey | "paragraphBlocks"
> & {
  lineBreakProviderGeneration: number;
  /**
   * The font set (`readFontSetSignature`) the measures were taken in. A face
   * that loads afterwards changes it, so fallback measures are never reused.
   */
  fontSet: string;
  /** The review view: each lays out different text, so a measure is reusable only within one. */
  markupView: DisplayMode;
};

export type FootnoteLayoutCache = {
  contentWidth: number;
  numbering: NumberingDefinitions | undefined;
  overrideTableStyleFontSizeAndJustification: boolean | undefined;
  entries: Map<number, CachedFootnoteEntry>;
  separator: CachedFootnoteSeparatorBand;
  continuationSeparator: CachedFootnoteSeparatorBand;
};

// Controller-owned memory for the incremental layout loop: the previous run's
// artifacts and the inputs that produced them, so a relayout can decide whether
// it can reuse work or must recompute.
export type LayoutSession = {
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  artifacts: LayoutArtifacts | null;
  lastEditorState: EditorState | null;
  lastPmDoc: EditorState["doc"] | null;
  lastMeasureInputs: LayoutMeasureInputs | null;
  lastTemplatePreview: LayoutTemplatePreview;
  /**
   * What note fields read off the last painted layout: the next run measures
   * notes with it, so an edit that moves no note lays them out once.
   */
  lastNoteFields: NoteFieldInputs | null;
  /** Measured footnote content and separator bands kept across unchanged body edits. */
  footnoteLayoutCache: FootnoteLayoutCache | null;
  /** Body paragraph blocks kept from earlier layout runs, so an edit converts only what it changed. */
  paragraphBlocks: ParagraphBlockCache;
};

export const createLayoutSession = (): LayoutSession => ({
  artifacts: null,
  lastEditorState: null,
  lastPmDoc: null,
  lastMeasureInputs: null,
  lastTemplatePreview: NO_TEMPLATE_PREVIEW,
  lastNoteFields: null,
  footnoteLayoutCache: null,
  paragraphBlocks: new ParagraphBlockCache(),
});
