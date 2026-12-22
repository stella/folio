import type { EditorState } from "prosemirror-state";

import type { NoteFieldInputs } from "../fields/resolveFieldValues";
import type { FontAlternates } from "../fonts/fontAlternates";
import { ParagraphBlockCache } from "../layout-bridge/convert/paragraphBlockCache";
import type { ResolvedFlowBlock } from "../layout-engine/paragraphSpacing";
import type { Layout, Measure } from "../layout-engine/types";
import type { DisplayMode } from "../managers/EditorModeManager";
import type {
  TemplatePreviewEntry,
  TemplatePreviewHiddenRange,
  TemplatePreviewValues,
} from "../prosemirror/plugins/templatePreviewValues";
import type { StyleDefinitions, Theme } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";

export type LayoutArtifacts = {
  blocks: ResolvedFlowBlock[];
  blockWidths: number[];
  measures: Measure[];
  pagination?: {
    layout: Layout;
    optionsKey: string;
    measures: Measure[];
    dependentPages: ReadonlySet<number>;
  };
};

export type LayoutTemplatePreview = {
  entries: readonly TemplatePreviewEntry[];
  hidden: readonly TemplatePreviewHiddenRange[];
  mode: TemplatePreviewValues["mode"];
};

/**
 * The inputs besides the ProseMirror document and block widths that a block's
 * measure depends on. An incremental pass keeps committed measures only when
 * these are the ones they were computed with. The `Document` model itself is
 * not among them: adapters hand back a new one after every edit, while a load
 * that changes how text measures brings new styles or font alternates.
 */
export type LayoutMeasureInputs = {
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFactsCacheIdentity: string | undefined;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  theme: DeepReadonly<Theme> | null | undefined;
  readonly bodyFlowSettingsKey: string;
  pageContentHeight: number;
  /**
   * The font set (`readFontSetSignature`) the measures were taken in. A face
   * that loads afterwards changes it, so fallback measures are never reused.
   */
  fontSet: string;
  fontAlternates: FontAlternates;
  /** The review view: each lays out different text, so a measure is reusable only within one. */
  markupView: DisplayMode;
  showCommentHighlights?: boolean;
  altChunkMarkerText?: string;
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
  /** Body paragraph blocks kept from earlier layout runs, so an edit converts only what it changed. */
  paragraphBlocks: ParagraphBlockCache;
};

export const createLayoutSession = (): LayoutSession => ({
  artifacts: null,
  lastEditorState: null,
  lastPmDoc: null,
  lastMeasureInputs: null,
  lastTemplatePreview: { entries: [], hidden: [], mode: "plain" },
  lastNoteFields: null,
  paragraphBlocks: new ParagraphBlockCache(),
});
