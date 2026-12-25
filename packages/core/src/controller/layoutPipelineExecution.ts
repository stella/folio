import type { EditorState } from "prosemirror-state";

import { survivingComments } from "@stll/docx-core/ops";

import { displayCommentsFrom } from "../display-list/build/commentAnnotations";
import type { createDisplayListPagePainter } from "../display-list/editor/displayListPagePainter";
import {
  displayListFurnitureFrom,
  type PageRendererName,
} from "../display-list/editor/pageRenderer";
import { resolveDocumentGridLinePitch } from "../docx/documentGrid";
import { buildBookmarkPageMap } from "../fields/bookmarkPages";
import { bookmarkRanges } from "../fields/bookmarkRanges";
import { buildBookmarkText } from "../fields/bookmarkText";
import { environmentFieldClock } from "../fields/fieldClock";
import { createFlowPlaces } from "../fields/flowPlaces";
import {
  buildNotePlaces,
  buildStoryFieldValues,
  fieldValuesEqual,
  noteFieldsSettled,
  resolveFieldValues,
  resolveNoteFieldValues,
  unplacedNoteFieldInputs,
} from "../fields/resolveFieldValues";
import type {
  NoteFieldInputs,
  NoteStoryFields,
  StoryFieldInputs,
  UnplacedField,
} from "../fields/resolveFieldValues";
import {
  collectRunningStyleReferences,
  type RunningStyleReferences,
} from "../fields/runningStyleReferences";
import { buildSectionPageCounts } from "../fields/sectionPageCounts";
import { buildSeqValues } from "../fields/seqValues";
import { buildDocumentFontFacts } from "../fonts/documentFontFacts";
import { buildFontAlternates } from "../fonts/fontAlternates";
import {
  prepareEndnoteAreas,
  resolveEndnotePosition,
  spliceEndnoteAreas,
  trailingEndnoteIds,
} from "../layout-bridge/convert/endnoteLayout";
import type { PreparedEndnoteAreas } from "../layout-bridge/convert/endnoteLayout";
import {
  buildFootnoteContentMap,
  collectFootnoteRefs,
  FOOTNOTE_ENTRY_MARGIN_BOTTOM,
  measureFootnoteSeparatorBand,
  remapNoteMarkerText,
} from "../layout-bridge/convert/footnoteLayout";
import type {
  CachedFootnoteEntry,
  CachedFootnoteSeparatorBand,
  MeasureBlocksFn,
} from "../layout-bridge/convert/footnoteLayout";
import { bodyMarginsClearHeaderFooter } from "../layout-bridge/convert/headerFooterBodyClearance";
import type {
  ConvertHeaderFooterOptions,
  HeaderFooterMetrics,
} from "../layout-bridge/convert/headerFooterLayout";
import { remapMarkupViewBlocks } from "../layout-bridge/convert/markupViewFlow";
import { resolveNoteLabels } from "../layout-bridge/convert/noteNumbering";
import { sameConversionConstants } from "../layout-bridge/convert/paragraphBlockCache";
import { applyTemplatePreviewToBlocks } from "../layout-bridge/convert/templatePreviewFlow";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import type { ToFlowBlocksOptions } from "../layout-bridge/convert/toFlowBlocks";
import { WORD_UNSPECIFIED_FONT_SIZE } from "../layout-bridge/convert/wordFontSize";
import type { ColumnLayout } from "../layout-engine";
import {
  footnoteHeadHeights,
  settleFootnoteContinuation,
} from "../layout-engine/footnoteContinuation";
import {
  recordLayoutComplete,
  recordLayoutError,
  recordLayoutPhase,
  recordLayoutStart,
  recordMarkupViewIncomplete,
  recordReusedMeasures,
  recordUnplacedField,
} from "../layout-engine/layoutInstrumentation";
import type { LayoutPhase } from "../layout-engine/layoutInstrumentation";
import { layoutResolvedDocument } from "../layout-engine/layoutResolvedDocument";
import {
  labelMeasureCachesFontSet,
  syncMeasureCachesToFontSet,
} from "../layout-engine/measure/cache";
import { collectRequestedHyphenationDictionaries } from "../layout-engine/measure/hyphenationDictionaries";
import { getLineBreakProviderGeneration } from "../layout-engine/measure/lineBreakProvider";
import {
  measureBlocks,
  measureSingleBlockWithoutFloatingZones,
} from "../layout-engine/measure/measureBlocks";
import {
  installCanvasMeasureProvider,
  resetCanvasContext,
} from "../layout-engine/measure/measureContainer";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import {
  type FloatingWrapInputs,
  settleBodyFloatingWrap,
} from "../layout-engine/measure/raisedTableWrap";
import { forgetTableMeasures } from "../layout-engine/measure/tableMeasureMemo";
import type {
  FieldTextValues,
  FlowBlock,
  FootnoteContent,
  FootnoteSeparatorBand,
  Layout,
  Measure,
  PageHeaderFooterRefs,
  PageMargins,
} from "../layout-engine/types";
import type { BlockLookup, LayoutPainter } from "../layout-painter";
import { renderPages } from "../layout-painter/renderPage";
import type {
  FootnoteRenderItem,
  HeaderFooterContent,
  RenderPageOptions,
} from "../layout-painter/renderPage";
import type { DisplayMode } from "../managers/EditorModeManager";
import {
  attachAuthoredMarginsToLayoutPages,
  resolveBodyPageGeometry,
} from "../paged-layout/bodyPageGeometry";
import { resolveDocumentLayoutSettings } from "../paged-layout/documentLayoutSettings";
import { tryBuildIncrementalMeasures } from "../paged-layout/incrementalMeasure";
import type {
  DirtyRange,
  IncrementalMeasureInput,
} from "../paged-layout/incrementalMeasure";
import type { LayoutSelectionGate } from "../paged-layout/LayoutSelectionGate";
import {
  getPageNumbering,
  twipsToPixels,
} from "../paged-layout/sectionGeometry";
import { markupViewNotes } from "../prosemirror/markupViewNotes";
import { projectMarkupView } from "../prosemirror/markupViewProjection";
import { templatePreviewValuesKey } from "../prosemirror/plugins/templatePreviewValues";
import type {
  TemplatePreviewEntry,
  TemplatePreviewHiddenRange,
} from "../prosemirror/plugins/templatePreviewValues";
import type {
  Document,
  Footnote,
  HeaderFooter,
  SectionProperties,
  StyleDefinitions,
  Theme,
  Watermark,
} from "../types/document";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "../types/documentModel";
import { getDocumentWatermark } from "../watermark";
import { diffAgainstCommittedLayout } from "./committedLayoutDiff";
import { clearCommittedLine } from "./committedLinePaint";
import type { HyphenationReadiness } from "./hyphenationReadiness";
import { LAYOUT_MEASURE, type LayoutRunOptions } from "./layoutRunOptions";
import type {
  FootnoteLayoutCache,
  LayoutArtifacts,
  LayoutMeasureInputs,
  LayoutSession,
  LayoutTemplatePreview,
  PaginationPass,
} from "./layoutSession";
import {
  canShiftPlacement,
  localParagraphEdit,
  matchingPass,
  measureLocalParagraph,
  paginationKey,
  reuseParagraphPages,
} from "./paragraphPagination";

const sameMeasureInputs = (
  left: LayoutMeasureInputs,
  right: LayoutMeasureInputs,
): boolean => {
  const environment = {
    fontSet: left.fontSet === right.fontSet,
    markupView: left.markupView === right.markupView,
    lineBreakProviderGeneration:
      left.lineBreakProviderGeneration === right.lineBreakProviderGeneration,
  } satisfies Record<
    Exclude<keyof LayoutMeasureInputs, keyof ToFlowBlocksOptions>,
    boolean
  >;
  return (
    Object.values(environment).every(Boolean) &&
    sameConversionConstants(left, right)
  );
};

type IncrementalDirtyRangeOptions = {
  session: LayoutSession;
  state: EditorState;
  preview: LayoutTemplatePreview;
  measureInputs: LayoutMeasureInputs;
};

/**
 * The range an incremental pass re-measures, or `null` for a full measure: the
 * committed measures must come from the same measure inputs, and the range is
 * where the current document and preview differ from the committed ones.
 */
const incrementalDirtyRange = ({
  session,
  state,
  preview,
  measureInputs,
}: IncrementalDirtyRangeOptions): DirtyRange | null => {
  const { lastPmDoc, lastMeasureInputs } = session;
  if (
    !lastPmDoc ||
    !lastMeasureInputs ||
    !sameMeasureInputs(lastMeasureInputs, measureInputs)
  ) {
    return null;
  }
  const diff = diffAgainstCommittedLayout(
    { doc: lastPmDoc, preview: session.lastTemplatePreview },
    { doc: state.doc, preview },
  );
  switch (diff.type) {
    case "full":
      return null;
    case "range":
      return diff.range;
    default: {
      const unreachable: never = diff;
      return unreachable;
    }
  }
};

// Different exit paths populate different subsets; the adapter applies whatever
// is present in the original setter order.
export type LayoutOutcome = {
  blocks?: FlowBlock[];
  measures?: Measure[];
  layout?: Layout;
  blockLookup?: BlockLookup;
};

/** Resolve only package-owned picture-watermark bytes for the DOM painter. */
const resolveWatermarkImageSrc = (
  document: Document,
  watermark: Watermark | undefined,
): string | undefined => {
  if (watermark?.kind !== "picture" || watermark.imageTargetExternal === true) {
    return undefined;
  }
  const target = watermark.imageTarget;
  return target === undefined
    ? undefined
    : document.package.media?.get(target)?.dataUrl;
};

// Everything the compute reads from the React adapter's scope. The adapter
// rebuilds this on every call from current props/refs/handlers, so plain values
// (not accessors) are safe: there is no stale-closure risk. `THfPMs` keeps the
// hidden header/footer ProseMirror handle opaque to the controller — it is only
// threaded through the injected render callbacks, never inspected here.
export type LayoutPipelineDeps<THfPMs> = {
  contentWidth: number;
  columns: ColumnLayout | undefined;
  pageSize: { w: number; h: number };
  margins: PageMargins;
  pageGap: number;
  showMarginGuides: boolean;
  marginGuideColor: string | undefined;
  syncCoordinator: LayoutSelectionGate;
  headerContent: HeaderFooter | null | undefined;
  footerContent: HeaderFooter | null | undefined;
  firstPageHeaderContent: HeaderFooter | null | undefined;
  firstPageFooterContent: HeaderFooter | null | undefined;
  headerContentRId: string | null | undefined;
  footerContentRId: string | null | undefined;
  firstPageHeaderContentRId: string | null | undefined;
  firstPageFooterContentRId: string | null | undefined;
  sectionHeaderFooterRefs: PageHeaderFooterRefs[] | undefined;
  theme: DeepReadonly<Theme> | null | undefined;
  sectionProperties: SectionProperties | null | undefined;
  /** The model; the pipeline reads it through `readModel`. */
  document: ReadonlyDocument | null;
  defaultTabStop: number | undefined;
  mirrorMargins: boolean;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  layout: Layout | null;
  // Refs read as their current value; `session` is the object itself because
  // the body reads AND writes its fields and those writes must persist.
  hfPMs: THfPMs;
  painter: LayoutPainter | null;
  pagesContainer: HTMLDivElement | null;
  session: LayoutSession;
  // Render/font helpers kept in the adapter; the controller calls them
  // opaquely.
  renderHfFromContentOrPm: (
    hf: HeaderFooter | null | undefined,
    rId: string | null | undefined,
    hfPMs: THfPMs,
    contentWidth: number,
    metrics: HeaderFooterMetrics,
    options: ConvertHeaderFooterOptions,
  ) => HeaderFooterContent | undefined;
  renderHeaderFooterContentByRId: (
    source: Map<string, HeaderFooter> | undefined,
    hfPMs: THfPMs,
    contentWidth: number,
    metrics: HeaderFooterMetrics,
    options: ConvertHeaderFooterOptions,
  ) => Map<string, HeaderFooterContent> | undefined;
  /** Names the faces measurement can use now (`fontReadiness.readFontSetSignature`). */
  readFontSetSignature: () => string;
  buildFootnoteRenderItems: (
    pageFootnoteMap: Map<number, number[]>,
    footnoteContentMap: Map<number, FootnoteContent>,
    doc: Document | null,
  ) => Map<number, FootnoteRenderItem[]>;
  describeInvalidHighlightMarks: (doc: EditorState["doc"]) => string;
  /**
   * Which renderer paints the pages. `"legacy"` is the painter that has always
   * painted them; `"display-list"` builds the painter-neutral paint IR from
   * this layout and paints the pages from it, so the editor and an export draw
   * from one structure.
   *
   * Only the *painting* is swapped. Page shells, virtualization, the
   * fingerprint comparison that skips an unchanged page and the painted event
   * are page-container concerns and stay shared, because a second copy of them
   * is how incremental repaint would quietly stop working on long documents.
   */
  pageRenderer?: PageRendererName;
  emptyTemplatePreviewEntries: readonly TemplatePreviewEntry[];
  emptyTemplatePreviewHidden: readonly TemplatePreviewHiddenRange[];
  /** Follows up on the hyphenation dictionaries a run lacked (relayout or error). */
  hyphenationReadiness: HyphenationReadiness;
  /**
   * The review view the body is laid out for. A view other than All Markup
   * lays out the text it shows (every revision accepted or rejected), not the
   * authored text with runs hidden afterwards.
   */
  markupView: DisplayMode;
  /** Independent highlight visibility in All Markup; resolved views always hide comments. */
  showCommentHighlights?: boolean;
  /** Localised text for a `w:altChunk` that has no text of its own to show. */
  altChunkMarkerText?: string;
};

export type DisplayListPagePainterFactory = typeof createDisplayListPagePainter;

type LayoutPipelineExecutionDeps<THfPMs> = Omit<
  LayoutPipelineDeps<THfPMs>,
  "pageRenderer"
> & {
  displayListPagePainter?: DisplayListPagePainterFactory;
};

export function runLayoutPipelineWithPainter<THfPMs>(
  deps: LayoutPipelineExecutionDeps<THfPMs>,
  state: EditorState,
  options: LayoutRunOptions = {},
): LayoutOutcome {
  clearCommittedLine(deps.pagesContainer);
  const { result, missing } = collectRequestedHyphenationDictionaries(() =>
    runLayoutPipelineMeasured(deps, state, options),
  );
  deps.hyphenationReadiness.track(missing);
  return result;
}

function runLayoutPipelineMeasured<THfPMs>(
  deps: LayoutPipelineExecutionDeps<THfPMs>,
  state: EditorState,
  options: LayoutRunOptions,
): LayoutOutcome {
  const {
    contentWidth,
    columns,
    pageSize,
    margins,
    pageGap,
    showMarginGuides,
    marginGuideColor,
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
    document: model,
    defaultTabStop,
    mirrorMargins,
    styles,
    layout,
    hfPMs,
    painter,
    pagesContainer,
    session,
    renderHfFromContentOrPm,
    renderHeaderFooterContentByRId,
    readFontSetSignature,
    buildFootnoteRenderItems,
    describeInvalidHighlightMarks,
    displayListPagePainter,
    emptyTemplatePreviewEntries: EMPTY_TEMPLATE_PREVIEW_ENTRIES,
    emptyTemplatePreviewHidden: EMPTY_TEMPLATE_PREVIEW_HIDDEN,
    markupView,
    showCommentHighlights = true,
    altChunkMarkerText,
  } = deps;
  const document = model && readModel(model);
  // Reassigned to {} in the catch so a failed run returns no outcome (the
  // adapter then keeps the previously painted layout instead of advancing React
  // state/overlays to a layout we failed to paint).
  let outcome: LayoutOutcome = {};
  let pendingArtifacts: LayoutArtifacts;
  let pendingTemplatePreview: LayoutTemplatePreview;
  let pendingNoteFields: NoteFieldInputs | null = null;
  let pendingFootnoteCache: FootnoteLayoutCache | null = null;
  // Composition root for text measurement: install the canvas backend
  // before any layout/measure runs. Idempotent; the engine measures
  // through the pure provider seam, which throws until a backend is set.
  installCanvasMeasureProvider();
  // The font set this run measures in. Cached widths and the previous run's
  // measures taken in another one (a subset has loaded since) are unusable:
  // they hold fallback advances for glyphs the loaded face now draws.
  const fontSet = readFontSetSignature();
  if (syncMeasureCachesToFontSet(fontSet)) {
    resetCanvasContext();
  }
  const reason = options.reason ?? "manual";
  const recordPhaseDuration = (phase: LayoutPhase, startedAt: number): void => {
    recordLayoutPhase(reason, phase, performance.now() - startedAt);
  };

  // Capture current state sequence for this layout run
  const currentEpoch = syncCoordinator.getStateSeq();

  // Signal layout is starting
  recordLayoutStart(reason);
  syncCoordinator.onLayoutStart();

  try {
    // The editor's environment, read once per layout run: every field the run
    // measures and paints reads this one clock.
    const fieldClock = environmentFieldClock();

    // Step 1: Convert PM doc to flow blocks
    let phaseStartedAt = performance.now();
    const pageContentHeight = pageSize.h - margins.top - margins.bottom;
    const fontAlternates = buildFontAlternates(document?.package.fontTable);
    const documentFontFacts = buildDocumentFontFacts(
      document?.package.fontTable,
    );
    const displayCommentHighlights =
      showCommentHighlights &&
      markupView !== "no-markup" &&
      markupView !== "original";
    const embeddedFontFamilies = session.embeddedFontFamilyMap
      ? { embeddedFontFamilyMap: session.embeddedFontFamilyMap }
      : {};
    const documentSettings = document?.package.settings;
    const resolvedDocumentSettings = resolveDocumentLayoutSettings(
      documentSettings,
      { defaultTabStopTwips: defaultTabStop },
    );
    const flowOpts: LayoutMeasureInputs = {
      fontSet,
      markupView,
      lineBreakProviderGeneration: getLineBreakProviderGeneration(),
      ...resolvedDocumentSettings.bodyFlowOptions,
      showCommentHighlights: displayCommentHighlights,
      ...(altChunkMarkerText === undefined ? {} : { altChunkMarkerText }),
      ...embeddedFontFamilies,
      ...(documentFontFacts === undefined ? {} : { documentFontFacts }),
      pageContentHeight,
      fontAlternates,
      ...(styles ? { styles } : {}),
      ...(document === null ? {} : { defaultSize: WORD_UNSPECIFIED_FONT_SIZE }),
    };
    if (_theme !== undefined) {
      flowOpts.theme = _theme;
    }
    const finalSectionDocumentGridLinePitchTwips = resolveDocumentGridLinePitch(
      document?.package.document.sections?.at(-1)?.properties.docGrid,
    );
    if (finalSectionDocumentGridLinePitchTwips !== undefined) {
      flowOpts.finalSectionDocumentGridLinePitchTwips =
        finalSectionDocumentGridLinePitchTwips;
    }
    const endnotePosition = resolveEndnotePosition(
      document?.package.settings?.endnotePr?.position,
      document?.package.document.sections?.at(-1)?.properties,
    );
    const bodyTrailingEndnoteIds = trailingEndnoteIds(
      document?.package.endnotes,
      endnotePosition,
    );
    if (bodyTrailingEndnoteIds.size > 0) {
      flowOpts.trailingEndnoteIds = bodyTrailingEndnoteIds;
    }
    if (
      session.lastMeasureInputs &&
      !sameMeasureInputs(session.lastMeasureInputs, flowOpts)
    )
      forgetTableMeasures();
    // The view reads the document with its revisions resolved; the editor
    // state keeps the authored document, so the blocks are re-addressed in
    // its positions before anything downstream (template preview ranges,
    // dirty ranges, caret and selection) reads them.
    const projection = projectMarkupView(state, markupView);
    if (
      projection.type === "resolved" &&
      projection.completeness === "partial"
    ) {
      recordMarkupViewIncomplete(markupView);
    }
    const viewDoc = projection.type === "resolved" ? projection.doc : state.doc;
    const flowDoc =
      document === null
        ? viewDoc.type.create(
            {
              ...viewDoc.attrs,
              _finalSectionStart: sectionProperties?.sectionStart ?? null,
            },
            viewDoc.content,
            viewDoc.marks,
          )
        : viewDoc;
    let newBlocks = toFlowBlocks(flowDoc, {
      ...flowOpts,
      paragraphBlocks: session.paragraphBlocks,
    });
    if (projection.type === "resolved") {
      newBlocks = remapMarkupViewBlocks(newBlocks, projection);
    }
    // Template fill preview: substitute each matched {{marker}} range
    // with its typed value at the flow-block level so the pages lay out
    // (wrap, paginate) as if the value were the document text, and drop the
    // blocks a hidden conditional span swallows whole so the pages paginate
    // without them. View-only: the PM doc — and with it the save path — is
    // never modified.
    const previewState = templatePreviewValuesKey.getState(state);
    const previewEntries =
      previewState?.entries ?? EMPTY_TEMPLATE_PREVIEW_ENTRIES;
    const previewHidden = previewState?.hidden ?? EMPTY_TEMPLATE_PREVIEW_HIDDEN;
    const previewMode = previewState?.preview?.mode ?? "plain";
    if (previewEntries.length > 0 || previewHidden.length > 0) {
      newBlocks = applyTemplatePreviewToBlocks(newBlocks, {
        entries: previewEntries,
        hidden: previewHidden,
        mode: previewMode,
      });
    }
    pendingTemplatePreview = {
      entries: previewEntries,
      hidden: previewHidden,
      mode: previewMode,
    };
    outcome.blocks = newBlocks;
    recordPhaseDuration("flow-blocks", phaseStartedAt);

    // Step 2.5: Collect footnote references from blocks
    phaseStartedAt = performance.now();
    const footnoteRefs = collectFootnoteRefs(newBlocks);
    // The notes read as the view reads the body.
    const documentFootnotes = markupViewNotes(
      document?.package.footnotes,
      markupView,
      state,
      document,
    );
    const hasFootnotes =
      footnoteRefs.length > 0 && documentFootnotes !== undefined;

    const documentEndnotes = markupViewNotes(
      document?.package.endnotes,
      markupView,
      state,
      document,
    );
    const sectionPropertiesForMargins =
      document?.package.document.sections?.map(
        (section) => section.properties,
      ) ?? (sectionProperties ? [sectionProperties] : []);
    // Body note markers carry the raw `w:id` as their run text (the PM doc
    // stores it that way; the save path serializes from the mark attrs).
    // Remap them to the notes' labels here, before measurement, so the measured
    // widths match the painted text and the marker agrees with the note area
    // built from the same map.
    const footnoteLabels = resolveNoteLabels({
      kind: "footnote",
      blocks: newBlocks,
      notes: documentFootnotes,
      sections: sectionPropertiesForMargins,
    });
    const endnoteLabels = resolveNoteLabels({
      kind: "endnote",
      blocks: newBlocks,
      notes: documentEndnotes,
      sections: sectionPropertiesForMargins,
    });
    newBlocks = remapNoteMarkerText(newBlocks, {
      footnotes: footnoteLabels,
      endnotes: endnoteLabels,
    });
    outcome.blocks = newBlocks;

    // Step 2.75: Prepare header/footer content for rendering. Headers and
    // footers are positioned independently from the authored body margins,
    // matching Word's overlap behavior when their content is unusually tall.
    const hfMetricsHeader: HeaderFooterMetrics = {
      section: "header",
      pageSize,
      margins,
    };
    const hfMetricsFooter: HeaderFooterMetrics = {
      section: "footer",
      pageSize,
      margins,
    };
    // Header/footer blocks are measured once but painted on every page with
    // a different page number. Measure with the prior render's page count
    // first, then rebuild the prepared HF content with the final page count
    // after body layout stabilizes so digit-boundary changes are reflected
    // before paint.
    const hfPageCountEstimate = layout?.pages.length ?? 1;
    const buildHfOptions = (
      pageCount: number,
      fieldInputs?: StoryFieldInputs,
    ) => {
      const hfMeasureBlocks: MeasureBlocksFn = (
        hfBlocks,
        hfWidth,
        fieldValues,
      ) =>
        measureBlocks(hfBlocks, hfWidth, fieldValues, undefined, undefined, {
          allowEndTabOverflow: true,
        });
      return {
        ...resolvedDocumentSettings.storyFlowOptions,
        markupView,
        showCommentHighlights: displayCommentHighlights,
        ...(altChunkMarkerText === undefined ? {} : { altChunkMarkerText }),
        ...(flowOpts.styles ? { styles: flowOpts.styles } : {}),
        ...(document?.package.numbering === undefined
          ? {}
          : { numbering: document.package.numbering }),
        ...(flowOpts.defaultSize === undefined
          ? {}
          : { defaultSize: flowOpts.defaultSize }),
        ...(_theme !== undefined ? { theme: _theme } : {}),
        fontAlternates,
        ...embeddedFontFamilies,
        ...(flowOpts.documentFontFacts === undefined
          ? {}
          : { documentFontFacts: flowOpts.documentFontFacts }),
        resolveFields: (hfBlocks: readonly FlowBlock[]) =>
          buildStoryFieldValues({
            blocks: hfBlocks,
            pageCount,
            clock: fieldClock,
            ...(fieldInputs === undefined ? {} : { inputs: fieldInputs }),
          }),
        measureBlocks: hfMeasureBlocks,
      };
    };
    const hfOptions = buildHfOptions(hfPageCountEstimate);
    let headerContentForRender = renderHfFromContentOrPm(
      headerContent,
      headerContentRId,
      hfPMs,
      contentWidth,
      hfMetricsHeader,
      hfOptions,
    );
    let footerContentForRender = renderHfFromContentOrPm(
      footerContent,
      footerContentRId,
      hfPMs,
      contentWidth,
      hfMetricsFooter,
      hfOptions,
    );
    const hasTitlePg = sectionProperties?.titlePg === true;
    let firstPageHeaderForRender = hasTitlePg
      ? renderHfFromContentOrPm(
          firstPageHeaderContent,
          firstPageHeaderContentRId,
          hfPMs,
          contentWidth,
          hfMetricsHeader,
          hfOptions,
        )
      : undefined;
    let firstPageFooterForRender = hasTitlePg
      ? renderHfFromContentOrPm(
          firstPageFooterContent,
          firstPageFooterContentRId,
          hfPMs,
          contentWidth,
          hfMetricsFooter,
          hfOptions,
        )
      : undefined;
    let headerContentByRId = renderHeaderFooterContentByRId(
      document?.package.headers,
      hfPMs,
      contentWidth,
      hfMetricsHeader,
      hfOptions,
    );
    let footerContentByRId = renderHeaderFooterContentByRId(
      document?.package.footers,
      hfPMs,
      contentWidth,
      hfMetricsFooter,
      hfOptions,
    );
    const pageGeometry = resolveBodyPageGeometry({
      blocks: newBlocks,
      pageSize,
      margins,
      columns,
      pageNumbering: getPageNumbering(sectionProperties),
      sections: sectionPropertiesForMargins,
      finalSection: document?.package.document.sections?.at(-1)?.properties,
      settings: documentSettings,
      sectionHeaderFooterRefs,
      header: headerContentForRender,
      footer: footerContentForRender,
      headerContentByRId,
      footerContentByRId,
    });
    const bodyBlocks = pageGeometry.blocks;
    outcome.blocks = bodyBlocks;
    const { blockWidths } = pageGeometry;
    recordPhaseDuration("header-footer", phaseStartedAt);

    phaseStartedAt = performance.now();
    const measureBody = (
      inputs: FloatingWrapInputs & { fieldValues: FieldTextValues },
    ) => pageGeometry.measure(bodyBlocks, inputs.fieldValues, inputs);
    const previousArtifacts = session.artifacts;
    const dirtyRange =
      options.measure === LAYOUT_MEASURE.incremental
        ? incrementalDirtyRange({
            session,
            state,
            preview: pendingTemplatePreview,
            measureInputs: flowOpts,
          })
        : null;
    const ordinaryFlow =
      projection.type !== "resolved" &&
      previewEntries.length === 0 &&
      previewHidden.length === 0;
    const edit =
      options.reason === "transaction" &&
      dirtyRange &&
      previousArtifacts &&
      session.lastPmDoc &&
      ordinaryFlow
        ? localParagraphEdit({
            previous: previousArtifacts,
            current: { blocks: bodyBlocks, blockWidths },
            before: session.lastPmDoc,
            after: state.doc,
            dirtyRange,
          })
        : undefined;
    const measureBlock: IncrementalMeasureInput["measureBlock"] = (
      block,
      blockWidth,
      blockIndex,
    ) =>
      measureSingleBlockWithoutFloatingZones({
        block,
        blockWidth,
        blockIndex,
        fieldValues: NO_FIELD_VALUES,
      });
    const incrementalResult =
      dirtyRange && previousArtifacts
        ? tryBuildIncrementalMeasures({
            previousBlocks: previousArtifacts.blocks,
            previousMeasures: previousArtifacts.measures,
            previousBlockWidths: previousArtifacts.blockWidths,
            nextBlocks: bodyBlocks,
            nextBlockWidths: blockWidths,
            dirtyRange,
            measureBlock,
          })
        : null;
    // A mixed document still resolves fields even if only one block needed measurement.
    const keptMeasures =
      incrementalResult?.measures ??
      (edit && measureLocalParagraph(edit, measureBlock));
    if (keptMeasures && previousArtifacts)
      recordReusedMeasures({
        blocks: bodyBlocks,
        measures: keptMeasures,
        previousMeasures: previousArtifacts.measures,
      });
    let forwardMeasures =
      keptMeasures ?? measureBody({ fieldValues: NO_FIELD_VALUES });
    let newMeasures = forwardMeasures;
    pendingArtifacts = {
      blocks: bodyBlocks,
      blockWidths,
      measures: newMeasures,
    };
    outcome.measures = newMeasures;
    recordPhaseDuration("measure-blocks", phaseStartedAt);

    // A note's fields are evaluated for the page it landed on in the last
    // painted layout, and checked against this one once it settles.
    let noteFields: NoteFieldInputs =
      session.lastNoteFields ??
      unplacedNoteFieldInputs(hfPageCountEstimate, fieldClock);
    let noteStories: NoteStoryFields[] = [];
    // Note stories convert and measure through the same options as the body.
    const buildNoteOptions = (): Parameters<
      typeof buildFootnoteContentMap
    >[3] & {
      measureBlocks: MeasureBlocksFn;
    } => {
      const noteOptions: Parameters<typeof buildFootnoteContentMap>[3] & {
        measureBlocks: MeasureBlocksFn;
      } = {
        ...resolvedDocumentSettings.storyFlowOptions,
        measureBlocks: (blocks, width, fieldValues) =>
          measureBlocks(blocks, width, fieldValues),
        resolveFields: (blocks, note) => {
          const values = resolveNoteFieldValues(blocks, note, noteFields);
          noteStories.push({ blocks, note, values });
          return values;
        },
        showCommentHighlights: displayCommentHighlights,
        ...(altChunkMarkerText === undefined ? {} : { altChunkMarkerText }),
        markupView,
      };
      if (flowOpts.styles) {
        noteOptions.styles = flowOpts.styles;
      }
      if (flowOpts.defaultSize !== undefined) {
        noteOptions.defaultSize = flowOpts.defaultSize;
      }
      if (_theme !== undefined) {
        noteOptions.theme = _theme;
      }
      if (document?.package.numbering !== undefined) {
        noteOptions.numbering = document.package.numbering;
      }
      noteOptions.fontAlternates = fontAlternates;
      if (session.embeddedFontFamilyMap) {
        noteOptions.embeddedFontFamilyMap = session.embeddedFontFamilyMap;
      }
      if (flowOpts.documentFontFacts !== undefined) {
        noteOptions.documentFontFacts = flowOpts.documentFontFacts;
      }
      return noteOptions;
    };

    // Endnotes paginate with the body, after its last block (or each
    // section's, for `w:pos="sectEnd"`). Converted and measured here, again
    // only when a note field reads a different page; spliced into whichever
    // body measures a layout pass uses.
    const prepareEndnotes = (): PreparedEndnoteAreas | undefined =>
      documentEndnotes
        ? prepareEndnoteAreas({
            blocks: bodyBlocks,
            endnotes: documentEndnotes,
            labels: endnoteLabels,
            position: endnotePosition,
            sections: sectionPropertiesForMargins,
            gutterSettings: documentSettings,
            separatorStories: {
              separator: document?.package.endnoteSeparator,
              continuationSeparator:
                document?.package.endnoteContinuationSeparator,
            },
            options: buildNoteOptions(),
          })
        : undefined;
    let endnoteAreas = prepareEndnotes();
    const paginateBody = (
      measures: Measure[],
      nextLayoutOpts: Parameters<typeof layoutResolvedDocument>[2],
    ): Layout => {
      if (endnoteAreas === undefined) {
        return layoutResolvedDocument(bodyBlocks, measures, nextLayoutOpts);
      }
      const flow = spliceEndnoteAreas(bodyBlocks, measures, endnoteAreas);
      return layoutResolvedDocument(flow.blocks, flow.measures, {
        ...nextLayoutOpts,
        noteAreas: endnoteAreas.noteAreas,
      });
    };
    let stabilizedFieldValues = NO_FIELD_VALUES;
    // The misses of the resolution `stabilizedFieldValues` came from.
    let unplacedFields: readonly UnplacedField[] = [];
    let wrapChanged = false;
    const layoutWithNoteAreas = (
      nextLayoutOpts: Parameters<typeof layoutResolvedDocument>[2],
    ): Layout => {
      const settled = settleBodyFloatingWrap({
        blocks: bodyBlocks,
        measures: forwardMeasures,
        layout: (measures) => paginateBody(measures, nextLayoutOpts),
        measure: (inputs) =>
          measureBody({ fieldValues: stabilizedFieldValues, ...inputs }),
      });
      // A new field pass has its own forward measures. Only a replacement
      // within this pass means placement itself changed the wrap.
      if (settled.measures !== forwardMeasures) wrapChanged = true;
      if (newMeasures !== settled.measures) {
        newMeasures = settled.measures;
        pendingArtifacts = {
          blocks: bodyBlocks,
          blockWidths,
          measures: newMeasures,
        };
        outcome.measures = newMeasures;
      }
      return settled.layout;
    };

    const withFootnoteHeights = (
      nextLayoutOpts: Parameters<typeof layoutResolvedDocument>[2],
    ): Parameters<typeof layoutResolvedDocument>[2] => {
      if (!hasFootnotes) {
        return nextLayoutOpts;
      }
      // Any per-fn wrapper margin applied by the painter is reserved
      // alongside content height. The value is zero for Word-like footnote
      // spacing; source paragraph spacing inside each note carries the
      // visible gaps. The layout engine adds the divider's height once per
      // fn-bearing page (in paginator.addFootnoteHeight).
      const footnoteHeightById = new Map<number, number>();
      for (const [id, content] of footnoteContentMap) {
        footnoteHeightById.set(
          id,
          content.height + FOOTNOTE_ENTRY_MARGIN_BOTTOM,
        );
      }
      return {
        ...nextLayoutOpts,
        ...(footnoteSeparator === undefined ? {} : { footnoteSeparator }),
        footnoteHeightById,
        footnoteHeadHeightById: footnoteHeadHeights(
          footnoteContentMap,
          footnoteHeightById,
        ),
        footnoteContinuation: nextLayoutOpts.footnoteContinuation ?? {
          trailingPages: 0,
        },
      };
    };

    // Step 3: Layout blocks onto pages (two-pass if footnotes exist)
    phaseStartedAt = performance.now();
    let newLayout: Layout;
    let pageFootnoteMap = new Map<number, number[]>();
    let footnoteContentMap = new Map<number, FootnoteContent>();
    let footnoteSeparator: FootnoteSeparatorBand | undefined;
    let footnoteContinuationSeparator: FootnoteSeparatorBand | undefined;

    // Common layout options for all passes
    const buildLayoutOpts = (): Parameters<
      typeof layoutResolvedDocument
    >[2] => {
      const nextLayoutOpts: Parameters<typeof layoutResolvedDocument>[2] = {
        ...pageGeometry.layoutOptions,
        ...resolvedDocumentSettings.layoutOptions,
        pageGap,
        mirrorMargins,
      };
      if (document?.package.document.sections !== undefined) {
        nextLayoutOpts.sectionVerticalAlignments =
          document.package.document.sections.map(
            ({ properties }) => properties.verticalAlign,
          );
      } else if (
        sectionProperties !== null &&
        sectionProperties !== undefined
      ) {
        nextLayoutOpts.sectionVerticalAlignments = [
          sectionProperties.verticalAlign,
        ];
      }
      if (nextLayoutOpts.sectionFirstPageMargins === undefined && hasTitlePg) {
        nextLayoutOpts.firstPageMargins = bodyMarginsClearHeaderFooter({
          authoredMargins: margins,
          pageHeight: pageSize.h,
          preparedHeader: firstPageHeaderForRender,
          preparedFooter: firstPageFooterForRender,
        });
      }
      return nextLayoutOpts;
    };
    const layoutOpts = buildLayoutOpts();
    // The exact options the layout was produced with, reused if the field-
    // width stabilization pass re-lays-out below.
    let layoutOptsUsed: Parameters<typeof layoutResolvedDocument>[2] =
      layoutOpts;

    const canReuseFootnotes =
      session.footnoteLayoutCache !== null &&
      session.lastMeasureInputs !== null &&
      sameMeasureInputs(session.lastMeasureInputs, flowOpts) &&
      session.footnoteLayoutCache.contentWidth === contentWidth &&
      session.footnoteLayoutCache.numbering === document?.package.numbering &&
      session.footnoteLayoutCache.overrideTableStyleFontSizeAndJustification ===
        resolvedDocumentSettings.storyFlowOptions
          .overrideTableStyleFontSizeAndJustification;
    let activeFootnoteCache: FootnoteLayoutCache | null = canReuseFootnotes
      ? session.footnoteLayoutCache
      : null;

    const measureCachedSeparator = (
      separator: Footnote | undefined,
      cached: CachedFootnoteSeparatorBand | undefined,
      noteOptions: ReturnType<typeof buildNoteOptions>,
    ): CachedFootnoteSeparatorBand => {
      if (
        cached !== undefined &&
        cached.separator === separator &&
        !cached.hasFields
      ) {
        return cached;
      }
      let hasFields = false;
      const resolveFields = noteOptions.resolveFields;
      const band = measureFootnoteSeparatorBand(
        separator,
        contentWidth,
        resolveFields === undefined
          ? noteOptions
          : {
              ...noteOptions,
              resolveFields: (blocks, note) => {
                const values = resolveFields(blocks, note);
                if (values.size > 0) {
                  hasFields = true;
                }
                return values;
              },
            },
      );
      return { separator, band, hasFields };
    };

    const prepareFootnotes = (
      footnotes: Parameters<typeof buildFootnoteContentMap>[0],
    ): void => {
      const noteOptions = buildNoteOptions();
      const nextEntries = new Map<number, CachedFootnoteEntry>();
      footnoteContentMap = buildFootnoteContentMap(
        footnotes,
        footnoteLabels,
        contentWidth,
        noteOptions,
        {
          ...(activeFootnoteCache === null
            ? {}
            : { previous: activeFootnoteCache.entries }),
          next: nextEntries,
        },
      );
      const nextSeparator = measureCachedSeparator(
        document?.package.footnoteSeparator,
        activeFootnoteCache?.separator,
        noteOptions,
      );
      const nextContinuationSeparator = measureCachedSeparator(
        document?.package.footnoteContinuationSeparator,
        activeFootnoteCache?.continuationSeparator,
        noteOptions,
      );
      footnoteSeparator = nextSeparator.band;
      footnoteContinuationSeparator = nextContinuationSeparator.band;
      activeFootnoteCache = {
        contentWidth,
        numbering: document?.package.numbering,
        overrideTableStyleFontSizeAndJustification:
          resolvedDocumentSettings.storyFlowOptions
            .overrideTableStyleFontSizeAndJustification,
        entries: nextEntries,
        separator: nextSeparator,
        continuationSeparator: nextContinuationSeparator,
      };
      pendingFootnoteCache = activeFootnoteCache;
    };

    if (hasFootnotes) {
      // Build footnote content and measure heights up front. The
      // per-fn height table feeds into the layout engine so each
      // body line carrying an fn ref reserves space for that fn
      // on its host page during placement. The engine retries only when
      // a later column grows the shared footnote band past earlier content.
      prepareFootnotes(documentFootnotes);

      layoutOptsUsed = withFootnoteHeights(layoutOpts);
    }
    // Replay the original sequence from the fallback measurement, never
    // start from a guessed fixed point. Each pass still resolves fields and
    // plans note windows, including the usual convergence checks and caps.
    const MAX_CACHED_PASSES = 6;
    let passes: PaginationPass[] | undefined =
      ordinaryFlow && !endnoteAreas ? [] : undefined;
    let replay = edit;
    let measuredFields = NO_FIELD_VALUES;
    const place = () => {
      if (!passes) return layoutWithNoteAreas(layoutOptsUsed);
      const optionsKey = paginationKey(layoutOptsUsed);
      if (optionsKey === undefined || passes.length === MAX_CACHED_PASSES) {
        passes = undefined;
        replay = undefined;
        return layoutWithNoteAreas(layoutOptsUsed);
      }
      const pass = matchingPass(replay, passes.length, measuredFields);
      const reused =
        replay && (passes.length === 0 || pass)
          ? reuseParagraphPages({
              edit: replay,
              measures: forwardMeasures,
              optionsKey,
              pass,
            })
          : undefined;
      if (!reused) replay = undefined;
      const placed = reused ?? layoutWithNoteAreas(layoutOptsUsed);
      if (reused) {
        newMeasures = forwardMeasures;
        pendingArtifacts.measures = newMeasures;
        outcome.measures = newMeasures;
      }
      if (wrapChanged) passes = undefined;
      else
        passes.push({
          layout: placed,
          optionsKey,
          measures: forwardMeasures,
          fields: measuredFields,
        });
      return placed;
    };
    newLayout = place();

    const rebuildFootnotePageMap = (): void => {
      pageFootnoteMap = new Map<number, number[]>();
      for (const page of newLayout.pages) {
        if (page.footnoteIds && page.footnoteIds.length > 0) {
          pageFootnoteMap.set(page.number, page.footnoteIds);
        }
      }
    };

    if (hasFootnotes) rebuildFootnotePageMap();

    const relayoutWithCurrentMeasures = (
      nextLayoutOpts: Parameters<typeof layoutResolvedDocument>[2],
    ): void => {
      layoutOptsUsed = withFootnoteHeights(nextLayoutOpts);
      newLayout = place();
      if (hasFootnotes) {
        rebuildFootnotePageMap();
      }
    };

    const bodyPlaces = () =>
      createFlowPlaces({
        blocks: bodyBlocks,
        measures: newMeasures,
        pages: newLayout.pages,
      });

    const stabilizeFieldWidths = (): void => {
      if (incrementalResult) {
        return;
      }
      const MAX_FIELD_STABILIZATION_PASSES = 3;
      let previousFieldValues: FieldTextValues | null = null;
      for (let pass = 0; pass < MAX_FIELD_STABILIZATION_PASSES; pass++) {
        const seqValues = buildSeqValues(bodyBlocks);
        const places = bodyPlaces();
        const bookmarkTextInputs =
          previousFieldValues === null
            ? { seqValues }
            : { fieldValues: previousFieldValues, seqValues };
        const resolved = resolveFieldValues({
          places,
          shared: {
            totalPages: newLayout.pages.length,
            bookmarkPages: buildBookmarkPageMap(places),
            bookmarkText: buildBookmarkText(
              bodyBlocks,
              bookmarkRanges(state.doc),
              bookmarkTextInputs,
            ),
            seqValues,
            sectionPageCounts: buildSectionPageCounts(newLayout.pages),
            clock: fieldClock,
          },
        });
        const { values, changed } = resolved;
        unplacedFields = resolved.unplaced;
        const settled =
          previousFieldValues === null
            ? !changed
            : fieldValuesEqual(previousFieldValues, values);
        if (settled) {
          stabilizedFieldValues = values;
          break;
        }
        previousFieldValues = values;
        stabilizedFieldValues = values;
        measuredFields = values;
        const next = passes && matchingPass(replay, passes.length, values);
        const local = replay && keptMeasures?.[replay.index];
        if (next && replay && local) {
          forwardMeasures = next.measures.slice();
          forwardMeasures[replay.index] = local;
        } else forwardMeasures = measureBody({ fieldValues: values });
        relayoutWithCurrentMeasures(layoutOptsUsed);
        pendingArtifacts = {
          blocks: bodyBlocks,
          blockWidths,
          measures: newMeasures,
        };
        outcome.measures = newMeasures;
      }
    };

    // Field-width stabilization: fields were measured at their cached
    // fallback text. Resolve them against this layout and, if a value's
    // width differs, re-measure and re-lay-out so wrapping matches what the
    // painter draws. PAGE/NUMPAGES depend on the layout they help produce,
    // so a re-layout can shift pages and change values again — iterate to a
    // fixed point with a small cap. Gated on a real change, so field-free
    // documents and most edits do zero passes; skipped on the incremental
    // (typing) path to keep keystrokes cheap.
    stabilizeFieldWidths();

    const settleFootnotes = (): void => {
      if (!hasFootnotes) {
        return;
      }
      const settled = settleFootnoteContinuation({
        layout: newLayout,
        contentById: footnoteContentMap,
        continuationSeparator: footnoteContinuationSeparator,
        used: {
          carriedHeights: layoutOptsUsed.footnoteCarriedHeights,
          trailingPages:
            layoutOptsUsed.footnoteContinuation?.trailingPages ?? 0,
        },
        // Fields are measured against the page count, which the new layout
        // changes.
        relayout: (carriedHeights, trailingPages) => {
          const next: Parameters<typeof layoutResolvedDocument>[2] = {
            ...layoutOptsUsed,
            footnoteContinuation: { trailingPages },
          };
          if (carriedHeights === undefined) {
            delete next.footnoteCarriedHeights;
          } else {
            next.footnoteCarriedHeights = carriedHeights;
          }
          relayoutWithCurrentMeasures(next);
          stabilizeFieldWidths();
          return newLayout;
        },
      });
      if (settled.changed) {
        newLayout = settled.layout;
        rebuildFootnotePageMap();
      }
    };
    settleFootnotes();

    const laidOutNoteFields = (): NoteFieldInputs => {
      const seqValues = buildSeqValues(bodyBlocks);
      const places = bodyPlaces();
      return {
        places: buildNotePlaces(newLayout.pages, (blockId) =>
          endnoteAreas?.noteStoryByBlockId.get(String(blockId)),
        ),
        shared: {
          totalPages: newLayout.pages.length,
          bookmarkPages: buildBookmarkPageMap(places),
          bookmarkText: buildBookmarkText(
            bodyBlocks,
            bookmarkRanges(state.doc),
            {
              fieldValues: stabilizedFieldValues,
              seqValues,
            },
          ),
          seqValues,
          sectionPageCounts: buildSectionPageCounts(newLayout.pages),
          clock: fieldClock,
        },
      };
    };
    // Notes were measured for the pages of the last painted layout. When this
    // layout moves a note or changes what its fields read, measure the notes
    // again and lay the body out around them. Every note field paints the text
    // it was measured at, so a capped run that has not settled still paints
    // what it measured. Notes without fields skip the check.
    const MAX_NOTE_FIELD_PASSES = 2;
    for (
      let pass = 0;
      pass < MAX_NOTE_FIELD_PASSES &&
      noteStories.some(({ values }) => values.size > 0);
      pass++
    ) {
      const laidOut = laidOutNoteFields();
      const settled = noteFieldsSettled(noteStories, laidOut);
      noteFields = laidOut;
      if (settled) {
        break;
      }
      noteStories = [];
      endnoteAreas = prepareEndnotes();
      if (hasFootnotes) {
        prepareFootnotes(documentFootnotes);
      }
      relayoutWithCurrentMeasures(layoutOpts);
      stabilizeFieldWidths();
      settleFootnotes();
    }

    pendingNoteFields = noteFields;
    // Reported once the footnote and note-field relayouts are done: the
    // pages paint the last resolution's values, so its misses are theirs.
    for (const field of unplacedFields) {
      recordUnplacedField(field);
    }

    const first = passes?.at(0);
    if (passes && first && (replay || bodyBlocks.every(canShiftPlacement))) {
      pendingArtifacts.pagination = {
        layout: first.layout,
        optionsKey: first.optionsKey,
        ...(passes.length > 1 ? { passes } : {}),
      };
    }

    newLayout = attachAuthoredMarginsToLayoutPages(newLayout, {
      authoredMargins: margins,
      mirrorMargins,
      sectionPropertiesForMargins,
      gutterSettings: documentSettings,
    });

    let runningStyleReferences: RunningStyleReferences | undefined;
    const getRunningStyleReferences = () =>
      (runningStyleReferences ??= collectRunningStyleReferences({
        pages: newLayout.pages,
        blocks: bodyBlocks,
        styles: flowOpts.styles,
      }));
    const rebuildHeaderFooterForLayout = (): void => {
      const seqValues = buildSeqValues(bodyBlocks);
      const places = bodyPlaces();
      const bookmarkTextInputs = {
        fieldValues: stabilizedFieldValues,
        seqValues,
      };
      const finalHfFieldInputs: StoryFieldInputs = {
        bookmarkPages: buildBookmarkPageMap(places),
        bookmarkText: buildBookmarkText(
          bodyBlocks,
          bookmarkRanges(state.doc),
          bookmarkTextInputs,
        ),
        seqValues,
        sectionPageCounts: buildSectionPageCounts(newLayout.pages),
        getRunningStyleReferences,
      };
      const finalHfOptions = buildHfOptions(
        newLayout.pages.length,
        finalHfFieldInputs,
      );
      headerContentForRender = renderHfFromContentOrPm(
        headerContent,
        headerContentRId,
        hfPMs,
        contentWidth,
        hfMetricsHeader,
        finalHfOptions,
      );
      footerContentForRender = renderHfFromContentOrPm(
        footerContent,
        footerContentRId,
        hfPMs,
        contentWidth,
        hfMetricsFooter,
        finalHfOptions,
      );
      firstPageHeaderForRender = hasTitlePg
        ? renderHfFromContentOrPm(
            firstPageHeaderContent,
            firstPageHeaderContentRId,
            hfPMs,
            contentWidth,
            hfMetricsHeader,
            finalHfOptions,
          )
        : undefined;
      firstPageFooterForRender = hasTitlePg
        ? renderHfFromContentOrPm(
            firstPageFooterContent,
            firstPageFooterContentRId,
            hfPMs,
            contentWidth,
            hfMetricsFooter,
            finalHfOptions,
          )
        : undefined;
      headerContentByRId = renderHeaderFooterContentByRId(
        document?.package.headers,
        hfPMs,
        contentWidth,
        hfMetricsHeader,
        finalHfOptions,
      );
      footerContentByRId = renderHeaderFooterContentByRId(
        document?.package.footers,
        hfPMs,
        contentWidth,
        hfMetricsFooter,
        finalHfOptions,
      );
    };

    rebuildHeaderFooterForLayout();

    outcome.layout = newLayout;
    recordPhaseDuration("layout-document", phaseStartedAt);

    // Step 4: Paint to DOM
    if (pagesContainer && painter) {
      phaseStartedAt = performance.now();
      // Build block lookup
      const blockLookup: BlockLookup = new Map();
      for (let i = 0; i < bodyBlocks.length; i++) {
        const block = bodyBlocks[i];
        const measure = newMeasures[i];
        if (block && measure) {
          blockLookup.set(String(block.id), { block, measure });
        }
      }
      for (const area of endnoteAreas?.areas ?? []) {
        for (const [index, block] of area.blocks.entries()) {
          const measure = area.measures[index];
          if (!measure) {
            continue;
          }
          const noteStory = endnoteAreas?.noteStoryByBlockId.get(
            String(block.id),
          );
          blockLookup.set(String(block.id), {
            block,
            measure,
            ...(noteStory === undefined ? {} : { noteStory }),
          });
        }
      }
      const continuationSeparator =
        endnoteAreas?.noteAreas.continuationSeparator;
      if (continuationSeparator) {
        blockLookup.set(
          String(continuationSeparator.block.id),
          continuationSeparator,
        );
      }
      outcome.blockLookup = blockLookup;

      // Build per-page footnote render items
      const footnotesByPage = hasFootnotes
        ? buildFootnoteRenderItems(
            pageFootnoteMap,
            footnoteContentMap,
            document,
          )
        : undefined;

      // Render pages to container.
      // Built incrementally so optional fields are only present when
      // defined (RenderPageOptions has `exactOptionalPropertyTypes`).
      const renderOpts: RenderPageOptions & {
        pageGap?: number;
        footnotesByPage?: Map<number, FootnoteRenderItem[]>;
      } = {
        ...embeddedFontFamilies,
        ...(documentFontFacts === undefined ? {} : { documentFontFacts }),
        pageGap,
        showShadow: true,
        blockLookup,
        titlePg: hasTitlePg,
      };
      if (showMarginGuides) {
        renderOpts.showMarginGuides = true;
        if (marginGuideColor !== undefined) {
          renderOpts.marginGuideColor = marginGuideColor;
        }
      }
      if (headerContentForRender) {
        renderOpts.headerContent = headerContentForRender;
      }
      if (footerContentForRender) {
        renderOpts.footerContent = footerContentForRender;
      }
      if (firstPageHeaderForRender) {
        renderOpts.firstPageHeaderContent = firstPageHeaderForRender;
      }
      if (firstPageFooterForRender) {
        renderOpts.firstPageFooterContent = firstPageFooterForRender;
      }
      if (headerContentByRId) {
        renderOpts.headerContentByRId = headerContentByRId;
      }
      if (footerContentByRId) {
        renderOpts.footerContentByRId = footerContentByRId;
      }
      if (
        sectionHeaderFooterRefs === undefined &&
        sectionProperties?.headerDistance !== undefined &&
        sectionProperties.headerDistance !== 0
      ) {
        renderOpts.headerDistance = twipsToPixels(
          sectionProperties.headerDistance,
        );
      }
      if (
        sectionHeaderFooterRefs === undefined &&
        sectionProperties?.footerDistance !== undefined &&
        sectionProperties.footerDistance !== 0
      ) {
        renderOpts.footerDistance = twipsToPixels(
          sectionProperties.footerDistance,
        );
      }
      if (sectionProperties?.pageBorders) {
        renderOpts.pageBorders = sectionProperties.pageBorders;
      }
      if (_theme) {
        renderOpts.theme = _theme;
      }
      if (footnotesByPage !== undefined && footnotesByPage.size > 0) {
        renderOpts.footnotesByPage = footnotesByPage;
      }
      // Per-section page counts so SECTIONPAGES fields resolve.
      renderOpts.sectionPageCounts = buildSectionPageCounts(newLayout.pages);
      if (runningStyleReferences !== undefined) {
        renderOpts.runningStyleReferences = runningStyleReferences;
      }
      // Document watermark (rendered behind every page). Build a
      // per-header-rId map so titlePg / even-odd / per-section
      // header parts each paint their own watermark; the painter
      // falls back to `renderOpts.watermark` for documents that
      // share one header. Picture watermarks use package-owned media
      // bytes only; linked targets remain unavailable to the painter.
      if (document) {
        const watermark = getDocumentWatermark(document);
        if (watermark) {
          renderOpts.watermark = watermark;
        }
        let watermarkByHeaderRId: Map<string, Watermark> | undefined;
        const headers = document.package.headers;
        if (headers) {
          watermarkByHeaderRId = new Map<string, Watermark>();
          for (const [rId, header] of headers) {
            if (header.watermark) {
              watermarkByHeaderRId.set(rId, header.watermark);
            }
          }
          if (watermarkByHeaderRId.size > 0) {
            renderOpts.watermarkByHeaderRId = watermarkByHeaderRId;
          }
        }
        // The renderer currently accepts one image source for all pages. Only
        // provide it when every active watermark resolves to that same source;
        // otherwise a page could paint another header's picture.
        const pictureSources = new Set(
          [watermark, ...(watermarkByHeaderRId?.values() ?? [])]
            .filter((candidate) => candidate !== undefined)
            .map((candidate) => resolveWatermarkImageSrc(document, candidate)),
        );
        const watermarkImageSrc =
          pictureSources.size === 1 ? [...pictureSources].at(0) : undefined;
        if (watermarkImageSrc !== undefined) {
          renderOpts.watermarkImageSrc = watermarkImageSrc;
        }
      }
      if (displayListPagePainter) {
        // Built once per layout run: `paintPage` is called per page, and
        // building the list per call would be quadratic in page count.
        renderOpts.paintPage = displayListPagePainter({
          layout: newLayout,
          blockLookup,
          doc: pagesContainer.ownerDocument,
          ...(document?.package.document.comments === undefined
            ? {}
            : { comments: displayCommentsFrom(survivingComments(document)) }),
          ...displayListFurnitureFrom(renderOpts),
          // Footnote bodies never reach `RenderPageOptions`: the existing
          // painter takes them per page through `footnotesByPage`, so the
          // furniture adapter cannot find them and the band would reserve its
          // height and paint nothing.
          ...(footnoteContentMap.size === 0
            ? {}
            : { footnoteContentById: footnoteContentMap }),
        }).paintPage;
      }
      // Read after measuring, so that it counts the families measured above.
      renderOpts.fontSet = readFontSetSignature();
      renderPages(newLayout.pages, pagesContainer, renderOpts);
      recordPhaseDuration("render-pages", phaseStartedAt);
    }

    // Commit the session memory only after layout AND paint have succeeded. A
    // paint throw is caught below and keeps the previous visible layout; marking
    // the doc as laid out here would make the next run skip a needed rerun and
    // leave stale pages.
    // Read the font set after measuring: a family this run measured first
    // joins the signature now, with the faces it measured in.
    const measuredFontSet = readFontSetSignature();
    labelMeasureCachesFontSet(measuredFontSet);
    session.artifacts = pendingArtifacts;
    session.lastTemplatePreview = pendingTemplatePreview;
    session.lastEditorState = state;
    session.lastPmDoc = state.doc;
    session.lastMeasureInputs = { ...flowOpts, fontSet: measuredFontSet };
    session.lastNoteFields = pendingNoteFields;
    session.footnoteLayoutCache = pendingFootnoteCache;
    recordLayoutComplete(reason);
  } catch (error) {
    const invalidHighlights = describeInvalidHighlightMarks(state.doc);
    recordLayoutError(
      reason,
      invalidHighlights
        ? new Error(`${String(error)} Invalid highlights: ${invalidHighlights}`)
        : error,
    );
    // Keep the previous visible layout if measurement or painting fails: drop
    // any partial outcome so the adapter applies nothing and the next run (the
    // session memory above was not committed) re-lays-out and repaints.
    outcome = {};
  }

  // Signal layout is complete for this sequence
  syncCoordinator.onLayoutComplete(currentEpoch);

  return outcome;
}
