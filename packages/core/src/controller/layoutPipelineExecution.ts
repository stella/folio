import type { EditorState } from "prosemirror-state";

import { survivingComments } from "@stll/docx-core/ops";

import { displayCommentsFrom } from "../display-list/build/commentAnnotations";
import type { createDisplayListPagePainter } from "../display-list/editor/displayListPagePainter";
import {
  displayListFurnitureFrom,
  type PageRendererName,
} from "../display-list/editor/pageRenderer";
import { resolveDocumentGridLinePitch } from "../docx/documentGrid";
import { formatOoxmlCounter } from "../docx/ooxmlCounterFormatter";
import { buildBookmarkPageMap } from "../fields/bookmarkPages";
import { buildBookmarkText } from "../fields/bookmarkText";
import {
  buildHeaderFooterFieldValues,
  fieldValuesEqual,
  resolveFieldValues,
} from "../fields/resolveFieldValues";
import type { HeaderFooterFieldInputs } from "../fields/resolveFieldValues";
import { buildSectionPageCounts } from "../fields/sectionPageCounts";
import { buildSeqValues } from "../fields/seqValues";
import {
  buildDocumentFontFacts,
  documentFontFactsCacheIdentity,
} from "../fonts/documentFontFacts";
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
  collectEndnoteRefs,
  collectFootnoteRefs,
  computeNoteDisplayNumbers,
  FOOTNOTE_ENTRY_MARGIN_BOTTOM,
  measureFootnoteSeparatorBand,
  remapNoteMarkerText,
} from "../layout-bridge/convert/footnoteLayout";
import type { MeasureBlocksFn } from "../layout-bridge/convert/footnoteLayout";
import type {
  ConvertHeaderFooterOptions,
  HeaderFooterMetrics,
} from "../layout-bridge/convert/headerFooterLayout";
import { remapMarkupViewBlocks } from "../layout-bridge/convert/markupViewFlow";
import { applyTemplatePreviewToBlocks } from "../layout-bridge/convert/templatePreviewFlow";
import {
  toFlowBlocks,
  WORD_UNSPECIFIED_FONT_SIZE,
} from "../layout-bridge/convert/toFlowBlocks";
import type { ToFlowBlocksOptions } from "../layout-bridge/convert/toFlowBlocks";
import { getColumns } from "../layout-bridge/sectionColumns";
import { layoutDocument } from "../layout-engine";
import type { ColumnLayout, SectionLayoutConfig } from "../layout-engine";
import { resolveAnchorLayoutInCellCompatibility } from "../layout-engine/anchorLayoutInCellCompatibility";
import {
  footnoteHeadHeights,
  settleFootnoteContinuation,
} from "../layout-engine/footnoteContinuation";
import { resolveJustificationCompatibility } from "../layout-engine/justificationCompatibility";
import { keepNextOverflowForCompatibility } from "../layout-engine/keepNextCompatibility";
import {
  recordLayoutComplete,
  recordLayoutError,
  recordLayoutPhase,
  recordLayoutStart,
  recordMarkupViewIncomplete,
} from "../layout-engine/layoutInstrumentation";
import type { LayoutPhase } from "../layout-engine/layoutInstrumentation";
import { resolveLineBreakRules } from "../layout-engine/lineBreakRulesCompatibility";
import {
  labelMeasureCachesFontSet,
  syncMeasureCachesToFontSet,
} from "../layout-engine/measure/cache";
import { collectRequestedHyphenationDictionaries } from "../layout-engine/measure/hyphenationDictionaries";
import {
  measureBlocks,
  measureSingleBlockWithoutFloatingZones,
} from "../layout-engine/measure/measureBlocks";
import {
  installCanvasMeasureProvider,
  resetCanvasContext,
} from "../layout-engine/measure/measureContainer";
import {
  type RaisedTableWrapInputs,
  settleRaisedTableWrap,
} from "../layout-engine/measure/raisedTableWrap";
import { forgetTableMeasures } from "../layout-engine/measure/tableMeasureMemo";
import { columnBalancingForCompatibility } from "../layout-engine/noColumnBalanceCompatibility";
import {
  resolveBodyTableLeadingSpacing,
  resolveEffectiveParagraphSpacingTree,
} from "../layout-engine/paragraphSpacing";
import { paragraphStartBreakSpacingForCompatibility } from "../layout-engine/paragraphStartBreakCompatibility";
import { tableHeaderGroupStartForCompatibility } from "../layout-engine/tableHeaderCompatibility";
import { resolveTableIndentCompatibility } from "../layout-engine/tableIndentCompatibility";
import type {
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
import { tryBuildIncrementalMeasures } from "../paged-layout/incrementalMeasure";
import type { DirtyRange } from "../paged-layout/incrementalMeasure";
import type { LayoutSelectionGate } from "../paged-layout/LayoutSelectionGate";
import { computePerBlockMeasureInputs } from "../paged-layout/sectionBlockWidths";
import {
  getMargins,
  getPageNumbering,
  getPageSize,
  type GutterSettings,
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
import type { HyphenationReadiness } from "./hyphenationReadiness";
import { LAYOUT_MEASURE, type LayoutRunOptions } from "./layoutRunOptions";
import type {
  LayoutArtifacts,
  LayoutMeasureInputs,
  LayoutSession,
  LayoutTemplatePreview,
} from "./layoutSession";

const formatEndnoteTexts = (
  numbers: ReadonlyMap<number, number>,
  formatNumber: (displayNumber: number) => string,
): ReadonlyMap<number, string> => {
  const texts = new Map<number, string>();
  for (const [id, displayNumber] of numbers) {
    texts.set(id, formatNumber(displayNumber));
  }
  return texts;
};

const sameMeasureInputs = (
  left: LayoutMeasureInputs,
  right: LayoutMeasureInputs,
): boolean =>
  left.embeddedFontFamilyMap === right.embeddedFontFamilyMap &&
  left.documentFontFactsCacheIdentity ===
    right.documentFontFactsCacheIdentity &&
  left.styles === right.styles &&
  left.theme === right.theme &&
  left.defaultTabStop === right.defaultTabStop &&
  left.pageContentHeight === right.pageContentHeight &&
  left.fontSet === right.fontSet &&
  left.fontAlternates.size === right.fontAlternates.size &&
  [...left.fontAlternates].every(
    ([name, alternate]) => right.fontAlternates.get(name) === alternate,
  ) &&
  left.markupView === right.markupView &&
  left.showCommentHighlights === right.showCommentHighlights &&
  left.altChunkMarkerText === right.altChunkMarkerText;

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

type BodyMarginClearanceOptions = {
  authoredMargins: PageMargins;
  preparedHeader: HeaderFooterContent | undefined;
  preparedFooter: HeaderFooterContent | undefined;
};

function bodyMarginsClearHeaderFooter({
  authoredMargins,
  preparedHeader,
  preparedFooter,
}: BodyMarginClearanceOptions): PageMargins {
  // OOXML uses the sign to select fixed body insets that may overlap
  // header/footer content. The distance from the page edge is its magnitude.
  const top =
    authoredMargins.top < 0
      ? -authoredMargins.top
      : Math.max(
          authoredMargins.top,
          preparedHeader
            ? (authoredMargins.header ?? 0) +
                (preparedHeader.marginPushBottom ?? preparedHeader.height)
            : 0,
          preparedHeader?.bodyTopClearance ?? 0,
        );
  const bottom =
    authoredMargins.bottom < 0
      ? -authoredMargins.bottom
      : Math.max(
          authoredMargins.bottom,
          preparedFooter
            ? (authoredMargins.footer ?? 0) +
                (preparedFooter.marginPushBottom ?? preparedFooter.height)
            : 0,
        );
  if (top === authoredMargins.top && bottom === authoredMargins.bottom) {
    return authoredMargins;
  }
  return { ...authoredMargins, top, bottom };
}

type SectionHeaderFooterClearanceOptions = {
  authoredMargins: PageMargins;
  sectionHeaderFooterRefs: PageHeaderFooterRefs[] | undefined;
  headerContentByRId: Map<string, HeaderFooterContent> | undefined;
  footerContentByRId: Map<string, HeaderFooterContent> | undefined;
};

function bodyBlocksClearSectionHeaderFooter(
  blocks: FlowBlock[],
  {
    authoredMargins,
    sectionHeaderFooterRefs,
    headerContentByRId,
    footerContentByRId,
  }: SectionHeaderFooterClearanceOptions,
): FlowBlock[] {
  if (!sectionHeaderFooterRefs) {
    return blocks;
  }

  let sectionIndex = 0;
  let currentAuthoredMargins = authoredMargins;
  let changed = false;
  const nextBlocks = blocks.map((block) => {
    if (block.kind !== "sectionBreak") {
      return block;
    }

    currentAuthoredMargins = block.margins ?? currentAuthoredMargins;
    const refs = sectionHeaderFooterRefs[sectionIndex];
    sectionIndex += 1;
    const effectiveMargins = bodyMarginsClearHeaderFooter({
      authoredMargins: currentAuthoredMargins,
      preparedHeader: refs?.headerDefault
        ? headerContentByRId?.get(refs.headerDefault)
        : undefined,
      preparedFooter: refs?.footerDefault
        ? footerContentByRId?.get(refs.footerDefault)
        : undefined,
    });
    if (
      effectiveMargins === currentAuthoredMargins &&
      block.margins === currentAuthoredMargins
    ) {
      return block;
    }

    changed = true;
    return { ...block, margins: effectiveMargins };
  });

  return changed ? nextBlocks : blocks;
}

const arePageMarginsEqual = (left: PageMargins, right: PageMargins): boolean =>
  left.top === right.top &&
  left.right === right.right &&
  left.bottom === right.bottom &&
  left.left === right.left &&
  left.header === right.header &&
  left.footer === right.footer;

const mirrorPageMarginsIfNeeded = (
  authoredMargins: PageMargins,
  pageNumber: number,
  mirrorMargins: boolean,
): PageMargins =>
  mirrorMargins && pageNumber % 2 === 0
    ? {
        ...authoredMargins,
        left: authoredMargins.right,
        right: authoredMargins.left,
      }
    : authoredMargins;

function attachAuthoredMarginsToLayoutPages(
  layout: Layout,
  options: {
    authoredMargins: PageMargins;
    mirrorMargins: boolean;
    sectionPropertiesForMargins: readonly (SectionProperties | undefined)[];
    gutterSettings: GutterSettings | undefined;
  },
): Layout {
  let changed = false;
  const pages = layout.pages.map((page) => {
    const sectionProperties =
      options.sectionPropertiesForMargins[page.sectionIndex ?? 0];
    const authoredMargins = mirrorPageMarginsIfNeeded(
      sectionProperties
        ? getMargins(sectionProperties, options.gutterSettings)
        : options.authoredMargins,
      page.number,
      options.mirrorMargins,
    );
    if (
      page.authoredMargins &&
      arePageMarginsEqual(page.authoredMargins, authoredMargins)
    ) {
      return page;
    }
    changed = true;
    return { ...page, authoredMargins };
  });
  return changed ? { ...layout, pages } : layout;
}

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
    const measureInputs: LayoutMeasureInputs = {
      ...embeddedFontFamilies,
      documentFontFactsCacheIdentity:
        documentFontFactsCacheIdentity(documentFontFacts),
      styles,
      theme: _theme,
      defaultTabStop,
      pageContentHeight,
      fontSet,
      fontAlternates,
      markupView,
      showCommentHighlights: displayCommentHighlights,
      ...(altChunkMarkerText === undefined ? {} : { altChunkMarkerText }),
    };
    // A table's measure is reused across passes only while what measuring
    // reads stays as it was.
    if (
      session.lastMeasureInputs &&
      !sameMeasureInputs(session.lastMeasureInputs, measureInputs)
    )
      forgetTableMeasures();
    const flowOpts: ToFlowBlocksOptions = {
      showCommentHighlights: displayCommentHighlights,
      ...(altChunkMarkerText === undefined ? {} : { altChunkMarkerText }),
      ...embeddedFontFamilies,
      ...(documentFontFacts === undefined ? {} : { documentFontFacts }),
      pageContentHeight,
      fontAlternates,
      ...(styles ? { styles } : {}),
      ...(document === null ? {} : { defaultSize: WORD_UNSPECIFIED_FONT_SIZE }),
      paragraphBlocks: session.paragraphBlocks,
    };
    if (_theme !== undefined) {
      flowOpts.theme = _theme;
    }
    // Stamp the document's `w:defaultTabStop` onto every paragraph so
    // list-marker tab-stop math (renderParagraph + measureParagraph)
    // uses the right grid. Absent settings.xml falls back to the
    // OOXML default inside `getListMarkerInlineWidth`.
    if (defaultTabStop !== undefined) {
      flowOpts.defaultTabStopTwips = defaultTabStop;
    }
    if (document?.package.settings?.splitPageBreakAndParagraphMark === true) {
      flowOpts.splitPageBreakAndParagraphMark = true;
    }
    const lineBreakRules = resolveLineBreakRules(document?.package.settings);
    if (lineBreakRules) {
      flowOpts.lineBreakRules = lineBreakRules;
    }
    if (document?.package.settings?.doNotUseHTMLParagraphAutoSpacing === true) {
      flowOpts.doNotUseHTMLParagraphAutoSpacing = true;
    }
    const documentSettings = document?.package.settings;
    const justificationCompatibility = resolveJustificationCompatibility(
      documentSettings?.compatibilityMode,
    );
    if (justificationCompatibility) {
      flowOpts.justificationCompatibility = justificationCompatibility;
    }
    const tableIndentCompatibility = resolveTableIndentCompatibility(
      documentSettings?.compatibilityMode,
    );
    if (tableIndentCompatibility) {
      flowOpts.tableIndentCompatibility = tableIndentCompatibility;
    }
    if (
      resolveAnchorLayoutInCellCompatibility(
        documentSettings?.compatibilityMode,
      )
    ) {
      flowOpts.forceAnchorLayoutInCell = true;
    }
    if (documentSettings?.gutterAtTop === true) {
      flowOpts.gutterAtTop = true;
    }
    if (documentSettings?.autoHyphenation === true) {
      flowOpts.automaticHyphenation = {
        enabled: true,
        ...(documentSettings.doNotHyphenateCaps !== undefined
          ? { doNotHyphenateCaps: documentSettings.doNotHyphenateCaps }
          : {}),
        ...(documentSettings.consecutiveHyphenLimit !== undefined
          ? { consecutiveLineLimit: documentSettings.consecutiveHyphenLimit }
          : {}),
        ...(documentSettings.hyphenationZoneTwips !== undefined
          ? { hyphenationZoneTwips: documentSettings.hyphenationZoneTwips }
          : {}),
      };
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
    let newBlocks = toFlowBlocks(flowDoc, flowOpts);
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

    // Body note markers carry the raw `w:id` as their run text (the PM doc
    // stores it that way; the save path serializes from the mark attrs).
    // Remap them to Word's sequential reference-order numbers here, before
    // measurement, so the measured widths match the painted digits and the
    // marker agrees with the footnote-area number built from the same map.
    const footnoteDisplayNumbers = documentFootnotes
      ? computeNoteDisplayNumbers(
          documentFootnotes,
          footnoteRefs.map((ref) => ref.footnoteId),
        )
      : undefined;
    const documentEndnotes = markupViewNotes(
      document?.package.endnotes,
      markupView,
      state,
      document,
    );
    const endnoteDisplayNumbers = documentEndnotes
      ? computeNoteDisplayNumbers(
          documentEndnotes,
          collectEndnoteRefs(newBlocks).map((ref) => ref.endnoteId),
        )
      : undefined;
    const endnoteNumberFormat =
      document?.package.document.sections?.at(-1)?.properties.endnotePr
        ?.numFmt ??
      document?.package.settings?.endnotePr?.numFmt ??
      "lowerRoman";
    const endnoteTexts = endnoteDisplayNumbers
      ? formatEndnoteTexts(endnoteDisplayNumbers, (displayNumber) =>
          formatOoxmlCounter(displayNumber, endnoteNumberFormat),
        )
      : undefined;
    newBlocks = remapNoteMarkerText(newBlocks, {
      ...(footnoteDisplayNumbers
        ? { footnoteNumbers: footnoteDisplayNumbers }
        : {}),
      ...(endnoteTexts ? { endnoteTexts } : {}),
    });
    newBlocks = resolveBodyTableLeadingSpacing(newBlocks);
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
    const hfClock = new Date();
    const buildHfOptions = (
      pageCount: number,
      fieldInputs?: HeaderFooterFieldInputs,
    ) => {
      const hfMeasureBlocks: MeasureBlocksFn = (hfBlocks, hfWidth) =>
        measureBlocks(
          hfBlocks,
          hfWidth,
          undefined,
          undefined,
          buildHeaderFooterFieldValues(
            hfBlocks,
            pageCount,
            hfClock,
            fieldInputs,
          ),
          { allowEndTabOverflow: true },
        );
      return {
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
        measureBlocks: hfMeasureBlocks,
        ...(defaultTabStop !== undefined
          ? { defaultTabStopTwips: defaultTabStop }
          : {}),
        ...(flowOpts.lineBreakRules
          ? { lineBreakRules: flowOpts.lineBreakRules }
          : {}),
        ...(flowOpts.doNotUseHTMLParagraphAutoSpacing
          ? { doNotUseHTMLParagraphAutoSpacing: true as const }
          : {}),
        ...(flowOpts.justificationCompatibility
          ? { justificationCompatibility: flowOpts.justificationCompatibility }
          : {}),
        ...(flowOpts.tableIndentCompatibility
          ? { tableIndentCompatibility: flowOpts.tableIndentCompatibility }
          : {}),
        ...(flowOpts.automaticHyphenation
          ? { automaticHyphenation: flowOpts.automaticHyphenation }
          : {}),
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
    const sectionPropertiesForMargins =
      document?.package.document.sections?.map(
        (section) => section.properties,
      ) ?? (sectionProperties ? [sectionProperties] : []);
    const sectionEvenPageMargins = sectionHeaderFooterRefs?.map(
      (refs, index) => {
        if (refs.evenAndOddHeaders !== true) {
          return undefined;
        }
        const properties = sectionPropertiesForMargins[index];
        const authoredMargins = properties
          ? getMargins(properties, documentSettings)
          : margins;
        return bodyMarginsClearHeaderFooter({
          authoredMargins,
          preparedHeader: refs.headerEven
            ? headerContentByRId?.get(refs.headerEven)
            : undefined,
          preparedFooter: refs.footerEven
            ? footerContentByRId?.get(refs.footerEven)
            : undefined,
        });
      },
    );

    // Each section's own `w:titlePg` (§17.10.6) decides whether its first page
    // shows first-page parts, so each section clears its own first-page parts.
    const sectionFirstPageMargins = sectionHeaderFooterRefs?.map(
      (refs, index) => {
        if (refs.titlePg !== true) {
          return undefined;
        }
        const properties = sectionPropertiesForMargins[index];
        const authoredMargins = properties
          ? getMargins(properties, documentSettings)
          : margins;
        return bodyMarginsClearHeaderFooter({
          authoredMargins,
          preparedHeader: refs.headerFirst
            ? headerContentByRId?.get(refs.headerFirst)
            : undefined,
          preparedFooter: refs.footerFirst
            ? footerContentByRId?.get(refs.footerFirst)
            : undefined,
        });
      },
    );

    newBlocks = bodyBlocksClearSectionHeaderFooter(newBlocks, {
      authoredMargins: margins,
      sectionHeaderFooterRefs,
      headerContentByRId,
      footerContentByRId,
    });
    outcome.blocks = newBlocks;

    const initialBodyMargins = bodyMarginsClearHeaderFooter({
      authoredMargins: margins,
      preparedHeader: headerContentForRender,
      preparedFooter: footerContentForRender,
    });

    recordPhaseDuration("header-footer", phaseStartedAt);

    // Compute per-block widths and band geometry from the effective body
    // margins after normal in-flow header/footer content has been accounted for.
    phaseStartedAt = performance.now();
    const bodyLayoutConfig: SectionLayoutConfig = {
      pageSize,
      margins: initialBodyMargins,
      pageNumbering: getPageNumbering(sectionProperties),
    };
    if (columns !== undefined) {
      bodyLayoutConfig.columns = columns;
    }
    const finalSectionProperties =
      document?.package.document.sections?.at(-1)?.properties;
    const finalHeaderRId = sectionHeaderFooterRefs?.at(-1)?.headerDefault;
    let finalHeaderForLayout = headerContentForRender;
    if (finalHeaderRId) {
      finalHeaderForLayout = headerContentByRId?.get(finalHeaderRId);
    } else if (sectionHeaderFooterRefs !== undefined) {
      finalHeaderForLayout = undefined;
    }
    const finalFooterRId = sectionHeaderFooterRefs?.at(-1)?.footerDefault;
    let finalFooterForLayout = footerContentForRender;
    if (finalFooterRId) {
      finalFooterForLayout = footerContentByRId?.get(finalFooterRId);
    } else if (sectionHeaderFooterRefs !== undefined) {
      finalFooterForLayout = undefined;
    }
    const finalLayoutConfig: SectionLayoutConfig = finalSectionProperties
      ? {
          pageSize: getPageSize(finalSectionProperties),
          margins: bodyMarginsClearHeaderFooter({
            authoredMargins: getMargins(
              finalSectionProperties,
              documentSettings,
            ),
            preparedHeader: finalHeaderForLayout,
            preparedFooter: finalFooterForLayout,
          }),
          pageNumbering: getPageNumbering(finalSectionProperties),
        }
      : bodyLayoutConfig;
    const finalColumns = getColumns(finalSectionProperties);
    if (finalColumns !== undefined) {
      finalLayoutConfig.columns = finalColumns;
    }
    const blockMeasureInputs = computePerBlockMeasureInputs({
      blocks: newBlocks,
      bodyConfig: bodyLayoutConfig,
      finalConfig: finalLayoutConfig,
    });
    const blockWidths = blockMeasureInputs.widths;
    const bodyMeasureGeometry = {
      pageWidth: blockMeasureInputs.pageWidths,
      pageHeight: blockMeasureInputs.pageHeights,
      marginLeft: blockMeasureInputs.marginLefts,
      marginRight: blockMeasureInputs.marginRights,
      marginBottom: blockMeasureInputs.marginBottoms,
      contentLeft: blockMeasureInputs.contentLefts,
      physicalPage: {
        pageWidth: blockMeasureInputs.physicalPageGeometry.pageWidths,
        pageHeight: blockMeasureInputs.physicalPageGeometry.pageHeights,
        marginTop: blockMeasureInputs.physicalPageGeometry.marginTops,
        marginLeft: blockMeasureInputs.physicalPageGeometry.marginLefts,
        marginRight: blockMeasureInputs.physicalPageGeometry.marginRights,
        marginBottom: blockMeasureInputs.physicalPageGeometry.marginBottoms,
      },
      columnIndex: blockMeasureInputs.columnIndices,
      columnCount: blockMeasureInputs.columnCounts,
      sectionAdvances: blockMeasureInputs.sectionAdvances,
    };
    const measureBody = (
      inputs: {
        fieldValues?: ReadonlyMap<number, string> | undefined;
        raisedTableWrap?: RaisedTableWrapInputs;
      } = {},
    ) =>
      measureBlocks(
        newBlocks,
        blockWidths,
        blockMeasureInputs.marginTops,
        bodyMeasureGeometry,
        inputs.fieldValues,
        inputs,
      );
    const previousArtifacts = session.artifacts;
    const dirtyRange =
      options.measure === LAYOUT_MEASURE.incremental
        ? incrementalDirtyRange({
            session,
            state,
            preview: pendingTemplatePreview,
            measureInputs,
          })
        : null;
    const incrementalResult =
      dirtyRange && previousArtifacts
        ? tryBuildIncrementalMeasures({
            previousBlocks: previousArtifacts.blocks,
            previousMeasures: previousArtifacts.measures,
            previousBlockWidths: previousArtifacts.blockWidths,
            nextBlocks: newBlocks,
            nextBlockWidths: blockWidths,
            dirtyRange,
            measureBlock: measureSingleBlockWithoutFloatingZones,
          })
        : null;
    let forwardMeasures = incrementalResult?.measures ?? measureBody();
    let newMeasures = forwardMeasures;
    // Match the historical post-measure suppression timing while keeping the
    // authored flow tree immutable. Layout, painting, and cached artifacts all
    // consume the same derived block identities from this point forward.
    newBlocks = resolveEffectiveParagraphSpacingTree(newBlocks);
    outcome.blocks = newBlocks;
    pendingArtifacts = {
      blocks: newBlocks,
      blockWidths,
      measures: newMeasures,
    };
    outcome.measures = newMeasures;
    recordPhaseDuration("measure-blocks", phaseStartedAt);

    // Note stories convert and measure through the same options as the body.
    const buildNoteOptions = (): Parameters<
      typeof buildFootnoteContentMap
    >[3] & {
      measureBlocks: MeasureBlocksFn;
    } => {
      const noteOptions: Parameters<typeof buildFootnoteContentMap>[3] & {
        measureBlocks: MeasureBlocksFn;
      } = {
        measureBlocks,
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
      if (defaultTabStop !== undefined) {
        noteOptions.defaultTabStopTwips = defaultTabStop;
      }
      if (flowOpts.lineBreakRules) {
        noteOptions.lineBreakRules = flowOpts.lineBreakRules;
      }
      if (flowOpts.doNotUseHTMLParagraphAutoSpacing) {
        noteOptions.doNotUseHTMLParagraphAutoSpacing = true;
      }
      if (flowOpts.justificationCompatibility) {
        noteOptions.justificationCompatibility =
          flowOpts.justificationCompatibility;
      }
      if (flowOpts.tableIndentCompatibility) {
        noteOptions.tableIndentCompatibility =
          flowOpts.tableIndentCompatibility;
      }
      if (flowOpts.automaticHyphenation) {
        noteOptions.automaticHyphenation = flowOpts.automaticHyphenation;
      }
      return noteOptions;
    };

    // Endnotes paginate with the body, after its last block (or each
    // section's, for `w:pos="sectEnd"`). Converted and measured once here;
    // spliced into whichever body measures a layout pass uses.
    const endnoteAreas: PreparedEndnoteAreas | undefined =
      documentEndnotes && endnoteDisplayNumbers && endnoteTexts
        ? prepareEndnoteAreas({
            blocks: newBlocks,
            endnotes: documentEndnotes,
            displayNumbers: endnoteDisplayNumbers,
            displayTexts: endnoteTexts,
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
    const paginateBody = (
      measures: Measure[],
      nextLayoutOpts: Parameters<typeof layoutDocument>[2],
    ): Layout => {
      if (endnoteAreas === undefined) {
        return layoutDocument(newBlocks, measures, nextLayoutOpts);
      }
      const flow = spliceEndnoteAreas(newBlocks, measures, endnoteAreas);
      return layoutDocument(flow.blocks, flow.measures, {
        ...nextLayoutOpts,
        noteAreas: endnoteAreas.noteAreas,
      });
    };
    let stabilizedFieldValues: Map<number, string> | undefined;
    const layoutWithNoteAreas = (
      nextLayoutOpts: Parameters<typeof layoutDocument>[2],
    ): Layout => {
      const settled = settleRaisedTableWrap({
        blocks: newBlocks,
        measures: forwardMeasures,
        layout: (measures) => paginateBody(measures, nextLayoutOpts),
        measure: (raisedTableWrap) =>
          measureBody({ fieldValues: stabilizedFieldValues, raisedTableWrap }),
      });
      if (newMeasures !== settled.measures) {
        newMeasures = settled.measures;
        pendingArtifacts = {
          blocks: newBlocks,
          blockWidths,
          measures: newMeasures,
        };
        outcome.measures = newMeasures;
      }
      return settled.layout;
    };

    const withFootnoteHeights = (
      nextLayoutOpts: Parameters<typeof layoutDocument>[2],
    ): Parameters<typeof layoutDocument>[2] => {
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
    const buildLayoutOpts = (): Parameters<typeof layoutDocument>[2] => {
      const nextLayoutOpts: Parameters<typeof layoutDocument>[2] = {
        pageSize,
        margins: initialBodyMargins,
        pageNumbering: bodyLayoutConfig.pageNumbering,
        pageGap,
        mirrorMargins,
        columnBalancing: columnBalancingForCompatibility(
          document?.package.settings?.noColumnBalance,
          document?.package.settings?.compatibilityMode,
        ),
        tableHeaderGroupStart: tableHeaderGroupStartForCompatibility(
          document?.package.settings?.compatibilityMode,
        ),
        keepNextOverflow: keepNextOverflowForCompatibility(
          document?.package.settings?.compatibilityMode,
        ),
        paragraphStartBreakSpacing: paragraphStartBreakSpacingForCompatibility(
          document?.package.settings?.compatibilityMode,
        ),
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
      if (sectionFirstPageMargins !== undefined) {
        nextLayoutOpts.sectionFirstPageMargins = sectionFirstPageMargins;
      } else if (hasTitlePg) {
        nextLayoutOpts.firstPageMargins = bodyMarginsClearHeaderFooter({
          authoredMargins: margins,
          preparedHeader: firstPageHeaderForRender,
          preparedFooter: firstPageFooterForRender,
        });
      }
      if (finalSectionProperties) {
        nextLayoutOpts.finalPageSize = finalLayoutConfig.pageSize;
        nextLayoutOpts.finalMargins = finalLayoutConfig.margins;
        nextLayoutOpts.finalColumns = finalLayoutConfig.columns ?? {
          count: 1,
          gap: 0,
        };
        nextLayoutOpts.finalPageNumbering = finalLayoutConfig.pageNumbering;
      }
      if (columns !== undefined) {
        nextLayoutOpts.columns = columns;
      }
      if (sectionHeaderFooterRefs !== undefined) {
        nextLayoutOpts.sectionHeaderFooterRefs = sectionHeaderFooterRefs;
      }
      if (sectionEvenPageMargins !== undefined) {
        nextLayoutOpts.sectionEvenPageMargins = sectionEvenPageMargins;
      }
      return nextLayoutOpts;
    };
    const layoutOpts = buildLayoutOpts();
    // The exact options the layout was produced with, reused if the field-
    // width stabilization pass re-lays-out below.
    let layoutOptsUsed: Parameters<typeof layoutDocument>[2] = layoutOpts;

    if (hasFootnotes) {
      // Build footnote content and measure heights up front. The
      // per-fn height table feeds into the layout engine so each
      // body line carrying an fn ref reserves space for that fn
      // on its host page during placement. The engine retries only when
      // a later column grows the shared footnote band past earlier content.
      footnoteContentMap = buildFootnoteContentMap(
        documentFootnotes,
        footnoteRefs,
        contentWidth,
        buildNoteOptions(),
      );
      footnoteSeparator = measureFootnoteSeparatorBand(
        document?.package.footnoteSeparator,
        contentWidth,
        buildNoteOptions(),
      );
      footnoteContinuationSeparator = measureFootnoteSeparatorBand(
        document?.package.footnoteContinuationSeparator,
        contentWidth,
        buildNoteOptions(),
      );

      layoutOptsUsed = withFootnoteHeights(layoutOpts);
      newLayout = layoutWithNoteAreas(layoutOptsUsed);

      // The layout engine assigned `page.footnoteIds` line-by-
      // line via `paginator.addFootnoteHeight(_, ids)`, so a fn
      // ref in a continuation fragment of a split paragraph
      // lands on the page where the ref-bearing line actually
      // is. Build pageFootnoteMap from those page records (not
      // from `mapFootnotesToPages`'s pmRange scan, which can't
      // disambiguate split-paragraph halves; Codex PR #258).
      pageFootnoteMap = new Map<number, number[]>();
      for (const page of newLayout.pages) {
        if (page.footnoteIds && page.footnoteIds.length > 0) {
          pageFootnoteMap.set(page.number, page.footnoteIds);
        }
      }
    } else {
      // No footnotes — single pass
      newLayout = layoutWithNoteAreas(layoutOpts);
    }

    const rebuildFootnotePageMap = (): void => {
      pageFootnoteMap = new Map<number, number[]>();
      for (const page of newLayout.pages) {
        if (page.footnoteIds && page.footnoteIds.length > 0) {
          pageFootnoteMap.set(page.number, page.footnoteIds);
        }
      }
    };

    const relayoutWithCurrentMeasures = (
      nextLayoutOpts: Parameters<typeof layoutDocument>[2],
    ): void => {
      layoutOptsUsed = withFootnoteHeights(nextLayoutOpts);
      newLayout = layoutWithNoteAreas(layoutOptsUsed);
      if (hasFootnotes) {
        rebuildFootnotePageMap();
      }
    };

    const stabilizeFieldWidths = (): void => {
      if (incrementalResult) {
        return;
      }
      const MAX_FIELD_STABILIZATION_PASSES = 3;
      const fieldClock = new Date();
      let previousFieldValues: Map<number, string> | null = null;
      for (let pass = 0; pass < MAX_FIELD_STABILIZATION_PASSES; pass++) {
        const seqValues = buildSeqValues(newBlocks);
        const bookmarkTextInputs =
          previousFieldValues === null
            ? { seqValues }
            : { fieldValues: previousFieldValues, seqValues };
        const { values, changed } = resolveFieldValues(
          newBlocks,
          newLayout.pages,
          {
            totalPages: newLayout.pages.length,
            bookmarkPages: buildBookmarkPageMap(newLayout.pages, newBlocks),
            bookmarkText: buildBookmarkText(newBlocks, bookmarkTextInputs),
            seqValues,
            sectionPageCounts: buildSectionPageCounts(newLayout.pages),
            now: fieldClock,
          },
        );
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
        forwardMeasures = measureBody({ fieldValues: values });
        relayoutWithCurrentMeasures(layoutOptsUsed);
        pendingArtifacts = {
          blocks: newBlocks,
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

    if (hasFootnotes) {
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
          const next: Parameters<typeof layoutDocument>[2] = {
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
    }

    newLayout = attachAuthoredMarginsToLayoutPages(newLayout, {
      authoredMargins: margins,
      mirrorMargins,
      sectionPropertiesForMargins,
      gutterSettings: documentSettings,
    });

    const rebuildHeaderFooterForLayout = (): void => {
      const seqValues = buildSeqValues(newBlocks);
      const bookmarkTextInputs =
        stabilizedFieldValues === undefined
          ? { seqValues }
          : { fieldValues: stabilizedFieldValues, seqValues };
      const finalHfFieldInputs: HeaderFooterFieldInputs = {
        bookmarkPages: buildBookmarkPageMap(newLayout.pages, newBlocks),
        bookmarkText: buildBookmarkText(newBlocks, bookmarkTextInputs),
        seqValues,
        sectionPageCounts: buildSectionPageCounts(newLayout.pages),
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
      for (let i = 0; i < newBlocks.length; i++) {
        const block = newBlocks[i];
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
      // Map bookmarks to the pages they land on so PAGEREF fields resolve
      // to live page numbers at paint.
      const bookmarkPages = buildBookmarkPageMap(newLayout.pages, newBlocks);
      if (bookmarkPages.size > 0) {
        renderOpts.bookmarkPages = bookmarkPages;
      }
      // Assign SEQ caption numbers in document order so SEQ fields resolve.
      const seqValues = buildSeqValues(newBlocks);
      if (seqValues.size > 0) {
        renderOpts.seqValues = seqValues;
      }
      // Bookmark text for REF cross-references.
      const bookmarkTextInputs =
        stabilizedFieldValues === undefined
          ? { seqValues }
          : { fieldValues: stabilizedFieldValues, seqValues };
      const bookmarkText = buildBookmarkText(newBlocks, bookmarkTextInputs);
      if (bookmarkText.size > 0) {
        renderOpts.bookmarkText = bookmarkText;
      }
      // Per-section page counts so SECTIONPAGES fields resolve.
      renderOpts.sectionPageCounts = buildSectionPageCounts(newLayout.pages);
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
    session.lastMeasureInputs = { ...measureInputs, fontSet: measuredFontSet };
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
