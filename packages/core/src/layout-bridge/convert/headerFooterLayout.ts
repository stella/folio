/**
 * Header / Footer Layout Utilities
 *
 * The header/footer rendering pipeline lives here so any rendering adapter
 * can share the conversion logic and just supply its platform-specific
 * `MeasureBlocksFn`. Mirrors the footnote pipeline in `footnoteLayout.ts`.
 *
 * Pipeline:
 *   HF.content -> headerFooterToProseDoc -> toFlowBlocks
 *     -> normalizeHeaderFooterMeasureBlocks (measure copy: drops floats and
 *        style-inherited spacing the renderer zeroes anyway, marks the
 *        canonical trailing-empty-paragraph-after-table as zero-height in
 *        headers)
 *     -> measureBlocks (caller-supplied)
 *     -> HeaderFooterContent (blocks, measures, height, visualTop/Bottom)
 *
 * The render side uses the ORIGINAL block list (full data: floating images,
 * inherited spacing). Measurement uses the normalized copy.
 */

import type { Node as PMNode } from "prosemirror-model";

import { cloneParagraphWithPropertySource } from "../../docx/paragraphPropertySource";
import { measureSignature } from "../../layout-engine/measure/measureSignature";
import type {
  FloatingTablePosition,
  FlowBlock,
  HeaderFooterContent,
  ImageRun,
  ImageRunPosition,
  Measure,
  PageMargins,
  ParagraphBlock,
  Run,
  TableBlock,
  TableMeasure,
} from "../../layout-engine/types";
import {
  isFloatingImageRun,
  isFloatingTextBoxBlock,
  isTextWrappingFloatingImageRun,
} from "../../layout-engine/types";
import type { DisplayMode } from "../../managers/EditorModeManager";
import {
  headerFooterToProseDoc,
  type ToProseDocOptions,
} from "../../prosemirror/conversion/toProseDoc";
import { projectStoryMarkupView } from "../../prosemirror/markupViewProjection";
import type {
  BlockContent,
  HeaderFooter,
  NumberingDefinitions,
  StyleDefinitions,
  Theme,
} from "../../types/document";
import type { DeepReadonly } from "../../types/documentModel";
import { emuToPixels } from "../../utils/units";
import { ALT_CHUNK_CONTENT } from "./flowConversionShared";
import type { MeasureBlocksFn } from "./footnoteLayout";
import { limitHeaderFooterStory } from "./headerFooterStoryLimit";
import { remapMarkupViewBlocks } from "./markupViewFlow";
import { toFlowBlocks } from "./toFlowBlocks";
import type { ToFlowBlocksOptions } from "./toFlowBlocks";

const DETACHED_WATERMARK_HOST = Symbol.for("stll.detachedWatermarkHost");

const headerFooterToProseDocWithDetachedWatermarkHost = (
  headerFooter: HeaderFooter,
  options: ToProseDocOptions,
): PMNode => {
  const markedContent: BlockContent[] = headerFooter.content.map(
    (block, blockIndex) => {
      if (
        blockIndex !== headerFooter.watermarkBlockIndex ||
        block.type !== "paragraph"
      ) {
        return block;
      }
      const marked = cloneParagraphWithPropertySource(block, {});
      Reflect.set(marked, DETACHED_WATERMARK_HOST, true);
      return marked;
    },
  );
  return headerFooterToProseDoc(markedContent, options);
};

// =============================================================================
// 1. Page-level metrics passed in by the caller
// =============================================================================

export type HeaderFooterMetrics = {
  section: "header" | "footer";
  pageSize: { w: number; h: number };
  margins: PageMargins;
};

// =============================================================================
// 2. Measurement-time block normalization
// =============================================================================
//
// Three transforms are applied to the FlowBlock list before measurement:
//
// 1. Drop anchored / floating images (#358). They're positioned absolutely
//    at page level and don't contribute to in-flow paragraph height. The
//    measurement copy renders only the inline runs.
//
// 2. Strip style-inherited paragraph spacing (#380). The reference renderer
//    does not honor inherited `spaceBefore` / `spaceAfter` on ordinary text
//    inside the page-furniture frame. Authored empty paragraphs are the
//    exception: they retain inherited spacing because it forms part of the
//    intentional spacer. Inline `<w:spacing>` set explicitly on a paragraph
//    is always honored. The parser flags inline spacing via
//    `spacingExplicit.before` / `.after`.
//
// 3. Zero trailing empty paragraph after a table in headers (#381). OOXML requires a
//    trailing block-level element after the last `<w:tbl>` in any block
//    container, including `<w:hdr>` / `<w:ftr>`. Word renders that empty
//    paragraph as a zero-height anchor in headers when it has no runs AND no
//    authored visual content (no paragraph borders, no explicit spacing).
//    Footers are bottom-anchored, so the same invisible paragraph still
//    contributes to the footer flow height: it moves the visible table upward
//    while not painting visible text. Empty paragraphs with authored `pBdr` or
//    explicit spacing are NOT suppressed — they exist for their visual side
//    effect, not just as a structural anchor.

function isAnchoredImageRun(run: Run): boolean {
  if (run.kind !== "image") {
    return false;
  }
  // Match the renderer's classification: explicit `<wp:positionH>` /
  // `<wp:positionV>` OR `wrapType` / `displayMode` that the body's
  // `isFloatingImageRun` recognizes (square, tight, through, behind,
  // inFront, or `displayMode: "float"`). Without the second arm,
  // wrapped header images that omit explicit positioning would still
  // be measured as in-flow, inflating header height.
  if (run.position) {
    return true;
  }
  return isFloatingImageRun(run);
}

function hasAuthoredVisualContent(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  const attrs = block.attrs;
  if (!attrs) {
    return false;
  }
  if (attrs.borders?.top || attrs.borders?.bottom) {
    return true;
  }
  if (attrs.spacingExplicit?.before || attrs.spacingExplicit?.after) {
    return true;
  }
  return false;
}

function preservesInheritedSpacing(block: ParagraphBlock): boolean {
  if (!isVisuallyEmptyParagraph(block)) {
    return false;
  }
  return (
    block.attrs?.styleId !== undefined ||
    block.attrs?.hasDirectParagraphFormatting === true ||
    block.attrs?.hasDirectParagraphMarkFormatting === true
  );
}

export function normalizeHeaderFooterMeasureBlocks(
  blocks: FlowBlock[],
  section: HeaderFooterMetrics["section"] = "header",
): FlowBlock[] {
  return normalizeFlowBlockArray(blocks, {
    suppressTrailingEmptyAfterTable: section === "header",
  });
}

type HeaderFooterMeasureNormalization = {
  suppressTrailingEmptyAfterTable: boolean;
};

function normalizeFlowBlockArray(
  blocks: FlowBlock[],
  normalization: HeaderFooterMeasureNormalization,
): FlowBlock[] {
  // Only the *canonical trailing* OOXML paragraph after the LAST block
  // qualifies for height suppression. Empty paragraphs used as authored
  // spacers in the middle of an HF (e.g. `[table, blank, paragraph,
  // blank, table]`) carry intentional vertical space and must not be
  // collapsed.
  const trailingEmptyAfterTable = new Set<number>();
  const lastIndex = blocks.length - 1;
  if (normalization.suppressTrailingEmptyAfterTable && lastIndex > 0) {
    const cur = blocks[lastIndex];
    const prev = blocks[lastIndex - 1];
    if (
      prev?.kind === "table" &&
      cur?.kind === "paragraph" &&
      cur.runs.length === 0 &&
      !hasAuthoredVisualContent(cur)
    ) {
      trailingEmptyAfterTable.add(lastIndex);
    }
  }

  return blocks.map((block, index) => {
    if (block.kind === "table") {
      return normalizeTableBlock(block);
    }
    if (block.kind !== "paragraph") {
      return block;
    }

    const isTrailingEmpty = trailingEmptyAfterTable.has(index);

    const explicit = block.attrs?.spacingExplicit;
    const hasResolvedBefore = block.attrs?.spacing?.before != null;
    const hasResolvedAfter = block.attrs?.spacing?.after != null;
    const preserveInherited = preservesInheritedSpacing(block);
    const beforeIsInherited =
      hasResolvedBefore && !explicit?.before && !preserveInherited;
    const afterIsInherited =
      hasResolvedAfter && !explicit?.after && !preserveInherited;
    const stripsSpacing = beforeIsInherited || afterIsInherited;

    const stripsImages = block.runs.some(isAnchoredImageRun);

    if (!stripsSpacing && !stripsImages && !isTrailingEmpty) {
      return block;
    }

    let inlineRuns: Run[] = block.runs;
    if (stripsImages) {
      inlineRuns = block.runs.filter((r) => !isAnchoredImageRun(r));
      if (inlineRuns.length === 0) {
        inlineRuns = [{ kind: "text" as const, text: "" }];
      }
    }

    let attrs = block.attrs;
    if (stripsSpacing && attrs?.spacing) {
      const newSpacing = { ...attrs.spacing };
      if (!explicit?.before) {
        delete newSpacing.before;
      }
      if (!explicit?.after) {
        delete newSpacing.after;
      }
      attrs = { ...attrs, spacing: newSpacing };
    }

    if (isTrailingEmpty) {
      attrs = { ...attrs, suppressEmptyParagraphHeight: true };
    }

    return attrs
      ? { ...block, runs: inlineRuns, attrs }
      : { ...block, runs: inlineRuns };
  });
}

function isCanonicalTrailingEmptyParagraphAfterTable(
  blocks: FlowBlock[],
  index: number,
): boolean {
  const cur = blocks[index];
  const prev = blocks[index - 1];
  return (
    index === blocks.length - 1 &&
    prev?.kind === "table" &&
    cur?.kind === "paragraph" &&
    isVisuallyEmptyParagraph(cur) &&
    !hasAuthoredVisualContent(cur)
  );
}

function isVisuallyEmptyParagraph(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  return block.runs.every(
    (run) => run.kind === "text" && run.text.trim().length === 0,
  );
}

function isPaintlessParagraph(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  return block.runs.every(
    (run) =>
      (run.kind === "text" && run.text.trim().length === 0) ||
      run.kind === "tab" ||
      run.kind === "lineBreak",
  );
}

function normalizeTableBlock(block: TableBlock): TableBlock {
  const blockState = { changed: false };
  const rows = block.rows.map((row) => {
    const rowState = { changed: false };
    const cells = row.cells.map((cell) => {
      const normalizedBlocks = normalizeFlowBlockArray(cell.blocks, {
        suppressTrailingEmptyAfterTable: true,
      });
      const cellChanged = normalizedBlocks.some(
        (normalizedBlock, idx) => normalizedBlock !== cell.blocks[idx],
      );
      if (!cellChanged) {
        return cell;
      }
      rowState.changed = true;
      return { ...cell, blocks: normalizedBlocks };
    });
    if (!rowState.changed) {
      return row;
    }
    blockState.changed = true;
    return { ...row, cells };
  });

  return blockState.changed ? { ...block, rows } : block;
}

// =============================================================================
// 3. Visual bounds (account for floating images that paint above/below the
//    nominal flow rectangle so HF clipping & shadow regions size correctly)
// =============================================================================

type PositionedAxis = {
  relativeTo?: string;
  posOffset?: number;
  align?: string;
  alignment?: string;
};

function getPositionAlignment(
  axis: PositionedAxis | undefined,
): string | undefined {
  return axis?.align ?? axis?.alignment;
}

export function resolveHeaderFooterPositionedVisualTop(
  position: ImageRunPosition | undefined,
  elementHeight: number,
  sourceY: number,
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): number {
  const flowTop =
    metrics.section === "header"
      ? (metrics.margins.header ?? 48)
      : metrics.pageSize.h - (metrics.margins.footer ?? 48) - flowHeight;
  const vertical = position?.vertical;

  if (!vertical) {
    return sourceY;
  }

  const align = getPositionAlignment(vertical);
  const offsetPx =
    vertical.posOffset !== undefined
      ? emuToPixels(vertical.posOffset)
      : undefined;

  if (vertical.relativeTo === "page") {
    if (offsetPx !== undefined) {
      return offsetPx - flowTop;
    }
    if (align === "top") {
      return -flowTop;
    }
    if (align === "bottom") {
      return metrics.pageSize.h - elementHeight - flowTop;
    }
    if (align === "center") {
      return (metrics.pageSize.h - elementHeight) / 2 - flowTop;
    }
  }

  if (vertical.relativeTo === "margin") {
    const marginTop = metrics.margins.top;
    const marginHeight =
      metrics.pageSize.h - metrics.margins.top - metrics.margins.bottom;
    if (offsetPx !== undefined) {
      return marginTop + offsetPx - flowTop;
    }
    if (align === "top") {
      return marginTop - flowTop;
    }
    if (align === "bottom") {
      return marginTop + marginHeight - elementHeight - flowTop;
    }
    if (align === "center") {
      return marginTop + (marginHeight - elementHeight) / 2 - flowTop;
    }
  }

  if (offsetPx !== undefined) {
    return sourceY + offsetPx;
  }

  return sourceY;
}

export function resolveHeaderFooterVisualTop(
  run: ImageRun,
  paragraphY: number,
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): number {
  return resolveHeaderFooterPositionedVisualTop(
    run.position,
    run.height,
    paragraphY,
    flowHeight,
    metrics,
  );
}

function pageBandInHeaderFooterCoords(
  metrics: HeaderFooterMetrics,
  flowHeight: number,
): { top: number; bottom: number } {
  const flowTop =
    metrics.section === "header"
      ? (metrics.margins.header ?? 48)
      : metrics.pageSize.h - (metrics.margins.footer ?? 48) - flowHeight;
  return {
    top: -flowTop,
    bottom: metrics.pageSize.h - flowTop,
  };
}

/** True when a float's box overlaps the page band in header/footer coordinates. */
function floatIntersectsPageBand(
  blockTop: number,
  blockBottom: number,
  metrics: HeaderFooterMetrics,
  flowHeight: number,
): boolean {
  const band = pageBandInHeaderFooterCoords(metrics, flowHeight);
  return blockBottom > band.top && blockTop < band.bottom;
}

function resolveHeaderFooterFloatingTableVisualTop(
  floating: FloatingTablePosition,
  measure: TableMeasure,
  sourceY: number,
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): number {
  const flowTop =
    metrics.section === "header"
      ? (metrics.margins.header ?? 48)
      : metrics.pageSize.h - (metrics.margins.footer ?? 48) - flowHeight;
  const vertAnchor = floating.vertAnchor ?? "margin";
  const vertFrameHeight =
    vertAnchor === "page"
      ? metrics.pageSize.h
      : metrics.pageSize.h - metrics.margins.top - metrics.margins.bottom;
  const vertFrameOffset =
    vertAnchor === "page" ? -flowTop : metrics.margins.top - flowTop;

  if (floating.tblpYSpec === "top") {
    return vertFrameOffset;
  }
  if (floating.tblpYSpec === "bottom") {
    return vertFrameOffset + vertFrameHeight - measure.totalHeight;
  }
  if (floating.tblpYSpec === "center") {
    return vertFrameOffset + (vertFrameHeight - measure.totalHeight) / 2;
  }
  if (floating.tblpY !== undefined) {
    return vertFrameOffset + floating.tblpY;
  }

  return sourceY;
}

function isBehindDocImageBlock(block: FlowBlock): boolean {
  return block.kind === "image" && block.anchor?.behindDoc === true;
}

type HeaderFooterTextBoxBlock = Extract<FlowBlock, { kind: "textBox" }>;

function isPositionedHeaderFooterTextBoxBlock(
  block: HeaderFooterTextBoxBlock,
): boolean {
  if (block.displayMode === "block" || block.displayMode === "inline") {
    return false;
  }
  return isFloatingTextBoxBlock(block);
}

export function calculateHeaderFooterVisualBounds(
  blocks: FlowBlock[],
  measures: Measure[],
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): { visualTop: number; visualBottom: number } {
  let visualTop = 0;
  let visualBottom = flowHeight;
  let cursorY = 0;

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const measure = measures[i];
    if (!block || !measure) {
      continue;
    }
    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      const paragraphStartY = cursorY;
      const paragraphBottomY = paragraphStartY + measure.totalHeight;
      visualTop = Math.min(visualTop, paragraphStartY);
      visualBottom = Math.max(visualBottom, paragraphBottomY);

      for (const run of block.runs) {
        if (run.kind !== "image") {
          continue;
        }
        // Match the extraction/normalization classification: any image
        // floating by `position` OR by `wrapType`/`displayMode` is
        // rendered absolutely and stripped from paragraph measurement,
        // so its extent must be factored into the visual bounds. Without
        // this, a wrap-type-only header image would be visible but
        // `visualBottom` would still equal the stripped paragraph height,
        // leaving prepared header/footer geometry inconsistent with paint.
        if (!run.position && !isFloatingImageRun(run)) {
          continue;
        }
        const runTop = resolveHeaderFooterVisualTop(
          run,
          paragraphStartY,
          flowHeight,
          metrics,
        );
        const runBottom = runTop + run.height;
        if (!floatIntersectsPageBand(runTop, runBottom, metrics, flowHeight)) {
          continue;
        }
        visualTop = Math.min(visualTop, runTop);
        visualBottom = Math.max(visualBottom, runBottom);
      }

      cursorY = paragraphBottomY;
    } else {
      // Tables / images / textBoxes contribute their measured height as a
      // single block (they don't reflow within the HF area). Floating
      // tables (`<w:tblpPr>`) and floating text boxes anchor at page-level
      // positions and don't participate in the cursorY flow — they're
      // positioned absolutely by the renderer and can overlap surrounding
      // HF content (Word semantics for unwrapped floating content).
      let blockHeight: number;
      let advancesCursor = true;
      if (block.kind === "table" && measure.kind === "table") {
        blockHeight = measure.totalHeight;
        if (block.floating) {
          advancesCursor = false;
        }
      } else if (block.kind === "image" && measure.kind === "image") {
        blockHeight = measure.height;
      } else if (block.kind === "textBox" && measure.kind === "textBox") {
        blockHeight = measure.height;
        if (isPositionedHeaderFooterTextBoxBlock(block)) {
          advancesCursor = false;
        }
      } else {
        continue;
      }
      if (advancesCursor) {
        const blockBottomY = cursorY + blockHeight;
        visualTop = Math.min(visualTop, cursorY);
        visualBottom = Math.max(visualBottom, blockBottomY);
        cursorY = blockBottomY;
      } else if (
        block.kind === "table" &&
        block.floating &&
        measure.kind === "table"
      ) {
        const blockTop = resolveHeaderFooterFloatingTableVisualTop(
          block.floating,
          measure,
          cursorY,
          flowHeight,
          metrics,
        );
        const blockBottom = blockTop + blockHeight;
        if (
          floatIntersectsPageBand(blockTop, blockBottom, metrics, flowHeight)
        ) {
          visualTop = Math.min(visualTop, blockTop);
          visualBottom = Math.max(visualBottom, blockBottom);
        }
      } else if (
        block.kind === "textBox" &&
        isPositionedHeaderFooterTextBoxBlock(block) &&
        measure.kind === "textBox"
      ) {
        const blockTop = resolveHeaderFooterPositionedVisualTop(
          block.position,
          measure.height,
          cursorY,
          flowHeight,
          metrics,
        );
        const blockBottom = blockTop + measure.height;
        if (
          floatIntersectsPageBand(blockTop, blockBottom, metrics, flowHeight)
        ) {
          visualTop = Math.min(visualTop, blockTop);
          visualBottom = Math.max(visualBottom, blockBottom);
        }
      }
    }
  }

  return { visualTop, visualBottom };
}

/**
 * Compute flow-only header/footer bounds, excluding anchored/floating objects
 * such as full-page letterheads and watermarks. Word positions those objects on
 * the page independently from header/footer flow. Keeping them in
 * `visualBottom` is still correct for rendering and page-hash invalidation;
 * these bounds separately describe the in-flow portion for API consumers.
 */
export function calculateHeaderFooterMarginPushBounds(
  blocks: FlowBlock[],
  measures: Measure[],
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): { top: number; bottom: number } {
  const isPaintlessStory =
    blocks.length > 0 &&
    blocks.every(
      (block) =>
        block.kind === "paragraph" &&
        isPaintlessParagraph(block) &&
        !hasAuthoredVisualContent(block) &&
        block.attrs?.suppressEmptyParagraphHeight !== false &&
        !preservesInheritedSpacing(block),
    );
  if (isPaintlessStory) {
    return { top: 0, bottom: 0 };
  }

  let top = 0;
  let bottom = 0;
  let cursorY = 0;

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const measure = measures[i];
    if (!block || !measure) {
      continue;
    }
    if (isCanonicalTrailingEmptyParagraphAfterTable(blocks, i)) {
      continue;
    }

    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      // Margin push is the in-flow extent only. The paragraph's measured
      // height already covers its inline content; anchored image runs are
      // positioned on the page (Word does not let them push the body down),
      // so they extend only the visual bounds, never the push bounds.
      // eigenpal/docx-editor#709.
      const paragraphBottomY = cursorY + measure.totalHeight;
      top = Math.min(top, cursorY);
      bottom = Math.max(bottom, paragraphBottomY);
      cursorY = paragraphBottomY;
    } else if (isBehindDocImageBlock(block)) {
      // ImageBlock with anchor.behindDoc: skip entirely for the same reason
      // as run-level behindDoc images. Does not advance cursorY because
      // anchored images don't participate in HF flow either.
      continue;
    } else {
      let blockHeight: number;
      let advancesCursor = true;
      if (block.kind === "table" && measure.kind === "table") {
        blockHeight = measure.totalHeight;
        if (block.floating) {
          advancesCursor = false;
        }
      } else if (block.kind === "image" && measure.kind === "image") {
        // Anchored images sit on the page (Word positions them there); they
        // extend only the visual bounds, not the body push. eigenpal #709.
        if (block.anchor?.isAnchored) {
          continue;
        }
        blockHeight = measure.height;
      } else if (block.kind === "textBox" && measure.kind === "textBox") {
        // Floating/anchored text boxes — e.g. a page-anchored letterhead — are
        // positioned on the page and must not push the body margin, or a tall
        // letterhead inflates the top margin past the page and the paginator
        // throws "no content area" (blank document). eigenpal #709.
        if (isPositionedHeaderFooterTextBoxBlock(block)) {
          continue;
        }
        blockHeight = measure.height;
      } else {
        continue;
      }
      if (advancesCursor) {
        const blockBottomY = cursorY + blockHeight;
        top = Math.min(top, cursorY);
        bottom = Math.max(bottom, blockBottomY);
        cursorY = blockBottomY;
      } else if (
        block.kind === "table" &&
        block.floating &&
        measure.kind === "table"
      ) {
        const blockTop = resolveHeaderFooterFloatingTableVisualTop(
          block.floating,
          measure,
          cursorY,
          flowHeight,
          metrics,
        );
        top = Math.min(top, blockTop);
        bottom = Math.max(bottom, blockTop + blockHeight);
      }
    }
  }

  return { top, bottom };
}

/**
 * Find the lower page edge of header `wrapTopAndBottom` artwork that overlaps
 * the authored body start. Unlike ordinary anchored artwork, this wrap mode
 * reserves a full-width horizontal band even when the drawing paints behind
 * text. Bands wholly below the body start need page-local flow support and are
 * intentionally not flattened into a top margin here.
 */
export function calculateHeaderFooterBodyTopClearance(
  blocks: FlowBlock[],
  flowHeight: number,
  metrics: HeaderFooterMetrics,
): number | undefined {
  if (metrics.section !== "header") {
    return undefined;
  }

  const flowTop = metrics.margins.header ?? 48;
  let clearance = 0;
  for (const block of blocks) {
    if (block.kind !== "paragraph") {
      continue;
    }
    for (const run of block.runs) {
      if (
        run.kind !== "image" ||
        run.wrapType !== "topAndBottom" ||
        (run.position?.vertical?.relativeTo !== "page" &&
          run.position?.vertical?.relativeTo !== "margin")
      ) {
        continue;
      }
      const pageTop =
        flowTop +
        resolveHeaderFooterVisualTop(run, 0, flowHeight, metrics) -
        (run.distTop ?? 0);
      if (pageTop > metrics.margins.top) {
        continue;
      }
      const pageBottom = Math.min(
        metrics.pageSize.h,
        pageTop + (run.distTop ?? 0) + run.height + (run.distBottom ?? 0),
      );
      clearance = Math.max(clearance, pageBottom);
    }
  }

  return clearance > 0 ? clearance : undefined;
}

// =============================================================================
// 4. HeaderFooter -> HeaderFooterContent (the public entry point)
// =============================================================================

export type ConvertHeaderFooterOptions = {
  /** Review projection applied before header/footer measurement. Defaults to All Markup. */
  markupView?: DisplayMode;
  /** Whether comment highlights are painted. Defaults to true. */
  showCommentHighlights?: boolean;
  altChunkMarkerText?: string;
  styles?: DeepReadonly<StyleDefinitions> | null;
  numbering?: NumberingDefinitions;
  theme?: DeepReadonly<Theme> | null;
  defaultSize?: number;
  fontAlternates?: ToFlowBlocksOptions["fontAlternates"];
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFacts?: ToFlowBlocksOptions["documentFontFacts"];
  mathPresentation?: ToFlowBlocksOptions["mathPresentation"];
  measureBlocks: MeasureBlocksFn;
  /** Document-wide `w:defaultTabStop` in twips — forwarded to toFlowBlocks. */
  defaultTabStopTwips?: number;
  lineBreakRules?: ToFlowBlocksOptions["lineBreakRules"];
  doNotUseHTMLParagraphAutoSpacing?: ToFlowBlocksOptions["doNotUseHTMLParagraphAutoSpacing"];
  justificationCompatibility?: ToFlowBlocksOptions["justificationCompatibility"];
  tableIndentCompatibility?: ToFlowBlocksOptions["tableIndentCompatibility"];
  automaticHyphenation?: ToFlowBlocksOptions["automaticHyphenation"];
  /**
   * Relationship id of the source HF part. Stamped onto the returned
   * `HeaderFooterContent.rId` so the painter can emit `data-rid` on the
   * `.layout-page-header` / `.layout-page-footer` DOM node for the pointer
   * pipeline (`HiddenHeaderFooterPMs` + `findHfPmSpans`).
   */
  rId?: string;
};

/**
 * Convert HeaderFooter (document type) to HeaderFooterContent (render type).
 *
 * Routes through the same pipeline as the body: HF.content ->
 * headerFooterToProseDoc -> toFlowBlocks -> measureBlocks. The inline editor
 * uses the same conversion chain, so block support (paragraph, table, image,
 * textBox, fields) and the inline editor's content stay in lockstep.
 *
 * No result cache — typing in the body shouldn't recompute HF, but the
 * upstream cache keyed on `HeaderFooter` identity went stale after inline
 * edits. The HF pipeline runs at most four times per layout pass and the
 * paragraph-level measurement cache one layer down covers most of the work.
 */
export function convertHeaderFooterToContent(
  headerFooter: HeaderFooter | null | undefined,
  contentWidth: number,
  metrics: HeaderFooterMetrics,
  options: ConvertHeaderFooterOptions,
): HeaderFooterContent | undefined {
  if (!headerFooter || headerFooter.content.length === 0) {
    return undefined;
  }

  const proseDocOptions: ToProseDocOptions = {};
  if (options.styles) {
    proseDocOptions.styles = options.styles;
  }
  if (options.theme !== undefined) {
    proseDocOptions.theme = options.theme;
  }
  if (options.numbering !== undefined) {
    proseDocOptions.numbering = options.numbering;
  }
  const pmDoc =
    headerFooter.watermarkBlockIndex === undefined
      ? headerFooterToProseDoc(headerFooter.content, proseDocOptions)
      : headerFooterToProseDocWithDetachedWatermarkHost(
          headerFooter,
          proseDocOptions,
        );
  return convertHeaderFooterPmDocToContent(
    pmDoc,
    contentWidth,
    metrics,
    options,
  );
}

// =============================================================================
// 5. PM doc source (persistent hidden HF EditorView path)
// =============================================================================

/**
 * Same as {@link convertHeaderFooterToContent}, but sourced from a live
 * ProseMirror document instead of `HeaderFooter.content`. Used by the
 * persistent hidden HF EditorView pipeline so the painter renders the PM's
 * current state (Word-style WYSIWYG: every keystroke repaints).
 *
 * The pmDoc is expected to be a body-shaped PM doc (the result of
 * `headerFooterToProseDoc` at mount, plus any user edits applied since).
 * Theme and styles are threaded again because effective character-style
 * toggles cannot all be represented by the flattened ProseMirror marks.
 */
export function convertHeaderFooterPmDocToContent(
  pmDoc: PMNode | null | undefined,
  contentWidth: number,
  metrics: HeaderFooterMetrics,
  options: ConvertHeaderFooterOptions,
): HeaderFooterContent | undefined {
  if (!pmDoc || pmDoc.content.size === 0) {
    return undefined;
  }
  const flowOptions: ToFlowBlocksOptions = {
    // A header's height moves the body: a long chunk could leave no page for it.
    altChunkContent: ALT_CHUNK_CONTENT.markerOnly,
    showCommentHighlights:
      options.showCommentHighlights !== false &&
      options.markupView !== "no-markup" &&
      options.markupView !== "original",
    ...(options.altChunkMarkerText === undefined
      ? {}
      : { altChunkMarkerText: options.altChunkMarkerText }),
  };
  if (options.mathPresentation !== undefined) {
    flowOptions.mathPresentation = options.mathPresentation;
  }
  if (options.defaultSize !== undefined) {
    flowOptions.defaultSize = options.defaultSize;
  }
  if (options.styles) {
    flowOptions.styles = options.styles;
  }
  if (options.theme !== undefined) {
    flowOptions.theme = options.theme;
  }
  if (options.embeddedFontFamilyMap !== undefined) {
    flowOptions.embeddedFontFamilyMap = options.embeddedFontFamilyMap;
  }
  if (options.documentFontFacts !== undefined) {
    flowOptions.documentFontFacts = options.documentFontFacts;
  }
  if (options.fontAlternates !== undefined) {
    flowOptions.fontAlternates = options.fontAlternates;
  }
  if (options.defaultTabStopTwips !== undefined) {
    flowOptions.defaultTabStopTwips = options.defaultTabStopTwips;
  }
  if (options.lineBreakRules) {
    flowOptions.lineBreakRules = options.lineBreakRules;
  }
  if (options.doNotUseHTMLParagraphAutoSpacing) {
    flowOptions.doNotUseHTMLParagraphAutoSpacing = true;
  }
  if (options.justificationCompatibility) {
    flowOptions.justificationCompatibility = options.justificationCompatibility;
  }
  if (options.tableIndentCompatibility) {
    flowOptions.tableIndentCompatibility = options.tableIndentCompatibility;
  }
  if (options.automaticHyphenation) {
    flowOptions.automaticHyphenation = options.automaticHyphenation;
  }
  const markupView = options.markupView ?? "all-markup";
  const projection = projectStoryMarkupView({
    doc: pmDoc,
    markupView,
    styles: options.styles,
    numbering: options.numbering,
  });
  const viewDoc = projection.type === "resolved" ? projection.doc : pmDoc;
  const flowBlocks = toFlowBlocks(viewDoc, flowOptions);
  const blocks =
    projection.type === "resolved"
      ? remapMarkupViewBlocks(flowBlocks, projection)
      : flowBlocks;
  return finalizeHeaderFooterContent(blocks, contentWidth, metrics, options);
}

// =============================================================================
// 6. Shared tail — blocks → HeaderFooterContent
// =============================================================================

type HorizontalImageLeftOptions = {
  run: ImageRun;
  contentWidth: number;
  metrics: HeaderFooterMetrics;
};

function horizontalImageLeft({
  run,
  contentWidth,
  metrics,
}: HorizontalImageLeftOptions): number {
  const horizontal = run.position?.horizontal;
  if (horizontal?.posOffset !== undefined) {
    const frameLeft =
      horizontal.relativeTo === "page" ? -metrics.margins.left : 0;
    return frameLeft + emuToPixels(horizontal.posOffset);
  }

  const alignment = getPositionAlignment(horizontal);
  const frameWidth =
    horizontal?.relativeTo === "page" ? metrics.pageSize.w : contentWidth;
  const frameLeft =
    horizontal?.relativeTo === "page" ? -metrics.margins.left : 0;
  if (alignment === "center") {
    return frameLeft + (frameWidth - run.width) / 2;
  }
  if (alignment === "right" || alignment === "outside") {
    return frameLeft + frameWidth - run.width;
  }
  return frameLeft;
}

/**
 * A paragraph-relative wrapping image that spans the whole story width leaves
 * no side on which following content can flow. Retain the host paragraph's
 * line box and reserve the complete anchored extent after it.
 */
type ReserveHeaderFooterFullWidthWrapBandsOptions = {
  blocks: FlowBlock[];
  measures: Measure[];
  contentWidth: number;
  metrics: HeaderFooterMetrics;
};

export function reserveHeaderFooterFullWidthWrapBands({
  blocks,
  measures,
  contentWidth,
  metrics,
}: ReserveHeaderFooterFullWidthWrapBandsOptions): Measure[] {
  return measures.map((measure, index) => {
    const block = blocks[index];
    if (block?.kind !== "paragraph" || measure.kind !== "paragraph") {
      return measure;
    }

    let reservedHeight = 0;
    for (const run of block.runs) {
      if (run.kind !== "image" || !isTextWrappingFloatingImageRun(run)) {
        continue;
      }
      const relativeTo = run.position?.vertical?.relativeTo;
      if (
        relativeTo !== undefined &&
        relativeTo !== "paragraph" &&
        relativeTo !== "line"
      ) {
        continue;
      }
      const distLeft = run.distLeft ?? 0;
      const left =
        horizontalImageLeft({ run, contentWidth, metrics }) - distLeft;
      const right = left + run.width + distLeft + (run.distRight ?? 0);
      if (left > 0 || right < contentWidth) {
        continue;
      }
      const offset = emuToPixels(run.position?.vertical?.posOffset ?? 0);
      reservedHeight = Math.max(
        reservedHeight,
        Math.max(0, offset) + run.height + (run.distBottom ?? 0),
      );
    }

    return reservedHeight > 0
      ? { ...measure, totalHeight: measure.totalHeight + reservedHeight }
      : measure;
  });
}

function finalizeHeaderFooterContent(
  blocks: FlowBlock[],
  contentWidth: number,
  metrics: HeaderFooterMetrics,
  options: { measureBlocks: MeasureBlocksFn; rId?: string },
): HeaderFooterContent | undefined {
  if (blocks.length === 0) {
    return undefined;
  }

  // Tables keep their `w:tblGrid` widths exactly as body tables do: an
  // autofit grid wider than the frame extends past the margin (§17.4.64).
  const blocksForMeasure = normalizeHeaderFooterMeasureBlocks(
    blocks,
    metrics.section,
  );
  const measuredBlocks = options.measureBlocks(blocksForMeasure, contentWidth);
  const limited = limitHeaderFooterStory({
    blocks,
    measuredBlocks: blocksForMeasure,
    measures: reserveHeaderFooterFullWidthWrapBands({
      blocks,
      measures: measuredBlocks,
      contentWidth,
      metrics,
    }),
    flowHeightOf: getHeaderFooterFlowMeasureHeight,
    pageHeight: metrics.pageSize.h,
  });
  const storyBlocks = limited.blocks;
  const measures = limited.measures;
  let flowHeight = 0;
  for (let i = 0; i < measures.length; i++) {
    const m = measures[i];
    const b = storyBlocks[i];
    if (!m || !b) {
      continue;
    }
    flowHeight += getHeaderFooterFlowMeasureHeight(b, m);
  }
  const { visualTop, visualBottom } = calculateHeaderFooterVisualBounds(
    storyBlocks,
    measures,
    flowHeight,
    metrics,
  );
  const { top: marginPushTop, bottom: marginPushBottom } =
    calculateHeaderFooterMarginPushBounds(
      storyBlocks,
      measures,
      flowHeight,
      metrics,
    );
  const bodyTopClearance = calculateHeaderFooterBodyTopClearance(
    storyBlocks,
    flowHeight,
    metrics,
  );

  return {
    blocks: storyBlocks,
    measures,
    height: flowHeight,
    visualTop,
    visualBottom,
    marginPushTop,
    marginPushBottom,
    ...(bodyTopClearance !== undefined ? { bodyTopClearance } : {}),
    textSig: computeHeaderFooterTextSig(storyBlocks, measures),
    ...(options.rId ? { rId: options.rId } : {}),
  };
}

function getHeaderFooterFlowMeasureHeight(
  block: FlowBlock,
  measure: Measure,
): number {
  if (block.kind === "paragraph" && measure.kind === "paragraph") {
    return measure.totalHeight;
  }
  if (block.kind === "table" && measure.kind === "table") {
    if (block.floating) {
      return 0;
    }
    return measure.totalHeight;
  }
  if (block.kind === "image" && measure.kind === "image") {
    if (block.anchor?.isAnchored) {
      return 0;
    }
    return measure.height;
  }
  if (block.kind === "textBox" && measure.kind === "textBox") {
    if (isPositionedHeaderFooterTextBoxBlock(block)) {
      return 0;
    }
    return measure.height;
  }
  return 0;
}

/**
 * Cheap content fingerprint for the painter's incremental-render cache. The
 * default fields hashed by `computeOptionsHash` (block count + flow height +
 * visual bounds) miss same-height in-place edits — typing a replacement
 * character, toggling bold, etc. — so the painter's incremental path then
 * skips re-rendering page shells and the user's HF edits stay invisible
 * until something else triggers a full repaint (Codex #487 P1 follow-up:
 * 21:02 review; extended for run formatting + fields per 21:28 review).
 *
 * For each run carry text + every visual-affecting field: text characters,
 * field type (PAGE / NUMPAGES / DATE / TIME), and the full RunFormatting
 * record (bold, italic, color, underline, fontSize, font, etc.). Toggling
 * bold or inserting a PAGE field on existing same-height content now
 * differentiates the signature and forces a repaint. Tables, images, and
 * text boxes are summarised by kind + dims so resize / image swap also
 * invalidate. JSON.stringify is moderately expensive but folio HF is
 * bounded (a handful of paragraphs, max).
 */
function computeHeaderFooterTextSig(
  blocks: FlowBlock[],
  measures: readonly Measure[],
): string {
  // The measured lines too: a face that loads after the first layout can
  // rebreak header text without changing its height.
  return `${blocks.map(blockSig).join("|")}#${measures.map(measureSignature).join("|")}`;
}

function blockSig(b: FlowBlock): string {
  if (b.kind === "paragraph") {
    // Carry paragraph-level formatting so same-height changes (alignment,
    // RTL/LTR, indent, line spacing, paragraph style, borders, shading,
    // list properties) still invalidate the cache. textSig was opening
    // every paragraph with a constant `p:` before, so the body PM could
    // toggle alignment / line spacing inside an HF paragraph without
    // shifting computeOptionsHash and the painter's incremental path
    // would skip the repaint (Codex #487 P2: 22:48 review).
    let text = `p:${serializeParagraphAttrs(b.attrs)}|`;
    for (const r of b.runs) {
      if (r.kind === "text") {
        text += `T:${r.text}|${serializeRunFmt(r)};`;
      } else if (r.kind === "tab") {
        text += `\\t|${serializeRunFmt(r)};`;
      } else if (r.kind === "lineBreak") {
        text += "\\n;";
      } else if (r.kind === "renderedPageBreak") {
        text += "R;";
      } else if (r.kind === "image") {
        // Include src + transform + wrapType so swapping the painted
        // image (different logo at the same dims) invalidates the
        // signature — width × height alone would let an unchanged
        // layout slip past the painter's incremental cache (Codex
        // #487 P2: 23:09 review).
        text +=
          `[i${r.width}x${r.height}|${r.src}|` +
          `${r.transform ?? ""}|${r.wrapType ?? ""}];`;
      } else if (r.kind === "math") {
        // OMML XML uniquely identifies the rendered MathML output;
        // changes to the equation must invalidate the HF cache so the
        // painter re-injects the updated `<math>` element.
        text += `M:${r.display}|${r.ommlXml};`;
      } else {
        // field run
        text += `F:${r.fieldType}|${serializeRunFmt(r)};`;
      }
    }
    return text;
  }
  if (b.kind === "table") {
    // Recurse into cells — same-height text / formatting / field edits
    // inside an existing HF table cell are otherwise invisible to the
    // painter's incremental cache (Codex #487 P2: 21:41 review). Row
    // count + per-cell block signatures detect every visible change a
    // user can produce without growing the table.
    const cellParts: string[] = [];
    for (const row of b.rows) {
      for (const cell of row.cells) {
        cellParts.push(cell.blocks.map(blockSig).join(","));
      }
    }
    return `t:${b.rows.length}:${cellParts.join("|")}`;
  }
  if (b.kind === "image") {
    return (
      `i:${b.width}x${b.height}|${b.src}|` +
      `${b.transform ?? ""}|${b.anchor?.behindDoc ? "behind" : ""}`
    );
  }
  if (b.kind === "textBox") {
    // Text boxes can carry their own content (paragraph + runs). Recurse
    // when the layout-engine TextBoxBlock surfaces nested blocks; for
    // shapes that only carry dims we keep the original bare tag.
    const inner = (b as { blocks?: FlowBlock[] }).blocks;
    if (Array.isArray(inner) && inner.length > 0) {
      return `tb:${inner.map(blockSig).join(",")}`;
    }
    return "tb";
  }
  return "";
}

function serializeParagraphAttrs(
  attrs: Record<string, unknown> | undefined,
): string {
  if (!attrs) {
    return "";
  }
  const keys = [
    "alignment",
    "bidi",
    "suppressEmptyParagraphHeight",
    "indent",
    "spacing",
    "styleId",
    "borders",
    "shading",
    "contextualSpacing",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "numPr",
    "listMarker",
    "listIsBullet",
    "listMarkerHidden",
    "listMarkerFormatting",
    "listMarkerAlignment",
    "listMarkerSuffix",
    "listLevelTabs",
    "tabs",
  ];
  const out: Record<string, unknown> = {};
  for (const k of keys) {
    const v = attrs[k];
    if (v !== undefined && v !== null) {
      out[k] = v;
    }
  }
  return JSON.stringify(out);
}

/**
 * Serialise the RunFormatting fields that actually drive the painter's
 * visual output. The Run type spreads RunFormatting in place, so we project
 * a small shape and JSON-stringify it; properties that are undefined are
 * skipped so the resulting string stays compact for unstyled runs.
 */
function serializeRunFmt(run: Record<string, unknown>): string {
  const keys = [
    "bold",
    "italic",
    "underline",
    "strikethrough",
    "color",
    "highlightColor",
    "fontSize",
    "fontFamily",
    "alternateFontFamily",
    "hAnsiFontFamily",
    "hAnsiAlternateFontFamily",
    "eastAsiaFontFamily",
    "eastAsiaAlternateFontFamily",
    "eastAsiaHint",
    "complexScriptFontFamily",
    "complexScriptAlternateFontFamily",
    "complexScriptFontSize",
    "complexScriptBold",
    "complexScriptItalic",
    "forceComplexScript",
    "verticalAlign",
    "letterSpacing",
    "smallCaps",
    "allCaps",
  ];
  const out: Record<string, unknown> = {};
  for (const k of keys) {
    const v = run[k];
    if (v !== undefined && v !== null) {
      out[k] = v;
    }
  }
  return JSON.stringify(out);
}
