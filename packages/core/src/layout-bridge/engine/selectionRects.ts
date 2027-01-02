/**
 * Selection Rectangles
 *
 * Converts ProseMirror selection ranges into screen rectangles for rendering
 * selection highlights and the caret cursor.
 *
 * The main function `selectionToRects` takes a PM range and returns an array
 * of rectangles that cover the selected text across all pages and fragments.
 */

import { lineHoldsCaret } from "../../internal/lineCaret";
import { textRunPositionAt } from "../../internal/textRunSlice";
import { measuredLineContentOffset } from "../../layout-engine/lineFlow";
import { automaticRunGap } from "../../layout-engine/measure/automaticTextSpacing";
import { fieldAsText } from "../../layout-engine/measure/fieldResultText";
import { measureMathRun } from "../../layout-engine/measure/mathRunMetrics";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
} from "../../layout-engine/measure/measureHelpers";
import { measurePositionedRun } from "../../layout-engine/measure/measureProvider";
import type { FontStyle } from "../../layout-engine/measure/measureTypes";
import { measuredLineFieldWidth } from "../../layout-engine/measure/paragraphMeasureShared";
import {
  intersectBands,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import type {
  BlockId,
  FlowBlock,
  Layout,
  Measure,
  MeasuredLine,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  Run,
  TabRun,
  TextRun,
} from "../../layout-engine/types";
import {
  resolveParagraphLineGeometryForBlock,
  resolvePhysicalParagraphInlineLayout,
} from "../../utils/paragraphInlineLayout";
import { inlineImageBoundingBox } from "../../utils/rotationBoundingBox";
import { indexBlocksById } from "./blockIndex";
import { getPageTop } from "./hitTest";
import { computeLinePmRange } from "./linePmRange";
import {
  type PlacedCellParagraph,
  type PlacedTableCell,
  type TableColumnsCache,
  tableParagraphsInRange,
} from "./placedTable";

/**
 * Width (px) of the highlight sliver painted for an empty paragraph the
 * selection spans. A genuinely empty paragraph has a zero-length line, so the
 * normal run-span overlap produces no rect; a fixed sliver keeps drag-selection
 * across blank lines visible (eigenpal/docx-editor#836).
 */
const EMPTY_PARAGRAPH_SLIVER_WIDTH = 4;

// =============================================================================
// TYPES
// =============================================================================

/**
 * A rectangle representing part of a selection.
 */
export type SelectionRect = {
  /** X coordinate in container space. */
  x: number;
  /** Y coordinate in container space. */
  y: number;
  /** Width of the rectangle. */
  width: number;
  /** Height of the rectangle (typically line height). */
  height: number;
  /** Page index (0-based). */
  pageIndex: number;
};

/**
 * Caret position for collapsed selection.
 */
export type CaretPosition = {
  /** X coordinate in container space. */
  x: number;
  /** Y coordinate in container space. */
  y: number;
  /** Height of the caret (line height). */
  height: number;
  /** Page index (0-based). */
  pageIndex: number;
};

/**
 * Where a position's caret goes. A hidden position is not a missing one: the
 * page lays it out but its cell cuts it off, so nothing draws it, and no
 * other way of finding the caret may.
 */
export type CaretLookup<Shown, Hidden> =
  | ({ readonly type: "shown" } & Shown)
  | ({ readonly type: "hidden" } & Hidden)
  | { readonly type: "notFound" };

export type CaretResult = CaretLookup<
  {
    readonly caret: CaretPosition;
    readonly container: "page" | "tableCell";
  },
  {
    readonly pageIndex: number;
    /** The height its cell shows nearest the line, in container space. */
    readonly y: number;
  }
>;

// =============================================================================
// HELPER FUNCTIONS
// =============================================================================

/**
 * Extract FontStyle from a run for measurement.
 */
function runToFontStyle(run: TextRun | TabRun): FontStyle {
  return buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE);
}

/**
 * Find lines in a paragraph that intersect with a PM range.
 */
function findLinesInRange(
  block: ParagraphBlock,
  measure: ParagraphMeasure,
  from: number,
  to: number,
): { line: MeasuredLine; index: number }[] {
  const result: { line: MeasuredLine; index: number }[] = [];

  for (let i = 0; i < measure.lines.length; i++) {
    // SAFETY: i < measure.lines.length in for loop
    const line = measure.lines[i]!;
    const range = computeLinePmRange(block, line);

    if (range.pmStart === undefined || range.pmEnd === undefined) {
      continue;
    }

    // A zero-length line (an empty paragraph) overlaps the selection when its
    // caret position is anywhere within it, INCLUSIVE of the endpoints, so a
    // drag that starts or ends exactly there still selects it. A non-empty line
    // uses the strict overlap test (eigenpal/docx-editor#836).
    const overlaps =
      range.pmStart === range.pmEnd
        ? from < to && range.pmStart >= from && range.pmStart <= to
        : range.pmEnd > from && range.pmStart < to;
    if (overlaps) {
      result.push({ line, index: i });
    }
  }

  return result;
}

/**
 * Convert a PM position to a character offset within a line.
 *
 * Walks the line's runs and maps through each run's own PM range, so runs
 * whose text length differs from their PM span (template-preview value
 * runs) keep the rest of the line aligned: positions inside the marker
 * clamp to the value text, positions after it land after the value. Falls
 * back to the legacy whole-line subtraction when a run lacks PM metadata.
 */
function pmPosToCharOffset(
  block: ParagraphBlock,
  line: MeasuredLine,
  pmPos: number,
): number {
  let charOffset = 0;

  for (
    let runIndex = line.fromRun;
    runIndex <= line.toRun && runIndex < block.runs.length;
    runIndex++
  ) {
    const run = block.runs[runIndex];
    if (!run) {
      continue;
    }
    if (run.pmStart === undefined) {
      const range = computeLinePmRange(block, line);
      if (range.pmStart === undefined) {
        return 0;
      }
      return Math.max(0, pmPos - range.pmStart);
    }

    if (run.kind === "text") {
      const startChar = runIndex === line.fromRun ? line.fromChar : 0;
      const endChar = runIndex === line.toRun ? line.toChar : run.text.length;
      const sliceLength = Math.max(0, endChar - startChar);
      const slicePmStart = textRunPositionAt(
        { ...run, pmStart: run.pmStart },
        startChar,
        "start",
      );
      const slicePmEnd = textRunPositionAt(
        { ...run, pmStart: run.pmStart },
        endChar,
        "end",
      );
      if (pmPos <= slicePmStart) {
        return charOffset;
      }
      if (pmPos < slicePmEnd) {
        return run.templatePreview === undefined
          ? charOffset + Math.min(pmPos - slicePmStart, sliceLength)
          : charOffset + sliceLength;
      }
      charOffset += sliceLength;
      continue;
    }

    // Non-text runs occupy one PM position and one character slot.
    if (pmPos <= run.pmStart) {
      return charOffset;
    }
    charOffset += 1;
  }

  return charOffset;
}

/**
 * Get the X coordinate for a character offset within a line.
 */
function charOffsetToX(
  block: ParagraphBlock,
  line: MeasuredLine,
  charOffset: number,
  _availableWidth: number,
): number {
  // Walk through runs measuring up to the character offset
  let x = 0;
  let charsProcessed = 0;
  /** A run as the line shows it, or undefined past its end. */
  const shownAt = (index: number): Run | undefined => {
    const run = block.runs[index];
    const isOnLine =
      index < line.toRun || (index === line.toRun && line.toChar > 0);
    return run && isOnLine
      ? fieldAsText(run, line.fieldText?.get(index))
      : undefined;
  };

  for (
    let runIndex = line.fromRun;
    runIndex <= line.toRun && runIndex < block.runs.length;
    runIndex++
  ) {
    const run = block.runs[runIndex];
    if (!run) {
      continue;
    }

    if (run.kind === "tab") {
      const tabWidth = run.width ?? 48;
      if (charsProcessed + 1 >= charOffset) {
        if (charOffset <= charsProcessed) {
          return x;
        }
        return x + tabWidth;
      }
      x += tabWidth;
      charsProcessed += 1;
      continue;
    }

    if (run.kind === "image") {
      // Rotated inline images occupy their axis-aligned bbox width — use
      // the same advance the painter does so selection rects line up with
      // what the user sees (eigenpal #424).
      const imageWidth = inlineImageBoundingBox(run).width;
      if (charsProcessed + 1 >= charOffset) {
        if (charOffset <= charsProcessed) {
          return x;
        }
        return x + imageWidth;
      }
      x += imageWidth;
      charsProcessed += 1;
      continue;
    }

    if (run.kind === "lineBreak") {
      if (charOffset <= charsProcessed) {
        return x;
      }
      charsProcessed += 1;
      continue;
    }

    if (run.kind === "math" || run.kind === "field") {
      const inlineWidth =
        run.kind === "math"
          ? measureMathRun(run).width
          : measuredLineFieldWidth(run, line.fieldText?.get(runIndex)) +
            automaticRunGap(shownAt(runIndex), shownAt(runIndex + 1));
      if (charsProcessed + 1 >= charOffset) {
        if (charOffset <= charsProcessed) {
          return x;
        }
        return x + inlineWidth;
      }
      x += inlineWidth;
      charsProcessed += 1;
      continue;
    }

    if (run.kind === "text") {
      const text = run.text;

      // Get portion of text for this line
      const isFirstRun = runIndex === line.fromRun;
      const isLastRun = runIndex === line.toRun;
      const start = isFirstRun ? line.fromChar : 0;
      const end = isLastRun ? line.toChar : text.length;
      const lineText = text.slice(start, end);
      const measurement = measurePositionedRun({
        text: lineText,
        style: runToFontStyle(run),
        trailingAutomaticSpacingPx: automaticRunGap(run, shownAt(runIndex + 1)),
      });

      if (charsProcessed + lineText.length >= charOffset) {
        // Target character is in this run
        const charInRun = charOffset - charsProcessed;
        let prefix = 0;
        for (let index = 0; index < charInRun; index += 1)
          prefix += measurement.charWidths[index] ?? 0;
        return x + prefix;
      }

      x += measurement.width;
      charsProcessed += lineText.length;
    }
  }

  return x;
}

// =============================================================================
// MAIN FUNCTIONS
// =============================================================================

type LineOnPage = {
  readonly fragment: { readonly x: number; readonly width: number };
  readonly block: ParagraphBlock;
  readonly line: MeasuredLine;
  readonly top: number;
  readonly isFirstLine: boolean;
};

/** Where a position falls across its line. */
const positionX = (
  { fragment, block, line, top, isFirstLine }: LineOnPage,
  position: number,
): number => {
  const { indentLeft, indentRight } =
    resolvePhysicalParagraphInlineLayout(block);
  const { paintStartXPx } = resolveParagraphLineGeometryForBlock({
    fragment,
    block,
    line,
    lineTopYPx: top,
    isFirstLine,
  });
  return (
    paintStartXPx +
    charOffsetToX(
      block,
      line,
      pmPosToCharOffset(block, line, position),
      Math.max(0, fragment.width - indentLeft - indentRight),
    )
  );
};

/**
 * A zero-length line is either a genuinely empty paragraph (a caret-only
 * line) or the blank row a trailing hard break leaves behind. The latter
 * starts past the last run and `computeLinePmRange` resolves it to the
 * paragraph START, so only a true empty paragraph draws a sliver, never the
 * trailing break row, which would otherwise highlight whenever the selection
 * merely crosses the paragraph start.
 */
const isEmptyParagraphLine = ({
  block,
  line,
}: Pick<LineOnPage, "block" | "line">): boolean => {
  const { pmStart, pmEnd } = computeLinePmRange(block, line);
  const isTrailingBreakRow =
    block.runs.length > 0 && line.fromRun >= block.runs.length;
  return pmStart === pmEnd && !isTrailingBreakRow;
};

type SelectedSpan = { readonly x: number; readonly width: number };

/** What a selection covers across a line; nothing when it covers none of it. */
const selectedSpan = (
  onPage: LineOnPage,
  from: number,
  to: number,
): SelectedSpan | undefined => {
  const { block, line } = onPage;
  const range = computeLinePmRange(block, line);
  const isEmptyLine = isEmptyParagraphLine(onPage);
  const sliceFrom = Math.max(range.pmStart, from);
  const sliceTo = Math.min(range.pmEnd, to);
  if (!isEmptyLine && sliceFrom >= sliceTo) {
    return undefined;
  }
  const startX = positionX(onPage, sliceFrom);
  const endX = positionX(onPage, sliceTo);
  return {
    x: Math.min(startX, endX),
    width: isEmptyLine
      ? EMPTY_PARAGRAPH_SLIVER_WIDTH
      : Math.max(1, Math.abs(endX - startX)),
  };
};

const cellLine = (
  { block, measure, top, cell }: PlacedCellParagraph,
  line: MeasuredLine,
  index: number,
): LineOnPage => ({
  fragment: { x: cell.contentLeft, width: cell.contentWidth },
  block,
  line,
  top: top + measuredLineContentOffset(measure.lines, 0, index),
  isFirstLine: index === 0,
});

/** Rounding between a band's cut and the line edge it was snapped to. */
const CLIP_EDGE_TOLERANCE_PX = 0.01;

/**
 * What `shown` leaves of a line, or nothing of one it only touches: that line
 * belongs to the other page. A line within rounding of it stays whole.
 */
const shownLineBand = (
  line: VisibleBand,
  shown: VisibleBand,
): VisibleBand | undefined => {
  if (
    shown.bottom - shown.top <= CLIP_EDGE_TOLERANCE_PX ||
    line.bottom <= shown.top + CLIP_EDGE_TOLERANCE_PX ||
    line.top >= shown.bottom - CLIP_EDGE_TOLERANCE_PX
  ) {
    return undefined;
  }
  return line.top >= shown.top - CLIP_EDGE_TOLERANCE_PX &&
    line.bottom <= shown.bottom + CLIP_EDGE_TOLERANCE_PX
    ? line
    : intersectBands(line, shown);
};

/** What a cell's sides leave of a selected line; nothing without any width. */
const cellSpan = (
  onPage: LineOnPage,
  { right: ownRight, shown: { left, right } }: PlacedTableCell,
  { from, to }: { readonly from: number; readonly to: number },
): SelectedSpan | undefined => {
  const span = selectedSpan(onPage, from, to);
  if (!span) {
    return undefined;
  }
  // The sliver marking an empty line stands inside its own cell's side.
  const start = isEmptyParagraphLine(onPage)
    ? Math.min(span.x, ownRight - span.width)
    : span.x;
  const x = Math.max(start, left);
  const width = Math.min(start + span.width, right) - x;
  return width > CLIP_EDGE_TOLERANCE_PX ? { x, width } : undefined;
};

const cellCaretX = (
  onPage: LineOnPage,
  cell: PlacedTableCell,
  position: number,
): number | undefined => {
  const lineX = positionX(onPage, position);
  const x = isEmptyParagraphLine(onPage) ? Math.min(lineX, cell.right) : lineX;
  const { left, right } = cell.shown;
  if (x > left + CLIP_EDGE_TOLERANCE_PX && x < right - CLIP_EDGE_TOLERANCE_PX) {
    return x;
  }
  if (x < left - CLIP_EDGE_TOLERANCE_PX || x > right + CLIP_EDGE_TOLERANCE_PX) {
    return undefined;
  }
  // At a holder's edge, the adjacent text or empty-line marker may be
  // entirely clipped. Only show the caret if some of it remains visible.
  return cellSpan(onPage, cell, { from: position - 1, to: position + 1 })
    ? x
    : undefined;
};

/** A layout, and what every read of it in one pass shares. */
type LayoutPass = {
  readonly layout: Layout;
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly Measure[];
  readonly blockIndices: ReadonlyMap<BlockId, number>;
  readonly columns: TableColumnsCache;
};

type SelectedRange = {
  readonly from: number;
  readonly to: number;
  readonly pageIndices?: Iterable<number> | undefined;
};

const rangeRects = (
  { layout, blocks, measures, blockIndices, columns }: LayoutPass,
  { from, to, pageIndices }: SelectedRange,
): SelectionRect[] => {
  // Empty selection
  if (from === to) {
    return [];
  }

  // Ensure from < to
  const selFrom = Math.min(from, to);
  const selTo = Math.max(from, to);

  const rects: SelectionRect[] = [];
  for (const pageIndex of pageIndices ?? layout.pages.keys()) {
    const page = layout.pages[pageIndex];
    if (!page) continue;
    const pageTopY = getPageTop(layout, pageIndex);

    for (const fragment of page.fragments) {
      // Handle paragraph fragments
      if (fragment.kind === "paragraph") {
        const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
        if (blockIndex === -1) {
          continue;
        }

        const block = blocks[blockIndex];
        const measure = measures[blockIndex];
        if (!block || block.kind !== "paragraph") {
          continue;
        }
        if (!measure || measure.kind !== "paragraph") {
          continue;
        }

        const paragraphBlock = block as ParagraphBlock;
        const paragraphMeasure = measure as ParagraphMeasure;
        const paragraphFragment = fragment as ParagraphFragment;

        // Find lines that intersect with selection
        const intersectingLines = findLinesInRange(
          paragraphBlock,
          paragraphMeasure,
          selFrom,
          selTo,
        );

        for (const { line, index } of intersectingLines) {
          // Skip lines not in this fragment
          if (
            index < paragraphFragment.fromLine ||
            index >= paragraphFragment.toLine
          ) {
            continue;
          }
          const top =
            fragment.y +
            measuredLineContentOffset(
              paragraphMeasure.lines,
              paragraphFragment.fromLine,
              index,
            );
          const span = selectedSpan(
            {
              fragment: paragraphFragment,
              block: paragraphBlock,
              line,
              top,
              isFirstLine: index === 0 && !paragraphFragment.continuesFromPrev,
            },
            selFrom,
            selTo,
          );
          if (span) {
            rects.push({
              ...span,
              y: top + pageTopY,
              height: line.lineHeight,
              pageIndex,
            });
          }
        }
      }

      // Handle table fragments
      if (fragment.kind === "table") {
        const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
        const block = blocks[blockIndex];
        const measure = measures[blockIndex];
        if (block?.kind !== "table" || measure?.kind !== "table") {
          continue;
        }
        for (const paragraph of tableParagraphsInRange(
          { fragment, block, measure, columns },
          { from: selFrom, to: selTo },
        )) {
          for (const { line, index } of findLinesInRange(
            paragraph.block,
            paragraph.measure,
            selFrom,
            selTo,
          )) {
            const onPage = cellLine(paragraph, line, index);
            const band = shownLineBand(
              { top: onPage.top, bottom: onPage.top + line.lineHeight },
              paragraph.cell.shown,
            );
            const span =
              band &&
              cellSpan(onPage, paragraph.cell, {
                from: selFrom,
                to: selTo,
              });
            if (span) {
              rects.push({
                ...span,
                y: band.top + pageTopY,
                height: band.bottom - band.top,
                pageIndex,
              });
            }
          }
        }
      }

      // Handle image fragments
      if (fragment.kind === "image") {
        const blockPmStart = fragment.pmStart ?? 0;
        const blockPmEnd = fragment.pmEnd ?? blockPmStart + 1;

        // Check if image overlaps with selection
        if (blockPmEnd > selFrom && blockPmStart < selTo) {
          rects.push({
            x: fragment.x,
            y: fragment.y + pageTopY,
            width: fragment.width,
            height: fragment.height,
            pageIndex,
          });
        }
      }
    }
  }

  return rects;
};

const positionCaret = (
  { layout, blocks, measures, blockIndices, columns }: LayoutPass,
  pmPosition: number,
): CaretResult => {
  // A line one page hides can show on the next, so a shown one always wins.
  let hidden: Extract<CaretResult, { type: "hidden" }> | undefined;
  let hiddenDistance = Infinity;
  for (const [pageIndex, page] of layout.pages.entries()) {
    for (const fragment of page.fragments) {
      if (fragment.kind === "paragraph") {
        const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
        const block = blocks[blockIndex];
        const measure = measures[blockIndex];
        if (block?.kind !== "paragraph" || measure?.kind !== "paragraph") {
          continue;
        }
        const blockPmStart = block.pmStart ?? 0;
        if (
          pmPosition < blockPmStart ||
          pmPosition > (block.pmEnd ?? blockPmStart)
        ) {
          continue;
        }
        for (
          let lineIndex = fragment.fromLine;
          lineIndex < fragment.toLine;
          lineIndex++
        ) {
          const line = measure.lines[lineIndex];
          if (!line || !lineHoldsCaret(block, line, pmPosition)) {
            continue;
          }
          const top =
            fragment.y +
            measuredLineContentOffset(
              measure.lines,
              fragment.fromLine,
              lineIndex,
            );
          const isFirstLine = lineIndex === 0 && !fragment.continuesFromPrev;
          return {
            type: "shown",
            container: "page",
            caret: {
              x: positionX(
                { fragment, block, line, top, isFirstLine },
                pmPosition,
              ),
              y: top + getPageTop(layout, pageIndex),
              height: line.lineHeight,
              pageIndex,
            },
          };
        }
      }

      if (fragment.kind === "table") {
        const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
        const block = blocks[blockIndex];
        const measure = measures[blockIndex];
        if (block?.kind !== "table" || measure?.kind !== "table") {
          continue;
        }
        for (const paragraph of tableParagraphsInRange(
          { fragment, block, measure, columns },
          { from: pmPosition, to: pmPosition },
        )) {
          const { shown } = paragraph.cell;
          for (const [index, line] of paragraph.measure.lines.entries()) {
            if (!lineHoldsCaret(paragraph.block, line, pmPosition)) {
              continue;
            }
            const onPage = cellLine(paragraph, line, index);
            const band = shownLineBand(
              { top: onPage.top, bottom: onPage.top + line.lineHeight },
              shown,
            );
            const pageTopY = getPageTop(layout, pageIndex);
            const x = band && cellCaretX(onPage, paragraph.cell, pmPosition);
            if (band && x !== undefined) {
              return {
                type: "shown",
                container: "tableCell",
                caret: {
                  x,
                  y: band.top + pageTopY,
                  height: band.bottom - band.top,
                  pageIndex,
                },
              };
            }
            const edge = Math.min(
              Math.max(onPage.top, shown.top, fragment.y),
              shown.bottom,
              fragment.y + fragment.height,
            );
            const distance = Math.abs(onPage.top - edge);
            if (distance < hiddenDistance) {
              hiddenDistance = distance;
              hidden = { type: "hidden", pageIndex, y: edge + pageTopY };
            }
          }
        }
      }

      // Check images
      if (fragment.kind === "image") {
        const fragPmStart = fragment.pmStart ?? 0;
        const fragPmEnd = fragment.pmEnd ?? fragPmStart + 1;

        if (pmPosition >= fragPmStart && pmPosition <= fragPmEnd) {
          const xOffset = pmPosition === fragPmStart ? 0 : fragment.width;
          return {
            type: "shown",
            container: "page",
            caret: {
              x: fragment.x + xOffset,
              y: fragment.y + getPageTop(layout, pageIndex),
              height: fragment.height,
              pageIndex,
            },
          };
        }
      }
    }
  }

  return hidden ?? { type: "notFound" };
};

/** Carets and selections of one layout. */
export type LayoutPositions = {
  /** The caret, or whether the page hides it or the layout lacks it. */
  readonly caretAt: (pmPosition: number) => CaretResult;
  /** The rectangles of a selection, on every page or on those given. */
  readonly selectionRects: (
    from: number,
    to: number,
    pageIndices?: Iterable<number>,
  ) => SelectionRect[];
};

/**
 * Reads many positions of one layout in one pass: they share the block index
 * and each table's columns and rows, so each costs its own row, not the table.
 */
export const readLayoutPositions = (
  layout: Layout,
  blocks: readonly FlowBlock[],
  measures: readonly Measure[],
): LayoutPositions => {
  const pass: LayoutPass = {
    layout,
    blocks,
    measures,
    blockIndices: indexBlocksById(blocks),
    columns: new WeakMap(),
  };
  return {
    caretAt: (pmPosition) => positionCaret(pass, pmPosition),
    selectionRects: (from, to, pageIndices) =>
      rangeRects(pass, { from, to, pageIndices }),
  };
};

/** {@link LayoutPositions.selectionRects} for a caller with one selection. */
export function selectionToRects(
  layout: Layout,
  blocks: FlowBlock[],
  measures: Measure[],
  from: number,
  to: number,
  pageIndices?: Iterable<number>,
): SelectionRect[] {
  return readLayoutPositions(layout, blocks, measures).selectionRects(
    from,
    to,
    pageIndices,
  );
}

/** {@link LayoutPositions.caretAt} for a caller with one position. */
export const getCaretPosition = (
  layout: Layout,
  blocks: readonly FlowBlock[],
  measures: readonly Measure[],
  pmPosition: number,
): CaretResult =>
  readLayoutPositions(layout, blocks, measures).caretAt(pmPosition);

/**
 * Check if a selection spans multiple pages.
 *
 * @param rects - Selection rectangles.
 * @returns True if selection spans multiple pages.
 */
export function isMultiPageSelection(rects: SelectionRect[]): boolean {
  if (rects.length <= 1) {
    return false;
  }

  const pageIndices = new Set(rects.map((r) => r.pageIndex));
  return pageIndices.size > 1;
}

/**
 * Get selection rectangles grouped by page.
 *
 * @param rects - Selection rectangles.
 * @returns Map of page index to rectangles on that page.
 */
export function groupRectsByPage(
  rects: SelectionRect[],
): Map<number, SelectionRect[]> {
  const map = new Map<number, SelectionRect[]>();

  for (const rect of rects) {
    const pageRects = map.get(rect.pageIndex) ?? [];
    pageRects.push(rect);
    map.set(rect.pageIndex, pageRects);
  }

  return map;
}
