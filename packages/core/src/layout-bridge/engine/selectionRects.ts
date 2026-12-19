/**
 * Selection Rectangles
 *
 * Converts ProseMirror selection ranges into screen rectangles for rendering
 * selection highlights and the caret cursor.
 *
 * The main function `selectionToRects` takes a PM range and returns an array
 * of rectangles that cover the selected text across all pages and fragments.
 */

import { getHeaderRowsHeight } from "../../layout-engine/index";
import { measuredLineContentOffset } from "../../layout-engine/lineFlow";
import {
  measuredFieldValues,
  measureParagraph,
} from "../../layout-engine/measure";
import { automaticRunGap } from "../../layout-engine/measure/automaticTextSpacing";
import { measureMathRun } from "../../layout-engine/measure/mathRunMetrics";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
} from "../../layout-engine/measure/measureHelpers";
import { measurePositionedRun } from "../../layout-engine/measure/measureProvider";
import type { FontStyle } from "../../layout-engine/measure/measureTypes";
import { tableCellContentBox } from "../../layout-engine/measure/tableCellContentBox";
import {
  buildTableCellFloatingZones,
  getTableCellContentWidth,
  getTableCellFloatingImages,
} from "../../layout-engine/measure/tableCellFloating";
import {
  createTableCellFlowState,
  placeTableCellBlock,
} from "../../layout-engine/measure/tableCellFlow";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  getTableCellBorderInsets,
  getTableCellSpacingInsetsY,
  type TableCellGrid,
  type TableCellPlacements,
} from "../../layout-engine/measure/tableCellGrid";
import {
  tableFragmentMeasure,
  tableFragmentRowClips,
  tablePlacedRowAbove,
  tableRowsHeight,
} from "../../layout-engine/measure/tableFragmentRows";
import { resolveTableCellPadding } from "../../layout-engine/types";
import type {
  FlowBlock,
  Layout,
  Measure,
  MeasuredLine,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  TableBlock,
  TableCell,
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

// =============================================================================
// HELPER FUNCTIONS
// =============================================================================

/**
 * Extract FontStyle from a run for measurement.
 */
function runToFontStyle(run: TextRun | TabRun): FontStyle {
  return buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE);
}

function getCellContentOffsetX(cell: TableCell): number {
  return resolveTableCellPadding(cell).left;
}

/** Clamp a projected PM position to the run's own end position. */
function clampToRunPmEnd(run: { pmEnd?: number }, position: number): number {
  return run.pmEnd === undefined ? position : Math.min(position, run.pmEnd);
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
      const slicePmStart = clampToRunPmEnd(run, run.pmStart + startChar);
      const slicePmEnd = clampToRunPmEnd(run, run.pmStart + endChar);
      if (pmPos <= slicePmStart) {
        return charOffset;
      }
      if (pmPos < slicePmEnd) {
        return charOffset + Math.min(pmPos - slicePmStart, sliceLength);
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

    if (run.kind === "math") {
      const mathWidth = measureMathRun(run).width;
      if (charsProcessed + 1 >= charOffset) {
        if (charOffset <= charsProcessed) {
          return x;
        }
        return x + mathWidth;
      }
      x += mathWidth;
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
      const next =
        runIndex < line.toRun &&
        !(runIndex + 1 === line.toRun && line.toChar === 0)
          ? block.runs[runIndex + 1]
          : undefined;
      const measurement = measurePositionedRun({
        text: lineText,
        style: runToFontStyle(run),
        trailingAutomaticSpacingPx: automaticRunGap(run, next),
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

/** Rounding between a band's cut and the line edge it was snapped to. */
const CLIP_EDGE_TOLERANCE_PX = 0.01;

/**
 * Convert a ProseMirror selection range to screen rectangles.
 *
 * @param layout - The document layout.
 * @param blocks - All flow blocks.
 * @param measures - All measurements.
 * @param from - Start PM position.
 * @param to - End PM position.
 * @returns Array of rectangles covering the selection.
 */
export function selectionToRects(
  layout: Layout,
  blocks: FlowBlock[],
  measures: Measure[],
  from: number,
  to: number,
  pageIndices?: Iterable<number>,
): SelectionRect[] {
  // Empty selection
  if (from === to) {
    return [];
  }

  // Ensure from < to
  const selFrom = Math.min(from, to);
  const selTo = Math.max(from, to);

  const rects: SelectionRect[] = [];
  const tableCellGrids = new WeakMap<
    TableBlock,
    { grid: TableCellGrid; placements: TableCellPlacements }
  >();

  const blockIndices = indexBlocksById(blocks);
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
        const { indentLeft, indentRight } =
          resolvePhysicalParagraphInlineLayout(paragraphBlock);
        const availableWidth = Math.max(
          0,
          fragment.width - indentLeft - indentRight,
        );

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

          const range = computeLinePmRange(paragraphBlock, line);
          if (range.pmStart === undefined || range.pmEnd === undefined) {
            continue;
          }

          // Calculate overlap with selection. A zero-length line is either a
          // genuinely empty paragraph (a caret-only line) or the blank row a
          // trailing hard break leaves behind. The latter starts past the last
          // run and `computeLinePmRange` resolves it to the paragraph START, so
          // only a true empty paragraph draws a sliver — never the trailing
          // break row, which would otherwise highlight whenever the selection
          // merely crosses the paragraph start (eigenpal/docx-editor#836).
          const isTrailingBreakRow =
            paragraphBlock.runs.length > 0 &&
            line.fromRun >= paragraphBlock.runs.length;
          const isEmptyLine =
            range.pmStart === range.pmEnd && !isTrailingBreakRow;
          const sliceFrom = Math.max(range.pmStart, selFrom);
          const sliceTo = Math.min(range.pmEnd, selTo);
          if (!isEmptyLine && sliceFrom >= sliceTo) {
            continue;
          }

          // Convert PM positions to character offsets
          const charOffsetFrom = pmPosToCharOffset(
            paragraphBlock,
            line,
            sliceFrom,
          );
          const charOffsetTo = pmPosToCharOffset(paragraphBlock, line, sliceTo);

          // Get X coordinates for selection bounds
          const startX = charOffsetToX(
            paragraphBlock,
            line,
            charOffsetFrom,
            availableWidth,
          );
          const endX = charOffsetToX(
            paragraphBlock,
            line,
            charOffsetTo,
            availableWidth,
          );

          // Calculate line Y offset within fragment
          const lineOffset = measuredLineContentOffset(
            paragraphMeasure.lines,
            paragraphFragment.fromLine,
            index,
          );
          const lineGeometry = resolveParagraphLineGeometryForBlock({
            fragment: paragraphFragment,
            block: paragraphBlock,
            line,
            lineTopYPx: fragment.y + lineOffset,
            isFirstLine: index === 0 && !paragraphFragment.continuesFromPrev,
          });

          // Create selection rectangle
          const rectX = lineGeometry.paintStartXPx + Math.min(startX, endX);
          const rectWidth = isEmptyLine
            ? EMPTY_PARAGRAPH_SLIVER_WIDTH
            : Math.max(1, Math.abs(endX - startX));
          const rectY = fragment.y + lineOffset;

          rects.push({
            x: rectX,
            y: rectY + pageTopY,
            width: rectWidth,
            height: line.lineHeight,
            pageIndex,
          });
        }
      }

      // Handle table fragments
      if (fragment.kind === "table") {
        const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
        if (blockIndex === -1) {
          continue;
        }

        const block = blocks[blockIndex];
        const measure = measures[blockIndex];
        if (!block || block.kind !== "table") {
          continue;
        }
        if (!measure || measure.kind !== "table") {
          continue;
        }

        const tableBlock = block;
        const tableFragment = fragment;
        const tableMeasure = tableFragmentMeasure({
          fragment: tableFragment,
          block: tableBlock,
          measure,
        });
        let cellGrid = tableCellGrids.get(tableBlock);
        if (!cellGrid) {
          const grid = buildTableCellGrid(
            tableBlock.rows,
            tableMeasure.columnWidths.length,
          );
          cellGrid = {
            grid,
            placements: buildTableCellPlacements({
              grid,
              columnWidths: tableMeasure.columnWidths,
              bidi: tableBlock.bidi === true,
              cellSpacing: tableBlock.cellSpacing,
            }),
          };
          tableCellGrids.set(tableBlock, cellGrid);
        }

        // Account for repeated header rows in continuation fragments
        const hdrCount = tableFragment.headerRowCount ?? 0;
        const headerOffset =
          hdrCount > 0 && tableFragment.continuesFromPrev
            ? getHeaderRowsHeight(tableMeasure, hdrCount)
            : 0;

        // Walk through visible rows (start after header offset). A split
        // band shifts every row up by what the previous page showed.
        const bandShift = tableFragment.topClip ?? 0;
        const rowClips = tableFragmentRowClips(tableFragment, tableMeasure);
        let rowY = headerOffset;
        for (
          let rowIndex = tableFragment.fromRow;
          rowIndex < tableFragment.toRow && rowIndex < tableBlock.rows.length;
          rowIndex++
        ) {
          const row = tableBlock.rows[rowIndex];
          const rowMeasure = tableMeasure.rows[rowIndex];
          if (!row || !rowMeasure) {
            continue;
          }
          const rowClip = rowClips?.[rowIndex - tableFragment.fromRow];

          for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex++) {
            const cell = row.cells[cellIndex];
            const cellMeasure = rowMeasure.cells[cellIndex];
            if (!cell || !cellMeasure) {
              continue;
            }
            const placement = cellGrid.placements.get(cell);
            if (!placement) {
              continue;
            }
            const contentWidth = getTableCellContentWidth(cell, cellMeasure);
            const floatingImages = getTableCellFloatingImages(
              cell,
              cellMeasure,
              contentWidth,
            );
            const floatingZones = buildTableCellFloatingZones(
              floatingImages,
              contentWidth,
            );
            const contentOffsetX = getCellContentOffsetX(cell);
            const spacing = getTableCellSpacingInsetsY(
              tableBlock.cellSpacing,
              rowIndex,
              cell.rowSpan ?? 1,
              tableBlock.rows.length,
            );
            // A merged cell is as tall as every row it covers.
            const slotHeight = tableRowsHeight(
              tableMeasure,
              rowIndex,
              rowIndex + Math.max(1, cell.rowSpan ?? 1),
            );
            const contentOffsetY =
              spacing.top +
              tableCellContentBox({
                cell,
                measuredHeight: cellMeasure.height,
                boxHeight: Math.max(
                  0,
                  slotHeight - spacing.top - spacing.bottom,
                ),
                insets: getTableCellBorderInsets({
                  grid: cellGrid.grid,
                  cell,
                  rowAbove: tablePlacedRowAbove(tableMeasure, rowIndex),
                  bordersSeparated: (tableBlock.cellSpacing ?? 0) > 0,
                }),
              }).contentTop;
            const cellClip = rowClip?.cells?.[cellIndex] ?? rowClip;
            const clipTop = cellClip?.top ?? 0;
            const clipBottom = Math.min(
              cellClip?.bottom ?? slotHeight,
              slotHeight,
            );
            // A cell this fragment shows no line of selects nothing here.
            if (clipBottom - clipTop <= CLIP_EDGE_TOLERANCE_PX) {
              continue;
            }

            // Stack the cell's blocks as every other reader does, so spacing
            // the cell flow collapses moves no selection line.
            const flowState = createTableCellFlowState();
            for (let blockIdx = 0; blockIdx < cell.blocks.length; blockIdx++) {
              const cellBlock = cell.blocks[blockIdx];
              const cellBlockMeasure = cellMeasure.blocks[blockIdx];
              if (!cellBlock || !cellBlockMeasure) {
                continue;
              }
              if (
                cellBlock.kind !== "paragraph" ||
                cellBlockMeasure.kind !== "paragraph"
              ) {
                placeTableCellBlock(flowState, cellBlock, cellBlockMeasure);
                continue;
              }

              const paragraphBlock = cellBlock;
              let paragraphMeasure = cellBlockMeasure;
              if (floatingZones.length > 0) {
                // Wrap around the floats where the block lands, then place
                // it with the measure it wraps to.
                const preview = placeTableCellBlock(
                  { ...flowState },
                  paragraphBlock,
                  paragraphMeasure,
                );
                paragraphMeasure = measureParagraph(
                  paragraphBlock,
                  contentWidth,
                  {
                    fieldValues: measuredFieldValues(
                      paragraphBlock,
                      paragraphMeasure,
                    ),
                    floatingZones,
                    paragraphYOffset: preview.contentTop,
                  },
                );
              }
              const blockY = placeTableCellBlock(
                flowState,
                paragraphBlock,
                paragraphMeasure,
              ).contentTop;
              const { indentLeft, indentRight } =
                resolvePhysicalParagraphInlineLayout(paragraphBlock);
              const availableWidth = Math.max(
                0,
                contentWidth - indentLeft - indentRight,
              );

              // Find lines that intersect with selection
              const intersectingLines = findLinesInRange(
                paragraphBlock,
                paragraphMeasure,
                selFrom,
                selTo,
              );

              for (const { line, index } of intersectingLines) {
                const range = computeLinePmRange(paragraphBlock, line);
                if (range.pmStart === undefined || range.pmEnd === undefined) {
                  continue;
                }

                // Only a true empty paragraph draws a sliver — not the blank row
                // a trailing hard break leaves behind (eigenpal/docx-editor#836).
                const isTrailingBreakRow =
                  paragraphBlock.runs.length > 0 &&
                  line.fromRun >= paragraphBlock.runs.length;
                const isEmptyLine =
                  range.pmStart === range.pmEnd && !isTrailingBreakRow;
                const sliceFrom = Math.max(range.pmStart, selFrom);
                const sliceTo = Math.min(range.pmEnd, selTo);
                if (!isEmptyLine && sliceFrom >= sliceTo) {
                  continue;
                }

                const charOffsetFrom = pmPosToCharOffset(
                  paragraphBlock,
                  line,
                  sliceFrom,
                );
                const charOffsetTo = pmPosToCharOffset(
                  paragraphBlock,
                  line,
                  sliceTo,
                );

                const startX = charOffsetToX(
                  paragraphBlock,
                  line,
                  charOffsetFrom,
                  availableWidth,
                );
                const endX = charOffsetToX(
                  paragraphBlock,
                  line,
                  charOffsetTo,
                  availableWidth,
                );
                const lineY = measuredLineContentOffset(
                  paragraphMeasure.lines,
                  0,
                  index,
                );
                const lineGeometry = resolveParagraphLineGeometryForBlock({
                  fragment: {
                    x: tableFragment.x + placement.left + contentOffsetX,
                    width: contentWidth,
                  },
                  block: paragraphBlock,
                  line,
                  lineTopYPx:
                    tableFragment.y + rowY + contentOffsetY + blockY + lineY,
                  isFirstLine: index === 0,
                });
                const clippedLineY = contentOffsetY + blockY + lineY;
                // A line the band's cut only touches belongs to the other page.
                if (
                  clippedLineY + line.lineHeight <=
                    clipTop + CLIP_EDGE_TOLERANCE_PX ||
                  clippedLineY >= clipBottom - CLIP_EDGE_TOLERANCE_PX
                ) {
                  continue;
                }

                rects.push({
                  x: lineGeometry.paintStartXPx + Math.min(startX, endX),
                  y:
                    tableFragment.y +
                    rowY +
                    clippedLineY -
                    bandShift +
                    pageTopY,
                  width: isEmptyLine
                    ? EMPTY_PARAGRAPH_SLIVER_WIDTH
                    : Math.max(1, Math.abs(endX - startX)),
                  height: line.lineHeight,
                  pageIndex,
                });
              }
            }
          }

          rowY += rowMeasure.height;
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
}

/**
 * Get caret position for a collapsed selection.
 *
 * @param layout - The document layout.
 * @param blocks - All flow blocks.
 * @param measures - All measurements.
 * @param pmPosition - The PM position.
 * @returns Caret position, or null if not found.
 */
export function getCaretPosition(
  layout: Layout,
  blocks: FlowBlock[],
  measures: Measure[],
  pmPosition: number,
): CaretPosition | null {
  const blockIndices = indexBlocksById(blocks);
  // Search through pages and fragments to find the position
  for (let pageIndex = 0; pageIndex < layout.pages.length; pageIndex++) {
    // SAFETY: pageIndex < layout.pages.length in for loop
    const page = layout.pages[pageIndex]!;
    const pageTopY = getPageTop(layout, pageIndex);

    for (const fragment of page.fragments) {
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

        const blockPmStart = paragraphBlock.pmStart ?? 0;
        const blockPmEnd = paragraphBlock.pmEnd ?? blockPmStart;

        // Check if position is in this block
        if (pmPosition < blockPmStart || pmPosition > blockPmEnd) {
          continue;
        }

        // Find which line contains this position
        for (
          let lineIndex = paragraphFragment.fromLine;
          lineIndex < paragraphFragment.toLine;
          lineIndex++
        ) {
          const line = paragraphMeasure.lines[lineIndex];
          if (!line) {
            continue;
          }

          const range = computeLinePmRange(paragraphBlock, line);
          if (range.pmStart === undefined || range.pmEnd === undefined) {
            continue;
          }

          if (pmPosition >= range.pmStart && pmPosition <= range.pmEnd) {
            // Position is in this line
            const charOffset = pmPosToCharOffset(
              paragraphBlock,
              line,
              pmPosition,
            );

            // Calculate indentation
            const { indentLeft, indentRight } =
              resolvePhysicalParagraphInlineLayout(paragraphBlock);
            const availableWidth = Math.max(
              0,
              fragment.width - indentLeft - indentRight,
            );
            const lineOffset = measuredLineContentOffset(
              paragraphMeasure.lines,
              paragraphFragment.fromLine,
              lineIndex,
            );
            const lineGeometry = resolveParagraphLineGeometryForBlock({
              fragment: paragraphFragment,
              block: paragraphBlock,
              line,
              lineTopYPx: fragment.y + lineOffset,
              isFirstLine:
                lineIndex === 0 && !paragraphFragment.continuesFromPrev,
            });

            const x = charOffsetToX(
              paragraphBlock,
              line,
              charOffset,
              availableWidth,
            );

            return {
              x: lineGeometry.paintStartXPx + x,
              y: fragment.y + lineOffset + pageTopY,
              height: line.lineHeight,
              pageIndex,
            };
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
            x: fragment.x + xOffset,
            y: fragment.y + pageTopY,
            height: fragment.height,
            pageIndex,
          };
        }
      }
    }
  }

  return null;
}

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
