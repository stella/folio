/**
 * Click-to-Position Mapping
 *
 * Maps click coordinates within a layout to ProseMirror document positions.
 * Uses geometry-based calculation with canvas text measurement for accuracy.
 *
 * The main entry point `clickToPosition` takes fragment hit data and local
 * coordinates and returns the PM position at the click point.
 */

import { lineFieldText } from "../../fields/paintedFieldText";
import { lineHoldsCaret } from "../../internal/lineCaret";
import {
  isValueRun,
  onlyEndShown,
  type PreviewTextRun,
  sliceTextRun,
} from "../../internal/textRunSlice";
import {
  measuredLineAdvance,
  measuredLineContentOffset,
} from "../../layout-engine/lineFlow";
import { automaticRunGap } from "../../layout-engine/measure/automaticTextSpacing";
import { fieldAsText } from "../../layout-engine/measure/fieldResultText";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
  findCharacterAtX as findCharAtX,
} from "../../layout-engine/measure/measureHelpers";
import { measurePositionedRun } from "../../layout-engine/measure/measureProvider";
import type { FontStyle } from "../../layout-engine/measure/measureTypes";
import { measuredLineFieldWidth } from "../../layout-engine/measure/paragraphMeasureShared";
import type {
  MeasuredLine,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  Run,
  TabRun,
  TextRun,
} from "../../layout-engine/types";
import {
  type PhysicalParagraphInlineLayout,
  resolveParagraphLineGeometryForBlock,
  resolvePhysicalParagraphInlineLayout,
} from "../../utils/paragraphInlineLayout";
import { inlineImageBoundingBox } from "../../utils/rotationBoundingBox";
import type { FragmentHit, TableCellHit } from "./hitTest";
import { computeLinePmRange } from "./linePmRange";

// =============================================================================
// TYPES
// =============================================================================

/**
 * Result of click-to-position mapping.
 */
export type PositionResult = {
  /** ProseMirror document position. */
  pmPosition: number;
  /** Character offset within the line (for debugging). */
  charOffset: number;
  /** Line index within the paragraph. */
  lineIndex: number;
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

/**
 * A click in the second half of an astral glyph can resolve to the UTF-16
 * offset between its surrogate pair (`measureRun` emits a 0-width entry for the
 * trailing surrogate). Nudge such an offset forward to the code-point boundary
 * so ProseMirror never receives — or edits inside — a half-pair position.
 */
export function snapPastTrailingSurrogate(
  text: string,
  offset: number,
): number {
  // codePointAt at a low-surrogate index returns that surrogate's code unit
  // (it only combines when read at the leading surrogate); guard undefined for
  // the out-of-range case the length check already excludes.
  const codeUnit = offset < text.length ? text.codePointAt(offset) : undefined;
  if (codeUnit !== undefined && codeUnit >= 0xdc_00 && codeUnit <= 0xdf_ff) {
    return offset + 1;
  }
  return offset;
}

/**
 * Slice the runs that are part of a specific line.
 * Returns only the text portions that belong to the line.
 */
function sliceRunsForLine(block: ParagraphBlock, line: MeasuredLine): Run[] {
  const result: Run[] = [];

  for (
    let runIndex = line.fromRun;
    runIndex <= line.toRun && runIndex < block.runs.length;
    runIndex++
  ) {
    const run = block.runs[runIndex];
    if (!run) {
      continue;
    }

    // Handle non-text runs as atomic units
    if (run.kind !== "text") {
      result.push(fieldAsText(run, line.fieldText?.get(runIndex)));
      continue;
    }

    // Handle text runs - may need to slice
    const slice = sliceTextRun(
      run,
      runIndex === line.fromRun ? line.fromChar : 0,
      runIndex === line.toRun ? line.toChar : run.text.length,
    );
    if (slice.text.length > 0) result.push(slice);
  }

  return result;
}

/** How many character slots a run takes on its line: a field is one, whatever it shows. */
const slotsOf = (run: PreviewTextRun): number =>
  run.field === undefined ? run.text.length : 1;

const measureRunBefore = (run: TextRun, next: Run | undefined) =>
  measurePositionedRun({
    text: run.text,
    style: runToFontStyle(run),
    trailingAutomaticSpacingPx: automaticRunGap(run, next),
  });

/** The end of its marker a place in a value stands for, however many runs of the line paint it. */
const valueEndAt = (
  runs: readonly Run[],
  index: number,
  localX: number,
): "start" | "end" => {
  const marker = runs[index]?.pmStart;
  const shown: PreviewTextRun["shownEnd"][] = [];
  let x = localX;
  let width = 0;
  for (const [at, run] of runs.entries()) {
    if (run.kind !== "text" || !isValueRun(run)) continue;
    if (run.pmStart !== marker) continue;
    const { shownEnd }: PreviewTextRun = run;
    shown.push(shownEnd);
    const measured = measureRunBefore(run, runs[at + 1]);
    width += measured.width;
    if (at < index) x += measured.width;
  }
  return onlyEndShown(shown) ?? (x * 2 < width ? "start" : "end");
};

/**
 * Find which line contains a Y coordinate within a fragment.
 *
 * @param measure - The paragraph measure with lines.
 * @param localY - Y coordinate relative to fragment top.
 * @param fromLine - First line index in the fragment.
 * @param toLine - Last line index (exclusive) in the fragment.
 * @returns Line index, or null if not found.
 */
function findLineAtY(
  measure: ParagraphMeasure,
  localY: number,
  fromLine: number,
  toLine: number,
): number | null {
  let y = 0;

  for (
    let lineIndex = fromLine;
    lineIndex < toLine && lineIndex < measure.lines.length;
    lineIndex++
  ) {
    // SAFETY: lineIndex < measure.lines.length in for loop
    const line = measure.lines[lineIndex]!;
    const lineAdvance = measuredLineAdvance(line);

    if (localY >= y && localY < y + lineAdvance) {
      return lineIndex;
    }

    y += lineAdvance;
  }

  // If Y is beyond all lines, return the last line
  if (toLine > fromLine) {
    return Math.min(toLine - 1, measure.lines.length - 1);
  }

  return null;
}

/**
 * Find the character position at an X coordinate within a line.
 *
 * Uses canvas text measurement for pixel-perfect accuracy.
 *
 * @param block - The paragraph block.
 * @param line - The measured line.
 * @param x - X coordinate relative to the line's start position.
 * @param availableWidth - Available width for alignment calculations.
 * @returns Character offset and PM position.
 */
type FindCharacterInLineOptions = {
  block: ParagraphBlock;
  line: MeasuredLine;
  x: number;
  availableWidth: number;
  alignment: PhysicalParagraphInlineLayout["alignment"];
};

function findCharacterInLine({
  block,
  line,
  x,
  availableWidth,
  alignment,
}: FindCharacterInLineOptions): { charOffset: number; pmPosition: number } {
  const { pmStart, pmEnd } = computeLinePmRange(block, line);

  if (pmStart === undefined || pmEnd === undefined) {
    return { charOffset: 0, pmPosition: block.pmStart ?? 0 };
  }

  // Calculate alignment offset
  let alignmentOffset = 0;

  if (alignment === "center") {
    alignmentOffset = Math.max(0, (availableWidth - line.width) / 2);
  } else if (alignment === "right") {
    alignmentOffset = Math.max(0, availableWidth - line.width);
  }
  // For 'justify', text is stretched to fill width - no offset needed

  // Adjust X for alignment
  const adjustedX = Math.max(0, x - alignmentOffset);

  // Get runs for this line
  const runs = sliceRunsForLine(block, line);
  const showsValueAt = (index: number): boolean => {
    const run = runs.at(index);
    return run?.kind === "text" && isValueRun(run);
  };

  // Before the content is its start; a value says itself which end it shows.
  if (runs.length === 0 || (adjustedX <= 0 && !showsValueAt(0))) {
    return { charOffset: 0, pmPosition: pmStart };
  }

  const fields = lineFieldText(block, line);

  // Walk through runs measuring each one
  let currentX = 0;
  let currentCharOffset = 0;
  // A run says itself where it stands: a value before it has another length
  // than the marker it is painted in place of.
  const positionIn = (run: Run, offset: number): number =>
    (run.pmStart ?? pmStart + currentCharOffset) + offset;

  for (let runIndex = 0; runIndex < runs.length; runIndex += 1) {
    const run = runs[runIndex];
    if (run === undefined) continue;
    // Handle tab runs
    if (run.kind === "tab") {
      const tabWidth = run.width ?? 48; // Default tab width
      const runEndX = currentX + tabWidth;

      if (adjustedX <= runEndX) {
        // Click is within this tab
        const midpoint = currentX + tabWidth / 2;
        if (adjustedX < midpoint) {
          return {
            charOffset: currentCharOffset,
            pmPosition: positionIn(run, 0),
          };
        }
        return {
          charOffset: currentCharOffset + 1,
          pmPosition: positionIn(run, 1),
        };
      }

      currentX = runEndX;
      currentCharOffset += 1;
      continue;
    }

    // Handle image runs. Use the rotated axis-aligned bbox so cursor
    // hit-testing matches the painter's currentX advance (eigenpal #424).
    if (run.kind === "image") {
      const imageWidth = inlineImageBoundingBox(run).width;
      const runEndX = currentX + imageWidth;

      if (adjustedX <= runEndX) {
        // Click is on or before the image
        const midpoint = currentX + imageWidth / 2;
        if (adjustedX < midpoint) {
          return {
            charOffset: currentCharOffset,
            pmPosition: positionIn(run, 0),
          };
        }
        return {
          charOffset: currentCharOffset + 1,
          pmPosition: positionIn(run, 1),
        };
      }

      currentX = runEndX;
      currentCharOffset += 1;
      continue;
    }

    // A field is one piece of the document: a click lands at its nearer end.
    if (run.kind === "field") {
      const width = measuredLineFieldWidth(run, fields.get(run));
      if (adjustedX <= currentX + width) {
        return adjustedX < currentX + width / 2
          ? { charOffset: currentCharOffset, pmPosition: positionIn(run, 0) }
          : {
              charOffset: currentCharOffset + 1,
              pmPosition: run.pmEnd ?? positionIn(run, 1),
            };
      }
      currentX += width;
      currentCharOffset += 1;
      continue;
    }

    // Handle line break runs
    if (run.kind === "lineBreak") {
      // Line breaks have no visual width but take up a position
      if (adjustedX >= currentX) {
        return {
          charOffset: currentCharOffset,
          pmPosition: runs[runIndex - 1]?.pmEnd ?? positionIn(run, 0),
        };
      }
      currentCharOffset += 1;
      continue;
    }

    // Handle text runs
    if (run.kind === "text") {
      const text = run.text;
      if (text.length === 0) {
        continue;
      }

      const measurement = measureRunBefore(run, runs[runIndex + 1]);
      const runEndX = currentX + measurement.width;

      if (
        adjustedX <= runEndX ||
        (runIndex === runs.length - 1 && showsValueAt(-1))
      ) {
        // Click is within this run - find exact character
        const localX = adjustedX - currentX;
        const charInRun = snapPastTrailingSurrogate(
          text,
          findCharAtX(localX, measurement.charWidths),
        );
        const charOffset = currentCharOffset + charInRun;
        if (isValueRun(run)) {
          const end = valueEndAt(runs, runIndex, localX);
          const length = slotsOf(run);
          return {
            charOffset:
              end === "start" ? currentCharOffset : currentCharOffset + length,
            pmPosition:
              end === "start"
                ? positionIn(run, 0)
                : (run.pmEnd ?? positionIn(run, length)),
          };
        }
        return { charOffset, pmPosition: positionIn(run, charInRun) };
      }

      currentX = runEndX;
      currentCharOffset += slotsOf(run);
    }
  }

  // X is past all content - return end position
  const finalOffset = pmEnd - pmStart;
  return { charOffset: finalOffset, pmPosition: pmEnd };
}

// =============================================================================
// MAIN ENTRY POINTS
// =============================================================================

/**
 * Map a click within a paragraph fragment to a PM position.
 *
 * @param fragmentHit - The fragment hit result from hitTestFragment.
 * @returns Position result, or null if mapping fails.
 */
export function clickToPositionInParagraph(
  fragmentHit: FragmentHit,
): PositionResult | null {
  const { fragment, block, measure, localX, localY } = fragmentHit;

  // Validate types
  if (fragment.kind !== "paragraph") {
    return null;
  }
  if (block.kind !== "paragraph") {
    return null;
  }
  if (measure.kind !== "paragraph") {
    return null;
  }

  const paragraphFragment = fragment as ParagraphFragment;
  const paragraphBlock = block as ParagraphBlock;
  const paragraphMeasure = measure as ParagraphMeasure;

  // Find which line contains the click
  const lineIndex = findLineAtY(
    paragraphMeasure,
    localY,
    paragraphFragment.fromLine,
    paragraphFragment.toLine,
  );

  if (lineIndex === null) {
    return null;
  }

  const line = paragraphMeasure.lines[lineIndex];
  if (!line) {
    return null;
  }

  const lineGeometry = resolveParagraphLineGeometryForBlock({
    fragment: paragraphFragment,
    block: paragraphBlock,
    line,
    lineTopYPx: 0,
    isFirstLine: lineIndex === 0 && !paragraphFragment.continuesFromPrev,
  });
  const availableWidth = Math.max(
    0,
    lineGeometry.layoutRightEdgeXPx - lineGeometry.layoutStartXPx,
  );

  // Find character at X position
  const { charOffset, pmPosition } = findCharacterInLine({
    block: paragraphBlock,
    line,
    x: localX - (lineGeometry.paintStartXPx - paragraphFragment.x),
    availableWidth,
    alignment: "left",
  });

  return {
    pmPosition,
    charOffset,
    lineIndex,
  };
}

/**
 * Map a click within a table cell to a PM position.
 *
 * @param tableCellHit - The table cell hit result from hitTestTableCell.
 * @returns PM position, or null if mapping fails.
 */
export function clickToPositionInTableCell(
  tableCellHit: TableCellHit,
): number | null {
  const { paragraph } = tableCellHit;

  if (!paragraph) {
    return null;
  }
  const {
    block: cellBlock,
    measure: cellMeasure,
    localX,
    localY,
    contentWidth,
  } = paragraph;
  if (cellBlock.fixedPosition !== undefined) {
    return cellBlock.fixedPosition;
  }

  // Create a synthetic fragment hit for the cell's paragraph
  const syntheticHit: FragmentHit = {
    fragment: {
      kind: "paragraph",
      blockId: cellBlock.id,
      x: 0,
      y: 0,
      width: contentWidth,
      fromLine: 0,
      toLine: cellMeasure.lines.length,
      height: cellMeasure.totalHeight,
    },
    block: cellBlock,
    measure: cellMeasure,
    pageIndex: tableCellHit.pageIndex,
    localX,
    localY,
  };

  const result = clickToPositionInParagraph(syntheticHit);
  return result?.pmPosition ?? null;
}

/**
 * Main entry point: Map a click to a PM position.
 *
 * This function takes the result of hit testing and returns the PM position.
 *
 * @param fragmentHit - Fragment hit from hitTestFragment.
 * @param tableCellHit - Optional table cell hit from hitTestTableCell.
 * @returns PM position, or null if mapping fails.
 */
export function clickToPosition(
  fragmentHit: FragmentHit | null,
  tableCellHit?: TableCellHit | null,
): number | null {
  // Handle table cells first (more specific)
  if (tableCellHit) {
    return clickToPositionInTableCell(tableCellHit);
  }

  // Handle regular fragments
  if (!fragmentHit) {
    return null;
  }

  const { fragment } = fragmentHit;

  if (fragment.kind === "paragraph") {
    if (
      fragmentHit.block.kind === "paragraph" &&
      fragmentHit.block.fixedPosition !== undefined
    ) {
      return fragmentHit.block.fixedPosition;
    }
    const result = clickToPositionInParagraph(fragmentHit);
    return result?.pmPosition ?? null;
  }

  if (fragment.kind === "image") {
    // For images, return the start position (select the image)
    return fragment.pmStart ?? null;
  }

  // Tables are handled via tableCellHit above
  return null;
}

/**
 * Map a PM position to X coordinates within a line (for caret positioning).
 *
 * @param block - The paragraph block.
 * @param measure - The paragraph measure.
 * @param pmPosition - The PM position to map.
 * @param fragmentWidth - Width of the fragment.
 * @returns X coordinate relative to fragment start, or null if not found.
 */
export function positionToX(
  block: ParagraphBlock,
  measure: ParagraphMeasure,
  pmPosition: number,
  _fragmentWidth: number,
): { x: number; lineIndex: number } | null {
  const blockPmStart = block.pmStart ?? 0;
  const blockPmEnd = block.pmEnd ?? blockPmStart;

  // Check if position is within this block
  if (pmPosition < blockPmStart || pmPosition > blockPmEnd) {
    return null;
  }

  const positionOffset = pmPosition - blockPmStart;

  // Find which line contains this position
  for (let lineIndex = 0; lineIndex < measure.lines.length; lineIndex++) {
    // SAFETY: lineIndex < measure.lines.length in for loop
    const line = measure.lines[lineIndex]!;
    const { pmStart: linePmStart, pmEnd: linePmEnd } = computeLinePmRange(
      block,
      line,
    );

    if (linePmStart === undefined || linePmEnd === undefined) {
      continue;
    }

    const lineStartOffset = linePmStart - blockPmStart;

    if (lineHoldsCaret(block, line, pmPosition)) {
      // Position is within this line
      const offsetInLine = positionOffset - lineStartOffset;

      // Calculate X by walking through runs
      const runs = sliceRunsForLine(block, line);
      const fields = lineFieldText(block, line);
      let x = 0;
      let charsProcessed = 0;

      for (let runIndex = 0; runIndex < runs.length; runIndex += 1) {
        const run = runs[runIndex];
        if (run === undefined) continue;
        if (run.kind === "field" || (run.kind === "text" && isValueRun(run))) {
          // What it shows has no characters of its own: a position is at its
          // start, or past as much of it as the line shows.
          const start =
            run.pmStart === undefined
              ? charsProcessed
              : run.pmStart - linePmStart;
          if (offsetInLine <= start) {
            return { x, lineIndex };
          }
          x +=
            run.kind === "field"
              ? measuredLineFieldWidth(run, fields.get(run))
              : measureRunBefore(run, runs[runIndex + 1]).width;
          charsProcessed =
            run.pmEnd === undefined ? start + 1 : run.pmEnd - linePmStart;
        } else if (run.kind === "tab") {
          if (offsetInLine <= charsProcessed + 1) {
            if (offsetInLine <= charsProcessed) {
              return { x, lineIndex };
            }
            return { x: x + (run.width ?? 48), lineIndex };
          }
          x += run.width ?? 48;
          charsProcessed += 1;
        } else if (run.kind === "image") {
          if (offsetInLine <= charsProcessed + 1) {
            if (offsetInLine <= charsProcessed) {
              return { x, lineIndex };
            }
            return { x: x + run.width, lineIndex };
          }
          x += run.width;
          charsProcessed += 1;
        } else if (run.kind === "lineBreak") {
          if (offsetInLine <= charsProcessed) {
            return { x, lineIndex };
          }
          charsProcessed += 1;
        } else if (run.kind === "text") {
          const text = run.text;
          const measurement = measurePositionedRun({
            text,
            style: runToFontStyle(run),
            trailingAutomaticSpacingPx: automaticRunGap(
              run,
              runs[runIndex + 1],
            ),
          });
          if (offsetInLine <= charsProcessed + text.length) {
            const charInRun = offsetInLine - charsProcessed;
            let prefix = 0;
            for (let index = 0; index < charInRun; index += 1)
              prefix += measurement.charWidths[index] ?? 0;
            return { x: x + prefix, lineIndex };
          }
          x += measurement.width;
          charsProcessed += text.length;
        }
      }

      // Position is at end of line
      return { x, lineIndex };
    }
  }

  return null;
}

/**
 * Get the bounding rect for a PM position (for caret rendering).
 */
export function getPositionRect(
  block: ParagraphBlock,
  measure: ParagraphMeasure,
  pmPosition: number,
  fragmentX: number,
  fragmentY: number,
  fragmentWidth: number,
  fromLine: number,
): { x: number; y: number; height: number } | null {
  const result = positionToX(block, measure, pmPosition, fragmentWidth);
  if (!result) {
    return null;
  }

  // Calculate alignment offset
  const { alignment, indentLeft, indentRight } =
    resolvePhysicalParagraphInlineLayout(block);
  const availableWidth = Math.max(0, fragmentWidth - indentLeft - indentRight);

  const line = measure.lines[result.lineIndex];
  if (!line) {
    return null;
  }

  let alignmentOffset = 0;
  if (alignment === "center") {
    alignmentOffset = Math.max(0, (availableWidth - line.width) / 2);
  } else if (alignment === "right") {
    alignmentOffset = Math.max(0, availableWidth - line.width);
  }

  const lineY = measuredLineContentOffset(
    measure.lines,
    fromLine,
    result.lineIndex,
  );

  return {
    x: fragmentX + indentLeft + alignmentOffset + result.x,
    y: fragmentY + lineY,
    height: line.lineHeight,
  };
}
