/**
 * Places a measured paragraph's lines onto pages: keep rules, widow/orphan
 * control, rendered-break reconciliation, and per-line footnote reservation.
 */

import {
  lineBorderAdvance,
  type paragraphBorderAdvances,
} from "../utils/paragraphGrouping";
import { hasKeepLines } from "./keep-together";
import {
  projectedFootnoteReserveGrowth,
  RENDERED_BREAK_REFLOW_TOLERANCE_LINES,
} from "./layoutFlowShared";
import {
  measuredLineAdvance,
  measuredLineBaseline,
  measuredLineRangeHeight,
} from "./lineFlow";
import { createPaginator, isEmptyCarrier } from "./paginator";
import { getParagraphFragmentPmRange } from "./paragraphFragmentRange";
import {
  getParagraphSpacingAfter,
  getParagraphSpacingBefore,
  resolveParagraphGap,
} from "./paragraphSpacing";
import type {
  MeasuredLine,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
} from "./types";

// Automatic spacing advances the next baseline. At a column boundary
// only the text box has to fit. Keep full advances for lines reserving notes.
function trailingLeading(line: MeasuredLine, noteHeight: number): number {
  return noteHeight === 0 && line.textHeight !== undefined
    ? Math.max(0, line.lineHeight - line.textHeight)
    : 0;
}

function hasWidowControl(block: ParagraphBlock): boolean {
  return block.attrs?.widowControl !== false;
}

/**
 * Footnote refs whose run sits in line `[fromRun..toRun]`, with their
 * pre-measured content heights. Empty when the engine isn't tracking
 * dynamic fn demand. Used by `layoutParagraph` to (a) reserve fn
 * height per line and (b) record the IDs on the host page so the
 * painter renders the fn on the page where the ref-bearing line
 * actually landed — even when the paragraph splits across pages
 * (fragment pmStart/pmEnd is paragraph-wide and cannot disambiguate
 * between split halves).
 */
function getLineFootnoteRefs(
  block: ParagraphBlock,
  fromRun: number,
  toRun: number,
  fnHeights: Map<number, number> | undefined,
): { ids: number[]; height: number } {
  if (!fnHeights) {
    return { ids: [], height: 0 };
  }
  const ids: number[] = [];
  let height = 0;
  for (let r = fromRun; r <= toRun; r++) {
    const run = block.runs[r];
    if (!run || run.kind !== "text") {
      continue;
    }
    const id = (run as { footnoteRefId?: number }).footnoteRefId;
    if (id === undefined) {
      continue;
    }
    const h = fnHeights.get(id);
    if (h !== undefined) {
      ids.push(id);
      height += h;
    }
  }
  return { ids, height };
}

/**
 * Layout a paragraph block onto pages.
 *
 * When `footnoteHeightById` is provided, each line carrying a footnote
 * ref additionally reserves space on its host page for the fn's
 * content. Pagination decisions include only the reservation growth
 * beyond any retry floor, so a line cannot land on a page that lacks
 * room for both body and note content.
 */
type LayoutParagraphOptions = {
  borders: ReturnType<typeof paragraphBorderAdvances>;
  block: ParagraphBlock;
  measure: ParagraphMeasure;
  paginator: ReturnType<typeof createPaginator>;
  contentWidth: number;
  footnoteHeightById: Map<number, number> | undefined;
  /**
   * What of each note must fit below its reference line for the line to keep
   * its page when the whole note does not; the note then fills the rest of the
   * page and continues on the next. Absent, a note moves with its line.
   */
  footnoteHeadHeightById?: Map<number, number> | undefined;
  /**
   * Last lines of a `w:keepNext` paragraph that open the next column with the
   * rest of its group (see `keepNextTailLineCount`), or 0.
   */
  keepNextTailLines?: number;
  suppressTopSpacing?: boolean;
  suppressSpaceBefore: boolean;
};

/**
 * The least note demand a line's references need on its page: every note but
 * the line's last in full, and the last one's head. Every note the line refers
 * to then starts on the line's page.
 */
function lineFootnoteHeadDemand(
  ids: readonly number[],
  fnHeights: Map<number, number> | undefined,
  headHeights: Map<number, number>,
): number {
  let demand = 0;
  for (const [index, id] of ids.entries()) {
    const full = fnHeights?.get(id) ?? 0;
    demand +=
      index === ids.length - 1
        ? Math.min(full, headHeights.get(id) ?? full)
        : full;
  }
  return demand;
}

// The legacy first-line reference is four fifths of a 12pt line.
// The relief reduces demand once and translates every line by that amount.
const LEGACY_FIRST_BASELINE_PX = ((12 * 96) / 72) * 0.8;

function suppressedTopLeading(
  spacing: NonNullable<ParagraphBlock["attrs"]>["spacing"],
): number {
  if (spacing?.line === undefined || spacing.preserveExactBaseline) return 0;
  if (spacing.lineRule === "exact") {
    return Math.max(0, spacing.line * 0.8 - LEGACY_FIRST_BASELINE_PX);
  }
  if (spacing.lineRule === "atLeast") {
    return Math.max(0, spacing.line - LEGACY_FIRST_BASELINE_PX);
  }
  return 0;
}

export function layoutParagraph({
  borders,
  block,
  measure,
  paginator,
  contentWidth,
  footnoteHeightById,
  footnoteHeadHeightById,
  keepNextTailLines = 0,
  suppressSpaceBefore,
  suppressTopSpacing,
}: LayoutParagraphOptions): void {
  // A hidden paragraph still anchors bookmarks and references, but it does
  // not consume the gap between the visible paragraphs on either side.
  const carrier = block.attrs?.collapsedHiddenMark
    ? paginator.getCurrentState()
    : undefined;
  const carriedSpace = carrier?.trailingSpacing ?? 0;
  const carriedColumn = carrier?.columnIndex;
  if (carrier) carrier.trailingSpacing = 0;
  const spaceBefore = suppressSpaceBefore
    ? 0
    : getParagraphSpacingBefore(block);
  const spaceAfter = getParagraphSpacingAfter(block);

  const adjacent = block.attrs?.spacing?.adjacent;
  const leading = adjacent
    ? ({ before: spaceBefore, adjacent } as const)
    : spaceBefore;
  const lines = measure.lines;
  if (lines.length === 0) {
    // Empty paragraph - still takes up space based on spacing
    const state = paginator.getCurrentState();

    // Create minimal fragment
    const fragment: ParagraphFragment = {
      kind: "paragraph",
      ...(borders.group ? { borderGroup: borders.group } : {}),
      ...(block.attrs?.suppressEmptyParagraphHeight === true
        ? { paginationRole: "empty-carrier" as const }
        : {}),
      blockId: block.id,
      x: paginator.getColumnX(state.columnIndex),
      y: state.cursorY + spaceBefore,
      width: contentWidth,
      height: 0,
      fromLine: 0,
      toLine: 0,
      ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
      ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
      ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
    };

    fragment.y =
      paginator.addFragment(
        fragment,
        borders.top + borders.bottom,
        leading,
        spaceAfter,
      ).y + borders.top;
    return;
  }

  // `w:keepLines` (§17.3.1.14) needs the whole paragraph's line and footnote
  // demand. Sum it once so the column retries below stay constant-time.
  let keepLinesDemand:
    { linesHeight: number; footnoteHeight: number } | undefined;
  if (lines.length > 1 && hasKeepLines(block)) {
    let footnoteHeight = 0;
    for (const line of lines) {
      footnoteHeight += getLineFootnoteRefs(
        block,
        line.fromRun,
        line.toRun,
        footnoteHeightById,
      ).height;
    }
    keepLinesDemand = {
      linesHeight:
        borders.top +
        borders.bottom +
        measuredLineRangeHeight(lines, 0, lines.length) -
        trailingLeading(lines.at(-1)!, footnoteHeight), // SAFETY: at least two lines
      footnoteHeight,
    };
  }
  let keepLinesMoveAttempted = false;
  // The first fragment ends before the kept tail, which goes on with the next.
  // The tail was priced where the paragraph starts, so it holds only there.
  const keepNextBreakLine =
    keepNextTailLines > 0 && keepNextTailLines < lines.length
      ? lines.length - keepNextTailLines
      : lines.length;
  const keepNextTailRegion = paginator.getCurrentState();
  const keepNextTailColumn = keepNextTailRegion.columnIndex;

  // Try to fit all lines on current page/column
  let currentLineIndex = 0;

  while (currentLineIndex < lines.length) {
    const state = paginator.getCurrentState();
    const currentLine = lines.at(currentLineIndex);
    const atPageTop =
      state.columnIndex === 0 && state.cursorY === state.topMargin;
    const markerAlreadySatisfied =
      atPageTop && state.page.fragments.length === 0;
    const suppressed =
      suppressTopSpacing &&
      atPageTop &&
      borders.top === 0 &&
      currentLine &&
      // Check prior anchors only for the line that will advance the cursor.
      !block.attrs?.suppressEmptyParagraphHeight &&
      state.page.fragments.every(isEmptyCarrier)
        ? Math.max(
            0,
            Math.min(
              suppressedTopLeading(block.attrs?.spacing),
              measuredLineAdvance(currentLine),
              measuredLineBaseline(currentLine),
            ),
          )
        : 0;
    const availableHeight = paginator.getAvailableHeight() + suppressed;
    if (
      currentLine?.renderedPageBreakBefore === true &&
      !markerAlreadySatisfied &&
      availableHeight <=
        measuredLineAdvance(currentLine) * RENDERED_BREAK_REFLOW_TOLERANCE_LINES
    ) {
      paginator.forcePageBreak();
      continue;
    }

    // Refit on a fresh page when collapsed spacing or the first border
    // pushes the opening line out of the remaining space.
    // Otherwise the `fittingLines === 0` fallback below strands its first line
    // here and `addFragment` carries it to the next page alone, splitting a
    // paragraph that fits whole into an artificial intra-page continuation
    // (eigenpal/docx-editor#782 follow-up).
    //
    // Only when the page already holds content (`cursorY !== topMargin`):
    // advancing then lands on a fresh page that resets `trailingSpacing` to 0,
    // so the re-entry takes the normal path. At a fresh page top, `ensureFits`
    // deliberately does not advance oversized content, so continuing there
    // would loop forever — fall through and let the fallback place the line.
    if (
      currentLineIndex === 0 &&
      (suppressTopSpacing ||
        state.trailingSpacing > 0 ||
        borders.top > 0 ||
        (lines.length === 1 && borders.bottom > 0)) &&
      state.cursorY !== state.topMargin &&
      !paginator.isAtFreshColumnRegion()
    ) {
      const firstLine = lines[0]!; // SAFETY: lines.length > 0 in while guard
      const firstLineRefs = getLineFootnoteRefs(
        block,
        firstLine.fromRun,
        firstLine.toRun,
        footnoteHeightById,
      );
      // A note that may continue on the next page only needs its head here.
      const firstLineDemand =
        footnoteHeadHeightById === undefined
          ? firstLineRefs.height
          : lineFootnoteHeadDemand(
              firstLineRefs.ids,
              footnoteHeightById,
              footnoteHeadHeightById,
            );
      const firstLineHeight =
        lineBorderAdvance(borders, 0, lines.length) +
        measuredLineAdvance(firstLine) -
        trailingLeading(firstLine, firstLineRefs.height) +
        projectedFootnoteReserveGrowth(
          state,
          firstLineDemand,
          paginator.footnoteSeparatorHeight,
        );
      const collapsedLead = resolveParagraphGap({
        before: spaceBefore,
        after: state.trailingSpacing,
        adjacent,
      });
      const columnCapacity = state.contentBottom - state.topMargin;
      if (
        collapsedLead + firstLineHeight > availableHeight &&
        spaceBefore + firstLineHeight <= columnCapacity
      ) {
        paginator.ensureFits({
          requiredHeight: collapsedLead + firstLineHeight,
          freshColumnHeight: firstLineHeight,
        });
        continue;
      }
    }

    // `w:keepLines` (§17.3.1.14): a paragraph that does not fit whole in the
    // rest of this column starts on the next one instead of splitting. One
    // taller than a full column cannot be kept together and splits normally.
    // The move is tried once; a paragraph still too tall for the column it
    // lands in splits there rather than retrying column by column.
    if (
      keepLinesDemand !== undefined &&
      !keepLinesMoveAttempted &&
      currentLineIndex === 0 &&
      state.cursorY !== state.topMargin
    ) {
      const wholeHeight =
        keepLinesDemand.linesHeight +
        projectedFootnoteReserveGrowth(
          state,
          keepLinesDemand.footnoteHeight,
          paginator.footnoteSeparatorHeight,
        );
      const collapsedLead = resolveParagraphGap({
        before: spaceBefore,
        after: state.trailingSpacing,
        adjacent,
      });
      const columnCapacity = state.contentBottom - state.topMargin;
      if (
        collapsedLead + wholeHeight > availableHeight &&
        spaceBefore + wholeHeight <= columnCapacity
      ) {
        keepLinesMoveAttempted = true;
        paginator.ensureFits({
          requiredHeight: collapsedLead + wholeHeight,
          freshColumnHeight: wholeHeight,
        });
        continue;
      }
    }

    // Calculate how many lines fit
    let linesHeight = 0;
    let linesFnHeight = 0;
    const linesFnIds: number[] = [];
    let fittingLines = 0;
    let forcePageBreakAfterFragment = false;
    let keepNextTailBreak = false;
    // Set when the fragment's last line keeps its page with only the head of
    // its note below it: the note fills the rest of the page.
    let noteFillsPage: { fullDemand: number } | undefined;

    // The first fragment of a paragraph eats `spaceBefore` from the
    // available height for *every* line check, not only the first one.
    // Pre-fix the loop checked `linesHeight + lineHeight + spaceBefore`
    // only when `j === currentLineIndex`; subsequent lines compared bare
    // line totals against the full available height. That let the loop
    // claim more lines than would actually fit, then `addFragment` (which
    // correctly reserves collapsed spacing + line height) refused the placement
    // and bumped the *whole* fragment to the next page. Result: page-end
    // paragraphs with multi-line content didn't split — they jumped the
    // page boundary, leaving a chunk of empty space above.
    //
    // `addFragment` collapses `spaceBefore` with the previous block's trailing
    // spacing, so the fit loop must reserve the same amount; otherwise a large
    // preceding `spaceAfter` repeats the same over-count (eigenpal/docx-editor#782).
    let firstFragmentSpaceBefore = 0;
    if (currentLineIndex === 0 && !paginator.isAtFreshColumnRegion()) {
      firstFragmentSpaceBefore = resolveParagraphGap({
        before: spaceBefore,
        after: state.trailingSpacing,
        adjacent,
      });
    }

    for (let j = currentLineIndex; j < lines.length; j++) {
      const line = lines[j]!; // SAFETY: j < lines.length
      const lineAdvance = measuredLineAdvance(line);
      if (
        currentLineIndex === 0 &&
        j === keepNextBreakLine &&
        state.page === keepNextTailRegion.page &&
        state.columnIndex === keepNextTailColumn
      ) {
        keepNextTailBreak = true;
        break;
      }
      if (
        j > currentLineIndex &&
        line.renderedPageBreakBefore === true &&
        availableHeight -
          (linesHeight + firstFragmentSpaceBefore + linesFnHeight) <=
          lineAdvance * RENDERED_BREAK_REFLOW_TOLERANCE_LINES
      ) {
        forcePageBreakAfterFragment = true;
        break;
      }
      const lineRefs = getLineFootnoteRefs(
        block,
        line.fromRun,
        line.toRun,
        footnoteHeightById,
      );
      const totalWithLine =
        linesHeight + lineAdvance + lineBorderAdvance(borders, j, lines.length);
      const footnoteGrowth = projectedFootnoteReserveGrowth(
        state,
        linesFnHeight + lineRefs.height,
        paginator.footnoteSeparatorHeight,
      );
      const withSpacing =
        totalWithLine + firstFragmentSpaceBefore + footnoteGrowth;

      if (
        withSpacing > availableHeight &&
        footnoteGrowth === 0 &&
        lineRefs.ids.length === 0 &&
        withSpacing - trailingLeading(line, linesFnHeight + lineRefs.height) <=
          availableHeight
      ) {
        // Consume the remainder so no subsequent line can use the leading.
        linesHeight = availableHeight - firstFragmentSpaceBefore;
        fittingLines++;
        break;
      }

      // A reference line keeps its page while the first lines of its
      // note fit below it; the rest of the note continues on the next page.
      if (
        withSpacing > availableHeight &&
        footnoteHeadHeightById !== undefined &&
        lineRefs.ids.length > 0 &&
        (state.page.columns?.count ?? 1) <= 1
      ) {
        const headDemand =
          linesFnHeight +
          lineFootnoteHeadDemand(
            lineRefs.ids,
            footnoteHeightById,
            footnoteHeadHeightById,
          );
        const headGrowth = projectedFootnoteReserveGrowth(
          state,
          headDemand,
          paginator.footnoteSeparatorHeight,
        );
        if (
          totalWithLine + firstFragmentSpaceBefore + headGrowth <=
          availableHeight
        ) {
          noteFillsPage = { fullDemand: linesFnHeight + lineRefs.height };
          linesHeight = totalWithLine;
          linesFnHeight = headDemand;
          for (const id of lineRefs.ids) {
            linesFnIds.push(id);
          }
          fittingLines++;
          break;
        }
      }

      if (withSpacing <= availableHeight || fittingLines === 0) {
        linesHeight = totalWithLine;
        linesFnHeight += lineRefs.height;
        for (const id of lineRefs.ids) {
          linesFnIds.push(id);
        }
        fittingLines++;
      } else {
        break;
      }
    }

    let forceBreakAfterFragment = keepNextTailBreak;
    // Widow/orphan control (§17.3.1.44) also forbids leaving a paragraph's
    // first line alone at the foot of a column: when only that line fits,
    // the paragraph starts in the next column instead. A break recorded in
    // the file at that line (`w:lastRenderedPageBreak`) is kept as saved.
    if (
      hasWidowControl(block) &&
      !forcePageBreakAfterFragment &&
      currentLineIndex === 0 &&
      fittingLines === 1 &&
      lines.length > 1 &&
      state.cursorY !== state.topMargin &&
      !paginator.isAtFreshColumnRegion()
    ) {
      paginator.forceColumnBreak();
      continue;
    }
    if (hasWidowControl(block)) {
      const remainingAfter = lines.length - (currentLineIndex + fittingLines);
      if (fittingLines > 1 && remainingAfter === 1) {
        if (
          currentLineIndex === 0 &&
          fittingLines === 2 &&
          state.cursorY !== state.topMargin
        ) {
          paginator.forceColumnBreak();
          continue;
        }
        fittingLines -= 1;
        forceBreakAfterFragment = true;
        // The line that kept only its note's head moves on with the widow.
        noteFillsPage = undefined;
        linesHeight = 0;
        linesFnHeight = 0;
        linesFnIds.length = 0;
        for (
          let j = currentLineIndex;
          j < currentLineIndex + fittingLines;
          j++
        ) {
          const line = lines[j]!; // SAFETY: j is within adjusted fitting range
          linesHeight +=
            measuredLineAdvance(line) +
            lineBorderAdvance(borders, j, lines.length);
          const lineRefs = getLineFootnoteRefs(
            block,
            line.fromRun,
            line.toRun,
            footnoteHeightById,
          );
          linesFnHeight += lineRefs.height;
          for (const id of lineRefs.ids) {
            linesFnIds.push(id);
          }
        }
      }
    }

    // Create fragment for these lines
    const isFirstFragment = currentLineIndex === 0;
    const isLastFragment = currentLineIndex + fittingLines >= lines.length;
    const effectiveSpaceBefore = isFirstFragment ? spaceBefore : 0;
    const effectiveSpaceAfter = isLastFragment ? spaceAfter : 0;

    const pmRange = getParagraphFragmentPmRange(
      block,
      measure,
      currentLineIndex,
      currentLineIndex + fittingLines,
    );

    const fragment: ParagraphFragment = {
      kind: "paragraph",
      ...(borders.group ? { borderGroup: borders.group } : {}),
      ...(block.attrs?.suppressEmptyParagraphHeight === true
        ? { paginationRole: "empty-carrier" as const }
        : {}),
      blockId: block.id,
      x: paginator.getColumnX(state.columnIndex),
      y: 0, // Will be set by addFragment
      width: contentWidth,
      // Borders paint outside the text fragment but consume column space.
      height:
        linesHeight -
        (isFirstFragment ? borders.top : 0) -
        (isLastFragment ? borders.bottom : 0),
      fromLine: currentLineIndex,
      toLine: currentLineIndex + fittingLines,
      ...(pmRange.pmStart !== undefined ? { pmStart: pmRange.pmStart } : {}),
      ...(pmRange.pmEnd !== undefined ? { pmEnd: pmRange.pmEnd } : {}),
      ...(!isFirstFragment ? { continuesFromPrev: true } : {}),
      ...(!isLastFragment ? { continuesOnNext: true } : {}),
      ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
    };

    // Ensure the page can accommodate body lines + footnote demand
    // *together* before placing. Without this, the `fittingLines === 0`
    // fallback in the loop above may force a line carrying a fn ref
    // onto a page that has only a hair of body space left — body fits
    // by itself but `addFootnoteHeight` afterwards drops contentBottom
    // below cursorY, producing an overlap with the fn area.
    //
    // The growth depends on the page: one that holds no note yet also
    // reserves the separator band, and a retry floor may already cover some
    // of it. When the first check moves on, price the lines again on the page
    // they moved to.
    if (linesFnHeight > 0) {
      const fitWithNotes = (): void => {
        const growth = projectedFootnoteReserveGrowth(
          paginator.getCurrentState(),
          linesFnHeight,
          paginator.footnoteSeparatorHeight,
        );
        const lead = paginator.isAtFreshColumnRegion()
          ? 0
          : resolveParagraphGap({
              before: effectiveSpaceBefore,
              after: paginator.getCurrentState().trailingSpacing,
              adjacent,
            });
        paginator.ensureFits({
          requiredHeight: lead + linesHeight + growth,
          freshColumnHeight: linesHeight + growth,
        });
      };
      fitWithNotes();
      fitWithNotes();
    }

    const result = paginator.addFragment(
      fragment,
      linesHeight - suppressed,
      isFirstFragment ? leading : 0,
      effectiveSpaceAfter,
    );
    if (
      carrier &&
      carrier === result.state &&
      carriedColumn === carrier.columnIndex
    ) {
      carrier.trailingSpacing = carriedSpace;
    }
    fragment.y = result.y + (isFirstFragment ? borders.top : 0) - suppressed;

    // Now that the lines have committed to this page, grow the page's
    // footnote reservation for any fn refs they carry, and record the
    // IDs on the host page directly. Page → fn-ID mapping is driven by
    // line-level placement here (not by post-layout pmRange mapping)
    // so a fn ref that lives in a continuation fragment of a split
    // paragraph is correctly attributed to the page where the
    // ref-bearing line landed (Codex PR #258 review).
    if (noteFillsPage !== undefined) {
      // The note takes the page below its reference line: reserve everything
      // down to the line (never more than the whole notes), so the body goes
      // on on the next page.
      const placed = paginator.getCurrentState();
      const separator =
        placed.footnoteDemandHeight === 0
          ? paginator.footnoteSeparatorHeight
          : 0;
      const room =
        placed.rawContentBottom -
        placed.cursorY -
        placed.footnoteDemandHeight -
        separator;
      paginator.addFootnoteHeight(
        Math.max(linesFnHeight, Math.min(noteFillsPage.fullDemand, room)),
        linesFnIds,
      );
    } else if (linesFnHeight > 0) {
      paginator.addFootnoteHeight(linesFnHeight, linesFnIds);
    }

    currentLineIndex += fittingLines;

    // If more lines remain, advance to next column/page
    if (currentLineIndex < lines.length) {
      if (forcePageBreakAfterFragment) {
        paginator.forcePageBreak();
      } else if (forceBreakAfterFragment) {
        paginator.forceColumnBreak();
      } else {
        paginator.ensureFits({
          requiredHeight:
            lineBorderAdvance(borders, currentLineIndex, lines.length) +
            measuredLineAdvance(lines[currentLineIndex]!), // SAFETY: guarded by length check
        });
      }
    }
  }
}
