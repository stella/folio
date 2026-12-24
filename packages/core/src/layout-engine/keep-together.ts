/**
 * Keep Together Logic - Handle keepNext and keepLines paragraph properties
 *
 * DOCX paragraphs can have keepNext (keep with next paragraph) and keepLines
 * (keep all lines together) properties that affect pagination.
 */

import { paragraphBorderAdvances } from "../utils/paragraphGrouping";
import { measuredLineRangeHeight } from "./lineFlow";
import {
  getParagraphSpacingAfter,
  getParagraphSpacingBefore,
  isAuthoredEmptyParagraph,
  isEmptyParagraph,
  resolveParagraphGap,
} from "./paragraphSpacing";
import { isKeepNextTable } from "./tableKeepNext";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableMeasure,
} from "./types";

/** Lines §17.3.1.44 widow control keeps on each side of a paragraph split. */
const MIN_WIDOW_CONTROL_SPLIT_LINES = 2;

/**
 * A chain of paragraphs that Word keeps with following content. This includes
 * explicit keepNext links and a trailing table separator that would otherwise
 * be stranded at the bottom of a page.
 */
export type KeepNextChain = {
  /** Index of the first paragraph in the chain. */
  startIndex: number;
  /** Index of the last keepNext or pass-through empty member. */
  endIndex: number;
  /** All keepNext and pass-through empty paragraph indices in the chain. */
  memberIndices: number[];
  /** Index of the anchor paragraph (first non-keepNext after chain), or -1 if none. */
  anchorIndex: number;
};

/**
 * Whether an empty paragraph is only a structural separator through which a
 * keep-with-next chain may pass. An explicitly styled or directly formatted
 * blank is authored layout content: it anchors the preceding keepNext rather
 * than implicitly linking that heading to later content.
 */
function isKeepNextPassThroughParagraph(block: ParagraphBlock): boolean {
  if (!isEmptyParagraph(block)) {
    return false;
  }
  if (block.attrs?.suppressEmptyParagraphHeight === true) {
    return true;
  }
  return !isAuthoredEmptyParagraph(block);
}

/**
 * Whether the block opens a page, column or section whatever is before it, so
 * no `w:keepNext` can tie it to that: a break, or a paragraph with
 * `w:pageBreakBefore` (§17.3.1.23).
 */
const opensFlowRegion = (block: FlowBlock): boolean =>
  block.kind === "sectionBreak" ||
  block.kind === "pageBreak" ||
  block.kind === "columnBreak" ||
  hasPageBreakBefore(block);

/** The block at `index` as the end of the chain before it, or -1. */
const anchorIndexAt = (blocks: FlowBlock[], index: number): number => {
  const anchor = blocks[index];
  return anchor === undefined || opensFlowRegion(anchor) ? -1 : index;
};

function startsTrailingTableSeparatorChain(
  blocks: FlowBlock[],
  index: number,
): boolean {
  const block = blocks[index];
  if (
    block?.kind !== "paragraph" ||
    !isKeepNextPassThroughParagraph(block) ||
    blocks[index - 1]?.kind !== "table"
  ) {
    return false;
  }

  for (let nextIndex = index + 1; nextIndex < blocks.length; nextIndex++) {
    const nextBlock = blocks[nextIndex];
    if (nextBlock?.kind !== "paragraph" || opensFlowRegion(nextBlock)) {
      return false;
    }
    if (!isKeepNextPassThroughParagraph(nextBlock)) {
      return true;
    }
  }

  return false;
}

/**
 * Pre-scan blocks to find all keepNext chains.
 *
 * A chain starts with a paragraph whose keepNext=true or with an empty
 * separator immediately following a table. It continues through further
 * keepNext paragraphs and structural empty separators. The first visible
 * non-keepNext paragraph is its anchor.
 *
 * Returns a map from chain start index to chain info.
 */
export function computeKeepNextChains(
  blocks: FlowBlock[],
): Map<number, KeepNextChain> {
  const chains = new Map<number, KeepNextChain>();
  const processed = new Set<number>();

  for (let i = 0; i < blocks.length; i++) {
    // Skip already-processed blocks (mid-chain members)
    if (processed.has(i)) {
      continue;
    }

    // SAFETY: i is bounded by blocks.length
    const block = blocks[i]!;
    // Only paragraphs can have keepNext
    if (block.kind !== "paragraph") {
      continue;
    }

    const para = block;
    // Word carries a trailing table separator to the next visible paragraph
    // instead of leaving the blank at the bottom of the preceding page.
    if (
      !para.attrs?.keepNext &&
      !startsTrailingTableSeparatorChain(blocks, i)
    ) {
      continue;
    }

    // Found a keepNext paragraph - scan forward to find full chain
    const memberIndices: number[] = [i];
    let endIndex = i;

    for (let j = i + 1; j < blocks.length; j++) {
      // SAFETY: j is bounded by blocks.length
      const nextBlock = blocks[j]!;

      if (nextBlock.kind !== "paragraph" || opensFlowRegion(nextBlock)) {
        break;
      }

      const nextPara = nextBlock;
      if (
        nextPara.attrs?.keepNext ||
        isKeepNextPassThroughParagraph(nextPara)
      ) {
        // Word carries keepNext across structural empty paragraphs. Treat
        // them as pass-through members so a blank separator cannot strand a
        // heading at the bottom of the preceding page.
        memberIndices.push(j);
        endIndex = j;
        processed.add(j);
      } else {
        // Found the anchor - stop here
        break;
      }
    }

    // Record the chain
    chains.set(i, {
      startIndex: i,
      endIndex,
      memberIndices,
      anchorIndex: anchorIndexAt(blocks, endIndex + 1),
    });
  }

  return chains;
}

/**
 * Chains joined through tables whose every row carries `w:keepNext`
 * (§17.3.1.15): such a table keeps with the block after it, so the chain
 * before it, the table and what follows form one group. Keyed by first member;
 * a group too tall for a page breaks along the chains it joins.
 */
export function joinKeepNextChains(
  blocks: FlowBlock[],
  chains: Map<number, KeepNextChain>,
): Map<number, KeepNextChain> {
  const joined = new Map<number, KeepNextChain>();
  let next = 0;
  for (
    let start = 0;
    start < blocks.length;
    start = Math.max(next, start + 1)
  ) {
    const memberIndices: number[] = [];
    let joinsTable = false;
    next = start;
    for (;;) {
      const member = blocks[next];
      if (next > start && member !== undefined && opensFlowRegion(member)) {
        break;
      }
      const chain = chains.get(next);
      if (chain) {
        memberIndices.push(...chain.memberIndices);
        next = chain.endIndex + 1;
      } else if (isKeepNextTable(member)) {
        memberIndices.push(next);
        joinsTable = true;
        next += 1;
      } else {
        break;
      }
    }
    if (!joinsTable) {
      continue;
    }
    joined.set(start, {
      startIndex: start,
      endIndex: next - 1,
      memberIndices,
      anchorIndex: anchorIndexAt(blocks, next),
    });
  }
  return joined;
}

/**
 * Lines of a paragraph that must share a page with the paragraph before it for
 * a `w:keepNext` link (§17.3.1.15) to hold.
 *
 * - `w:keepLines` (§17.3.1.14): the paragraph never splits, so all of it.
 * - `w:widowControl` (§17.3.1.44): a split leaves at least two lines on each
 *   side, so a paragraph shorter than four lines cannot split at all and a
 *   longer one needs its first two lines.
 * - Otherwise a single line.
 */
function minimumOpeningLineCount(
  block: ParagraphBlock,
  measure: ParagraphMeasure,
): number {
  const lineCount = measure.lines.length;
  if (block.attrs?.keepLines === true) {
    return lineCount;
  }
  if (block.attrs?.widowControl !== false) {
    return lineCount < MIN_WIDOW_CONTROL_SPLIT_LINES * 2
      ? lineCount
      : MIN_WIDOW_CONTROL_SPLIT_LINES;
  }
  return Math.min(1, lineCount);
}

/** Lines a member gives to the next page: two under `w:widowControl`. */
const tailLineCount = (block: ParagraphBlock): number =>
  block.attrs?.widowControl !== false ? MIN_WIDOW_CONTROL_SPLIT_LINES : 1;

/** A `w:keepNext` group (§17.3.1.15) priced where its first member would go. */
export type KeepNextGroupPlan = {
  /**
   * Flow height from the cursor through the opening of what the group keeps
   * with: see {@link planKeepNextGroup}.
   */
  height: number;
  /**
   * Index of the last member that fits whole in the room, after members that
   * all fit whole, and that may split under its own keeps; -1 when there is
   * none. When the group does not fit, this is the member nearest the overflow
   * that can give its last lines to the next page.
   */
  lastSplittableMember: number;
  /**
   * What of `height` opens the next page when that member gives it its last
   * lines: those lines and the group after them. 0 when there is no member.
   */
  heightFromTail: number;
};

/** What {@link planKeepNextGroup} prices a `w:keepNext` group from. */
export type KeepNextGroupInput = {
  chain: KeepNextChain;
  /** The member the group is priced from: the chain start or a later member. */
  fromIndex: number;
  blocks: FlowBlock[];
  measures: Measure[];
  /** Space placement leaves above the first line of `fromIndex`. */
  lead: number;
  /** Flow height left below the cursor in this column. */
  room: number;
  /** Pricing stops once the group is taller than this; defaults to `room`. */
  limit?: number;
  /** Height a table takes of the group that `above` has already taken. */
  tableHeight?: (options: KeptTableOptions) => number;
};

export type KeptTableOptions = {
  block: TableBlock;
  measure: TableMeasure;
  /** Whether the table is a member, kept whole, or what the group ends at. */
  role: "member" | "end";
  above: number;
};

/**
 * Price a `w:keepNext` group (§17.3.1.15) from one of its members.
 *
 * `w:keepNext` holds the last line of a paragraph on the page where the next
 * paragraph opens. Each member is priced in order:
 *
 * - A member that fits whole in the room keeps its successor's opening beside
 *   it, so pricing continues through the successor.
 * - A member that does not fit whole but may split (see
 *   {@link minimumOpeningLineCount}) splits where the room ends, and its last
 *   lines open the next page with its successor. The group ends at its
 *   shortest opening.
 * - A member that may not split is counted whole.
 *
 * The group ends at the opening of the paragraph after the last member, or of
 * a table: `tableHeight` gives the part of a table that must start beside the
 * paragraph before it.
 *
 * A paragraph measure's `totalHeight` already includes its own spacing before
 * and after. The group accounts for spacing separately (collapsing each gap to
 * the larger side, as the paginator does), so members contribute only their
 * line advances; otherwise every gap would be counted twice.
 */
export function planKeepNextGroup({
  chain,
  fromIndex,
  blocks,
  measures,
  lead,
  room,
  limit = room,
  tableHeight,
}: KeepNextGroupInput): KeepNextGroupPlan {
  const from = chain.memberIndices.indexOf(fromIndex);
  let total = lead;
  let trailingSpacing = 0;
  let fitsSoFar = true;
  let lastSplittableMember = -1;
  let heightAboveTail = 0;
  const plan = (height: number): KeepNextGroupPlan => ({
    height,
    lastSplittableMember,
    heightFromTail: lastSplittableMember < 0 ? 0 : height - heightAboveTail,
  });
  if (from < 0) {
    return plan(total);
  }

  for (const [offset, index] of chain.memberIndices.slice(from).entries()) {
    const block = blocks[index];
    const measure = measures[index];
    if (block?.kind === "table" && measure?.kind === "table" && tableHeight) {
      const above = total + trailingSpacing;
      total = above + tableHeight({ block, measure, role: "member", above });
      trailingSpacing = 0;
      fitsSoFar &&= total <= room;
      if (total > limit) {
        return plan(total);
      }
      continue;
    }
    if (block?.kind !== "paragraph" || measure?.kind !== "paragraph") {
      return plan(total);
    }
    if (offset > 0) {
      total += resolveParagraphGap({
        before: getParagraphSpacingBefore(block),
        adjacent: block.attrs?.spacing?.adjacent,
        after: trailingSpacing,
      });
    }
    const lineCount = measure.lines.length;
    const edges = paragraphBorderAdvances(blocks, index);
    const whole =
      edges.top +
      edges.bottom +
      measuredLineRangeHeight(measure.lines, 0, lineCount);
    const openingLines = minimumOpeningLineCount(block, measure);
    const splittable = openingLines < lineCount;
    if (splittable && total + whole > room) {
      // It splits where the room ends: its last lines go on with the next.
      return plan(
        total +
          edges.top +
          measuredLineRangeHeight(measure.lines, 0, openingLines),
      );
    }
    if (fitsSoFar && total + whole <= room) {
      if (splittable) {
        lastSplittableMember = index;
        heightAboveTail =
          total +
          edges.top +
          measuredLineRangeHeight(
            measure.lines,
            0,
            lineCount - tailLineCount(block),
          );
      }
    } else {
      fitsSoFar = false;
    }
    total += whole;
    trailingSpacing = getParagraphSpacingAfter(block);
    if (total > limit) {
      return plan(total);
    }
  }

  const anchorBlock = blocks[chain.anchorIndex];
  const anchorMeasure = measures[chain.anchorIndex];
  if (
    tableHeight !== undefined &&
    anchorBlock?.kind === "table" &&
    anchorMeasure?.kind === "table" &&
    anchorBlock.floating === undefined
  ) {
    // A table has no paragraph spacing of its own: the gap before it is the
    // previous paragraph's space after.
    const above = total + trailingSpacing;
    return plan(
      above +
        tableHeight({
          block: anchorBlock,
          measure: anchorMeasure,
          role: "end",
          above,
        }),
    );
  }
  if (
    anchorBlock?.kind !== "paragraph" ||
    anchorMeasure?.kind !== "paragraph"
  ) {
    return plan(total);
  }
  total += resolveParagraphGap({
    before: getParagraphSpacingBefore(anchorBlock),
    adjacent: anchorBlock.attrs?.spacing?.adjacent,
    after: trailingSpacing,
  });
  const opening = minimumOpeningLineCount(anchorBlock, anchorMeasure);
  const edges = paragraphBorderAdvances(blocks, chain.anchorIndex);
  return plan(
    total +
      edges.top +
      (opening === anchorMeasure.lines.length ? edges.bottom : 0) +
      measuredLineRangeHeight(anchorMeasure.lines, 0, opening),
  );
}

/**
 * Lines a `w:keepNext` member gives to the next page so that it opens that
 * page with the rest of its group (compatibility mode 15), or 0.
 *
 * When the group priced from this member does not fit, the member nearest the
 * overflow that fits whole and may split breaks early: two lines go over under
 * `w:widowControl` (§17.3.1.44), otherwise one. A member before it stays
 * whole, and a member after it moves with those lines.
 */
export function keepNextTailLineCount(
  block: ParagraphBlock,
  index: number,
  plan: KeepNextGroupPlan,
  room: number,
): number {
  if (plan.height <= room || plan.lastSplittableMember !== index) {
    return 0;
  }
  return tailLineCount(block);
}

/**
 * Check if a paragraph has keepLines property (all lines must stay together).
 */
export function hasKeepLines(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  const para = block;
  return para.attrs?.keepLines === true;
}

/**
 * Check if a paragraph should start on a new page (pageBreakBefore).
 */
export function hasPageBreakBefore(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  const para = block;
  return para.attrs?.pageBreakBefore === true;
}
