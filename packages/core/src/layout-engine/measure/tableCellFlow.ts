import { measuredLineRangeHeight } from "../lineFlow";
import {
  collapseParagraphSpacing,
  getParagraphSpacingAfter,
  getParagraphSpacingBefore,
  isEmptyParagraph,
} from "../paragraphSpacing";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
} from "../types";
import { isFloatingTextBoxBlock } from "../types";

export type TableCellBlockPlacement = {
  top: number;
  contentTop: number;
  contentHeight: number;
  leadingSpacing: number;
};

const TABLE_CELL_FLOW_POSITION = {
  start: "start",
  interior: "interior",
} as const;
type TableCellFlowPosition =
  (typeof TABLE_CELL_FLOW_POSITION)[keyof typeof TABLE_CELL_FLOW_POSITION];

const TABLE_CELL_TRAILING_SPACING_TYPE = {
  none: "none",
  retained: "retained",
  suppressedAtCellEnd: "suppressedAtCellEnd",
} as const;

type TableCellTrailingSpacing =
  | { type: typeof TABLE_CELL_TRAILING_SPACING_TYPE.none }
  | { type: typeof TABLE_CELL_TRAILING_SPACING_TYPE.retained; value: number }
  | {
      type: typeof TABLE_CELL_TRAILING_SPACING_TYPE.suppressedAtCellEnd;
      value: number;
    };

export type TableCellFlowState = {
  height: number;
  /**
   * The top a text box floating after the blocks placed so far is offset
   * from: the last paragraph's content top, or the end of any other block,
   * since a box after a table hangs from a shape-only paragraph the cell
   * leaves out, at the table's end.
   */
  floatAnchorTop: number;
  position: TableCellFlowPosition;
  previousParagraphWasEmpty: boolean;
  trailingSpacing: TableCellTrailingSpacing;
  /** Space a placement inserted before a block (`TableCellMeasure.blockGaps`). */
  blockGaps: ReadonlyMap<FlowBlock, number>;
  /** Gap a block placing no content passed on to the next one. */
  pendingGap: number;
};

/** A cell's blocks and the gaps its measure inserts before them, by index. */
export type TableCellFlowGaps = {
  readonly blocks: readonly FlowBlock[] | undefined;
  readonly gaps: ReadonlyMap<number, number> | undefined;
};

/** No gaps: a cell as measured, before any placement. */
export const NO_CELL_FLOW_GAPS: TableCellFlowGaps = {
  blocks: undefined,
  gaps: undefined,
};

/**
 * A cell's block stacking from its top. Every reader passes the cell
 * measure's gaps, so the space a placement inserts moves the same blocks
 * for all of them, whichever blocks a reader skips.
 */
export const createTableCellFlowState = ({
  blocks,
  gaps,
}: TableCellFlowGaps): TableCellFlowState => ({
  height: 0,
  floatAnchorTop: 0,
  position: TABLE_CELL_FLOW_POSITION.start,
  previousParagraphWasEmpty: false,
  trailingSpacing: { type: TABLE_CELL_TRAILING_SPACING_TYPE.none },
  blockGaps: new Map(
    [...(gaps ?? [])].flatMap(([index, by]) => {
      const block = blocks?.[index];
      return block === undefined ? [] : [[block, by] as const];
    }),
  ),
  pendingGap: 0,
});

const trailingSpacingValue = (spacing: TableCellTrailingSpacing): number => {
  switch (spacing.type) {
    case TABLE_CELL_TRAILING_SPACING_TYPE.none:
      return 0;
    case TABLE_CELL_TRAILING_SPACING_TYPE.retained:
    case TABLE_CELL_TRAILING_SPACING_TYPE.suppressedAtCellEnd:
      return spacing.value;
    default: {
      const unhandled: never = spacing;
      return unhandled;
    }
  }
};

export const finishTableCellFlow = (state: TableCellFlowState): number => {
  if (
    state.trailingSpacing.type ===
    TABLE_CELL_TRAILING_SPACING_TYPE.suppressedAtCellEnd
  ) {
    return state.height;
  }
  return state.height + trailingSpacingValue(state.trailingSpacing);
};

const isSuppressedParagraphMeasure = (measure: ParagraphMeasure): boolean =>
  measure.totalHeight === 0 &&
  measure.lines.every(({ lineHeight }) => lineHeight === 0);

const paragraphSpacing = (
  block: ParagraphBlock,
  measure: ParagraphMeasure,
): { before: number; after: number } => {
  if (isSuppressedParagraphMeasure(measure)) {
    return { before: 0, after: 0 };
  }
  return {
    before: getParagraphSpacingBefore(block),
    after: getParagraphSpacingAfter(block),
  };
};

export const getTableCellBlockContentHeight = (
  block: FlowBlock,
  measure: Measure,
): number => {
  if (block.kind === "textBox" && isFloatingTextBoxBlock(block)) {
    return 0;
  }
  if (block.kind === "paragraph" && measure.kind === "paragraph") {
    return measuredLineRangeHeight(measure.lines, 0, measure.lines.length);
  }
  if ("totalHeight" in measure) {
    return measure.totalHeight;
  }
  if ("height" in measure) {
    return measure.height;
  }
  return 0;
};

/**
 * Place one block in an unpaginated table-cell story.
 *
 * Adjacent paragraph spacing collapses to the larger side. Consecutive
 * authored empty paragraphs remain independent vertical spacers, including
 * at the end of the cell.
 */
export const placeTableCellBlock = (
  state: TableCellFlowState,
  block: FlowBlock,
  measure: Measure,
): TableCellBlockPlacement => {
  const top = state.height;
  const contentHeight = getTableCellBlockContentHeight(block, measure);
  const gap = state.pendingGap + (state.blockGaps.get(block) ?? 0);
  state.pendingGap = 0;
  if (
    block.kind === "paragraph" &&
    measure.kind === "paragraph" &&
    isSuppressedParagraphMeasure(measure)
  ) {
    state.floatAnchorTop = top;
    state.pendingGap = gap;
    return { top, contentTop: top, contentHeight: 0, leadingSpacing: 0 };
  }
  // Floating text boxes paint outside the cell's block flow. Keeping this a
  // no-op matches the painter and preserves the boundary for visible content.
  if (block.kind === "textBox" && isFloatingTextBoxBlock(block)) {
    state.pendingGap = gap;
    return { top, contentTop: top, contentHeight: 0, leadingSpacing: 0 };
  }
  if (block.kind !== "paragraph" || measure.kind !== "paragraph") {
    const leadingSpacing = trailingSpacingValue(state.trailingSpacing) + gap;
    const contentTop = top + leadingSpacing;
    state.height = contentTop + contentHeight;
    state.floatAnchorTop = state.height;
    state.position = TABLE_CELL_FLOW_POSITION.interior;
    state.previousParagraphWasEmpty = false;
    state.trailingSpacing = { type: TABLE_CELL_TRAILING_SPACING_TYPE.none };
    return { top, contentTop, contentHeight, leadingSpacing };
  }

  const spacing = paragraphSpacing(block, measure);
  const empty = isEmptyParagraph(block);
  // The first visible paragraph in the cell drops automatic space before.
  const before =
    state.position === TABLE_CELL_FLOW_POSITION.start &&
    block.attrs?.automaticSpacing?.before === true
      ? 0
      : spacing.before;
  const trailingSpacing = trailingSpacingValue(state.trailingSpacing);
  const leadingSpacing =
    (empty && state.previousParagraphWasEmpty
      ? before + trailingSpacing
      : collapseParagraphSpacing({ before, after: trailingSpacing })) + gap;
  const contentTop = top + leadingSpacing;
  state.height = contentTop + contentHeight;
  state.floatAnchorTop = contentTop;
  state.position = TABLE_CELL_FLOW_POSITION.interior;
  state.previousParagraphWasEmpty = empty;
  // Numbered lists keep their automatic trailing margin at the cell edge.
  const suppressAfterAtCellEnd =
    block.attrs?.automaticSpacing?.after === true &&
    block.attrs.listNumbering === undefined;
  state.trailingSpacing = {
    type: suppressAfterAtCellEnd
      ? TABLE_CELL_TRAILING_SPACING_TYPE.suppressedAtCellEnd
      : TABLE_CELL_TRAILING_SPACING_TYPE.retained,
    value: spacing.after,
  };
  return { top, contentTop, contentHeight, leadingSpacing };
};
