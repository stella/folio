import { measuredLineRangeHeight } from "../lineFlow";
import {
  getParagraphSpacingAfter,
  getParagraphSpacingBefore,
  isEmptyParagraph,
  resolveParagraphGap,
} from "../paragraphSpacing";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableCellMeasure,
} from "../types";
import { isFloatingTextBoxBlock } from "../types";
import type { FloatingImageZone } from "./floatingZones";
import {
  measuredFieldValues,
  measureGappedParagraph,
  NO_LINE_GAPS,
} from "./measureParagraph";

/**
 * Space a slice opening inserted into a cell (`TableGapAnchor`), by block
 * index. The cell flow stacks a block gap into the block's leading spacing;
 * a line gap is already in its paragraph measure as the line's leading skip,
 * and a reader that measures the paragraph again lays it out again there.
 */
export type TableCellGaps = {
  readonly blocks: ReadonlyMap<number, number>;
  /** Before a paragraph's line after its first, by line index. */
  readonly lines: ReadonlyMap<number, ReadonlyMap<number, number>>;
};

/** A cell as measured: no placement has inserted space into it yet. */
export const NO_TABLE_CELL_GAPS: TableCellGaps = {
  blocks: new Map(),
  lines: new Map(),
};

/** A cell's measure as a placement lays it out, with the space it inserted. */
export type PlacedTableCellMeasure = TableCellMeasure & {
  readonly gaps: TableCellGaps;
};

export type TableCellBlockPlacement = {
  /**
   * Where the block's slot starts: below any gap a slice opening inserted
   * before it, so what is anchored to the block moves with it.
   */
  top: number;
  contentTop: number;
  contentHeight: number;
  /** From the previous block's end to the content, any gap included. */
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
  /** Space a placement inserted before a block (`TableCellGaps.blocks`). */
  blockGaps: ReadonlyMap<FlowBlock, number>;
  /** Space it inserted before a paragraph's lines (`TableCellGaps.lines`). */
  lineGaps: ReadonlyMap<FlowBlock, ReadonlyMap<number, number>>;
  /** Gap a block placing no content passed on to the next one. */
  pendingGap: number;
};

/** A cell's blocks and the gaps its measure inserts into them, by index. */
export type TableCellFlowGaps = {
  readonly blocks: readonly FlowBlock[] | undefined;
  readonly gaps: TableCellGaps;
};

/** No gaps: a cell as measured, before any placement. */
export const NO_CELL_FLOW_GAPS: TableCellFlowGaps = {
  blocks: undefined,
  gaps: NO_TABLE_CELL_GAPS,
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
  blockGaps: byBlock(blocks, gaps.blocks),
  lineGaps: byBlock(blocks, gaps.lines),
  pendingGap: 0,
});

/** Values by block index, keyed by the blocks themselves. */
const byBlock = <Value>(
  blocks: readonly FlowBlock[] | undefined,
  values: ReadonlyMap<number, Value>,
): ReadonlyMap<FlowBlock, Value> =>
  new Map(
    [...values].flatMap(([index, value]) => {
      const block = blocks?.[index];
      return block === undefined ? [] : [[block, value] as const];
    }),
  );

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
    return { top: top + gap, contentTop, contentHeight, leadingSpacing };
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
      : resolveParagraphGap({
          before,
          adjacent: block.attrs?.spacing?.adjacent,
          after: trailingSpacing,
        })) + gap;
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
  return { top: top + gap, contentTop, contentHeight, leadingSpacing };
};

type ReflowTableCellParagraphOptions = {
  readonly block: ParagraphBlock;
  readonly measure: ParagraphMeasure;
  /** The width its lines wrap to. */
  readonly width: number;
  readonly floatingZones: FloatingImageZone[];
};

/**
 * A cell paragraph measured again where the flow is about to place it: to a
 * reader's width, around the cell's floats at that top, and with the space
 * a slice opening inserted before its lines. Place it with
 * {@link placeTableCellBlock} after.
 */
const reflowTableCellParagraph = (
  state: TableCellFlowState,
  { block, measure, width, floatingZones }: ReflowTableCellParagraphOptions,
): ParagraphMeasure => {
  const preview = placeTableCellBlock({ ...state }, block, measure);
  return measureGappedParagraph(block, width, {
    fieldValues: measuredFieldValues(block, measure),
    floatingZones,
    paragraphYOffset: preview.contentTop,
    lineGaps: state.lineGaps.get(block) ?? NO_LINE_GAPS,
  });
};

/**
 * The width a reader wraps a cell's paragraphs to: as measured, or turned
 * (`w:textDirection` btLr, tbRl) along the cell's height, which always wraps
 * them again. Both wrap around the cell's floats.
 */
export type TableCellWrap =
  | { readonly kind: "measured"; readonly width: number }
  | { readonly kind: "turned"; readonly width: number };

export type TableCellFlowStep =
  | {
      readonly kind: "placed";
      readonly index: number;
      readonly block: FlowBlock;
      /** The block's measure as the reader wraps it. */
      readonly measure: Measure;
      readonly placement: TableCellBlockPlacement;
      /** Where a float anchored at the block sits, before it is placed. */
      readonly floatAnchorTop: number;
      /** The flow's bottom after the block. */
      readonly flowBottom: number;
    }
  | {
      readonly kind: "missing";
      readonly index: number;
      readonly block: FlowBlock | undefined;
    };

type WalkTableCellFlowOptions = {
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly Measure[];
  readonly gaps: TableCellGaps;
  readonly wrap: TableCellWrap;
  readonly floatingZones: FloatingImageZone[];
};

/**
 * A cell's blocks laid out as every reader lays them out: each paragraph
 * wrapped to the reader's width around the cell's floats where the flow
 * places it, then placed. Returns the flow's height.
 */
export const walkTableCellFlow = (
  { blocks, measures, gaps, wrap, floatingZones }: WalkTableCellFlowOptions,
  visit: (step: TableCellFlowStep) => void,
): number => {
  const state = createTableCellFlowState({ blocks, gaps });
  const count = Math.max(blocks.length, measures.length);
  for (let index = 0; index < count; index += 1) {
    const block = blocks[index];
    const measured = measures[index];
    if (block === undefined || measured === undefined) {
      visit({ kind: "missing", index, block });
      continue;
    }
    const measure =
      block.kind === "paragraph" &&
      measured.kind === "paragraph" &&
      (wrap.kind === "turned" || floatingZones.length > 0)
        ? reflowTableCellParagraph(state, {
            block,
            measure: measured,
            width: wrap.width,
            floatingZones,
          })
        : measured;
    const floatAnchorTop = state.floatAnchorTop;
    const placement = placeTableCellBlock(state, block, measure);
    visit({
      kind: "placed",
      index,
      block,
      measure,
      placement,
      floatAnchorTop,
      flowBottom: state.height,
    });
  }
  return finishTableCellFlow(state);
};
