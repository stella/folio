/** Moving one text position across one foreign operation. */
import {
  compareGapsWithoutParagraph,
  gapBeforeAll,
  namesZeroWidthLeaf,
} from "../gaps";
import { paragraphIdsIn } from "../ids";
import { compareGaps, leafSpans } from "../leaves";
import { contentWidth } from "../offsets";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InsertContentOp,
  SPLIT_HALVES,
  type TextPosition,
} from "../types";
import { sameStory } from "./address";
import type { SequencedOpEffect } from "./envelope";

type ParagraphAddress = Pick<TextPosition, "story" | "blockId">;
export const sameParagraph = (
  left: ParagraphAddress,
  right: ParagraphAddress,
): boolean =>
  sameStory(left.story, right.story) && left.blockId === right.blockId;

/**
 * Content inserted at one point that only adds units: runs, text and atoms,
 * without zero-width leaves, comment references or paragraphs of its own. It
 * moves the offsets after its point by its width, as text does, whether or
 * not it merges with the records at that point.
 */
export const addsOnlyUnits = (op: DocumentOp): op is InsertContentOp =>
  op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
  contentWidth(op.slice.content) > 0 &&
  paragraphIdsIn(op.slice.content).length === 0 &&
  leafSpans(op.slice.content).every(
    ({ node, before, after }) =>
      after.offset > before.offset && node.type !== "commentReference",
  );

/** Content that only adds units, in a closed slice: it merges with nothing. */
export const isInlineInsertion = (op: DocumentOp): op is InsertContentOp =>
  addsOnlyUnits(op) && op.slice.openStart === 0 && op.slice.openEnd === 0;

/** The units content inserted at one point adds. */
export const insertionWidth = (op: InsertContentOp): number =>
  contentWidth(op.slice.content);

/**
 * A point past an inline insertion at its own offset: after the inserted
 * units, before the zero-width leaves the insertion point had after it.
 */
const pastInsertion = (
  point: TextPosition,
  over: InsertContentOp,
): TextPosition => {
  const moved = { ...point, offset: point.offset + insertionWidth(over) };
  if (point.offset !== over.at.offset || point.zeroWidthBefore === undefined)
    return moved;
  return {
    ...moved,
    zeroWidthBefore:
      point.zeroWidthBefore - gapBeforeAll(over.at).zeroWidthBefore,
  };
};

/**
 * Move a point across an inline insertion. At the insertion's own offset the
 * zero-width gaps decide; at the same gap the later-sequenced side goes after
 * the earlier one (`order`). Undefined when the gaps cannot be compared.
 */
export const mapInsertion = (
  point: TextPosition,
  over: InsertContentOp,
  order: "before" | "after",
): TextPosition | undefined => {
  if (!sameParagraph(point, over.at) || point.offset < over.at.offset)
    return point;
  if (point.offset > over.at.offset) return pastInsertion(point, over);
  const gap = compareGapsWithoutParagraph(point, over.at);
  if (gap === undefined) return undefined;
  if (gap < 0 || (gap === 0 && order === "before")) return point;
  return pastInsertion(point, over);
};

/** The facts a point needs to move across one foreign operation. */
export type PointMapping = {
  over: DocumentOp;
  effect: SequencedOpEffect | undefined;
  order: "before" | "after";
  /** Whether a point at a split's own offset may move into the second half. */
  splitTiesToSecond: boolean;
};

/** Move a point across one foreign operation by paragraph identity and offset. */
export const mapPoint = (
  point: TextPosition,
  affinity: "before" | "after",
  { over, effect, order, splitTiesToSecond }: PointMapping,
): TextPosition | undefined => {
  if (over.type === DOCUMENT_OP_TYPES.INSERT_TEXT) {
    if (!sameParagraph(point, over.at)) return point;
    // Text goes in exactly at its gap: a point at that offset after the
    // gap's zero-width leaves follows the text, before the leaves still
    // after it there.
    if (
      point.offset === over.at.offset &&
      point.zeroWidthBefore !== undefined &&
      over.at.zeroWidthBefore !== undefined
    ) {
      const past = point.zeroWidthBefore - over.at.zeroWidthBefore;
      return past > 0 || (past === 0 && order === "after")
        ? {
            ...point,
            offset: point.offset + over.text.length,
            zeroWidthBefore: past,
          }
        : point;
    }
    const shift =
      point.offset > over.at.offset ||
      (point.offset === over.at.offset && order === "after");
    return shift
      ? { ...point, offset: point.offset + over.text.length }
      : point;
  }
  if (over.type === DOCUMENT_OP_TYPES.DELETE_RANGE) {
    if (!sameParagraph(point, over.from)) return point;
    if (over.revision) return point;
    if (
      namesZeroWidthLeaf(point) &&
      point.offset >= over.from.offset &&
      point.offset <= over.to.offset
    )
      return undefined;
    if (point.offset <= over.from.offset) return point;
    const offset = Math.max(
      over.from.offset,
      point.offset - (over.to.offset - over.from.offset),
    );
    // A point the deletion closes up to its start lands after the zero-width
    // leaves the range kept there: a note's own mark inside it stays too.
    if (
      offset === over.from.offset &&
      effect?.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      effect.keptMark !== undefined &&
      compareGaps(gapBeforeAll(point), effect.keptMark) > 0
    )
      return {
        ...point,
        offset,
        zeroWidthBefore: gapBeforeAll(over.from).zeroWidthBefore + 1,
      };
    return offset === over.from.offset &&
      point.zeroWidthBefore !== undefined &&
      over.from.zeroWidthBefore !== undefined
      ? { ...point, offset, zeroWidthBefore: over.from.zeroWidthBefore }
      : { ...point, offset };
  }
  if (over.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) {
    if (!sameParagraph(point, over.at)) return point;
    const half =
      over.newHalf ??
      (effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
        ? effect.newHalf
        : undefined);
    if (!half || namesZeroWidthLeaf(point) || namesZeroWidthLeaf(over.at))
      return undefined;
    const second =
      point.offset > over.at.offset ||
      (point.offset === over.at.offset &&
        affinity === "after" &&
        splitTiesToSecond);
    return {
      ...point,
      blockId:
        second === (half === SPLIT_HALVES.SECOND)
          ? over.newBlockId
          : over.at.blockId,
      offset: second ? point.offset - over.at.offset : point.offset,
    };
  }
  if (over.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS) {
    if (
      !sameStory(point.story, over.story) ||
      (point.blockId !== over.blockId && point.blockId !== over.nextBlockId)
    )
      return point;
    if (over.revision) return point;
    const length =
      effect?.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS
        ? effect.firstLength
        : undefined;
    if (length === undefined) return undefined;
    const survivor =
      over.survivor === SPLIT_HALVES.FIRST ? over.blockId : over.nextBlockId;
    return {
      ...point,
      blockId: survivor,
      offset: point.offset + (point.blockId === over.nextBlockId ? length : 0),
    };
  }
  if (isInlineInsertion(over)) return mapInsertion(point, over, order);
  // Formatting and inline record splits and joins move no offset.
  if (
    over.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS ||
    over.type === DOCUMENT_OP_TYPES.SPLIT_INLINE ||
    over.type === DOCUMENT_OP_TYPES.JOIN_INLINE
  )
    return point;
  return undefined;
};
