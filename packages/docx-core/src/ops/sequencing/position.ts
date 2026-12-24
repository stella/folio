import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type OpStory,
  type TextPosition,
} from "../types";
import { restoreDocumentOp } from "../wire";
import { sameStory } from "./address";
import {
  isAnchoredComment,
  positionPastCommentAnchor,
} from "./commentTransform";
import type { SequencedBatch, SequencedOpEffect } from "./envelope";
import { isInlineInsertion, mapPoint } from "./points";
import { operationStory, operationTargets } from "./rebase";

/**
 * A position among zero-width children (a note's own mark, a bookmark) at an
 * offset a split or a direct deletion does not cut at: the children stay
 * with the text around them, so it maps as the plain offset it stands at and
 * keeps its place among them. One a direct deletion covers goes where the
 * deletion starts. Undefined for any other position or operation.
 */
const apartFromEdges = (
  point: TextPosition,
  op: DocumentOp,
):
  | { plain: TextPosition; zeroWidthBefore: number; covered?: TextPosition }
  | undefined => {
  const { zeroWidthBefore } = point;
  if (zeroWidthBefore === undefined || zeroWidthBefore === 0) return undefined;
  const plain = { ...point, zeroWidthBefore: 0 };
  if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK)
    return op.at.blockId !== point.blockId || op.at.offset !== point.offset
      ? { plain, zeroWidthBefore }
      : undefined;
  if (op.type !== DOCUMENT_OP_TYPES.DELETE_RANGE) return undefined;
  if (op.from.blockId !== point.blockId) return { plain, zeroWidthBefore };
  if (point.offset === op.from.offset || point.offset === op.to.offset)
    return undefined;
  return op.revision === undefined &&
    point.offset > op.from.offset &&
    point.offset < op.to.offset
    ? { plain, zeroWidthBefore, covered: op.from }
    : { plain, zeroWidthBefore };
};

/** A contiguous half-open character range `[from, to)` inside one paragraph. */
export type TextRange = {
  story: OpStory;
  blockId: string;
  from: number;
  to: number;
};

/** The result of moving a bound range across an applied operation. */
export type RangeMapResult =
  { status: "ok"; range: TextRange } | { status: "removedContent" };

/**
 * Move one position across one applied operation, using the sequencing layer's
 * point mapping directly. Undefined when the operation removes the paragraph or
 * changes it in a way an offset cannot follow.
 */
export const mapPositionOverOp = (
  point: TextPosition,
  op: DocumentOp,
  effect: SequencedOpEffect | undefined,
  affinity: "before" | "after" = "after",
): TextPosition | undefined => {
  const story = operationStory(op);
  if (story !== undefined && !sameStory(story, point.story)) return point;
  if (isAnchoredComment(op))
    return positionPastCommentAnchor(point, op, affinity);
  // A control's properties, a drawing's image, table/row/cell properties, and
  // a tracked block deletion name the paragraphs they touched, and leave every
  // offset in them where it was.
  if (
    op.type === DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL ||
    op.type === DOCUMENT_OP_TYPES.SET_DRAWING ||
    op.type === DOCUMENT_OP_TYPES.SET_CELL_PROPS ||
    op.type === DOCUMENT_OP_TYPES.SET_ROW_PROPS ||
    op.type === DOCUMENT_OP_TYPES.SET_TABLE_PROPS ||
    (op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS && op.revision !== undefined)
  )
    return point;
  if (effect?.type === "touchedBlocks")
    return effect.blockIds.includes(point.blockId) ? undefined : point;
  const addressed = operationTargets(op);
  if (addressed !== undefined && !addressed.includes(point.blockId))
    return point;
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
      // Content merged into the records at its point leaves no offset
      // to follow in its paragraph.
      if (
        op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
        !isInlineInsertion(op)
      )
        return undefined;
      const apart = apartFromEdges(point, op);
      if (apart?.covered !== undefined) return apart.covered;
      const mapped = mapPoint(apart?.plain ?? point, affinity, {
        over: op,
        effect,
        order: affinity,
        splitTiesToSecond: true,
      });
      if (mapped === undefined) return undefined;
      return apart === undefined
        ? mapped
        : { ...mapped, zeroWidthBefore: apart.zeroWidthBefore };
    }
    case DOCUMENT_OP_TYPES.DELETE_BLOCKS:
      return op.revision !== undefined ? point : undefined;
    // Formatting, inline record splits and joins, paragraph insertion
    // beside the position, table/row/cell properties and package metadata
    // leave every offset where it was.
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
    case DOCUMENT_OP_TYPES.SET_REVISION_INFO:
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
      return point;
    // A header or footer part changes no body offset.
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
      return point.story === OP_STORIES.MAIN ? point : undefined;
    case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
    case DOCUMENT_OP_TYPES.REPLACE_INLINE:
    case DOCUMENT_OP_TYPES.RESOLVE_REVISION:
    case DOCUMENT_OP_TYPES.INSERT_TABLE:
    case DOCUMENT_OP_TYPES.DELETE_TABLE:
    case DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP:
    case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS:
    case DOCUMENT_OP_TYPES.INSERT_ROW:
    case DOCUMENT_OP_TYPES.DELETE_ROW:
    case DOCUMENT_OP_TYPES.SET_TABLE_ROWS:
    case DOCUMENT_OP_TYPES.INSERT_COLUMN:
    case DOCUMENT_OP_TYPES.DELETE_COLUMN:
    case DOCUMENT_OP_TYPES.MERGE_CELLS:
    case DOCUMENT_OP_TYPES.SPLIT_CELL:
    case DOCUMENT_OP_TYPES.SET_TABLE_GRID:
    case DOCUMENT_OP_TYPES.SET_TABLE:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
    // A reply, a deletion or a restoration adds or removes comment
    // references the operation does not name.
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
      return undefined;
    default: {
      const exhaustive: never = op;
      return exhaustive;
    }
  }
};

/**
 * Move a non-empty bound range `[from, to)` across one applied operation using
 * `mapPositionOverOp` on its two edges: `from` with `"after"` and `to` with
 * `"before"`. One operation cannot both insert and delete inside `[from, to)`,
 * so the range survives iff both edges map into the same paragraph and the
 * length is unchanged; otherwise it returns `{ status: "removedContent" }` and
 * never narrows. A comment's reference takes an offset and is no content: a
 * range it lands in still holds, and covers it.
 */
export const mapRangeOverOp = (
  range: TextRange,
  op: DocumentOp,
  effect: SequencedOpEffect | undefined,
): RangeMapResult => {
  const from = mapPositionOverOp(
    { story: range.story, blockId: range.blockId, offset: range.from },
    op,
    effect,
    "after",
  );
  const to = mapPositionOverOp(
    { story: range.story, blockId: range.blockId, offset: range.to },
    op,
    effect,
    "before",
  );
  if (
    from === undefined ||
    to === undefined ||
    from.blockId !== to.blockId ||
    (to.offset - from.offset !== range.to - range.from &&
      !isAnchoredComment(op))
  )
    return { status: "removedContent" };
  return {
    status: "ok",
    range: {
      story: from.story,
      blockId: from.blockId,
      from: from.offset,
      to: to.offset,
    },
  };
};

/**
 * Where a position lands after an ordered journal tail, by paragraph identity
 * and offset, never by an editor's own coordinates. At a foreign insertion's
 * or split's own offset, `before` keeps the position ahead of what was
 * inserted and `after` moves it past. Undefined when the tail removes the
 * position's paragraph or changes it in a way an offset cannot follow.
 */
export const transformPosition = (
  position: TextPosition,
  over: readonly SequencedBatch[],
  affinity: "before" | "after" = "after",
): TextPosition | undefined => {
  let point = position;
  for (const sequenced of over) {
    for (const [index, wire] of sequenced.ops.entries()) {
      const restored = restoreDocumentOp(wire);
      if (restored.isErr()) return undefined;
      const mapped = mapPositionOverOp(
        point,
        restored.value,
        sequenced.effects?.at(index),
        affinity,
      );
      if (mapped === undefined) return undefined;
      point = mapped;
    }
  }
  return point;
};
