/**
 * Pending text a client's change moves: the change takes the edit back, lets
 * the foreign edits through and puts it where they leave it, in batches of
 * their own (`ClientChangeBatch`, `moved`). Whatever stands in that text or
 * right after it, a caret or a later pending edit, belongs with it and goes
 * where it goes rather than closing up where it was.
 */
import type { Result } from "better-result";

import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type TextPosition,
} from "../types";
import { CLIENT_BATCH_KINDS, type ClientBatchKind } from "./clientBatchKinds";
import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import { isSeamJoin } from "./inlineTransform";
import { sameParagraph } from "./points";
import { restoredText } from "./restoreTransform";
import { stepPosition } from "./stepPosition";

/** A batch that may take back, or put again, the pending edit `moved` names. */
export type MovingBatch = SequencedBatch & {
  readonly kind?: ClientBatchKind;
  readonly moved?: string;
};

/**
 * A batch as a position elsewhere meets it. Taking a deletion back puts its
 * content in again with ends that merge into the records it was cut from:
 * only its place and width count for a position beside it.
 */
export const asPositions = (batch: MovingBatch): MovingBatch =>
  batch.kind === CLIENT_BATCH_KINDS.INVERSE
    ? {
        ...batch,
        ops: batch.ops.map((op) =>
          op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT
            ? { ...op, slice: { ...op.slice, openStart: 0, openEnd: 0 } }
            : op,
        ),
      }
    : batch;

/** The text a batch takes back, which may also restore records around it. */
const removedText = ({
  ops,
}: MovingBatch): { from: TextPosition; to: TextPosition } | undefined => {
  for (const op of ops) {
    if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE) return op;
    if (op.type !== DOCUMENT_OP_TYPES.REPLACE_INLINE) continue;
    const { from, to, restoredTo } = restoredText(op);
    if (from.offset === to.offset || restoredTo.offset !== from.offset)
      continue;
    const { story, blockId } = op;
    return {
      from: { story, blockId, offset: from.offset },
      to: { story, blockId, offset: to.offset },
    };
  }
  return undefined;
};

/** Where a batch taking a deletion back puts the deleted text in again. */
const restoredAt = ({ ops }: MovingBatch): TextPosition | undefined => {
  const [put] = ops;
  return put?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT ? put.at : undefined;
};

/**
 * How far into the text a batch takes back a position stands: 0 at its start,
 * and where a batch taking a deletion back puts the deleted text in again.
 */
export const insideTakenBack = (
  point: TextPosition,
  batch: MovingBatch,
): number | undefined => {
  const restored = restoredAt(batch);
  if (restored !== undefined)
    return sameParagraph(restored, point) && restored.offset === point.offset
      ? 0
      : undefined;
  const removal = removedText(batch);
  return removal !== undefined &&
    sameParagraph(removal.from, point) &&
    sameParagraph(removal.to, point) &&
    point.offset >= removal.from.offset &&
    point.offset <= removal.to.offset
    ? point.offset - removal.from.offset
    : undefined;
};

/** Whether a position in or beside moved text stays with it rather than before it. */
export const staysWithMovedText = (
  inside: number,
  takenBack: MovingBatch,
): boolean => inside > 0 || restoredAt(takenBack) !== undefined;

/**
 * The position `inside` units into the text a batch puts again, or where the
 * batch deletes again, carried through any remaining operations in the batch
 * so it stands in the document the batch leaves.
 */
export const insidePutAgain = (
  { ops, effects }: MovingBatch,
  inside: number,
  affinity: "before" | "after" = "after",
): TextPosition | undefined => {
  const putIndex = ops.findIndex(
    (op) => op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT,
  );
  let anchorIndex: number;
  let point: TextPosition | undefined;
  if (putIndex >= 0) {
    const put = ops[putIndex];
    if (put?.type !== DOCUMENT_OP_TYPES.INSERT_CONTENT) return undefined;
    anchorIndex = putIndex;
    point = { ...put.at, offset: put.at.offset + inside, zeroWidthBefore: 0 };
  } else {
    if (inside !== 0) return undefined;
    const removalIndex = ops.findIndex(
      (op) => op.type === DOCUMENT_OP_TYPES.DELETE_RANGE,
    );
    const removal = removalIndex >= 0 ? ops[removalIndex] : undefined;
    if (removal?.type !== DOCUMENT_OP_TYPES.DELETE_RANGE) return undefined;
    anchorIndex = removalIndex;
    point = removal.from;
  }
  for (let index = anchorIndex + 1; index < ops.length; index += 1) {
    const over = ops[index];
    if (over === undefined || point === undefined) return undefined;
    point = stepPosition(point, over, effects?.at(index), affinity);
  }
  return point;
};

type Move = { takenBack: MovingBatch; putAgain: MovingBatch };

/** An edit of moved text, or right after it, made where the text now stands. */
const withMovedText = (
  batch: DocumentBatch,
  { takenBack, putAgain }: Move,
): DocumentBatch | undefined => {
  const [first, ...seams] = batch.ops;
  if (first === undefined || !seams.every(isSeamJoin)) return undefined;
  const follow = (
    point: TextPosition,
    affinity: "before" | "after" = "after",
  ): TextPosition | undefined => {
    const inside = insideTakenBack(point, takenBack);
    return inside === undefined
      ? undefined
      : insidePutAgain(putAgain, inside, affinity);
  };
  let edit: DocumentOp;
  let by: number;
  if (first.type === DOCUMENT_OP_TYPES.INSERT_CONTENT) {
    const inside = insideTakenBack(first.at, takenBack);
    const at = follow(first.at);
    if (inside === undefined || at === undefined) return undefined;
    // At the text's start it goes along too, unless it continues a record
    // standing before that text.
    if (
      !staysWithMovedText(inside, takenBack) &&
      first.slice.openStart > first.slice.openEnd
    )
      return undefined;
    edit = { ...first, at };
    by = at.offset - first.at.offset;
  } else if (first.type === DOCUMENT_OP_TYPES.DELETE_RANGE) {
    const from = follow(first.from);
    const to = follow(first.to, "before");
    if (from === undefined || to === undefined) return undefined;
    edit = { ...first, from, to };
    by = from.offset - first.from.offset;
  } else return undefined;
  const { blockId } = "at" in edit ? edit.at : edit.from;
  return {
    ...batch,
    ops: [
      edit,
      ...seams.flatMap((op) =>
        op.type === DOCUMENT_OP_TYPES.JOIN_INLINE
          ? [
              {
                ...op,
                at: { ...op.at, blockId, offset: op.at.offset + by },
              },
            ]
          : [],
      ),
    ],
  };
};

type Rebased = {
  batch: DocumentBatch;
  /** Whether it followed moved text, which no transform over `over` says. */
  followed: boolean;
};

/** Whether a batch puts content in at one gap, and only tidies its seams. */
const isInsertion = ({ ops }: DocumentBatch): boolean =>
  ops.at(0)?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
  ops.slice(1).every(isSeamJoin);

/** Rebase a pending batch over `over`, with the text it edits where that moves. */
export const rebaseWithMovedText = (
  batch: DocumentBatch,
  leading: readonly MovingBatch[],
  transform: (
    batch: DocumentBatch,
    over: readonly MovingBatch[],
  ) => Result<DocumentBatch, BatchRejection>,
): Result<Rebased, BatchRejection> => {
  const over = isInsertion(batch) ? leading.map(asPositions) : leading;
  for (const [start, takenBack] of over.entries()) {
    const { moved } = takenBack;
    if (moved === undefined) continue;
    const end = over.findIndex(
      (other, index) => index > start && other.moved === moved,
    );
    const putAgain = over[end];
    if (putAgain === undefined) continue;
    const reached = transform(batch, over.slice(0, start));
    if (reached.isErr()) break;
    const placed = withMovedText(reached.value, { takenBack, putAgain });
    if (placed === undefined) continue;
    return rebaseWithMovedText(placed, over.slice(end + 1), transform).map(
      (rest) => ({ batch: rest.batch, followed: true }),
    );
  }
  return transform(batch, over).map((rebased) => ({
    batch: rebased,
    followed: false,
  }));
};
