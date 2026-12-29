import { panic, Result } from "better-result";

import { gapBeforeAll } from "../gaps";
import { idKey } from "../ids";
import { compareGaps } from "../leaves";
import { newHalfOfSplit } from "../splitHalf";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  type InsertContentOp,
  type OpStory,
  type RevisionAbsorption,
  SPLIT_HALVES,
  type SplitBlockOp,
  type TextPosition,
} from "../types";
import { captureDocumentOp, restoreDocumentOp } from "../wire";
import { sameStory } from "./address";
import {
  anchorPoints,
  isAnchoredComment,
  passCommentAnchor,
} from "./commentTransform";
import { continuedInsertion } from "./continuedInsertion";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
  type SequencedBatch,
  type SequencedOpEffect,
} from "./envelope";
import {
  isSeamJoin,
  isYieldingSeam,
  seamOverDeletion,
  yieldingSeamOver,
} from "./inlineTransform";
import type { PairRules } from "./pairRules";
import {
  insertionWidth,
  isInlineInsertion,
  mapPoint,
  type PointMapping,
  sameParagraph,
} from "./points";
import { transformByFootprint } from "./scope";
import {
  fragmentedDeletionOverlap,
  splitInsideTrackedDeletion,
  zeroWidthSpanOverlap,
} from "./trackedTransform";
import type { TransformOptions } from "./transform";

export const operationStory = (op: DocumentOp): OpStory | undefined => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
      return op.at.story;
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return op.from.story;
    case DOCUMENT_OP_TYPES.DELETE_BLOCKS:
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
    case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
    case DOCUMENT_OP_TYPES.REPLACE_INLINE:
    case DOCUMENT_OP_TYPES.RESOLVE_REVISION:
    case DOCUMENT_OP_TYPES.SET_REVISION_INFO:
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
    case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
    case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
    case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
    case DOCUMENT_OP_TYPES.SET_TABLE:
    case DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL:
      return op.story;
    case DOCUMENT_OP_TYPES.SET_DRAWING:
      return op.at.story;
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      return isAnchoredComment(op) ? anchorPoints(op)[0]?.story : undefined;
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
    case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
      return undefined;
    default: {
      const exhaustive: never = op;
      void exhaustive;
      return panic("Unknown document operation kind.");
    }
  }
};

export const operationTargets = (
  op: DocumentOp,
): readonly string[] | undefined => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
    case DOCUMENT_OP_TYPES.SET_DRAWING:
      return [op.at.blockId];
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return [op.from.blockId, op.to.blockId];
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      return [op.blockId];
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
      return [op.blockId, op.nextBlockId];
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
      return [
        op.at.blockId,
        ...op.blocks.flatMap((p) => (p.paraId ? [p.paraId] : [])),
      ];
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      return isAnchoredComment(op)
        ? anchorPoints(op).map(({ blockId }) => blockId)
        : undefined;
    default:
      return undefined;
  }
};

const independent = (a: DocumentOp, b: DocumentOp): boolean => {
  const left = operationTargets(a);
  const right = operationTargets(b);
  return (
    left !== undefined &&
    right !== undefined &&
    !left.some((id) => right.includes(id))
  );
};

const refusal = (op: DocumentOp, over: DocumentOp, message: string) =>
  Result.err(
    new BatchRejection({
      reason: BATCH_REJECTION_REASONS.UNSUPPORTED_PAIR,
      message,
      opType: op.type,
      overType: over.type,
    }),
  );

type PairOptions = {
  op: DocumentOp;
  /** The paragraph length `op` found where it applied, a foreign split. */
  opSplitLength?: number | undefined;
  over: DocumentOp;
  effect: SequencedOpEffect | undefined;
  /** The paragraph length `over` found where it applied, a split. */
  splitLength?: number | undefined;
  order: "before" | "after";
  rules: PairRules;
};

/**
 * A direct deletion over a concurrent direct format lying inside it: in the
 * other order the records the format cut (`cutRecords`) were whole, and the
 * deletion kept each that keeps a leaf on both sides of the format one
 * record: a leaf past the deletion's end, or the note's own mark, which the
 * deletion keeps. So the deletion joins their pieces again where they meet,
 * at its point or right after a kept mark that stood before the format, that
 * many levels below the records still running across it. Undefined for
 * every other pair.
 */
const rejoinedOverFormat = ({
  op,
  over,
  effect,
}: Pick<PairOptions, "op" | "over" | "effect">):
  Result<readonly DocumentOp[], BatchRejection> | undefined => {
  if (
    op.type !== DOCUMENT_OP_TYPES.DELETE_RANGE ||
    op.revision !== undefined ||
    op.expected !== undefined ||
    op.join !== undefined ||
    over.type !== DOCUMENT_OP_TYPES.SET_RUN_PROPS ||
    effect?.type !== DOCUMENT_OP_TYPES.SET_RUN_PROPS ||
    effect.cutRecords === undefined ||
    !sameParagraph(op.from, op.to) ||
    !sameParagraph(op.from, over.from) ||
    !sameParagraph(over.from, over.to)
  )
    return undefined;
  const from = gapBeforeAll(op.from);
  const to = gapBeforeAll(op.to);
  if (
    compareGaps(gapBeforeAll(over.from), from) < 0 ||
    compareGaps(to, gapBeforeAll(over.to)) < 0
  )
    return undefined;
  const formatFrom = gapBeforeAll(over.from);
  const formatTo = gapBeforeAll(over.to);
  let depth = 0;
  // The pieces meet after the note's own mark when the mark the deletion
  // keeps stood before the format: it ends the first piece.
  let afterMark = false;
  for (const { from: start, to: end, keptMark } of effect.cutRecords) {
    const kept =
      keptMark !== undefined &&
      compareGaps(from, keptMark) <= 0 &&
      compareGaps(keptMark, to) < 0
        ? keptMark
        : undefined;
    const markFirst =
      kept !== undefined &&
      compareGaps(
        { offset: kept.offset, zeroWidthBefore: kept.zeroWidthBefore + 1 },
        formatFrom,
      ) <= 0;
    const markLast = kept !== undefined && compareGaps(formatTo, kept) <= 0;
    if (
      (compareGaps(start, from) < 0 || markFirst) &&
      (compareGaps(to, end) < 0 || markLast)
    ) {
      depth += 1;
      afterMark ||= markFirst;
    }
  }
  if (depth === 0) return undefined;
  const at = afterMark
    ? { ...op.from, zeroWidthBefore: from.zeroWidthBefore + 1 }
    : op.from;
  return Result.ok([
    op,
    { type: DOCUMENT_OP_TYPES.JOIN_INLINE, at, depth, ifAlike: true },
  ]);
};

const editRevision = (op: DocumentOp) =>
  "revision" in op ? op.revision : undefined;

const allocatedRevisions = (op: DocumentOp) =>
  ("newIds" in op ? op.newIds : undefined)?.revision;

/**
 * A revision decision over a concurrent direct positional edit, including a
 * comment anchor: it decides the same revisions after the edit, unless the
 * edit cut a revision record in two and gave its second half a new id, or is
 * a tracked edit whose records may continue a decided revision: one order
 * decides those and the other does not, so the decision is refused. Over a
 * direct paragraph insertion it passes unless it decides a revision the
 * insertion's sequenced effect names as bordering it.
 * Undefined for every other pair.
 */
const decisionOverEdit = ({
  op,
  over,
  effect,
  rules: { heldRevisionIds },
}: Omit<PairOptions, "order">):
  Result<readonly DocumentOp[], BatchRejection> | undefined => {
  if (op.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION) return undefined;
  switch (over.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      break;
    // A direct join removes the first paragraph's mark, which goes in either
    // order, and merges the records meeting at the seam, which keep their
    // ids. Where it states both halves without property changes and the kept
    // one without a mark change, no decided revision moves between them.
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
      if (
        over.sectionBoundary !== undefined ||
        over.expectedRetired === undefined ||
        over.expectedRetired.propertyChanges !== undefined ||
        over.expectedRetired.markPropertyChange !== undefined ||
        over.expectedSurvivor === undefined ||
        over.expectedSurvivor.propertyChanges !== undefined ||
        over.expectedSurvivor.markPropertyChange !== undefined ||
        over.expectedSurvivor.pPrMark !== undefined
      )
        return undefined;
      break;
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      if (!isInlineInsertion(over)) return undefined;
      break;
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      if (!isAnchoredComment(over)) return undefined;
      break;
    // Paragraphs inserted beside a paragraph change no revision record, but
    // resolving the mark of that paragraph or of the one before it joins or
    // removes a paragraph beside them, which differs with and without them,
    // and so does resolving a table row or cell holding them. The effect
    // names those revisions; an insertion sequenced before it recorded
    // none, so a decision over one is refused rather than guessed.
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
      if (over.at.type !== "before" && over.at.type !== "after")
        return undefined;
      if (over.revision !== undefined) break;
      if (effect?.type !== DOCUMENT_OP_TYPES.INSERT_BLOCKS)
        return refusal(
          op,
          over,
          "A concurrent paragraph insertion records no revisions it borders.",
        );
      if (op.revisionIds.some((id) => effect.borderingRevisionIds.includes(id)))
        return refusal(
          op,
          over,
          "A concurrent paragraph insertion borders a paragraph mark this decision resolves.",
        );
      // A direct insertion's new revision ids only freshen copies of the
      // revisions its paragraphs hold: a copy of a decided one keeps its id
      // in one order and takes a new one in the other.
      if (
        heldRevisionIds(over.blocks).some((id) =>
          op.revisionIds.some((decided) => String(decided) === id),
        )
      )
        return refusal(
          op,
          over,
          "A concurrent paragraph insertion holds a copy of a revision this decision resolves.",
        );
      return Result.ok([op]);
    default:
      return undefined;
  }
  // A tracked edit records revisions of its own, which may continue a
  // decided one: decided in one order and not in the other.
  if (
    editRevision(over) !== undefined ||
    continuedInsertion(over) !== undefined ||
    // A concurrent deletion can close a continued slice while the text
    // inside still carries the revision the reviewer saw before typing.
    (over.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
      heldRevisionIds(over.slice.content).some((id) =>
        op.revisionIds.some((decided) => String(decided) === id),
      ))
  )
    return refusal(
      op,
      over,
      "A concurrent tracked edit may continue a revision this decision resolves.",
    );
  if ((allocatedRevisions(over)?.length ?? 0) > 0)
    return refusal(
      op,
      over,
      "A concurrent edit cut a revision record this decision resolves.",
    );
  return Result.ok([op]);
};

const transformRestoredOp = ({
  op,
  opSplitLength,
  over,
  effect,
  splitLength,
  order,
  rules,
}: PairOptions): Result<readonly DocumentOp[], BatchRejection> => {
  const scoped = transformByFootprint({ op, over, effect, order, rules });
  if (scoped !== undefined) return scoped;
  const story = operationStory(op);
  const overStory = operationStory(over);
  if (story === undefined || overStory === undefined)
    return refusal(
      op,
      over,
      "Package resources, numbering and section metadata require an exclusive edit.",
    );
  if (!sameStory(story, overStory)) return Result.ok([op]);
  if (independent(op, over)) return Result.ok([op]);
  // A decision names its revisions, not positions.
  const decided = decisionOverEdit({ op, over, effect, rules });
  if (decided !== undefined) return decided;
  // A range or point comment moves like text; text moves past its reference.
  if (isAnchoredComment(op))
    return rules.moveCommentAnchor({ op, over, effect, order });
  if (isAnchoredComment(over))
    return passCommentAnchor({ op, over, effect, order });
  if (
    effect?.type === "touchedBlocks" &&
    op.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION
  ) {
    const addressed = operationTargets(op);
    if (addressed && addressed.every((id) => !effect.blockIds.includes(id)))
      return Result.ok([op]);
    return refusal(
      op,
      over,
      "The operation targets a structurally changed block.",
    );
  }
  // A direct deletion over a direct format inside it.
  const rejoined = rejoinedOverFormat({ op, over, effect });
  if (rejoined !== undefined) return rejoined;
  if (splitInsideTrackedDeletion(op, over))
    return refusal(
      op,
      over,
      "A paragraph split inside a tracked deletion requires source-bound revision identities.",
    );
  if (fragmentedDeletionOverlap(op, over))
    return refusal(
      op,
      over,
      "Overlapping a potentially fragmented tracked deletion requires source-bound revision identities.",
    );
  // Inline insertions, and inline record splits and joins.
  const inline = rules.transformInlinePair({
    op,
    opSplitLength,
    over,
    effect,
    splitLength,
    order,
  });
  if (inline !== undefined) return inline;
  if (
    op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION &&
    over.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION
  ) {
    if (
      op.decision !== over.decision &&
      op.revisionIds.some((id) => over.revisionIds.includes(id))
    ) {
      return refusal(op, over, "Conflicting revision decisions.");
    }
    return Result.ok([op]);
  }
  if (
    op.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS &&
    over.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS
  ) {
    if (
      "numPr" in op.patch ||
      "numPr" in over.patch ||
      op.expected ||
      over.expected ||
      op.revision ||
      over.revision
    ) {
      return refusal(
        op,
        over,
        "Numbering, tracked properties and property preconditions require an exclusive edit.",
      );
    }
    if (order === "before") {
      const patch = { ...op.patch };
      for (const key of Object.keys(over.patch))
        Reflect.deleteProperty(patch, key);
      return Result.ok([{ ...op, patch }]);
    }
    return Result.ok([op]);
  }
  if (
    (op.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS &&
      (over.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
        over.type === DOCUMENT_OP_TYPES.DELETE_RANGE ||
        over.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS)) ||
    (over.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS &&
      (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE ||
        op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS))
  )
    return Result.ok([op]);
  // Paragraphs inserted beside a paragraph name it by id: text typed in it
  // moves neither the anchor nor any offset the insertion leaves.
  if (
    op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS &&
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT
  )
    return Result.ok([op]);
  if (
    op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
    (over.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
      over.type === DOCUMENT_OP_TYPES.DELETE_RANGE ||
      over.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS)
  )
    return Result.ok([op]);
  if (
    op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS &&
    over.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS
  ) {
    if (op.at.type !== over.at.type || op.at.blockId !== over.at.blockId)
      return refusal(op, over, "Overlapping block insertion identities.");
    // A tracked insertion can move the anchor's former mark and allocate
    // its formatting snapshot. The payloads carry neither that snapshot
    // nor the anchor's formatting, so a concurrent direct insertion cannot
    // safely transfer the inserted mark in either sequence order.
    if (
      op.at.type === "after" &&
      (op.revision === undefined) !== (over.revision === undefined)
    )
      return refusal(
        op,
        over,
        "Concurrent direct and tracked insertions after one paragraph need its former mark's formatting snapshot.",
      );
    if ((order === "before") === (op.at.type === "after"))
      return Result.ok([op]);
    const anchor =
      op.at.type === "after" ? over.blocks.at(-1) : over.blocks.at(0);
    if (!anchor?.paraId)
      return refusal(op, over, "Inserted paragraph has no identity.");
    return Result.ok([
      { ...op, at: { type: op.at.type, blockId: anchor.paraId } },
    ]);
  }
  if (
    op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    over.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS
  ) {
    if (op.expected || over.expected || op.revision || over.revision)
      return refusal(
        op,
        over,
        "Tracked or conditional run properties need an unchanged range.",
      );
    if (
      Object.keys(op.patch).some((key) => key in over.patch) &&
      Math.max(op.from.offset, over.from.offset) <
        Math.min(op.to.offset, over.to.offset) &&
      (op.from.offset !== over.from.offset || op.to.offset !== over.to.offset)
    )
      return refusal(
        op,
        over,
        "Partially overlapping competing keys require captured run boundaries.",
      );
    if (
      order === "before" &&
      Object.keys(op.patch).some((key) => key in over.patch)
    ) {
      if (
        Math.max(op.from.offset, over.from.offset) >=
        Math.min(op.to.offset, over.to.offset)
      )
        return Result.ok([op]);
      const patch = { ...op.patch };
      for (const key of Object.keys(over.patch))
        Reflect.deleteProperty(patch, key);
      return Result.ok(Object.keys(patch).length > 0 ? [{ ...op, patch }] : []);
    }
    return Result.ok([op]);
  }
  if (
    op.type !== DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.type !== DOCUMENT_OP_TYPES.DELETE_RANGE &&
    op.type !== DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    op.type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK
  ) {
    return refusal(op, over, "This operation pair has no position transform.");
  }
  if (
    (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      (op.expected || op.join !== undefined)) ||
    (op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
      (op.expected || op.joinStart !== undefined || op.joinEnd !== undefined))
  ) {
    let outside = false;
    if (over.type === DOCUMENT_OP_TYPES.INSERT_TEXT) {
      outside =
        over.at.offset < op.from.offset || over.at.offset > op.to.offset;
    }
    if (over.type === DOCUMENT_OP_TYPES.DELETE_RANGE) {
      outside =
        over.to.offset < op.from.offset || over.from.offset > op.to.offset;
    }
    // A split away from the range, or a join of the range's paragraph with
    // its neighbour, leaves the range's content as it was: only its
    // paragraph or offsets move.
    const inOneParagraph =
      sameParagraph(op.from, op.to) &&
      !(op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && op.join !== undefined) &&
      !(
        op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
        (op.joinStart !== undefined || op.joinEnd !== undefined)
      );
    if (over.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK && inOneParagraph)
      outside =
        over.at.offset < op.from.offset || over.at.offset > op.to.offset;
    if (over.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS) outside = inOneParagraph;
    if (!outside)
      return refusal(
        op,
        over,
        "Structural inverse preconditions require an unchanged range.",
      );
  }
  if (
    op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    over.runProps !== INHERIT_RUN_PROPS &&
    over.at.offset >= op.from.offset &&
    over.at.offset <= op.to.offset
  )
    return refusal(
      op,
      over,
      "Explicit inserted formatting needs a range partition.",
    );
  if (
    op.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    over.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    op.runProps !== INHERIT_RUN_PROPS &&
    op.at.offset >= over.from.offset &&
    op.at.offset <= over.to.offset
  )
    return refusal(
      op,
      over,
      "Explicit inserted formatting needs a range partition.",
    );
  if (
    over.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
    over.revision &&
    op.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.at.offset > over.from.offset &&
    op.at.offset < over.to.offset
  )
    return refusal(
      op,
      over,
      "Insertion inside tracked-deleted content requires wrapper affinity.",
    );
  if (
    op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
    op.revision &&
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    over.at.offset > op.from.offset &&
    over.at.offset < op.to.offset
  )
    return refusal(
      op,
      over,
      "Tracking a concurrent insertion requires a revision partition.",
    );
  if (zeroWidthSpanOverlap(op, over))
    return refusal(
      op,
      over,
      "Tracked deletion and zero-width boundaries require an unchanged range.",
    );
  const mapping: PointMapping = {
    over,
    effect,
    order,
    splitTiesToSecond:
      op.type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK || order === "after",
  };
  const map = (
    point: TextPosition,
    affinity: "before" | "after" = "after",
  ): TextPosition | undefined => mapPoint(point, affinity, mapping);
  if (
    op.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
    op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
  ) {
    if (
      op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
      over.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS
    )
      return refusal(
        op,
        over,
        "Splitting a joined boundary requires an exclusive edit.",
      );
    if (
      op.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
      over.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
      !over.revision &&
      (over.depth ?? 0) === 0 &&
      op.at.blockId === over.nextBlockId &&
      op.at.offset === 0
    )
      return refusal(
        op,
        over,
        "Insertion at a retained run boundary needs explicit affinity.",
      );
    const at = map(op.at);
    return at
      ? Result.ok([{ ...op, at }])
      : refusal(
          op,
          over,
          "Position cannot be mapped without structural context.",
        );
  }
  // Keep a concurrent insertion out of a direct deletion, even inside its range.
  if (
    op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
    !op.revision &&
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.from.offset < over.at.offset &&
    over.at.offset < op.to.offset
  ) {
    if (op.newIds || over.revision)
      return refusal(
        op,
        over,
        "Splitting this deletion requires new revision identities.",
      );
    return Result.ok([
      {
        ...op,
        from: { ...op.from, offset: over.at.offset + over.text.length },
        to: { ...op.to, offset: op.to.offset + over.text.length },
      },
      { ...op, to: { ...op.to, offset: over.at.offset } },
    ]);
  }
  const from = map(op.from);
  let to = map(op.to, "before");
  if (
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    op.to.offset === over.at.offset &&
    to
  )
    to = { ...to, offset: op.to.offset + over.text.length };
  // Text inherited at a paragraph's start takes the run after it, which a
  // range formatted from the start covers: the range keeps the text.
  const inheritsFormattedStart =
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS &&
    over.runProps === INHERIT_RUN_PROPS &&
    sameParagraph(op.from, over.at) &&
    over.at.offset === 0 &&
    op.from.offset === 0 &&
    op.to.offset > 0;
  const adjustedFrom =
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    ((op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && !op.revision) ||
      op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS) &&
    op.from.offset === over.at.offset &&
    from
      ? {
          ...from,
          offset: inheritsFormattedStart
            ? 0
            : op.from.offset + over.text.length,
        }
      : from;
  if (
    over.type === DOCUMENT_OP_TYPES.INSERT_TEXT &&
    op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
    !op.revision &&
    op.to.offset === over.at.offset &&
    to
  )
    to = { ...to, offset: op.to.offset };
  if (!adjustedFrom || !to)
    return refusal(
      op,
      over,
      "Range cannot be mapped without structural context.",
    );
  if (!sameParagraph(adjustedFrom, to)) {
    if (!sameStory(adjustedFrom.story, to.story))
      return refusal(op, over, "A range cannot cross stories.");
    if (
      over.type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK ||
      op.newIds ||
      op.from.offset >= over.at.offset ||
      op.to.offset <= over.at.offset
    )
      return refusal(
        op,
        over,
        "Range crosses an unsupported paragraph boundary.",
      );
    const first = {
      ...op,
      from: adjustedFrom,
      to: { ...adjustedFrom, offset: over.at.offset },
    };
    const second = { ...op, from: { ...to, offset: 0 }, to };
    return Result.ok(
      op.type === DOCUMENT_OP_TYPES.DELETE_RANGE
        ? [second, first]
        : [first, second],
    );
  }
  if (
    adjustedFrom.offset === to.offset &&
    op.type === DOCUMENT_OP_TYPES.DELETE_RANGE
  )
    return Result.ok([]);
  return Result.ok([{ ...op, from: adjustedFrom, to }]);
};

const restoreForTransform = (
  op: DocumentOp,
): Result<DocumentOp, BatchRejection> => {
  const restored = restoreDocumentOp(op);
  if (restored.isErr()) {
    return Result.err(
      new BatchRejection({
        reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
        message: restored.error.message,
        opType: op.type,
      }),
    );
  }
  return Result.ok(restored.value);
};

const transformOp = (
  options: PairOptions,
): Result<readonly DocumentOp[], BatchRejection> => {
  const op = restoreForTransform(options.op);
  if (op.isErr()) return op;
  const over = restoreForTransform(options.over);
  if (over.isErr()) return over;
  const transformed = transformRestoredOp({
    ...options,
    op: op.value,
    over: over.value,
  });
  if (transformed.isErr()) return transformed;
  return Result.ok(transformed.value.map(captureDocumentOp));
};

/**
 * Whether a sequenced decision moves past a local edit it was just rebased
 * past unchanged: its effect names every paragraph holding a revision it
 * decided, and the edit addresses none of them, so the edit neither cuts nor
 * continues a decided revision, tracked or not.
 */
const decidedElsewhere = (
  decision: DocumentOp,
  edit: DocumentOp,
  effect: SequencedOpEffect | undefined,
): boolean => {
  if (
    decision.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    effect?.type !== "touchedBlocks"
  )
    return false;
  const story = operationStory(edit);
  const addressed = operationTargets(edit);
  return (
    story !== undefined &&
    sameStory(story, decision.story) &&
    addressed !== undefined &&
    !paragraphsOverlap(addressed, effect.blockIds)
  );
};

const paragraphsOverlap = (
  left: readonly string[],
  right: readonly string[],
): boolean =>
  left.some((id) => right.some((other) => idKey(id) === idKey(other)));

type InlineDecisionPair = {
  decision: DocumentOp;
  edit: DocumentOp;
  effect: SequencedOpEffect | undefined;
  rules: PairRules;
};

/** Whether the decision and an inline edit or a paragraph split or join can cross each other unchanged. */
const passesInlineDecision = ({
  decision,
  edit,
  effect,
  rules: { heldRevisionIds },
}: InlineDecisionPair): boolean => {
  const revision = editRevision(edit);
  if (
    decision.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    effect?.type !== "touchedBlocks" ||
    effect.blockIds.length === 0 ||
    (revision !== undefined && decision.revisionIds.includes(revision.id)) ||
    allocatedRevisions(edit)?.some((id) => decision.revisionIds.includes(id))
  )
    return false;
  switch (edit.type) {
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      if (
        !isInlineInsertion(edit) ||
        heldRevisionIds(edit.slice.content).some((id) =>
          decision.revisionIds.some((decided) => String(decided) === id),
        )
      )
        return false;
      break;
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      break;
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
      if (
        heldRevisionIds(edit.blocks).some((id) =>
          decision.revisionIds.some((decided) => String(decided) === id),
        )
      )
        return false;
      break;
    // A paragraph split or join changes only the paragraphs it names and the
    // one it makes; resolving a mark changes the paragraph after it too,
    // which the decision's effect then names.
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
      if (
        heldRevisionIds(edit).some((id) =>
          decision.revisionIds.some((decided) => String(decided) === id),
        )
      )
        return false;
      break;
    default:
      return false;
  }
  return decidedElsewhere(decision, edit, effect);
};

/**
 * Whether a decision names some, not all, of the revisions a concurrent one
 * joined into a single record: applied after it, the decision would take the
 * others in with the one that stands for them all, or find its own gone.
 */
const decidesPartOfJoined = (
  decision: DocumentOp,
  over: DocumentOp,
  absorbed: readonly RevisionAbsorption[] = [],
): boolean => {
  if (
    decision.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    over.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    !sameStory(decision.story, over.story)
  )
    return false;
  const names = (id: number) => decision.revisionIds.includes(id);
  // One pair of a record differing means its revisions are not all named.
  return absorbed.some(
    ({ absorbed: id, survivor }) => names(id) !== names(survivor),
  );
};

type DecisionScopeAfterEdit = {
  decision: DocumentOp;
  edit: DocumentOp;
  decisionScope: SequencedOpEffect | undefined;
  editEffect: SequencedOpEffect | undefined;
  rules: PairRules;
};

/** Structural edits still run their ordinary transform, even with disjoint scope. */
const retainedDecisionScope = ({
  decision,
  edit,
  decisionScope,
  editEffect,
  rules: { heldRevisionIds },
}: DecisionScopeAfterEdit): SequencedOpEffect | undefined => {
  if (
    decision.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    decisionScope?.type !== "touchedBlocks"
  )
    return undefined;
  if (
    edit.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS &&
    editEffect?.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS &&
    decidedElsewhere(decision, edit, decisionScope)
  )
    return decisionScope;
  const story = operationStory(edit);
  if (
    editEffect?.type !== "touchedBlocks" ||
    story === undefined ||
    !sameStory(story, decision.story) ||
    paragraphsOverlap(editEffect.blockIds, decisionScope.blockIds) ||
    heldRevisionIds(edit).some((id) =>
      decision.revisionIds.some((decided) => String(decided) === id),
    )
  )
    return undefined;
  return decisionScope;
};

type JoinEffect = Extract<SequencedOpEffect, { type: "joinBlocks" }>;

/**
 * A direct join's effect after a local operation `op` that applies before it:
 * the length of the first paragraph (`blockId`) and the zero-width leaves at
 * its end. `leavesKnown` is false when the operation does not say how many
 * remain there.
 */
const joinEffectAfter = (
  { firstLength, firstZeroWidth = 0 }: JoinEffect,
  op: DocumentOp,
  blockId: string,
): { effect: JoinEffect; leavesKnown: boolean } => {
  const after = (length: number, leaves: number | undefined) => ({
    effect: {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      firstLength: length,
      ...(leaves === undefined || leaves === 0
        ? {}
        : { firstZeroWidth: leaves }),
    },
    leavesKnown: leaves !== undefined,
  });
  if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT || isInlineInsertion(op)) {
    if (op.at.blockId !== blockId) return after(firstLength, firstZeroWidth);
    const width =
      op.type === DOCUMENT_OP_TYPES.INSERT_TEXT
        ? op.text.length
        : insertionWidth(op);
    if (op.at.offset !== firstLength || firstZeroWidth === 0)
      return after(firstLength + width, firstZeroWidth);
    // Only the leaves after the insertion's gap still end the paragraph.
    const { zeroWidthBefore } = op.at;
    if (zeroWidthBefore === undefined)
      return after(firstLength + width, undefined);
    return after(firstLength + width, firstZeroWidth - zeroWidthBefore);
  }
  // A comment reference occupies one unit of the first paragraph, beside
  // range markers that occupy none.
  if (isAnchoredComment(op)) {
    const points = anchorPoints(op);
    if (points.at(-1)?.blockId === blockId)
      return after(firstLength + 1, undefined);
    return after(
      firstLength,
      points.some((point) => point.blockId === blockId)
        ? undefined
        : firstZeroWidth,
    );
  }
  if (
    op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
    !op.revision &&
    op.from.blockId === blockId &&
    op.to.blockId === blockId
  )
    return after(
      firstLength - (op.to.offset - op.from.offset),
      op.to.offset < firstLength ? firstZeroWidth : undefined,
    );
  return after(firstLength, firstZeroWidth);
};

/**
 * The length of the paragraph a foreign insertion or split addresses once
 * `op` has applied before it; `moved` is the foreign operation past `op`.
 */
const lengthAfter = (
  length: number,
  foreign: InsertContentOp | SplitBlockOp,
  op: DocumentOp,
  moved: DocumentOp | undefined,
): number => {
  const { blockId, offset } = foreign.at;
  if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT)
    return op.at.blockId === blockId ? length + op.text.length : length;
  if (isInlineInsertion(op))
    return op.at.blockId === blockId ? length + insertionWidth(op) : length;
  if (isAnchoredComment(op))
    return anchorPoints(op).at(-1)?.blockId === blockId ? length + 1 : length;
  if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE)
    return !op.revision &&
      op.from.blockId === blockId &&
      op.to.blockId === blockId
      ? length - (op.to.offset - op.from.offset)
      : length;
  if (op.type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK || op.at.blockId !== blockId)
    return length;
  const second = length - op.at.offset;
  if (op.at.offset !== offset)
    return op.at.offset > offset ? op.at.offset : second;
  if (moved?.type !== foreign.type) return second;
  // At the split's own offset the half it went into is told by its id: the
  // paragraph's own, or the new one, which either half may take.
  const keepsId = moved.at.blockId === blockId;
  const newHalf = newHalfOfSplit({
    newHalf: op.newHalf,
    offset: op.at.offset,
    length,
  });
  return keepsId === (newHalf === SPLIT_HALVES.SECOND) ? op.at.offset : second;
};

type RebaseOptions = TransformOptions & { rules: PairRules };

/**
 * `transformBatch` under the given pair rules. Production rebases under
 * `PAIR_RULES`; a mutation test passes a copy with one rule broken.
 */
export const rebaseBatch = (
  batch: DocumentBatch,
  over: readonly SequencedBatch[],
  options: RebaseOptions,
): Result<DocumentBatch, BatchRejection> => {
  const { rules } = options;
  for (const candidate of [batch, ...over]) {
    const invalid = candidate.ops.find(
      (op) =>
        (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE ||
          op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS) &&
        !sameParagraph(op.from, op.to),
    );
    if (invalid === undefined) continue;
    return Result.err(
      new BatchRejection({
        reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
        message: "A range must start and end in the same paragraph.",
        opType: invalid.type,
      }),
    );
  }
  let ops = batch.ops.map((op, index) => ({
    op,
    decisionScope:
      op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION
        ? options.localEffects?.at(index)
        : undefined,
  }));
  const order = options.order ?? "after";
  for (const [batchIndex, sequenced] of over.entries()) {
    const absorbed = options.absorbedRevisions?.at(batchIndex);
    for (const [index, other] of sequenced.ops.entries()) {
      const next: typeof ops = [];
      let remote: readonly DocumentOp[] = [other];
      let remoteEffect = sequenced.effects?.at(index);
      let splitLength = options.splitLengths?.at(batchIndex)?.at(index);
      // The seam joins ending the batch only merge runs its edits put side by
      // side: they go where the foreign operation cannot be carried to them,
      // or leaves them no place, and the edits stand.
      const lastEdit = ops.findLastIndex((entry) => !isSeamJoin(entry.op));
      let seamsLost = false;
      // Whether a direct join's effect still counts the zero-width leaves at
      // its boundary: without them no insertion takes a seam over it.
      let leavesKnown = true;
      // The insertion the yielding seams after it stand beside, and where the
      // foreign operation leaves it.
      let beside: { insertion: InsertContentOp; moved: DocumentOp } | undefined;
      for (const [opIndex, entry] of ops.entries()) {
        const { op, decisionScope } = entry;
        if (isYieldingSeam(op)) {
          const kept =
            beside === undefined
              ? undefined
              : seamOverDeletion(op, { ...beside, over: other });
          if (kept !== undefined || seamsLost) {
            for (const seam of kept ?? [])
              next.push({ op: seam, decisionScope: undefined });
            continue;
          }
        } else if (seamsLost) continue;
        const endingSeam = lastEdit >= 0 && opIndex > lastEdit;
        if (decidesPartOfJoined(op, other, absorbed?.at(index)))
          return refusal(
            op,
            other,
            "A concurrent decision joined a revision this decision resolves with another.",
          );
        let local = [entry];
        for (const remoteOp of remote) {
          const mapped: typeof ops = [];
          for (const candidate of local) {
            // A yielding seam moves no offset and refuses nothing.
            if (isYieldingSeam(remoteOp)) {
              mapped.push(candidate);
              continue;
            }
            const seam = candidate.op;
            if (isYieldingSeam(seam)) {
              const moved = yieldingSeamOver(
                seam,
                remoteOp,
                transformOp({
                  op: seam,
                  over: remoteOp,
                  effect: remoteEffect,
                  order,
                  rules,
                }),
              );
              for (const movedSeam of moved)
                mapped.push({ op: movedSeam, decisionScope: undefined });
              continue;
            }
            if (
              passesInlineDecision({
                decision: candidate.op,
                edit: remoteOp,
                effect: candidate.decisionScope,
                rules,
              })
            ) {
              mapped.push(candidate);
              continue;
            }
            const transformed = transformOp({
              op: candidate.op,
              over: remoteOp,
              effect: remoteEffect,
              splitLength,
              order,
              rules,
            });
            if (transformed.isErr()) {
              if (endingSeam) continue;
              return transformed;
            }
            const retained = retainedDecisionScope({
              decision: candidate.op,
              edit: remoteOp,
              decisionScope: candidate.decisionScope,
              editEffect: remoteEffect,
              rules,
            });
            for (const transformedOp of transformed.value) {
              if (!leavesKnown && isYieldingSeam(transformedOp)) continue;
              mapped.push({ op: transformedOp, decisionScope: retained });
            }
          }
          local = mapped;
        }
        next.push(...local);
        // Only the batch's first operation is in the coordinates the foreign
        // operation was sequenced in.
        const moved = local.at(0)?.op;
        if (!isYieldingSeam(op))
          beside =
            opIndex === 0 && isInlineInsertion(op) && moved !== undefined
              ? { insertion: op, moved }
              : undefined;
        // The foreign operation passes a yielding seam as it is.
        if (opIndex === ops.length - 1 || isYieldingSeam(op)) continue;
        // A seam join moves no offset, so every piece passes it as it is.
        if (remote.length > 1 && isSeamJoin(op)) continue;
        if (remote.length > 1) {
          if (opIndex !== lastEdit)
            return refusal(
              op,
              other,
              "An expanded foreign deletion requires a sequence partition.",
            );
          seamsLost = true;
          continue;
        }
        // The next local operation is addressed after this original local
        // operation. Move the foreign operation into that coordinate space.
        const reciprocal: DocumentOp[] = [];
        for (const remoteOp of remote) {
          const reciprocalOrder = order === "after" ? "before" : "after";
          if (isYieldingSeam(remoteOp)) {
            reciprocal.push(
              ...yieldingSeamOver(
                remoteOp,
                op,
                transformOp({
                  op: remoteOp,
                  over: op,
                  effect: undefined,
                  order: reciprocalOrder,
                  rules,
                }),
              ),
            );
            continue;
          }
          const mapped =
            decidedElsewhere(remoteOp, op, remoteEffect) ||
            passesInlineDecision({
              decision: op,
              edit: remoteOp,
              effect: decisionScope,
              rules,
            })
              ? Result.ok([remoteOp])
              : transformOp({
                  op: remoteOp,
                  opSplitLength: splitLength,
                  over: op,
                  // Both stand in the paragraph the insertion was measured in.
                  splitLength:
                    remoteEffect?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT
                      ? remoteEffect.paragraphLength
                      : undefined,
                  effect: undefined,
                  order: reciprocalOrder,
                  rules,
                });
          if (mapped.isErr()) {
            if (opIndex < lastEdit || lastEdit < 0) return mapped;
            seamsLost = true;
            break;
          }
          reciprocal.push(...mapped.value);
          const story = operationStory(op);
          if (
            remoteOp.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
            !remoteOp.revision &&
            remoteEffect?.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
            story !== undefined &&
            sameStory(story, remoteOp.story)
          ) {
            const after = joinEffectAfter(remoteEffect, op, remoteOp.blockId);
            remoteEffect = after.effect;
            leavesKnown &&= after.leavesKnown;
          }
          if (
            remoteOp.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
            remoteEffect?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
            remoteEffect.paragraphLength !== undefined &&
            story !== undefined &&
            sameStory(story, remoteOp.at.story)
          ) {
            const paragraphLength = lengthAfter(
              remoteEffect.paragraphLength,
              remoteOp,
              op,
              mapped.value.at(0),
            );
            if (paragraphLength !== remoteEffect.paragraphLength)
              remoteEffect = { ...remoteEffect, paragraphLength };
          }
          if (
            remoteOp.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
            splitLength !== undefined &&
            story !== undefined &&
            sameStory(story, remoteOp.at.story)
          )
            splitLength = lengthAfter(
              splitLength,
              remoteOp,
              op,
              mapped.value.at(0),
            );
        }
        remote = reciprocal;
      }
      ops = next;
    }
  }
  const last = over.at(-1);
  const captured: DocumentOp[] = [];
  for (const { op } of ops) {
    const restored = restoreForTransform(op);
    if (restored.isErr()) return restored;
    captured.push(captureDocumentOp(restored.value));
  }
  return Result.ok({
    ...batch,
    baseRev: last?.revision ?? batch.baseRev,
    ops: captured,
  });
};
