import { panic } from "better-result";

/** What an annotation adds: run formatting, or a comment's anchor. */
export const BATCH_ANNOTATION_KINDS: Readonly<{
  FORMATTING: "formatting";
  COMMENT: "comment";
}> = {
  FORMATTING: "formatting",
  COMMENT: "comment",
};

export type BatchAnnotationKind =
  (typeof BATCH_ANNOTATION_KINDS)[keyof typeof BATCH_ANNOTATION_KINDS];

/**
 * The execution coordinates of an operation resolved against a batch's
 * pre-state. Positions and table coordinates are ordered from right to left;
 * equal content coordinates use an explicit rank, then reverse input order.
 * Annotations run before moving edits, while table-shape and column edits run
 * after ordinary content edits. Table mutations in nested tables still run
 * right to left before the phase order is applied within the same table.
 *
 * Formatting moves no position, and a later write of a property replaces an
 * earlier one, so formatting annotations run first and in input order, as
 * one at a time; comment annotations follow them.
 */
export type BatchOrderAddress =
  | {
      type: "annotation";
      kind: BatchAnnotationKind;
      position: number;
      inputIndex: number;
    }
  | { type: "content"; position: number; rank: number; inputIndex: number }
  | {
      type: "cell";
      tablePosition: number;
      bottom: number;
      right: number;
      inputIndex: number;
    }
  | {
      type: "column";
      tablePosition: number;
      columnIndex: number;
      insertion: boolean;
      inputIndex: number;
    };

const PHASE = { annotation: 0, content: 1, cell: 2, column: 3 } as const;

const ANNOTATION_PHASE = {
  [BATCH_ANNOTATION_KINDS.FORMATTING]: 0,
  [BATCH_ANNOTATION_KINDS.COMMENT]: 1,
} as const satisfies Record<BatchAnnotationKind, number>;

type ContentRankOperation = { type: string; position?: unknown };

/**
 * Rank content operations at one pre-batch target. A tracked split deletion
 * must retract the inserted paragraph before a table is placed after it;
 * ordinary edits stay between those two exceptional operations.
 */
export const contentRank = (
  operation: ContentRankOperation,
  target: { hasDeletedSplit: boolean },
): number => {
  if (!target.hasDeletedSplit) return 1;
  if (operation.type === "deleteBlock") return 0;
  if (operation.type === "insertTable" && operation.position !== "before")
    return 2;
  return 1;
};

/** Compare two pre-batch addresses in the documented batch execution order. */
export const compareBatchOrder = (
  left: BatchOrderAddress,
  right: BatchOrderAddress,
): number => {
  if (
    (left.type === "cell" || left.type === "column") &&
    (right.type === "cell" || right.type === "column") &&
    left.tablePosition !== right.tablePosition
  ) {
    return right.tablePosition - left.tablePosition;
  }
  if (left.type !== right.type) return PHASE[left.type] - PHASE[right.type];
  if (left.type === "annotation" && right.type === "annotation") {
    const phase = ANNOTATION_PHASE[left.kind] - ANNOTATION_PHASE[right.kind];
    if (phase !== 0) return phase;
    if (left.kind === BATCH_ANNOTATION_KINDS.FORMATTING)
      return (
        left.inputIndex - right.inputIndex || right.position - left.position
      );
  }
  if (
    (left.type === "annotation" || left.type === "content") &&
    (right.type === "annotation" || right.type === "content")
  ) {
    return (
      right.position - left.position ||
      (left.type === "content" && right.type === "content"
        ? left.rank - right.rank
        : 0) ||
      right.inputIndex - left.inputIndex
    );
  }
  if (left.type === "cell" && right.type === "cell") {
    return (
      right.tablePosition - left.tablePosition ||
      right.bottom - left.bottom ||
      right.right - left.right ||
      right.inputIndex - left.inputIndex
    );
  }
  if (left.type === "column" && right.type === "column") {
    let insertionOrder = 0;
    if (left.insertion !== right.insertion)
      insertionOrder = left.insertion ? -1 : 1;
    return (
      right.tablePosition - left.tablePosition ||
      right.columnIndex - left.columnIndex ||
      insertionOrder ||
      right.inputIndex - left.inputIndex
    );
  }
  return 0;
};

/** Order operations once from addresses captured before the batch changes the document. */
export const orderBatchOperations = <T>(
  operations: readonly T[],
  addressOf: (operation: T) => BatchOrderAddress,
): T[] =>
  operations.toSorted((left, right) =>
    compareBatchOrder(addressOf(left), addressOf(right)),
  );

/** The pre-batch blocks an operation names and the ones it takes away. */
export type BatchBlockAccess<Block> = {
  /** Blocks the operation edits or places something beside. */
  addresses: readonly Block[];
  /** Blocks the operation deletes, or merges into the block before them. */
  removes: readonly Block[];
};

/** A paragraph before a container's final paragraph, and whether the batch deletes it. */
export type FinalBreakCandidate<Paragraph> = {
  paragraph: Paragraph;
  deleted: boolean;
};

/**
 * Which paragraph settles the deletion of a container's final paragraph:
 *
 * - `kept`: the nearest one before it the batch keeps. The final paragraph
 *   goes, and its break retires onto that one.
 * - `runStart`: the batch deletes every paragraph back to the container's
 *   start or another block. The final paragraph stays, emptied, with the
 *   properties of the run's first paragraph: applied right to left, the run
 *   collapses into that one. One at a time, the final paragraph's deletion
 *   runs while that paragraph still stands, and the paragraph's own deletion
 *   follows it.
 * - `none`: no paragraph precedes it; it stays, emptied, as it is.
 */
export type FinalBreakCarrier<Paragraph> =
  | { type: "kept"; paragraph: Paragraph }
  | { type: "runStart"; paragraph: Paragraph }
  | { type: "none" };

/**
 * The carrier of a deleted final paragraph's break, from the paragraphs
 * before it in its container, nearest first, up to the container's start or
 * another block. The engine's batch and the one-at-a-time replay both read
 * it from here, so they settle the deletion on the same paragraph.
 */
export const finalBreakCarrier = <Paragraph>(
  before: readonly FinalBreakCandidate<Paragraph>[],
): FinalBreakCarrier<Paragraph> => {
  const kept = before.find(({ deleted }) => !deleted);
  if (kept) return { type: "kept", paragraph: kept.paragraph };
  const start = before.at(-1);
  return start
    ? { type: "runStart", paragraph: start.paragraph }
    : { type: "none" };
};

/**
 * Whether deleting a block takes it out of the document. A container (a
 * story, cell, note or text box) has to end with a paragraph, so deleting its
 * last one with no paragraph the batch keeps before it to take its break only
 * empties it: it stays, and can still be addressed.
 */
export const deletionRemovesBlock = (deletion: {
  endsContainer: boolean;
  carrier: FinalBreakCarrier<unknown>["type"];
}): boolean => !deletion.endsContainer || deletion.carrier === "kept";

/**
 * A batch equals its operations applied one at a time with every operation
 * that addresses a block before any operation that removes that block: a
 * single edit can only address a block that still stands. Each operation
 * that addresses a block another one ahead of it removes moves to just before
 * the earliest such remover; every other operation keeps its place.
 */
export const orderAddressingBeforeRemoval = <T, Block>(
  ordered: readonly T[],
  accessOf: (operation: T) => BatchBlockAccess<Block>,
): T[] => {
  // An operation's access does not depend on where it stands, so it is read
  // once: a batch of n operations takes n reads, not one per comparison.
  const entries = ordered.map((operation) => ({
    operation,
    access: accessOf(operation),
  }));
  // Every move takes an operation earlier, past at least one remover, so the
  // order settles; the bound only guards against a cycle.
  for (let round = 0; round <= entries.length * entries.length; round += 1) {
    const move = firstAddressingAfterRemoval(entries);
    if (move === undefined) return entries.map(({ operation }) => operation);
    const [entry] = entries.splice(move.from, 1);
    if (entry === undefined) panic("A misordered operation has no entry");
    entries.splice(move.to, 0, entry);
  }
  throw new Error(
    "A batch has no order that addresses each block before removing it",
  );
};

type AddressingMove = { from: number; to: number };

/**
 * The first operation that addresses a block an operation ahead of it
 * removes (`from`), and where the earliest such remover stands (`to`), in
 * one pass that keeps the earliest remover of each block seen so far.
 */
const firstAddressingAfterRemoval = <Block>(
  entries: readonly { access: BatchBlockAccess<Block> }[],
): AddressingMove | undefined => {
  const earliestRemover = new Map<Block, number>();
  for (const [from, { access }] of entries.entries()) {
    let to: number | undefined;
    for (const block of access.addresses) {
      const remover = earliestRemover.get(block);
      if (remover !== undefined && (to === undefined || remover < to))
        to = remover;
    }
    if (to !== undefined) return { from, to };
    for (const block of access.removes)
      if (!earliestRemover.has(block)) earliestRemover.set(block, from);
  }
  return undefined;
};

/**
 * Partition an ordered batch into execution runs. Insertions at the same
 * position share a run; every other operation remains a singleton.
 *
 * An operation that `keepsGap` admits (one that writes properties and places
 * nothing in the gap) does not end a run: an equal-gap insertion after it
 * still joins the run, which runs before it. Otherwise a property write tied
 * between two insertions at one gap would split them, and they would inherit
 * their anchor's properties from different moments while landing in one
 * requested sequence, which no series of single edits produces.
 */
export const groupInsertionRuns = <T>(
  operations: readonly T[],
  insertionPositionOf: (operation: T) => number | null,
  keepsGap: (operation: T) => boolean = () => false,
): T[][] => {
  const groups: T[][] = [];
  let open: { run: T[]; position: number } | null = null;
  for (const operation of operations) {
    const position = insertionPositionOf(operation);
    if (position !== null && open !== null && open.position === position) {
      open.run.push(operation);
      continue;
    }
    if (position !== null) {
      const run = [operation];
      groups.push(run);
      open = { run, position };
      continue;
    }
    groups.push([operation]);
    if (!keepsGap(operation)) open = null;
  }
  return groups;
};
