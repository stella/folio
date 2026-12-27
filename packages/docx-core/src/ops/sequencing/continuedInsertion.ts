/**
 * Text typed into standing records: a pending insertion, a content control,
 * a wrapper or a link.
 *
 * Such text compiles to `insertContent` with an open slice: one chain of
 * copies of the records it continues, open into the standing ones on each
 * side of the caret that holds them. The records keep their ids and fields
 * whatever is edited elsewhere in the paragraph, so the insertion moves by
 * its offset like any other. Only two things beside its caret matter: what a
 * concurrent insertion at the same gap puts between it and a record it
 * continues ({@link placeAtSharedGap}), and a concurrent deletion that takes
 * the last of a record ({@link applyRebasedBatch}).
 */
import { Result } from "better-result";

import type { Document } from "../../model/document";
import { gapBeforeAll } from "../gaps";
import {
  asParagraphContent,
  canHoldNodes,
  childNodes,
  type InlineNode,
  leafSpans,
  rebuildNode,
  spanningRecords,
} from "../leaves";
import { findStoryParagraph } from "../paragraphLocator";
import type { DocumentOpRefusal } from "../refusal";
import { findStoryBody } from "../stories";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InlineSlice,
  type InsertContentOp,
  type TextPosition,
} from "../types";
import { restoreDocumentOp } from "../wire";

/** The records typed text goes into rather than beside. */
const CONTINUED_RECORDS: ReadonlySet<InlineNode["type"]> = new Set([
  "insertion",
  "inlineSdt",
  "inlineWrapper",
  "hyperlink",
]);

/**
 * The records a slice's open ends continue, outermost first: none for a
 * closed slice, undefined when an end merges with anything else or the slice
 * holds more than one chain of them, as the inverse of a deletion does.
 */
export const continuedRecords = ({
  content,
  openStart,
  openEnd,
}: InlineSlice): readonly InlineNode[] | undefined => {
  const chain: InlineNode[] = [];
  let list: readonly InlineNode[] = content;
  const depth = Math.max(openStart, openEnd);
  while (chain.length < depth) {
    const record = list.at(0);
    if (
      record === undefined ||
      list.length !== 1 ||
      !CONTINUED_RECORDS.has(record.type)
    )
      return undefined;
    chain.push(record);
    list = childNodes(record) ?? [];
  }
  return chain;
};

/** What a slice puts in itself, inside the records it continues. */
export const ownContent = (slice: InlineSlice): readonly InlineNode[] => {
  const innermost = continuedRecords(slice)?.at(-1);
  return innermost === undefined
    ? slice.content
    : (childNodes(innermost) ?? []);
};

/** The pending insertion an operation types into, if any. */
export const continuedInsertion = (
  op: DocumentOp,
): Extract<InlineNode, { type: "insertion" }> | undefined =>
  op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT
    ? continuedRecords(op.slice)?.find((record) => record.type === "insertion")
    : undefined;

const depthOf = ({ openStart, openEnd }: InlineSlice): number =>
  Math.max(openStart, openEnd);

/** Whether an operation types into standing records. */
export const continuesRecords = (op: DocumentOp): boolean =>
  op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
  depthOf(op.slice) > 0 &&
  continuedRecords(op.slice) !== undefined;

/**
 * How many records two insertions at one gap both continue: the ones each
 * is open into on the same side.
 */
const sharedDepth = (left: InlineSlice, right: InlineSlice): number =>
  Math.max(
    Math.min(left.openStart, right.openStart),
    Math.min(left.openEnd, right.openEnd),
  );

type SharedGapPlace = {
  order: "before" | "after";
  slice: InlineSlice;
};

/**
 * Where an insertion goes beside another one at its own gap, and its ends
 * there. Each stays against a record it continues, which decides the order
 * whichever was sequenced first: text continuing the record that ends at the
 * gap goes first, text continuing the one that starts there goes last.
 * Between two pieces of one record, text that cuts it goes after text that
 * continues it, so the piece keeping the record's id is the one continued.
 * Where either place serves both, `order` decides, as for any two
 * insertions. Undefined when neither place serves both.
 */
export const placeAtSharedGap = (
  { slice }: InsertContentOp,
  { slice: over }: InsertContentOp,
  order: "before" | "after",
): SharedGapPlace | undefined => {
  const shared = sharedDepth(slice, over);
  const held = (side: InlineSlice, open: number) =>
    open === depthOf(side) || shared === depthOf(side);
  const canPrecede = (first: InlineSlice, second: InlineSlice) =>
    held(first, first.openStart) && held(second, second.openEnd);
  const isCut = (side: InlineSlice) =>
    side.openStart === side.openEnd && depthOf(side) > shared;
  const first = canPrecede(slice, over);
  const last = canPrecede(over, slice);
  if (!first && !last) return undefined;
  const goesFirst =
    first && (!last || isCut(slice) || (!isCut(over) && order === "before"));
  return goesFirst
    ? { order: "before", slice: { ...slice, openEnd: shared } }
    : { order: "after", slice: { ...slice, openStart: shared } };
};

/** Which half of a paragraph split at its gap typed text stays in. */
export const continuedHalf = (
  op: InsertContentOp,
): "first" | "second" | undefined => {
  if (!continuesRecords(op)) return undefined;
  return op.slice.openStart === depthOf(op.slice) ? "first" : "second";
};

/** A slice's ends in one half of a paragraph split at its gap. */
export const sliceInHalf = (
  slice: InlineSlice,
  half: "first" | "second",
): InlineSlice =>
  half === "first" ? { ...slice, openEnd: 0 } : { ...slice, openStart: 0 };

/** The slice with only its tracked record, for text whose other records are gone. */
const withoutUntrackedRecords = (slice: InlineSlice): InlineSlice => {
  let content = [...ownContent(slice)];
  const insertion = continuedRecords(slice)?.find(
    ({ type }) => type === "insertion",
  );
  if (insertion !== undefined) content = [rebuildNode(insertion, content)];
  return { content: asParagraphContent(content), openStart: 0, openEnd: 0 };
};

/** Shallower ends for a slice, the deepest first, down to standing alone. */
const narrowed = (slice: InlineSlice): readonly InlineSlice[] => {
  const out: InlineSlice[] = [];
  for (let openStart = slice.openStart; openStart >= 0; openStart -= 1)
    for (let openEnd = slice.openEnd; openEnd >= 0; openEnd -= 1) {
      if (openStart === slice.openStart && openEnd === slice.openEnd) continue;
      out.push(
        openStart === 0 && openEnd === 0
          ? withoutUntrackedRecords(slice)
          : { ...slice, openStart, openEnd },
      );
    }
  return out;
};

/**
 * The ends of the tracked records an insertion's gap cuts, the innermost
 * first: where the insertion stands clear of them. A concurrent suggested
 * deletion may have joined struck text on both sides of the gap, which its
 * operation does not say.
 */
const clearOfRecords = (
  document: Document,
  { at }: InsertContentOp,
): readonly TextPosition[] => {
  const body = findStoryBody(document, at.story);
  const content =
    body === undefined
      ? undefined
      : findStoryParagraph(body, at.blockId)?.paragraph.content;
  if (content === undefined) return [];
  const spans = leafSpans(content);
  return spanningRecords(content, [gapBeforeAll(at)], 0, 1)
    .filter(({ type }) => type === "deletion" || type === "insertion")
    .toReversed()
    .flatMap((record) => {
      const last = spans.findLast(({ ancestors }) =>
        ancestors.includes(record),
      );
      return last === undefined
        ? []
        : [{ story: at.story, blockId: at.blockId, ...last.after }];
    });
};

/** The records text can go into without coming under somebody's revision. */
const UNTRACKED_RECORDS: ReadonlySet<InlineNode["type"]> = new Set([
  "inlineSdt",
  "inlineWrapper",
  "hyperlink",
]);

/**
 * The slice in the records its gap would cut, the fewest first. A concurrent
 * deletion of what stood between two pieces of a control makes them one
 * again, and cutting that one takes an id the insertion does not bring: its
 * author saw a gap between two controls. It goes only into records that all
 * can hold it: a link goes beside the pieces of a link, not into it.
 */
const insideJoinedRecords = (
  document: Document,
  { at, slice }: InsertContentOp,
): readonly InlineSlice[] => {
  if (depthOf(slice) > 0) return [];
  const body = findStoryBody(document, at.story);
  const content =
    body === undefined
      ? undefined
      : findStoryParagraph(body, at.blockId)?.paragraph.content;
  if (content === undefined) return [];
  const spanning = spanningRecords(content, [gapBeforeAll(at)], 0, 1);
  const end = spanning.findIndex(({ type }) => !UNTRACKED_RECORDS.has(type));
  const chain = end === -1 ? spanning : spanning.slice(0, end);
  return chain.flatMap((_, index) => {
    const depth = index + 1;
    const around = chain.slice(0, depth);
    if (!around.every((record) => canHoldNodes(record, slice.content)))
      return [];
    let inside: readonly InlineNode[] = slice.content;
    for (const record of around.toReversed())
      inside = [rebuildNode(record, inside)];
    return {
      content: asParagraphContent([...inside]),
      openStart: depth,
      openEnd: depth,
    };
  });
};

/** Other ways to put in what does not apply as it is, the closest first. */
const placements = (
  document: Document,
  op: InsertContentOp,
): readonly InsertContentOp[] => {
  const slices = continuesRecords(op)
    ? narrowed(op.slice)
    : insideJoinedRecords(document, op);
  const placed = (at: TextPosition, slice: InlineSlice): InsertContentOp => ({
    ...op,
    at,
    slice,
  });
  return [
    ...slices.map((slice) => placed(op.at, slice)),
    ...clearOfRecords(document, op).flatMap((at) =>
      [op.slice, ...slices].map((slice) => placed(at, slice)),
    ),
  ];
};

type RebasedBatch<Applied> = {
  ops: readonly DocumentOp[];
  applied: Applied;
  /** Whether an insertion went elsewhere than its operation said. */
  displaced: boolean;
};

/**
 * Apply a rebased batch. A concurrent deletion may have taken the last of a
 * record typed text continues, or struck the text around its gap, which its
 * operation cannot say: where the batch does not apply, text whose record is
 * gone from a side continues it on the other or, gone from both, stands as an
 * insertion of its own under the record's author, date and id, text at the
 * former gap between two pieces of a control that are one again goes into it,
 * and text inside a tracked record it cannot cut goes to the record's end.
 * Returns the
 * operations that applied: they are what is sequenced, so every receiver
 * applies them as they are.
 */
export const applyRebasedBatch = <Applied extends { document: Document }>(
  document: Document,
  ops: readonly DocumentOp[],
  apply: (
    current: Document,
    batchOps: readonly DocumentOp[],
  ) => Result<Applied, DocumentOpRefusal>,
): Result<RebasedBatch<Applied>, DocumentOpRefusal> => {
  const whole = apply(document, ops);
  if (whole.isOk())
    return Result.ok({ ops, applied: whole.value, displaced: false });
  const fitted: DocumentOp[] = [];
  let current = document;
  let changed = false;
  let displaced = false;
  for (const wire of ops) {
    const applied = apply(current, [wire]);
    if (applied.isOk()) {
      fitted.push(wire);
      current = applied.value.document;
      continue;
    }
    const restored = restoreDocumentOp(wire);
    if (
      restored.isErr() ||
      restored.value.type !== DOCUMENT_OP_TYPES.INSERT_CONTENT ||
      continuedRecords(restored.value.slice) === undefined
    )
      return Result.err(whole.error);
    let standing: { op: InsertContentOp; document: Document } | undefined;
    for (const op of placements(current, restored.value)) {
      const placed = apply(current, [op]);
      if (placed.isErr()) continue;
      standing = { op, document: placed.value.document };
      break;
    }
    if (standing === undefined) return Result.err(whole.error);
    fitted.push(standing.op);
    current = standing.document;
    changed = true;
    displaced ||= standing.op.at.offset !== restored.value.at.offset;
  }
  if (!changed) return Result.err(whole.error);
  return apply(document, fitted).map((applied) => ({
    ops: fitted,
    applied,
    displaced,
  }));
};
