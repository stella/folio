import { panic } from "better-result";

import {
  applyClientBatch,
  CLIENT_BATCH_KINDS,
  type ClientChangeBatch,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentBatch,
  type DocumentOp,
  type OpStory,
  paragraphLength,
  paragraphsThroughTextBoxes,
  type SequencedBatch,
  type TextPosition,
  transformBatch,
  transformPosition,
} from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import type { CanonicalSelection } from "./canonicalSession";

/**
 * A remote edit at a position's own offset lands after it: text another actor
 * types where the local caret stands appears after the caret, so typing goes
 * on where it was.
 */
const REMOTE_AFFINITY = "before";

/** Operations whose transform reads facts captured from the document. */
const EFFECT_OPERATION_TYPES: ReadonlySet<DocumentOp["type"]> = new Set([
  DOCUMENT_OP_TYPES.SPLIT_BLOCK,
  DOCUMENT_OP_TYPES.JOIN_BLOCKS,
  DOCUMENT_OP_TYPES.DELETE_BLOCKS,
  DOCUMENT_OP_TYPES.RESOLVE_REVISION,
]);
const readsEffects = (ops: readonly DocumentOp[]): boolean =>
  ops.some((op) => EFFECT_OPERATION_TYPES.has(op.type));

/**
 * A selection moved across `over` by paragraph id and offset. A cell or
 * inline-node selection becomes a text selection over the same ends, which
 * the remote edit may have reshaped. Undefined when an end cannot be mapped.
 * The session moves its own selection this way and a peer's presence moves
 * the same way, so both land where the other expects.
 */
export const remapSelection = (
  selection: CanonicalSelection,
  over: readonly SequencedBatch[],
  affinity: "before" | "after" = REMOTE_AFFINITY,
): CanonicalSelection | undefined => {
  const anchor = transformPosition(selection.anchor, over, affinity);
  const head = transformPosition(selection.head, over, affinity);
  if (anchor === undefined || head === undefined) return undefined;
  return { type: selection.type === "all" ? "all" : "text", anchor, head };
};

const storyParagraphList = (document: Document, story: OpStory) =>
  paragraphsThroughTextBoxes(document, story).map(({ paragraph }) => paragraph);

/**
 * Where a position the remote edit could not map goes: its paragraph clamped
 * to the paragraph's new length, else the start of the nearest paragraph
 * that survived, following ones first, else the start of the story.
 */
const nearestPosition = ({
  position,
  previous,
  document,
  story,
}: {
  position: TextPosition | undefined;
  previous: Document;
  document: Document;
  story: OpStory;
}): TextPosition => {
  const target = position?.story ?? story;
  const paragraphs = storyParagraphList(document, target);
  const surviving = new Map(
    paragraphs.flatMap((paragraph) =>
      paragraph.paraId === undefined
        ? []
        : [[paragraph.paraId, paragraph] as const],
    ),
  );
  if (position !== undefined) {
    const same = surviving.get(position.blockId);
    if (same !== undefined)
      return {
        story: target,
        blockId: position.blockId,
        offset: Math.min(position.offset, paragraphLength(same)),
      };
    const order = storyParagraphList(previous, target).map(
      ({ paraId }) => paraId,
    );
    const index = order.indexOf(position.blockId);
    if (index >= 0) {
      const candidates = [
        ...order.slice(index + 1),
        ...order.slice(0, index).toReversed(),
      ];
      const nearest = candidates.find(
        (blockId) => blockId !== undefined && surviving.has(blockId),
      );
      if (nearest !== undefined)
        return { story: target, blockId: nearest, offset: 0 };
    }
  }
  const first = paragraphs.find(({ paraId }) => paraId !== undefined)?.paraId;
  if (first === undefined)
    return panic("A story keeps an identified paragraph.");
  return { story: target, blockId: first, offset: 0 };
};

/**
 * The local selection after a remote edit, moved by paragraph id and offset.
 * Each end moves on its own: an end the edit leaves no offset to follow goes
 * to the nearest position, and the other end still moves with its text.
 */
export const remoteSelection = ({
  selection,
  over,
  previous,
  document,
  story,
  affinity = REMOTE_AFFINITY,
}: {
  selection: CanonicalSelection | null;
  /** The remote edit's batches, in order. */
  over: readonly SequencedBatch[];
  previous: Document;
  document: Document;
  story: OpStory;
  /** Which side of content put in at an end's own place the end keeps to. */
  affinity?: "before" | "after";
}): CanonicalSelection => {
  const mapped =
    selection === null ? undefined : remapSelection(selection, over, affinity);
  if (mapped !== undefined) return mapped;
  const move = (position: TextPosition | undefined) =>
    (position === undefined
      ? undefined
      : transformPosition(position, over, affinity)) ??
    nearestPosition({ position, previous, document, story });
  return {
    type: selection?.type === "all" ? "all" : "text",
    anchor: move(selection?.anchor),
    head: move(selection?.head),
  };
};

/**
 * One step of local history: `ops` apply to the document the step above it
 * left (the top step: the current document), `before` is the selection in
 * that document and `after` the one the step leaves.
 */
export type HistoryStep = {
  ops: readonly DocumentOp[];
  before: CanonicalSelection;
  after: CanonicalSelection;
};

const HISTORY_BATCH = {
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId: "local-history",
  actor: "local-history",
} as const;

/**
 * A history step while it crosses a remote edit's batches: a selection the
 * edit removed is `undefined` until the last batch, where it takes the
 * fallback, a selection in the document all the batches leave.
 */
type RebasingStep = {
  ops: readonly DocumentOp[];
  before: CanonicalSelection | undefined;
  after: CanonicalSelection | undefined;
};

type RebaseHistoryStepsOptions = {
  document: Document;
  /** The remote edit's batches, in order. */
  over: readonly ClientChangeBatch[];
  steps: readonly HistoryStep[];
  /** The selection a step takes when the remote edit removed its own. */
  fallback: CanonicalSelection;
};

/**
 * The paragraph lengths a remote batch's splits found, read only where a step
 * puts content in.
 */
const splitLengthsOver = (
  step: readonly DocumentOp[],
  { kind, ops }: ClientChangeBatch,
  base: () => Document | undefined,
) => {
  if (
    !step.some(({ type }) => type === DOCUMENT_OP_TYPES.INSERT_CONTENT) ||
    !ops.some(({ type }) => type === DOCUMENT_OP_TYPES.SPLIT_BLOCK)
  )
    return undefined;
  const document = base();
  if (document === undefined) return undefined;
  const applied = applyClientBatch(document, { kind, ops });
  return applied.isErr() ? undefined : applied.value.splitLengths;
};

/**
 * {@link rebaseHistorySteps} over one batch. Each step's ops are transformed
 * over the batch, then the batch over the step, so the next step down sees
 * it in its own coordinates.
 */
const rebaseOverBatch = ({
  document,
  over,
  steps,
}: {
  document: Document;
  over: ClientChangeBatch;
  steps: readonly RebasingStep[];
}): RebasingStep[] => {
  let remote = over;
  // The document the next step applies to, reached lazily: only operations
  // whose transform reads captured facts need it. A step is a recorded
  // inverse; the remote batch applies by its own kind.
  let cursor = document;
  let unapplied: (readonly DocumentOp[])[] = [];
  const settled = (): Document | undefined => {
    for (const ops of unapplied) {
      const applied = applyClientBatch(cursor, {
        kind: CLIENT_BATCH_KINDS.INVERSE,
        ops,
      });
      if (applied.isErr()) return undefined;
      cursor = applied.value.document;
    }
    unapplied = [];
    return cursor;
  };
  const remapped = (
    selection: CanonicalSelection | undefined,
  ): CanonicalSelection | undefined =>
    selection === undefined ? undefined : remapSelection(selection, [remote]);
  const rebased: RebasingStep[] = [];
  for (const step of steps) {
    const batch: DocumentBatch = {
      ...HISTORY_BATCH,
      baseRev: remote.baseRev,
      ops: step.ops,
    };
    const splitLengths = splitLengthsOver(step.ops, remote, settled);
    const adjusted = transformBatch(batch, [remote], {
      splitLengths: [splitLengths],
    });
    if (adjusted.isErr()) break;
    const before = remapped(step.before);
    let effects: SequencedBatch["effects"];
    let stepSplitLengths: ReturnType<typeof splitLengthsOver>;
    if (readsEffects(step.ops) || readsEffects(remote.ops)) {
      const base = settled();
      if (base === undefined) break;
      const applied = applyClientBatch(base, {
        kind: CLIENT_BATCH_KINDS.INVERSE,
        ops: step.ops,
      });
      if (applied.isErr()) break;
      cursor = applied.value.document;
      ({ effects, splitLengths: stepSplitLengths } = applied.value);
    } else unapplied.push(step.ops);
    const propagated = transformBatch(
      remote,
      [
        {
          ...batch,
          revision: remote.revision,
          ...(effects === undefined ? {} : { effects }),
        },
      ],
      { order: "before", splitLengths: [stepSplitLengths] },
    );
    if (propagated.isErr()) {
      rebased.push({ ops: adjusted.value.ops, before, after: undefined });
      break;
    }
    let remoteEffects: SequencedBatch["effects"];
    if (readsEffects(propagated.value.ops)) {
      const base = settled();
      const captured =
        base === undefined
          ? undefined
          : applyClientBatch(base, {
              kind: remote.kind,
              ops: propagated.value.ops,
            });
      if (captured === undefined || captured.isErr()) {
        rebased.push({ ops: adjusted.value.ops, before, after: undefined });
        break;
      }
      remoteEffects = captured.value.effects;
    }
    remote = {
      ...propagated.value,
      kind: remote.kind,
      revision: remote.revision,
      ...(remoteEffects === undefined ? {} : { effects: remoteEffects }),
    };
    rebased.push({
      ops: adjusted.value.ops,
      before,
      after: remapped(step.after),
    });
  }
  return rebased;
};

/**
 * Rebase a history stack, top step first, over a remote edit made to the
 * document the top step applies to, one of its batches after another: each
 * settles at its own end, so the stack crosses them in turn. The stack stops
 * at the first step that does not rebase: it and every step beneath it are
 * left out of the result, since they were recorded on top of what it
 * restores.
 */
export const rebaseHistorySteps = ({
  document,
  over,
  steps,
  fallback,
}: RebaseHistoryStepsOptions): HistoryStep[] => {
  let cursor = document;
  let rebased: RebasingStep[] = [...steps];
  for (const [index, batch] of over.entries()) {
    rebased = rebaseOverBatch({
      document: cursor,
      over: batch,
      steps: rebased,
    });
    if (rebased.length === 0 || index === over.length - 1) break;
    // As the client folded them, each by its kind.
    const applied = applyClientBatch(cursor, batch);
    if (applied.isErr())
      return panic("A remote edit's batches apply in turn to the document.");
    cursor = applied.value.document;
  }
  return rebased.map(({ ops, before, after }) => ({
    ops,
    before: before ?? fallback,
    after: after ?? fallback,
  }));
};
