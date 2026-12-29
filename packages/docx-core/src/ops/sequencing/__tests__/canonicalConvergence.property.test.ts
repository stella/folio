import { panic, Result } from "better-result";
/**
 * Peers editing one room concurrently with every kind of canonical edit,
 * comment threads among them, through the real sequencer and optimistic
 * client, with every batch crossing the JSON wire: all of them end on the
 * authority's bytes, comments included, no edit is lost without a notice,
 * and every concurrent batch the authority accepted commutes with the
 * journal tail it was rebased over.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { checkCoverageSample } from "../../../../../../test/property-coverage";
import { namedProperty } from "../../../../../../test/property-symptoms";
import {
  assertExamples,
  assertProperty,
  checkExamples,
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import type { Document } from "../../../model/document";
import { serializeDocumentToDocx } from "../../../serialize/docx";
import { createEditorIntentIdAllocator } from "../../editorIntent";
import { equalForStaleness } from "../../equality";
import {
  ID_LEASE_KINDS,
  introducedIds,
  leasedIdCensus,
  trimIdLease,
} from "../../idLease";
import { IDENTITY_SPACES, identityKeysIn, slotKey } from "../../ids";
import {
  type DeleteRangeOp,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InsertContentOp,
  SECTION_BOUNDARY_POLICIES,
  type TextPosition,
} from "../../types";
import { restoreDocumentOp } from "../../wire";
import { applyBatch } from "../applyBatch";
import { type ClientDocumentChange, type createClient } from "../client";
import { clientOver } from "../clientOver";
import {
  anchorPoints,
  isAnchoredComment,
  isCommentOp,
} from "../commentTransform";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type BatchRejectionReason,
  type DocumentBatch,
  EXCLUSIVE_PARTS,
  type SequencedBatch,
  validateDocumentBatch,
} from "../envelope";
import { foldBatches } from "../foldBatches";
import { SEQUENCING_KERNEL, type SequencingKernel } from "../kernel";
import { PAIR_RULES, type PairRules } from "../pairRules";
import { insertionWidth, isInlineInsertion, sameParagraph } from "../points";
import { transformPosition } from "../position";
import { rebaseBatch } from "../rebase";
import { isBlockScoped } from "../scope";
import { type BatchSubmission, createSequencer } from "../sequencer";
import { sequencerOver } from "../sequencerOver";
import * as trackedTransform from "../trackedTransform";
import {
  canonicalBase,
  compileCanonicalEdit,
  type EditAuthor,
  type EditKind,
  type EditSeed,
  editSeedArbitrary,
} from "./canonicalEdits";

const NUM_RUNS = 25;

/**
 * What a simulation runs, and the order-dependent pairs it declares:
 * production's, or a copy a mutation test broke for that simulation alone.
 */
type Harness = {
  kernel: SequencingKernel;
  trackedOrderPair: typeof trackedTransform.trackedOrderPair;
};

const HONEST: Harness = {
  kernel: SEQUENCING_KERNEL,
  trackedOrderPair: trackedTransform.trackedOrderPair,
};

/** Production's kernel, rebasing under the given pair rules. */
const kernelUnder = (rules: PairRules): SequencingKernel => ({
  applyBatch,
  transformBatch: (batch, over, options) =>
    rebaseBatch(batch, over, { ...options, rules }),
});

type Step =
  | { type: "edit"; peer: number; seed: EditSeed }
  | { type: "undo"; peer: number }
  | { type: "submit"; peer: number }
  | { type: "deliver"; seed: number }
  /**
   * The peer's connection drops before its answer arrives: the answer is
   * lost and the batch in flight is submitted again under its operation id.
   */
  | { type: "reconnect"; peer: number };

type Peer = {
  author: EditAuthor;
  client: ReturnType<typeof createClient>;
  /** The same owner receiving each drained authoritative revision separately. */
  observer: ReturnType<typeof createClient>;
  /** Delivered acknowledgements hide public pending entries before their broadcasts. */
  acknowledged: Set<string>;
  /** The inverse of this peer's last edit, as applying it returned. */
  undo: readonly DocumentOp[] | undefined;
};

type Delivery =
  | { peer: number; type: "result"; result: BatchSubmission }
  | { peer: number; type: "broadcast"; batch: SequencedBatch };

const wire = <Value>(value: Value): Value => JSON.parse(JSON.stringify(value));

/** Refusals that would mean the wire, the base or the leases failed. */
const FORBIDDEN: ReadonlySet<BatchRejectionReason> = new Set([
  BATCH_REJECTION_REASONS.INVALID_BATCH,
  BATCH_REJECTION_REASONS.UNSUPPORTED_SCHEMA,
  BATCH_REJECTION_REASONS.STALE_BASE,
  BATCH_REJECTION_REASONS.OUTSIDE_ID_LEASE,
]);

type Outcome = {
  enqueued: string[];
  sequenced: string[];
  rejected: BatchRejectionReason[];
  dropped: string[];
  documents: Document[];
  authority: Document;
  /** Accepted batches rebased over a tail, and how many were proven to commute. */
  rebased: number;
  proven: number;
  scopedRebased: number;
  /** Accepted rebased batches with a comment operation in them or their tail. */
  commentRebased: number;
  /** Accepted rebased batches whose result differs from the commuted order. */
  diverged: string[];
  /** Accepted rebased batches with a tracked deletion in one paragraph as one in their tail. */
  trackedPairs: number;
  /** Concurrent pairs in one paragraph or thread, accepted and refused. */
  pairs: PairCounts;
  /** Why two typings refused each other: the pair's types and message. */
  typingRefusals: string[];
  /** Typing pairs refused because one side cuts or rejoins an identified record. */
  identifiedTypingRefusals: string[];
  /** Accepted batches that did not commute, all of a declared tracked pair kind. */
  trackedOrder: Record<trackedTransform.TrackedOrderPair, number>;
  /** Refusals of a declared tracked pair kind: the bar is none. */
  trackedRefusals: string[];
  /**
   * Restorations and positional edits of their paragraphs refused by the
   * block footprint alone rather than by the restoration's span: none.
   */
  restoreRefusals: string[];
  /**
   * Pending batches a client dropped that share no paragraph with the batch
   * that dropped them nor with a batch dropped before them in that answer.
   */
  independentDrops: string[];
  /** Changes a peer with pending batches got as a replacement, by the pair kinds they met. */
  replaced: Tally;
  /** Changes a peer with pending batches got rebased, by the pair kinds they met. */
  rebasedChanges: Tally;
  /** Batches submitted again after a lost answer. */
  resubmitted: number;
};

const noTrackedOrder = (): Record<
  trackedTransform.TrackedOrderPair,
  number
> => ({
  cutAtTrackedChange: 0,
  deletionAtTrackedEdge: 0,
  overlappingDeletions: 0,
});
const TRACKED_ORDER_KINDS = Object.values(trackedTransform.TRACKED_ORDER_PAIRS);

/**
 * The declared tracked pairs a batch forms with the tail it was rebased
 * over, each compared in one coordinate space: the batch moved over the
 * tail batches sequenced before the one it meets, in the document that one
 * applied to, where a tracked edit may extend a change already there.
 */
type DeclaredOverOptions = {
  batch: DocumentBatch;
  tail: readonly SequencedBatch[];
  history: readonly Document[];
  harness: Harness;
};

const declaredOver = ({
  batch,
  tail,
  history,
  harness: { kernel, trackedOrderPair },
}: DeclaredOverOptions): Set<trackedTransform.TrackedOrderPair> => {
  const kinds = new Set<trackedTransform.TrackedOrderPair>();
  for (const [index, remote] of tail.entries()) {
    const moved = kernel.transformBatch(batch, tail.slice(0, index));
    const source = history.at(remote.revision - 1);
    if (moved.isErr() || source === undefined) break;
    for (const [remoteIndex, remoteOp] of remote.ops.entries()) {
      const remotePrefix = remote.ops.slice(0, remoteIndex);
      const remoteState = kernel.applyBatch(source, remotePrefix);
      if (remoteState.isErr()) break;
      const local = kernel.transformBatch(moved.value, [
        { ...remote, ops: remotePrefix, effects: remoteState.value.effects },
      ]);
      if (local.isErr()) break;
      for (const [localIndex, localOp] of local.value.ops.entries()) {
        const localPrefix = local.value.ops.slice(0, localIndex);
        const localState = kernel.applyBatch(
          remoteState.value.document,
          localPrefix,
        );
        if (localState.isErr()) break;
        const opposite = kernel.transformBatch(
          { ...remote, ops: [remoteOp], baseRev: local.value.baseRev },
          [
            {
              ...local.value,
              ops: localPrefix,
              revision: remote.revision + 1,
              effects: localState.value.effects,
            },
          ],
          { order: "before" },
        );
        if (opposite.isErr()) break;
        for (const kind of trackedOrderPairs({
          ops: [localOp],
          others: opposite.value.ops,
          document: localState.value.document,
          trackedOrderPair,
        }))
          kinds.add(kind);
      }
    }
  }
  return kinds;
};

// Keep the whole failing batch for coverage counts, but classify tracked
// refusals against the first remote operation to make the transform fail.
type RefusalContextOptions = {
  batch: DocumentBatch;
  tail: readonly SequencedBatch[];
  kernel: SequencingKernel;
};

const refusalContext = ({ batch, tail, kernel }: RefusalContextOptions) => {
  let local = batch.ops;
  for (const [index, remote] of tail.entries()) {
    const preceding = tail.slice(0, index);
    const moved = kernel.transformBatch(batch, [...preceding, remote]);
    if (moved.isOk()) {
      local = moved.value.ops;
      continue;
    }
    let atFailure = local;
    for (const [remoteIndex, op] of remote.ops.entries()) {
      const prefixLength = remoteIndex + 1;
      const effects = remote.effects?.slice(0, prefixLength);
      const prefix = kernel.transformBatch(batch, [
        ...preceding,
        {
          ...remote,
          ops: remote.ops.slice(0, prefixLength),
          ...(effects === undefined ? {} : { effects }),
        },
      ]);
      if (prefix.isErr())
        return {
          local,
          remote: remote.ops,
          tracked: {
            local: atFailure,
            op,
            prefix: remote.ops.slice(0, remoteIndex),
            revision: remote.revision,
          },
        };
      atFailure = prefix.value.ops;
    }
    return { local, remote: remote.ops, tracked: undefined };
  }
  return {
    local: batch.ops,
    remote: tail.flatMap(({ ops }) => ops),
    tracked: undefined,
  };
};

// Where two values first differ, for a failure message.
const differenceAt = (
  left: unknown,
  right: unknown,
  path: string,
): string | undefined => {
  if (equalForStaleness(left, right)) return undefined;
  if (
    typeof left === "object" &&
    left !== null &&
    typeof right === "object" &&
    right !== null
  )
    for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) {
      const found = differenceAt(
        Reflect.get(left, key),
        Reflect.get(right, key),
        `${path}.${key}`,
      );
      if (found !== undefined) return found;
    }
  return `${path}: ${JSON.stringify(left)?.slice(0, 300) ?? "undefined"} != ${JSON.stringify(right)?.slice(0, 300) ?? "undefined"}`;
};

// An insertion and a deletion, either way round.
const insertionAgainstDeletion = (
  op: DocumentOp,
  other: DocumentOp,
): boolean => {
  const inserts = (candidate: DocumentOp) =>
    candidate.type === DOCUMENT_OP_TYPES.INSERT_CONTENT ||
    candidate.type === DOCUMENT_OP_TYPES.INSERT_TEXT;
  return (
    (inserts(op) && other.type === DOCUMENT_OP_TYPES.DELETE_RANGE) ||
    (inserts(other) && op.type === DOCUMENT_OP_TYPES.DELETE_RANGE)
  );
};

// A split or a join that is not a seam join: it cuts or merges records exactly.
const cutsRecordsExactly = (op: DocumentOp): boolean =>
  op.type === DOCUMENT_OP_TYPES.SPLIT_INLINE ||
  (op.type === DOCUMENT_OP_TYPES.JOIN_INLINE && op.ifAlike !== true);

/**
 * What a value depends on, anywhere in it: the paragraphs it names
 * (positions, block ids, created paragraphs and the blocks an effect records) and the tracked
 * changes it names or holds (a decision's revisions, a stamp, a wrapper).
 * Section boundary and view changes share the document-wide sections part
 * even when a split or join addresses entirely different paragraph ids.
 * Undefined names none.
 */
const dependenciesIn = (value: unknown): string[] => {
  const ids = new Set(identityKeysIn(value));
  const visit = (node: unknown): void => {
    if (Array.isArray(node)) {
      for (const child of node) visit(child);
      return;
    }
    if (typeof node !== "object" || node === null) return;
    for (const [key, child] of Object.entries(node)) {
      if (
        child !== undefined &&
        (key === "sectionBoundary" ||
          key === "firstSectionProperties" ||
          key === "sectionView" ||
          key === "sectionBoundaries")
      )
        ids.add(`part:${EXCLUSIVE_PARTS.SECTIONS}`);
      if (
        (/blockId$/iu.test(key) || key === "paraId") &&
        typeof child === "string"
      ) {
        ids.add(child.toUpperCase());
      } else if (key === "blockIds" && Array.isArray(child)) {
        for (const block of child)
          if (typeof block === "string") ids.add(block.toUpperCase());
      } else if (key === "revisionIds" && Array.isArray(child)) {
        for (const revision of child)
          if (typeof revision === "number")
            ids.add(slotKey({ space: IDENTITY_SPACES.REVISION, id: revision }));
      } else if (
        key === "revision" &&
        typeof child === "object" &&
        child !== null &&
        typeof Reflect.get(child, "id") === "number"
      ) {
        ids.add(
          slotKey({
            space: IDENTITY_SPACES.REVISION,
            id: Reflect.get(child, "id"),
          }),
        );
      } else {
        visit(child);
      }
    }
  };
  visit(value);
  return [...ids];
};

// An inverse whose preconditions or joins pin the range it restores.
const holdsPreconditions = (op: DocumentOp): boolean => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
      return op.expected !== undefined || op.join !== undefined;
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return (
        op.expected !== undefined ||
        op.joinStart !== undefined ||
        op.joinEnd !== undefined
      );
    default:
      return false;
  }
};

/** Changes a peer with pending batches got, by the pair kinds they met. */
type Tally = Record<PairKind | "other", number>;
const noTally = (): Tally => ({
  typingTyping: 0,
  typingFormat: 0,
  typingDeletion: 0,
  typingComment: 0,
  replyReply: 0,
  suggestedDeletions: 0,
  suggestedEdits: 0,
  suggestionAgainstDirect: 0,
  other: 0,
});

// The declared order-dependent tracked pairs between a batch's operations
// and some concurrent ones.
type TrackedOrderPairsOptions = {
  ops: readonly DocumentOp[];
  others: readonly DocumentOp[];
  document: Document;
  trackedOrderPair: Harness["trackedOrderPair"];
};

const trackedOrderPairs = ({
  ops,
  others,
  document,
  trackedOrderPair,
}: TrackedOrderPairsOptions): Set<trackedTransform.TrackedOrderPair> => {
  const kinds = new Set<trackedTransform.TrackedOrderPair>();
  for (const op of restoredOps(ops))
    for (const other of restoredOps(others)) {
      const kind = trackedOrderPair(op, other, document);
      if (kind !== undefined) kinds.add(kind);
    }
  return kinds;
};

/**
 * Concurrent pairs in one paragraph (or on one thread) a batch met in the
 * tail it was rebased over: inline insertions against each other, a format,
 * a deletion and a comment anchor; two replies to one parent.
 */
const TYPING_PAIR_KINDS = [
  "typingTyping",
  "typingFormat",
  "typingDeletion",
  "typingComment",
  "replyReply",
] as const;
/**
 * Suggesting pairs in one paragraph: two tracked deletions, two other
 * tracked changes (two suggesting typists among them), and a tracked change
 * against a direct edit.
 */
const SUGGESTING_PAIR_KINDS = [
  "suggestedDeletions",
  "suggestedEdits",
  "suggestionAgainstDirect",
] as const;
const PAIR_KINDS = [...TYPING_PAIR_KINDS, ...SUGGESTING_PAIR_KINDS] as const;
type PairKind = (typeof PAIR_KINDS)[number];
type PairCounts = Record<PairKind, { accepted: number; refused: number }>;
const noPairs = (): PairCounts => ({
  typingTyping: { accepted: 0, refused: 0 },
  typingFormat: { accepted: 0, refused: 0 },
  typingDeletion: { accepted: 0, refused: 0 },
  typingComment: { accepted: 0, refused: 0 },
  replyReply: { accepted: 0, refused: 0 },
  suggestedDeletions: { accepted: 0, refused: 0 },
  suggestedEdits: { accepted: 0, refused: 0 },
  suggestionAgainstDirect: { accepted: 0, refused: 0 },
});

// The paragraph position an operation of a counted pair addresses.
const pairPoint = (op: DocumentOp): TextPosition | undefined => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      return op.at;
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return op.from;
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      return isAnchoredComment(op) ? anchorPoints(op).at(0) : undefined;
    default:
      return undefined;
  }
};

// Direct typing or an inserted atom: an inline insertion recording no change.
const isTyping = (op: DocumentOp): op is InsertContentOp =>
  isInlineInsertion(op) && op.revision === undefined;

const typingAgainst = (
  typed: DocumentOp,
  other: DocumentOp,
): PairKind | undefined => {
  if (!isTyping(typed)) return undefined;
  const point = pairPoint(other);
  if (point === undefined || !sameParagraph(point, typed.at)) return undefined;
  switch (other.type) {
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      return isTyping(other) ? "typingTyping" : undefined;
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return "typingFormat";
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
      return "typingDeletion";
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      return "typingComment";
    default:
      return undefined;
  }
};

// Whether an operation records a text change as tracked.
const tracksText = (op: DocumentOp): boolean =>
  (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE ||
    op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT ||
    op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS) &&
  op.revision !== undefined;

const suggestingPair = (
  left: DocumentOp,
  right: DocumentOp,
): PairKind | undefined => {
  const leftPoint = pairPoint(left);
  const rightPoint = pairPoint(right);
  if (
    leftPoint === undefined ||
    rightPoint === undefined ||
    left.type === DOCUMENT_OP_TYPES.CREATE_COMMENT ||
    right.type === DOCUMENT_OP_TYPES.CREATE_COMMENT ||
    !sameParagraph(leftPoint, rightPoint)
  )
    return undefined;
  const tracked = [tracksText(left), tracksText(right)];
  if (tracked.every(Boolean))
    return left.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      right.type === DOCUMENT_OP_TYPES.DELETE_RANGE
      ? "suggestedDeletions"
      : "suggestedEdits";
  return tracked.some(Boolean) ? "suggestionAgainstDirect" : undefined;
};

const pairKindsOf = (left: DocumentOp, right: DocumentOp): PairKind[] => {
  if (
    left.type === DOCUMENT_OP_TYPES.CREATE_COMMENT &&
    right.type === DOCUMENT_OP_TYPES.CREATE_COMMENT &&
    left.anchor.kind === "reply" &&
    right.anchor.kind === "reply" &&
    left.anchor.parentId === right.anchor.parentId
  )
    return ["replyReply"];
  return [
    typingAgainst(left, right) ?? typingAgainst(right, left),
    suggestingPair(left, right),
  ].filter((kind): kind is PairKind => kind !== undefined);
};

const restoredOps = (ops: readonly DocumentOp[]): DocumentOp[] =>
  ops.flatMap((op) => {
    const restored = restoreDocumentOp(op);
    return restored.isOk() ? [restored.value] : [];
  });

// The kinds of pair between a batch's operations and some concurrent ones.
const pairKinds = (
  ops: readonly DocumentOp[],
  others: readonly DocumentOp[],
): Set<PairKind> => {
  const kinds = new Set<PairKind>();
  for (const op of restoredOps(ops))
    for (const other of restoredOps(others)) {
      for (const kind of pairKindsOf(op, other)) kinds.add(kind);
    }
  return kinds;
};

// Operation kinds with the fields that decide a typing pair.
const describeOps = (ops: readonly DocumentOp[]): string =>
  ops
    .map((op) => {
      switch (op.type) {
        case DOCUMENT_OP_TYPES.JOIN_INLINE:
          return `joinInline@${String(op.at.offset)}/${String(op.depth)}${op.ifAlike === true ? "/seam" : ""}`;
        case DOCUMENT_OP_TYPES.SPLIT_INLINE:
          return `splitInline@${String(op.at.offset)}/${String(op.depth)}`;
        case DOCUMENT_OP_TYPES.INSERT_CONTENT:
          return `insertContent@${String(op.at.offset)}${op.revision === undefined ? "" : "/tracked"}`;
        case DOCUMENT_OP_TYPES.DELETE_RANGE:
          return `deleteRange@${String(op.from.offset)}-${String(op.to.offset)}${op.revision === undefined ? "" : "/tracked"}`;
        default:
          return op.type;
      }
    })
    .join(", ");

// The tail batch a refused batch could not be rebased over, else the whole tail.
/**
 * Refusals of a restoration and an edit of its paragraph other than by its
 * span: the block footprint alone, or an edit the paragraph does not take
 * alone.
 */
const notBySpan = (message: string): boolean =>
  message ===
    "A concurrent operation changed a paragraph this operation addresses." ||
  message.startsWith(
    "A restored paragraph does not take a concurrent edit alone",
  );

/** The paragraphs a restoration rewrites. */
const restoredParagraphs = (op: DocumentOp) => {
  if (op.type === DOCUMENT_OP_TYPES.REPLACE_INLINE) return [op];
  if (op.type === DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE)
    return op.expected.anchors;
  return [];
};

/** Where a positional edit of one paragraph edits. */
const editedAt = (op: DocumentOp) => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
      return op.at;
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      return isInlineInsertion(op) ? op.at : undefined;
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return sameParagraph(op.from, op.to) ? op.from : undefined;
    default:
      return undefined;
  }
};

/** Whether a refusal names a restoration and a positional edit. */
const namesRestorePair = (reason: {
  opType?: string;
  overType?: string;
}): boolean => {
  const restorations: ReadonlySet<string> = new Set([
    DOCUMENT_OP_TYPES.REPLACE_INLINE,
    DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE,
  ]);
  const named = [reason.opType, reason.overType];
  return (
    named.some((type) => type !== undefined && restorations.has(type)) &&
    named.some((type) => type !== undefined && !restorations.has(type))
  );
};

type RestorePairsOptions = {
  mine: readonly DocumentOp[];
  theirs: readonly DocumentOp[];
  reason: Pick<BatchRejection, "opType" | "overType">;
};

/** The refused restoration/positional-edit pair among two operation lists. */
const restorePairs = ({
  mine,
  theirs,
  reason,
}: RestorePairsOptions): string[] =>
  [
    ...mine.flatMap((op) => theirs.map((other) => [op, other] as const)),
    ...theirs.flatMap((op) => mine.map((other) => [op, other] as const)),
  ]
    .filter(([restoration, edit]) => {
      const named =
        (restoration.type === reason.opType && edit.type === reason.overType) ||
        (restoration.type === reason.overType && edit.type === reason.opType);
      if (!named) return false;
      const at = editedAt(edit);
      return (
        at !== undefined &&
        restoredParagraphs(restoration).some((paragraph) =>
          sameParagraph(paragraph, at),
        )
      );
    })
    .map(([restoration, edit]) => `${restoration.type} and ${edit.type}`);

const isTrackedDeletion = (op: DocumentOp): op is DeleteRangeOp =>
  op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && op.revision !== undefined;

// Whether the batch and its tail hold tracked deletions of one paragraph.
const meetsTrackedDeletion = (
  batch: DocumentBatch,
  tail: readonly SequencedBatch[],
): boolean =>
  batch.ops.some(
    (op) =>
      isTrackedDeletion(op) &&
      tail.some(({ ops }) =>
        ops.some(
          (other) =>
            isTrackedDeletion(other) && sameParagraph(op.from, other.from),
        ),
      ),
  );

/** Each direct deletion's gap in the document after the entire replay. */
const deletionGaps = (batches: readonly SequencedBatch[]): TextPosition[] => {
  const gaps: TextPosition[] = [];
  for (const [index, entry] of batches.entries()) {
    for (const [at, op] of entry.ops.entries()) {
      if (op.type !== DOCUMENT_OP_TYPES.DELETE_RANGE || op.revision) continue;
      const remainder = {
        ...entry,
        ops: entry.ops.slice(at + 1),
        effects: entry.effects?.slice(at + 1) ?? [],
      };
      const gap = transformPosition(op.from, [
        remainder,
        ...batches.slice(index + 1),
      ]);
      if (gap !== undefined) gaps.push(gap);
    }
  }
  return gaps;
};

/**
 * Apply `batch` where it was authored, then each tail batch rebased over it:
 * the result must be the authority's. Undefined when a step of that order is
 * refused, which leaves nothing to compare.
 */
type CommutesOptions = {
  history: readonly Document[];
  batch: DocumentBatch;
  tail: readonly SequencedBatch[];
  result: Document;
  kernel: SequencingKernel;
};

const commutes = ({
  history,
  batch,
  tail,
  result,
  kernel,
}: CommutesOptions): boolean | undefined => {
  const base = history.at(batch.baseRev);
  if (base === undefined) return undefined;
  const first = kernel.applyBatch(base, batch.ops);
  if (first.isErr()) return undefined;
  let document = first.value.document;
  let mine: SequencedBatch = {
    ...batch,
    revision: batch.baseRev + 1,
    effects: first.value.effects,
  };
  // What each side joined, which a sequencer measures and hands over too.
  let mineAbsorbed = first.value.absorbedRevisions;
  const opposite: SequencedBatch[] = [];
  for (const remote of tail) {
    const moved = kernel.transformBatch(remote, [mine], {
      order: "before",
      absorbedRevisions: [mineAbsorbed],
    });
    if (moved.isErr()) return undefined;
    const applied = kernel.applyBatch(document, moved.value.ops);
    if (applied.isErr()) return undefined;
    document = applied.value.document;
    opposite.push({
      ...moved.value,
      revision: remote.revision + 1,
      effects: applied.value.effects,
    });
    const before = history.at(remote.revision - 1);
    const at = history.at(remote.revision);
    if (before === undefined || at === undefined) return undefined;
    const theirs = kernel.applyBatch(before, remote.ops);
    if (theirs.isErr()) return undefined;
    const next = kernel.transformBatch(mine, [remote], {
      absorbedRevisions: [theirs.value.absorbedRevisions],
    });
    if (next.isErr()) return undefined;
    const placed = kernel.applyBatch(at, next.value.ops);
    if (placed.isErr()) return undefined;
    mine = {
      ...next.value,
      revision: remote.revision + 1,
      effects: placed.value.effects,
    };
    mineAbsorbed = placed.value.absorbedRevisions;
  }
  if (equalForStaleness(document, result)) return true;
  // A direct deletion can expose a different neighbour to typed text
  // (sequencing/README.md, Inline insertions). Replay only the typing's
  // conditional join at the deletion gap in the order that deleted last.
  // All other cuts, formatting and identities must still match exactly.
  const joinsAfterDeletion = (
    typing: readonly DocumentOp[],
    gaps: readonly TextPosition[],
    deletedLast: Document,
    typedLast: Document,
  ): boolean => {
    const insertions = typing.filter(isInlineInsertion);
    const joins = typing.filter(
      (op) =>
        op.type === DOCUMENT_OP_TYPES.JOIN_INLINE &&
        op.ifAlike === true &&
        insertions.some(
          (insert) =>
            !insert.revision &&
            sameParagraph(insert.at, op.at) &&
            (op.at.offset === insert.at.offset ||
              op.at.offset === insert.at.offset + insertionWidth(insert)),
        ) &&
        gaps.some(
          (gap) =>
            sameParagraph(op.at, gap) &&
            op.at.offset === gap.offset &&
            (op.at.zeroWidthBefore ?? 0) === (gap.zeroWidthBefore ?? 0),
        ),
    );
    if (joins.length === 0) return false;
    const joined = kernel.applyBatch(deletedLast, joins);
    return joined.isOk() && equalForStaleness(joined.value.document, typedLast);
  };
  return (
    joinsAfterDeletion(mine.ops, deletionGaps(opposite), document, result) ||
    joinsAfterDeletion(
      opposite.at(-1)?.ops ?? [],
      deletionGaps([mine]),
      result,
      document,
    )
  );
};

const simulateUnder = (
  harness: Harness,
  [peers, steps]: readonly [number, readonly Step[]],
): Outcome => {
  const { kernel } = harness;
  const base = canonicalBase();
  const sequencer = sequencerOver(base, { kernel });
  const history: Document[] = [base];
  const team: Peer[] = Array.from({ length: peers }, (_, index) => {
    const actor = `actor-${index}`;
    const granted = sequencer.grantIdLease(actor);
    if (granted.isErr()) throw granted.error;
    return {
      author: {
        actor,
        tag: String(index),
        lease: granted.value,
        allocate: createEditorIntentIdAllocator(),
      },
      client: clientOver(base, kernel),
      observer: clientOver(base, kernel),
      acknowledged: new Set(),
      undo: undefined,
    };
  });
  const outcome: Outcome = {
    enqueued: [],
    sequenced: [],
    rejected: [],
    dropped: [],
    documents: [],
    authority: base,
    rebased: 0,
    proven: 0,
    scopedRebased: 0,
    commentRebased: 0,
    diverged: [],
    trackedPairs: 0,
    pairs: noPairs(),
    typingRefusals: [],
    identifiedTypingRefusals: [],
    trackedOrder: noTrackedOrder(),
    trackedRefusals: [],
    restoreRefusals: [],
    independentDrops: [],
    replaced: noTally(),
    rebasedChanges: noTally(),
    resubmitted: 0,
  };
  const delivery: Delivery[] = [];
  // The batch each peer last submitted, which a reconnection submits again.
  const inFlight = new Map<number, DocumentBatch>();
  let serial = 10;
  // The paragraphs each batch changed where it was made, which its
  // operations need not name: a decision names only its revisions.
  const changedBy = new Map<string, string[]>();

  const enqueue = (peer: Peer, ops: readonly DocumentOp[]): void => {
    const before = peer.client.document;
    const batch: DocumentBatch = {
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: `edit-${serial++}`,
      actor: peer.author.actor,
      baseRev: peer.client.headRev,
      ops,
    };
    // Every compiled edit and every undo crosses the wire.
    const sent = validateDocumentBatch(wire(batch));
    if (sent.isErr())
      throw new Error(
        `${ops.map(({ type }) => type).join(", ")} is not sendable: ${sent.error.message}`,
      );
    const queued = peer.client.enqueue(wire(batch));
    const observed = peer.observer.enqueue(wire(batch));
    expect(observed.isOk()).toBe(queued.isOk());
    // A stale undo is dropped here, never forced.
    if (queued.isErr()) {
      expect(queued.error.reason).toBe(
        BATCH_REJECTION_REASONS.INVALID_OPERATION,
      );
      return;
    }
    outcome.enqueued.push(batch.opId);
    const applied = kernel.applyBatch(before, queued.value.ops);
    peer.undo = applied.isOk() ? applied.value.inverse : undefined;
    if (applied.isOk())
      changedBy.set(batch.opId, dependenciesIn(applied.value.effects));
    const minted = introducedIds(
      leasedIdCensus(before),
      leasedIdCensus(peer.client.document),
    );
    const lease = peer.author.lease;
    if (lease !== undefined)
      peer.author = { ...peer.author, lease: trimIdLease(lease, minted) };
  };

  const submit = (index: number): void => {
    const peer = team.at(index);
    const batch = peer?.client.nextSubmission();
    expect(peer?.observer.nextSubmission()).toEqual(batch);
    if (batch === undefined) return;
    const tail = sequencer.broadcasts.slice(batch.baseRev);
    const result = sequencer.submit(wire(batch));
    inFlight.set(index, batch);
    delivery.push({ peer: index, type: "result", result });
    if (result.type === "reject") {
      outcome.rejected.push(result.reason.reason);
      const { opType, overType } = result.reason;
      // Two typings refuse each other only through their insertions and
      // seam joins; another operation of the batch may refuse instead.
      const typingPair = [result.reason.opType, result.reason.overType].every(
        (type) =>
          type === DOCUMENT_OP_TYPES.INSERT_CONTENT ||
          type === DOCUMENT_OP_TYPES.JOIN_INLINE,
      );
      const {
        local,
        remote: refusing,
        tracked,
      } = refusalContext({
        batch,
        tail,
        kernel,
      });
      const atRefusal = restoredOps(local);
      const remoteOps = restoredOps(refusing);
      if (notBySpan(result.reason.message) && namesRestorePair(result.reason))
        outcome.restoreRefusals.push(
          ...restorePairs({
            mine: atRefusal,
            theirs: remoteOps,
            reason: result.reason,
          }).map((pair) => `refused: ${pair}: ${result.reason.message}`),
        );
      // No declared tracked pair is refused: the authority's order decides.
      // An inverse keeps its preconditions, which refuse by their own rule,
      // an insertion against a deletion's range is the typing and deletion
      // class, and a hard inline split or join (rejoining or cutting a
      // record exactly) the record cutting class, each with rules of its own.
      // A direct deletion overlapping a tracked one that supplies revision
      // ids refuses in both orders, outside the policy. The refusal names
      // operation types only: when an excluded operation or pair of a named
      // type is among them, it may be the one refused.
      const named = (op: DocumentOp, other: DocumentOp): boolean =>
        (op.type === opType && other.type === overType) ||
        (op.type === overType && other.type === opType);
      const excluded = (op: DocumentOp): boolean =>
        holdsPreconditions(op) || cutsRecordsExactly(op);
      if (tracked !== undefined) {
        const trackedLocal = restoredOps(tracked.local);
        const over = restoreDocumentOp(tracked.op).unwrap();
        const source = history.at(tracked.revision - 1);
        const refusalSource =
          source === undefined
            ? undefined
            : kernel.applyBatch(source, tracked.prefix).unwrap().document;
        const ambiguous =
          [...trackedLocal, over].some(
            (op) =>
              (op.type === opType || op.type === overType) && excluded(op),
          ) ||
          trackedLocal.some(
            (op) =>
              named(op, over) &&
              trackedTransform.fragmentedDeletionOverlap(op, over),
          );
        for (const op of ambiguous ? [] : trackedLocal) {
          const kind = harness.trackedOrderPair(op, over, refusalSource);
          if (
            kind !== undefined &&
            named(op, over) &&
            !insertionAgainstDeletion(op, over)
          )
            outcome.trackedRefusals.push(
              `${kind}: ${String(opType)} over ${String(overType)}: ${result.reason.message} (${describeOps(batch.ops)} over ${describeOps(refusing)})`,
            );
        }
      }
      // An edit that cuts an identified record (a revision or a content
      // control) at the shared point, or joins its pieces again, would give
      // the record's second half the id of whichever applied first.
      const identified =
        result.reason.message.includes("identified record") ||
        [...batch.ops, ...refusing].some(
          (op) =>
            op.type === DOCUMENT_OP_TYPES.JOIN_INLINE && op.ifAlike !== true,
        );
      for (const kind of pairKinds(batch.ops, refusing)) {
        if (kind === "typingTyping" && !typingPair) continue;
        outcome.pairs[kind].refused += 1;
        if (kind !== "typingTyping") continue;
        const described = `${String(result.reason.opType)} over ${String(result.reason.overType)}: ${result.reason.message} (${describeOps(batch.ops)} over ${describeOps(refusing)})`;
        if (identified) outcome.identifiedTypingRefusals.push(described);
        else outcome.typingRefusals.push(described);
      }
      return;
    }
    history.push(sequencer.document);
    if (tail.length > 0) {
      outcome.rebased += 1;
      for (const kind of pairKinds(
        batch.ops,
        tail.flatMap(({ ops }) => ops),
      ))
        outcome.pairs[kind].accepted += 1;
      if (
        [batch, ...tail].some(({ ops }) => ops.some((op) => isBlockScoped(op)))
      )
        outcome.scopedRebased += 1;
      if ([batch, ...tail].some(({ ops }) => ops.some((op) => isCommentOp(op))))
        outcome.commentRebased += 1;
      if (meetsTrackedDeletion(batch, tail)) outcome.trackedPairs += 1;
      const proven = commutes({
        history,
        batch,
        tail,
        result: sequencer.document,
        kernel,
      });
      if (proven === true) outcome.proven += 1;
      if (proven === false) {
        // Only a declared tracked pair may record other cuts, or leave
        // shared content to another deletion, in the other order; every
        // peer still reaches the authority's document by replay.
        const declared = declaredOver({ batch, tail, history, harness });
        if (declared.size === 0) outcome.diverged.push(batch.opId);
        for (const kind of declared) outcome.trackedOrder[kind] += 1;
      }
    }
    const broadcast = sequencer.broadcasts.at(-1);
    if (broadcast === undefined) return;
    for (let target = 0; target < peers; target += 1)
      delivery.push({
        peer: target,
        type: "broadcast",
        batch: wire(broadcast),
      });
  };

  type QueuedDependency = {
    opId: string;
    dependencies: string[];
    positional: boolean;
  };
  type RecordDropsOptions = {
    client: ReturnType<typeof createClient>;
    event: Delivery;
    noticed: number;
    queued: QueuedDependency[];
  };
  const recordDrops = ({
    client,
    event,
    noticed,
    queued,
  }: RecordDropsOptions): void => {
    if (event.type === "broadcast")
      for (const notice of client.notices.slice(noticed))
        if (notBySpan(notice.reason.message) && namesRestorePair(notice.reason))
          outcome.restoreRefusals.push(
            ...restorePairs({
              mine: restoredOps(notice.ops),
              theirs: restoredOps(event.batch.ops),
              reason: notice.reason,
            }).map((pair) => `dropped: ${pair}: ${notice.reason.message}`),
          );
    // The first batch an answer drops failed against the remote or rejected
    // batch itself. A later one depends on what dropped it: it shares a
    // paragraph (named or changed) or a tracked change with the remote or
    // rejected batch, or
    // with a pending batch before it: a dropped one, or a kept one the
    // remote batch may not carry past, when the batches after it cross its
    // inverse. Block-scoped operations depend on parts, tables and numbering
    // a value's names do not show, so the check covers answers where every
    // batch involved edits by position only.
    const remotePositional =
      event.type === "broadcast"
        ? event.batch.ops.every((op) => !isBlockScoped(op))
        : true;
    const rejected = client.notices.at(noticed);
    const cause = new Set(
      event.type === "broadcast"
        ? dependenciesIn(event.batch)
        : [
            ...dependenciesIn(rejected?.ops),
            ...(changedBy.get(rejected?.opId ?? "") ?? []),
          ],
    );
    for (const [index, notice] of client.notices.slice(noticed).entries()) {
      const touched = [
        ...dependenciesIn(notice.ops),
        ...(changedBy.get(notice.opId) ?? []),
      ];
      const ahead = queued.slice(
        0,
        Math.max(
          0,
          queued.findIndex(({ opId }) => opId === notice.opId),
        ),
      );
      const earlier = new Set(
        ahead.flatMap(({ dependencies }) => dependencies),
      );
      if (
        index > 0 &&
        remotePositional &&
        ahead.every(({ positional }) => positional) &&
        notice.ops.every((op) => !isBlockScoped(op)) &&
        touched.length > 0 &&
        touched.every((id) => !cause.has(id) && !earlier.has(id))
      )
        outcome.independentDrops.push(
          `${notice.opId} (${describeOps(notice.ops)}) dropped by ${event.type === "broadcast" ? describeOps(event.batch.ops) : "a rejection"}: ${notice.reason.message}`,
        );
      for (const id of touched) cause.add(id);
    }
  };

  // A broadcast may release several buffered revisions. The observer uses
  // the actual client owner one revision at a time to retain each notice's
  // cause and its full unreplayed prefix, without reconstructing rebase semantics.
  // Defer acknowledgements on this observer: public pending hides acknowledged
  // entries, but their inverses still take part until the authoritative broadcast.
  // Track delivered acknowledgements only to compare the public pending view.
  const observeAnswer = (peer: Peer, event: Delivery): void => {
    const observe = (answer: Delivery): void => {
      const noticed = peer.observer.notices.length;
      const queued = peer.observer.pending.map(({ opId, ops }) => ({
        opId,
        dependencies: [...dependenciesIn(ops), ...(changedBy.get(opId) ?? [])],
        positional: ops.every((op) => !isBlockScoped(op)),
      }));
      switch (answer.type) {
        case "broadcast": {
          const received = peer.observer.receiveBroadcast(wire(answer.batch));
          if (received.isErr()) throw received.error;
          break;
        }
        case "result":
          if (answer.result.type === "ack")
            peer.acknowledged.add(answer.result.opId);
          else peer.observer.receiveReject(answer.result);
          break;
        default: {
          const exhaustive: never = answer;
          return exhaustive;
        }
      }
      recordDrops({ client: peer.observer, event: answer, noticed, queued });
    };
    if (event.type === "broadcast") {
      const from = peer.observer.headRev;
      const to = peer.client.headRev;
      for (let revision = from + 1; revision <= to; revision += 1) {
        const batch = sequencer.broadcasts.at(revision - 1);
        if (batch === undefined)
          return panic(
            "A drained revision must exist in the authoritative journal.",
          );
        observe({ peer: event.peer, type: "broadcast", batch });
      }
    } else observe(event);
    expect(peer.observer.headRev).toBe(peer.client.headRev);
    expect(
      equalForStaleness(peer.observer.document, peer.client.document),
    ).toBe(true);
    expect(
      peer.observer.pending.filter(({ opId }) => !peer.acknowledged.has(opId)),
    ).toEqual([...peer.client.pending]);
    const facts = (client: ReturnType<typeof createClient>) =>
      client.notices.map(({ reason, ...notice }) => ({
        ...notice,
        reason: { ...reason, stack: undefined },
      }));
    expect(facts(peer.observer)).toEqual(facts(peer.client));
  };

  const deliver = (seed: number): void => {
    const event = delivery.splice(seed % delivery.length, 1).at(0);
    const peer = event === undefined ? undefined : team.at(event.peer);
    if (event === undefined || peer === undefined) return;
    const before = peer.client.document;
    const pending = peer.client.pending.flatMap(({ ops }) => ops);
    let changes: readonly ClientDocumentChange[];
    if (event.type === "broadcast") {
      const received = peer.client.receiveBroadcast(event.batch);
      if (received.isErr()) throw received.error;
      changes = received.value;
    } else if (event.result.type === "ack") {
      peer.client.receiveAck(event.result);
      changes = [];
    } else changes = peer.client.receiveReject(event.result);
    observeAnswer(peer, event);
    // Every change takes the peer's document exactly where the client is:
    // a rebased one is never trusted short of it.
    let document = before;
    for (const change of changes) {
      // An answer may bring several revisions: each change, and its
      // moves, apply where the one before it left the document.
      if (change.type === "replaced" && change.moves !== undefined) {
        const moved = foldBatches(document, change.moves, kernel.applyBatch);
        if (moved.isErr())
          throw new Error(
            `A replacement's moves do not apply where it does: ${moved.error.message}`,
          );
      }
      // A change's batches settle at their own ends: they apply only
      // folded in turn.
      const applied = foldBatches(document, change.batches, kernel.applyBatch);
      if (applied.isErr()) throw applied.error;
      document = applied.value.document;
    }
    if (!equalForStaleness(document, peer.client.document))
      throw new Error(
        `The ${changes.map(({ type }) => type).join(", ")} change of ${event.type === "broadcast" ? event.batch.opId : event.result.opId} leaves another document than the client's, first at ${JSON.stringify(differenceAt(document, peer.client.document, "document"))}`,
      );
    if (event.type !== "broadcast" || pending.length === 0) return;
    const kinds = [...pairKinds(pending, event.batch.ops)];
    for (const change of changes) {
      const tally =
        change.type === "replaced" ? outcome.replaced : outcome.rebasedChanges;
      if (kinds.length === 0) tally.other += 1;
      for (const kind of kinds) tally[kind] += 1;
    }
  };

  // The connection drops before the answer arrives: the answer is lost and
  // the batch is submitted again under its operation id, which the
  // sequencer answers as it did the first time.
  const reconnect = (index: number): void => {
    const peer = team.at(index);
    const batch = inFlight.get(index);
    if (peer === undefined || batch === undefined) return;
    if (!peer.client.pending.some(({ opId }) => opId === batch.opId)) return;
    for (let at = delivery.length - 1; at >= 0; at -= 1) {
      const event = delivery[at];
      if (
        event?.type === "result" &&
        event.peer === index &&
        event.result.opId === batch.opId
      )
        delivery.splice(at, 1);
    }
    const result = sequencer.submit(wire(batch));
    outcome.resubmitted += 1;
    delivery.push({ peer: index, type: "result", result });
  };

  for (const step of steps) {
    if (step.type === "deliver") {
      if (delivery.length > 0) deliver(step.seed);
      continue;
    }
    const index = step.peer % peers;
    const peer = team.at(index);
    if (peer === undefined) continue;
    if (step.type === "submit") {
      submit(index);
      continue;
    }
    if (step.type === "reconnect") {
      reconnect(index);
      continue;
    }
    if (step.type === "undo") {
      if (peer.undo !== undefined && peer.undo.length > 0)
        enqueue(peer, peer.undo);
      peer.undo = undefined;
      continue;
    }
    const ops = compileCanonicalEdit(
      peer.client.document,
      peer.author,
      step.seed,
      serial,
    );
    if (ops !== undefined && ops.length > 0) enqueue(peer, ops);
  }
  let rounds = 0;
  while (
    delivery.length > 0 ||
    team.some(({ client }) => client.pending.length > 0)
  ) {
    expect(rounds++).toBeLessThan(10_000);
    for (let index = 0; index < peers; index += 1) submit(index);
    if (delivery.length > 0) deliver(rounds * 7919);
  }
  return {
    ...outcome,
    sequenced: sequencer.broadcasts.map(({ opId }) => opId),
    dropped: team.flatMap(({ client }) =>
      client.notices.map(({ opId }) => opId),
    ),
    documents: team.map(({ client }) => client.document),
    authority: sequencer.document,
  };
};

const simulate = (peers: number, steps: readonly Step[]): Outcome =>
  simulateUnder(HONEST, [peers, steps]);

const stepArbitrary = (
  peers: number,
  seeds: fc.Arbitrary<EditSeed> = editSeedArbitrary,
  undo = true,
  reconnect = false,
): fc.Arbitrary<Step> => {
  const peer = fc.nat({ max: peers - 1 });
  const editStep = {
    weight: 5,
    arbitrary: fc.record({
      type: fc.constant("edit" as const),
      peer,
      seed: seeds,
    }),
  };
  const undoStep = {
    weight: 1,
    arbitrary: fc.record({ type: fc.constant("undo" as const), peer }),
  };
  const submitStep = {
    weight: 2,
    arbitrary: fc.record({ type: fc.constant("submit" as const), peer }),
  };
  const deliverStep = {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      seed: fc.nat({ max: 100_000 }),
    }),
  };
  const reconnectStep = {
    weight: 1,
    arbitrary: fc.record({ type: fc.constant("reconnect" as const), peer }),
  };
  return fc.oneof(
    editStep,
    ...(undo ? [undoStep] : []),
    submitStep,
    deliverStep,
    ...(reconnect ? [reconnectStep] : []),
  );
};

type Scenario = [number, Step[]];

const scenarioArbitrary = (
  seeds?: fc.Arbitrary<EditSeed>,
  undo?: boolean,
  reconnect?: boolean,
): fc.Arbitrary<Scenario> =>
  fc.integer({ min: 3, max: 4 }).chain((peers) =>
    fc.tuple(
      fc.constant(peers),
      fc.array(stepArbitrary(peers, seeds, undo, reconnect), {
        minLength: 8,
        maxLength: 30,
      }),
    ),
  );

/** Edits of the body's first paragraph, at the same and nearby offsets. */
const focusedSeeds = (
  kinds: readonly [EditKind, ...EditKind[]],
  suggest: fc.Arbitrary<boolean>,
): fc.Arbitrary<EditSeed> =>
  fc.record({
    kind: fc.constantFrom(...kinds),
    a: fc.nat({ max: 24 }),
    b: fc.nat({ max: 100_000 }),
    suggest,
    focus: fc.constant(true as const),
  });

/** Typing and inserted atoms only, as an author typing directly does. */
const typingScenarioArbitrary = scenarioArbitrary(
  focusedSeeds(["type", "type", "tab"], fc.constant(false)),
  false,
);

/** Typing among formats, erases, comments and replies in one paragraph. */
const sameParagraphScenarioArbitrary = scenarioArbitrary(
  focusedSeeds(
    [
      "type",
      "type",
      "type",
      "tab",
      "erase",
      "replace",
      "format",
      "comment",
      "pointComment",
      "reply",
      "reply",
    ],
    fc.boolean(),
  ),
);

/**
 * Suggesting and direct typing, erases, replacements and formats in one
 * paragraph, mostly suggesting, with lost answers submitted again. A format
 * at a tracked change's edge is pinned (`formatAcrossSuggestedErase`).
 */
const trackedScenarioArbitrary = scenarioArbitrary(
  focusedSeeds(
    ["type", "type", "erase", "erase", "replace", "tab", "format"],
    fc.constantFrom(true, true, false),
  ),
  true,
  true,
);

const bytes = async (document: Document): Promise<Uint8Array> =>
  new Uint8Array(await serializeDocumentToDocx(document));

type Counts = {
  rebased: number;
  proven: number;
  scopedRebased: number;
  commentRebased: number;
  trackedPairs: number;
  pairs: PairCounts;
  /** Why two typings refused each other: the pair's types and message. */
  typingRefusals: string[];
  /** Typing pairs refused because one side cuts or rejoins an identified record. */
  identifiedTypingRefusals: string[];
  trackedOrder: Record<trackedTransform.TrackedOrderPair, number>;
  replaced: Tally;
  rebasedChanges: Tally;
  resubmitted: number;
};

const noCounts = (): Counts => ({
  rebased: 0,
  proven: 0,
  scopedRebased: 0,
  commentRebased: 0,
  trackedPairs: 0,
  pairs: noPairs(),
  typingRefusals: [],
  identifiedTypingRefusals: [],
  trackedOrder: noTrackedOrder(),
  replaced: noTally(),
  rebasedChanges: noTally(),
  resubmitted: 0,
});

/** The convergence property over a harness, production's or a broken one. */
const convergenceOver =
  (harness: Harness) =>
  (
    counts: Counts = noCounts(),
    scenarios: fc.Arbitrary<Scenario> = scenarioArbitrary(),
    // Whether every edit must be accepted, rather than refused with a type.
    acceptAll = false,
  ) =>
    fc.property(scenarios, async ([peers, steps]) => {
      const outcome = simulateUnder(harness, [peers, steps]);
      counts.rebased += outcome.rebased;
      counts.proven += outcome.proven;
      counts.scopedRebased += outcome.scopedRebased;
      counts.commentRebased += outcome.commentRebased;
      counts.trackedPairs += outcome.trackedPairs;
      for (const kind of PAIR_KINDS) {
        counts.pairs[kind].accepted += outcome.pairs[kind].accepted;
        counts.pairs[kind].refused += outcome.pairs[kind].refused;
      }
      counts.typingRefusals.push(...outcome.typingRefusals);
      counts.identifiedTypingRefusals.push(...outcome.identifiedTypingRefusals);
      for (const kind of TRACKED_ORDER_KINDS)
        counts.trackedOrder[kind] += outcome.trackedOrder[kind];
      for (const kind of [...PAIR_KINDS, "other"] as const) {
        counts.replaced[kind] += outcome.replaced[kind];
        counts.rebasedChanges[kind] += outcome.rebasedChanges[kind];
      }
      counts.resubmitted += outcome.resubmitted;
      // No declared tracked pair is refused.
      expect(outcome.trackedRefusals).toEqual([]);
      // A restoration meets an edit of its paragraph by its span alone.
      expect(outcome.restoreRefusals).toEqual([]);
      // A dropped batch takes with it only the batches that depend on it.
      expect(outcome.independentDrops).toEqual([]);
      // Every refusal is typed, and none is a wire, base or lease failure.
      expect(
        outcome.rejected.filter((reason) => FORBIDDEN.has(reason)),
      ).toEqual([]);
      if (acceptAll) {
        expect(outcome.rejected).toEqual([]);
        expect(outcome.dropped).toEqual([]);
      }
      // Concurrent batches the authority accepted commute with what they were
      // rebased over: the transform never accepts a pair it maps wrongly.
      if (outcome.diverged.length > 0)
        throw new Error(
          `Accepted batches do not commute with their tail: ${outcome.diverged.join(", ")}`,
        );
      // No acknowledged edit is lost, and no edit vanishes unreported.
      expect(new Set(outcome.sequenced).size).toBe(outcome.sequenced.length);
      expect([...outcome.sequenced, ...outcome.dropped].toSorted()).toEqual(
        outcome.enqueued.toSorted(),
      );
      const authority = await bytes(outcome.authority);
      for (const document of outcome.documents) {
        expect(equalForStaleness(document, outcome.authority)).toBe(true);
        expect(await bytes(document)).toEqual(authority);
      }
    });

const convergence = convergenceOver(HONEST);

const edit = (peer: number, seed: Omit<EditSeed, "suggest">): Step => ({
  type: "edit",
  peer,
  seed: { ...seed, suggest: false },
});

/** Three peers restructure one table at once: rows at different indexes. */
const concurrentRows: Scenario = [
  3,
  [
    edit(0, { kind: "insertRow", a: 1, b: 0 }),
    edit(1, { kind: "insertRow", a: 2, b: 3 }),
    edit(2, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "submit", peer: 1 },
    { type: "submit", peer: 2 },
  ],
];

// The queue drains in order: every answer and broadcast reaches its peer.
const drain = (count: number): Step[] =>
  Array.from({ length: count }, () => ({ type: "deliver", seed: 0 }));

/**
 * A comment on the first paragraph's fourth character while another peer
 * erases its first: the comment's range moves back by one.
 */
const commentOverErase: Scenario = [
  3,
  [
    edit(0, { kind: "erase", a: 0, b: 0 }),
    edit(1, { kind: "comment", a: 24, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "submit", peer: 1 },
  ],
];

/**
 * One thread, seen by every peer, then replied to, resolved and edited at
 * once: the three commute.
 */
const concurrentThread: Scenario = [
  3,
  [
    edit(0, { kind: "comment", a: 24, b: 0 }),
    { type: "submit", peer: 0 },
    ...drain(4),
    edit(1, { kind: "reply", a: 0, b: 0 }),
    edit(2, { kind: "resolveComment", a: 0, b: 0 }),
    edit(0, { kind: "editComment", a: 0, b: 0 }),
    { type: "submit", peer: 1 },
    { type: "submit", peer: 2 },
    { type: "submit", peer: 0 },
  ],
];

/** A thread deleted while another peer resolves it: the later one refuses. */
const deleteAgainstResolve: Scenario = [
  3,
  [
    edit(0, { kind: "pointComment", a: 36, b: 0 }),
    { type: "submit", peer: 0 },
    ...drain(4),
    edit(1, { kind: "deleteComment", a: 0, b: 0 }),
    edit(2, { kind: "resolveComment", a: 0, b: 0 }),
    { type: "undo", peer: 1 },
    { type: "submit", peer: 1 },
    { type: "submit", peer: 2 },
  ],
];

/**
 * Two suggesting peers erase one character each in the fifth body
 * paragraph, the second ending where the first starts: the tracked
 * deletions are adjacent, and whichever wraps first records the cut between
 * them.
 */
const adjacentSuggestedErases: Scenario = [
  4,
  [
    {
      type: "edit",
      peer: 0,
      seed: { kind: "erase", a: 47_038, b: 0, suggest: true },
    },
    {
      type: "edit",
      peer: 1,
      seed: { kind: "erase", a: 83_446, b: 0, suggest: true },
    },
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "undo", peer: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
  ],
];

/** A suggesting erase of the body's first paragraph from `a`. */
const suggestedErase = (
  peer: number,
  seed: Omit<EditSeed, "kind" | "focus" | "suggest">,
): Step => ({
  type: "edit",
  peer,
  seed: { ...seed, kind: "erase", suggest: true, focus: true },
});

const submitAll: Step[] = [0, 1, 2].map((peer) => ({ type: "submit", peer }));

/**
 * Concurrent erases in the first paragraph, each phase drained before the
 * next: a tracked deletion of 2..5 with one nested in it (3..4) and one
 * adjacent to it (5..7); the same range twice (10..12) beside a separate one
 * (14..15); a tracked deletion of 6..9 with a direct one nested in it (7..8).
 */
const concurrentSuggestedErases: Scenario = [
  3,
  [
    suggestedErase(0, { a: 2, b: 2 }),
    suggestedErase(1, { a: 3, b: 0 }),
    suggestedErase(2, { a: 5, b: 1 }),
    ...submitAll,
    ...drain(24),
    suggestedErase(0, { a: 10, b: 1 }),
    suggestedErase(1, { a: 10, b: 1 }),
    suggestedErase(2, { a: 14, b: 0 }),
    ...submitAll,
    ...drain(24),
    suggestedErase(0, { a: 6, b: 2 }),
    {
      type: "edit",
      peer: 1,
      seed: { kind: "erase", a: 7, b: 0, suggest: false, focus: true },
    },
    ...submitAll,
  ],
];

/** An edit of the body's first paragraph at `a`. */
const focused = (
  peer: number,
  seed: Omit<EditSeed, "focus" | "suggest">,
): Step => ({
  type: "edit",
  peer,
  seed: { ...seed, suggest: false, focus: true },
});

/**
 * Three peers in the first paragraph ("Paragraph 0 text"), each phase
 * concurrent and drained before the next:
 * 1. typing at one offset (4, twice) and the next one (5);
 * 2. typing at 8 inside a concurrent format of 6..9, beside a concurrent
 *    deletion of 9..11 that the format ends against;
 * 3. a comment over the text typed in phase 1 (4..6), with typing inside it
 *    (5) and after its reference (8);
 * 4. two replies to that comment.
 */
const sameParagraphTyping: Scenario = [
  3,
  [
    focused(0, { kind: "type", a: 4, b: 0 }),
    focused(1, { kind: "type", a: 4, b: 1 }),
    focused(2, { kind: "type", a: 5, b: 0 }),
    ...submitAll,
    ...drain(24),
    focused(2, { kind: "type", a: 8, b: 1 }),
    focused(0, { kind: "format", a: 6, b: 2 }),
    focused(1, { kind: "erase", a: 9, b: 1 }),
    { type: "submit", peer: 2 },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 1 },
    ...drain(24),
    focused(0, { kind: "comment", a: 4, b: 1 }),
    focused(1, { kind: "type", a: 5, b: 0 }),
    focused(2, { kind: "type", a: 8, b: 0 }),
    ...submitAll,
    ...drain(24),
    focused(1, { kind: "reply", a: 0, b: 0 }),
    focused(2, { kind: "reply", a: 0, b: 0 }),
    { type: "submit", peer: 1 },
    { type: "submit", peer: 2 },
  ],
];
const SAME_PARAGRAPH_EDITS = sameParagraphTyping[1].filter(
  ({ type }) => type === "edit",
).length;

/**
 * A suggesting erase of 2..4 in the first paragraph while another peer
 * formats 3..6: the format cuts the run inside the tracked range, which
 * decides whether one record ran across all of it.
 */
const formatAcrossSuggestedErase: Scenario = [
  3,
  [
    suggestedErase(0, { a: 2, b: 1 }),
    {
      type: "edit",
      peer: 1,
      seed: { kind: "format", a: 3, b: 2, suggest: false, focus: true },
    },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 1 },
  ],
];

/**
 * Two peers accept the same suggestion at once and the one sequenced first
 * undoes its decision: the undo puts back the change the other peer decided.
 */
const undoAgainstRepeatedDecision: Scenario = [
  3,
  [
    edit(1, { kind: "decide", a: 0, b: 0 }),
    edit(0, { kind: "decide", a: 0, b: 0 }),
    { type: "undo", peer: 0 },
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 0 },
  ],
];

/** A suggesting edit of the body's first paragraph at `a`. */
const suggested = (
  peer: number,
  seed: Omit<EditSeed, "focus" | "suggest">,
): Step => ({
  type: "edit",
  peer,
  seed: { ...seed, suggest: true, focus: true },
});

/**
 * Tracked changes meeting in the first paragraph, each phase concurrent:
 * 1. peer 0 suggests erasing 4..5 and typing at 10, both pending, while
 *    peer 1 suggests erasing 5..6, sequenced first; both lose their first
 *    answer and submit again; peer 2 has nothing pending;
 * 2. peer 0 suggests erasing 12..15, peer 1 erases 14..17 directly (one
 *    edge of it), peer 2 suggests erasing 13..14 (inside it).
 */
const trackedPending: Scenario = [
  3,
  [
    suggestedErase(0, { a: 4, b: 0 }),
    suggested(0, { kind: "type", a: 10, b: 0 }),
    suggestedErase(1, { a: 5, b: 0 }),
    { type: "submit", peer: 1 },
    { type: "reconnect", peer: 1 },
    { type: "submit", peer: 0 },
    { type: "deliver", seed: 0 },
    { type: "reconnect", peer: 0 },
    ...drain(24),
    { type: "submit", peer: 0 },
    ...drain(24),
    suggestedErase(0, { a: 12, b: 2 }),
    focused(1, { kind: "erase", a: 14, b: 2 }),
    suggestedErase(2, { a: 13, b: 0 }),
    ...submitAll,
  ],
];

/**
 * Peer 1 suggests erasing 5..8 of the first paragraph, sequenced first,
 * while peer 0 splits the paragraph at 6, inside it (refused: each half
 * would need a deletion of its own), and then types in the third paragraph.
 * Peer 0 hears of the erase with both batches pending: the split is dropped,
 * the typing is not.
 */
const independentAfterDropped: Scenario = [
  3,
  [
    suggestedErase(1, { a: 5, b: 2 }),
    { type: "submit", peer: 1 },
    focused(0, { kind: "split", a: 6, b: 0 }),
    edit(0, { kind: "type", a: 2, b: 0 }),
    { type: "deliver", seed: 1 },
    ...drain(24),
  ],
];

/**
 * A peer splits the paragraph at 10000005 as a suggestion, undoes the split
 * and then accepts a revision of another paragraph. The undo does not
 * rebase over a concurrent split and is dropped, so the decision
 * crosses the undo's inverse, the tracked split again: it decides nothing
 * in the split paragraph and is kept.
 */
const decisionAfterDroppedSplit: Scenario = [
  4,
  [
    edit(1, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "insertColumn", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    edit(0, { kind: "split", a: 37_071, b: 0 }),
    {
      type: "edit",
      peer: 1,
      seed: { kind: "split", a: 11, b: 0, suggest: true },
    },
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "undo", peer: 1 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(1, { kind: "decide", a: 0, b: 0 }),
  ],
];

/**
 * A direct format of 10..12 in the first paragraph's one run while another
 * peer erases 9..12 directly: the format cut the run, and the erase rebased
 * over it joins the run's pieces again, so both orders leave one run.
 */
const formatInsideErase: Scenario = [
  3,
  [
    {
      type: "edit",
      peer: 0,
      seed: { kind: "format", a: 10, b: 1, suggest: false, focus: true },
    },
    {
      type: "edit",
      peer: 1,
      seed: { kind: "erase", a: 9, b: 2, suggest: false, focus: true },
    },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 1 },
  ],
];

/**
 * Peer 1 replaces directly, rejoining a run exactly beside the replacement
 * peer 0 suggests at the same place: the exact join is refused by its own
 * class, which the tracked pair check must not count.
 */
const exactJoinBesideSuggestedReplace: Scenario = [
  3,
  [
    { type: "undo", peer: 0 },
    { type: "deliver", seed: 0 },
    focused(1, { kind: "replace", a: 24, b: 0 }),
    suggested(0, { kind: "replace", a: 23, b: 8551 }),
    suggested(0, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "reconnect", peer: 0 },
    { type: "deliver", seed: 0 },
  ],
];

/**
 * Suggested replacements and typing from four peers, so that one answer
 * brings a peer several revisions with a replacement among them: its moves
 * apply where the change before it left the document.
 */
const replacementAmongRevisions: Scenario = [
  4,
  [
    suggested(2, { kind: "replace", a: 24, b: 99370 }),
    suggested(1, { kind: "type", a: 0, b: 33211 }),
    suggested(3, { kind: "replace", a: 24, b: 99370 }),
    { type: "deliver", seed: 0 },
    suggested(0, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    suggested(0, { kind: "type", a: 0, b: 0 }),
    suggested(0, { kind: "type", a: 0, b: 0 }),
    { type: "undo", peer: 0 },
  ],
];

/**
 * Peer 0 deletes a note while peers 0 and 1 each add one, then peer 0
 * types: the two new notes take their places in the note list by id, so
 * the list is the same whichever was added first.
 */
const concurrentNotes: Scenario = [
  3,
  [
    edit(0, { kind: "deleteNote", a: 0, b: 0 }),
    edit(1, { kind: "note", a: 541, b: 0 }),
    edit(0, { kind: "note", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
  ],
];

/** A point comment refuses pending typing, but not a decision of another paragraph's revision. */
const decisionAfterCommentRefusesTyping = [
  3,
  [
    {
      type: "edit",
      peer: 2,
      seed: {
        kind: "insertTable",
        a: 0,
        b: 0,
        suggest: false,
      },
    },
    {
      type: "submit",
      peer: 2,
    },
    {
      type: "edit",
      peer: 0,
      seed: {
        kind: "deleteNote",
        a: 0,
        b: 0,
        suggest: false,
      },
    },
    {
      type: "deliver",
      seed: 0,
    },
    {
      type: "edit",
      peer: 0,
      seed: {
        kind: "type",
        a: 57922,
        b: 0,
        suggest: false,
      },
    },
    {
      type: "deliver",
      seed: 0,
    },
    {
      type: "deliver",
      seed: 0,
    },
    {
      type: "deliver",
      seed: 0,
    },
    {
      type: "edit",
      peer: 2,
      seed: {
        kind: "type",
        a: 0,
        b: 0,
        suggest: false,
      },
    },
    {
      type: "submit",
      peer: 0,
    },
    {
      type: "undo",
      peer: 0,
    },
    {
      type: "edit",
      peer: 1,
      seed: {
        kind: "pointComment",
        a: 16393,
        b: 0,
        suggest: false,
      },
    },
    {
      type: "deliver",
      seed: 36547,
    },
    {
      type: "edit",
      peer: 0,
      seed: {
        kind: "decide",
        a: 61359,
        b: 47534,
        suggest: true,
      },
    },
    {
      type: "deliver",
      seed: 13466,
    },
    {
      type: "edit",
      peer: 1,
      seed: {
        kind: "reply",
        a: 62177,
        b: 97872,
        suggest: false,
      },
    },
  ],
] satisfies Scenario;

// Original saved case 822202994; each edit still comes from the canonical producer.
const bufferedHeaderConflicts = [
  3,
  [
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "join", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(1, { kind: "header", a: 0, b: 0 }),
    edit(0, { kind: "pointComment", a: 1057, b: 0 }),
    { type: "deliver", seed: 32426 },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 0 },
  ],
] satisfies Scenario;

// Original saved case -1347331987; each edit still comes from the canonical producer.
const commentUndoOverPasteSplit = [
  4,
  [
    edit(1, { kind: "deleteParagraph", a: 0, b: 12 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(1, { kind: "paste", a: 96092, b: 0 }),
    edit(0, { kind: "comment", a: 63703, b: 0 }),
    { type: "deliver", seed: 0 },
    { type: "submit", peer: 0 },
    { type: "deliver", seed: 0 },
    edit(0, { kind: "join", a: 14, b: 0 }),
    edit(1, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    { type: "undo", peer: 0 },
    { type: "submit", peer: 0 },
  ],
] satisfies Scenario;

// Original saved case -34335464; each edit still comes from the canonical producer.
const bufferedSectionConflicts = [
  4,
  [
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "join", a: 34699, b: 0 }),
    edit(2, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "submit", peer: 0 },
    { type: "submit", peer: 0 },
    edit(3, { kind: "type", a: 0, b: 0 }),
    edit(2, { kind: "join", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    edit(0, { kind: "type", a: 43354, b: 0 }),
    edit(1, { kind: "insertColumn", a: 0, b: 0 }),
  ],
] satisfies Scenario;

/** Typing into a pending paragraph depends on the operation that created it. */
const typingInRefusedParagraph = [
  4,
  [
    {
      type: "edit",
      peer: 0,
      seed: { kind: "erase", a: 70203, b: 0, suggest: false },
    },
    {
      type: "edit",
      peer: 2,
      seed: { kind: "insertParagraph", a: 13659, b: 0, suggest: false },
    },
    {
      type: "edit",
      peer: 2,
      seed: { kind: "type", a: 81800, b: 0, suggest: false },
    },
    { type: "deliver", seed: 0 },
    { type: "deliver", seed: 0 },
    { type: "deliver", seed: 0 },
    {
      type: "edit",
      peer: 0,
      seed: { kind: "type", a: 0, b: 0, suggest: false },
    },
    {
      type: "edit",
      peer: 0,
      seed: { kind: "type", a: 0, b: 0, suggest: false },
    },
    { type: "submit", peer: 0 },
    {
      type: "edit",
      peer: 0,
      seed: { kind: "type", a: 0, b: 0, suggest: false },
    },
    {
      type: "edit",
      peer: 0,
      seed: { kind: "type", a: 0, b: 0, suggest: false },
    },
  ],
] satisfies Scenario;

/** The pinned scenarios, which the fixed coverage sample starts with. */
/**
 * Peer 0 inserts a paragraph directly, sequenced, while peer 1 decides the
 * base's suggestion (saved flow 2027546520): the decision names no revision
 * the insertion borders, so it passes the insertion rather than being
 * dropped.
 */
const decisionOverInsertion: Scenario = [
  3,
  [
    edit(0, { kind: "insertParagraph", a: 45_945, b: 0 }),
    { type: "submit", peer: 0 },
    { type: "deliver", seed: 0 },
    edit(1, { kind: "type", a: 0, b: 0 }),
    edit(1, { kind: "paragraphFormat", a: 91_269, b: 0 }),
    { type: "submit", peer: 0 },
    edit(1, { kind: "decide", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
  ],
];

/**
 * Peer 1 inserts a paragraph after one peer 0 joins away, which refuses the
 * insertion, and types in the paragraph that follows it (seed 902562861): the
 * insertion never changed that paragraph, so the typing is kept.
 */
const typingBesideRefusedInsertion: Scenario = [
  4,
  [
    edit(1, { kind: "insertParagraph", a: 80_698, b: 0 }),
    edit(1, { kind: "type", a: 59_539, b: 0 }),
    edit(0, { kind: "join", a: 23_973, b: 0 }),
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "submit", peer: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
    edit(0, { kind: "type", a: 0, b: 0 }),
    { type: "deliver", seed: 0 },
    { type: "deliver", seed: 0 },
    edit(0, { kind: "type", a: 0, b: 0 }),
  ],
];

const PINNED: readonly Scenario[] = [
  concurrentRows,
  commentOverErase,
  concurrentThread,
  deleteAgainstResolve,
  adjacentSuggestedErases,
  concurrentSuggestedErases,
  formatAcrossSuggestedErase,
  undoAgainstRepeatedDecision,
  trackedPending,
  independentAfterDropped,
  formatInsideErase,
  concurrentNotes,
  decisionOverInsertion,
  typingBesideRefusedInsertion,
];

describe("canonical sequencing", () => {
  test("section edits share a part across disjoint paragraphs, ordinary joins do not", () => {
    const join = {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: "main",
      blockId: "10000000",
      nextBlockId: "10000001",
    } as const satisfies DocumentOp;
    const split = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: { story: "main", blockId: "10000010", offset: 1 },
      newBlockId: "10000011",
      firstSectionProperties: {},
    } as const satisfies DocumentOp;
    const shared = new Set(dependenciesIn(split));
    const removing = {
      ...join,
      sectionBoundary: SECTION_BOUNDARY_POLICIES.REMOVE,
    } satisfies DocumentOp;
    expect(dependenciesIn(join).filter((id) => shared.has(id))).toEqual([]);
    expect(dependenciesIn(removing).filter((id) => shared.has(id))).toEqual([
      `part:${EXCLUSIVE_PARTS.SECTIONS}`,
    ]);
  });

  test("dependency facts bind produced source revisions to their decisions", () => {
    const stamp = { id: 7, author: "Reviewer", date: "2026-01-01T00:00:00Z" };
    const produced = applyBatch(canonicalBase(), [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: { story: "main", blockId: "10000000", offset: 0 },
        slice: {
          openStart: 0,
          openEnd: 0,
          content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
        },
        revision: stamp,
        newIds: { revision: [], control: [] },
      },
    ]).unwrap();
    const decision = {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: "main",
      revisionIds: [stamp.id],
      decision: "reject",
    } as const satisfies DocumentOp;
    expect(dependenciesIn(produced.document)).toContain("revision:7");
    expect(dependenciesIn(decision)).toEqual(["revision:7"]);
  });

  test(
    "acknowledged structural edits remain dependencies until their broadcasts",
    async () => {
      const scenario = [
        4,
        [
          {
            type: "edit",
            peer: 1,
            seed: { kind: "deleteTable", a: 0, b: 1, suggest: false },
          },
          { type: "undo", peer: 0 },
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 1, b: 0, suggest: false },
          },
          { type: "undo", peer: 0 },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "type", a: 67877, b: 0, suggest: false },
          },
        ],
      ] as const satisfies Scenario;
      const outcome = simulate(...scenario);
      expect(outcome.dropped).toEqual(["edit-11", "edit-12", "edit-13"]);
      expect(outcome.independentDrops).toEqual([]);
      await fc.assert(
        convergence(noCounts(), fc.constant(scenario)),
        propertyConfig({ numRuns: 1 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a restored revision end preserves concurrent typing outside the revision",
    async () => {
      // Original saved flow -1867636773: exercise the real compiler, wire and optimistic clients.
      const scenario = [
        3,
        [
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 21, b: 36297, suggest: true, focus: true },
          },
          { type: "deliver", seed: 0 },
          { type: "submit", peer: 0 },
          { type: "deliver", seed: 0 },
          { type: "deliver", seed: 0 },
          {
            type: "edit",
            peer: 1,
            seed: { kind: "erase", a: 24, b: 0, suggest: false, focus: true },
          },
          { type: "undo", peer: 1 },
          {
            type: "edit",
            peer: 2,
            seed: { kind: "type", a: 4, b: 0, suggest: false, focus: true },
          },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "type", a: 0, b: 0, suggest: false, focus: true },
          },
        ],
      ] as const satisfies Scenario;
      await fc.assert(
        convergence(noCounts(), fc.constant(scenario)),
        propertyConfig({ numRuns: 1 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a join made after a rejected decision goes with it as an edit of the paragraph it changed",
    async () => {
      // Saved flow -424242 (factor 4): peer 0 decides a revision, joins
      // paragraphs and types; the decision is rejected beside a concurrent
      // table, and the join, whose paragraph the decision changed, goes too.
      const scenario = [
        4,
        [
          {
            type: "edit",
            peer: 0,
            seed: { kind: "decide", a: 0, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "join", a: 82051, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          { type: "deliver", seed: 0 },
          { type: "submit", peer: 1 },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          { type: "submit", peer: 1 },
          {
            type: "edit",
            peer: 3,
            seed: { kind: "insertTable", a: 0, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          { type: "submit", peer: 3 },
        ],
      ] as const satisfies Scenario;
      await fc.assert(
        convergence(noCounts(), fc.constant(scenario)),
        propertyConfig({ numRuns: 1 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a decision elsewhere passes every operation of a pending suggested replacement",
    async () => {
      // Saved flow 1878345790 (factor 4): peer 0 accepts a revision while
      // peer 2's suggested replacement in another paragraph is pending. The
      // decision moves past the replacement's deletion to meet its
      // insertion, and is not refused as a tracked edit continuing it.
      const scenario = [
        4,
        [
          {
            type: "edit",
            peer: 2,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 2,
            seed: { kind: "type", a: 37124, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          { type: "deliver", seed: 0 },
          { type: "undo", peer: 0 },
          { type: "deliver", seed: 0 },
          { type: "deliver", seed: 0 },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "editComment", a: 0, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "decide", a: 0, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 2,
            seed: { kind: "replace", a: 16665, b: 0, suggest: true },
          },
        ],
      ] as const satisfies Scenario;
      await fc.assert(
        convergence(noCounts(), fc.constant(scenario)),
        propertyConfig({ numRuns: 1 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a paragraph split at a concurrent suggested insertion's point is accepted in either order",
    async () => {
      // Saved flow -706043845: the split is sequenced after the suggestion.
      const splitLater = [
        3,
        [
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 7, b: 0, suggest: true },
          },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          { type: "deliver", seed: 0 },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "join", a: 53294, b: 0, suggest: false },
          },
          { type: "deliver", seed: 0 },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "split", a: 7, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 0,
            seed: { kind: "type", a: 0, b: 0, suggest: false },
          },
          { type: "submit", peer: 0 },
        ],
      ] as const satisfies Scenario;
      // The split is sequenced first; the suggestion made before it arrives
      // is rebased over it.
      const splitFirst = [
        3,
        [
          {
            type: "edit",
            peer: 0,
            seed: { kind: "split", a: 7, b: 0, suggest: false },
          },
          {
            type: "edit",
            peer: 1,
            seed: { kind: "type", a: 7, b: 0, suggest: true },
          },
          { type: "submit", peer: 0 },
          { type: "submit", peer: 1 },
        ],
      ] as const satisfies Scenario;
      for (const scenario of [splitLater, splitFirst])
        await fc.assert(
          convergence(noCounts(), fc.constant(scenario)),
          propertyConfig({ numRuns: 1 }),
        );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a source-seam undo retains its scoped refusal beside tracked typing",
    async () => {
      // The original saved flow is retained because its old generator path no longer replays.
      const scenario = [
        3,
        [
          {
            type: "edit",
            peer: 0,
            seed: {
              kind: "erase",
              a: 0,
              b: 45299,
              suggest: false,
              focus: true,
            },
          },
          {
            type: "undo",
            peer: 0,
          },
          {
            type: "edit",
            peer: 1,
            seed: {
              kind: "type",
              a: 3,
              b: 0,
              suggest: true,
              focus: true,
            },
          },
          {
            type: "edit",
            peer: 0,
            seed: {
              kind: "type",
              a: 0,
              b: 0,
              suggest: false,
              focus: true,
            },
          },
          {
            type: "deliver",
            seed: 0,
          },
          {
            type: "submit",
            peer: 0,
          },
          {
            type: "undo",
            peer: 0,
          },
          {
            type: "edit",
            peer: 0,
            seed: {
              kind: "type",
              a: 0,
              b: 0,
              suggest: false,
              focus: true,
            },
          },
          {
            type: "edit",
            peer: 0,
            seed: {
              kind: "type",
              a: 0,
              b: 0,
              suggest: false,
              focus: true,
            },
          },
        ],
      ] as const satisfies Scenario;
      await fc.assert(
        convergence(noCounts(), fc.constant(scenario)),
        propertyConfig({ numRuns: 1 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test.each([3, typingInRefusedParagraph[1].length])(
    "typing in a refused paragraph is a dependent drop (%i steps)",
    async (length) => {
      const scenario = [
        typingInRefusedParagraph[0],
        typingInRefusedParagraph[1].slice(0, length),
      ] satisfies Scenario;
      const outcome = simulate(...scenario);
      expect(outcome.dropped).toEqual(["edit-11", "edit-12"]);
      expect(outcome.independentDrops).toEqual([]);
      await assertProperty(convergence(noCounts(), fc.constant(scenario)), {
        numRuns: 1,
        id: "canonical sequencing created paragraph dependencies",
      });
    },
    propertyTestTimeout(60_000),
  );

  test.each([
    {
      name: "header relationships",
      scenario: bufferedHeaderConflicts,
      dropped: ["edit-11", "edit-14"],
    },
    {
      name: "section metadata",
      scenario: bufferedSectionConflicts,
      dropped: ["edit-15", "edit-11"],
    },
    {
      name: "paste paragraph split",
      scenario: commentUndoOverPasteSplit,
      dropped: ["edit-15"],
    },
  ])(
    "buffered refusal attribution preserves the protocol for $name",
    async ({ scenario, dropped }) => {
      const outcome = simulate(...scenario);
      expect(outcome.dropped).toEqual([...dropped]);
      await assertProperty(convergence(noCounts(), fc.constant(scenario)), {
        numRuns: 1,
        id: "canonical sequencing refusal cause attribution",
      });
    },
    propertyTestTimeout(60_000),
  );

  test("a refused inline restoration cannot hide behind a sibling paragraph split", () => {
    const kernel = kernelUnder({
      ...PAIR_RULES,
      transformRestorePair: (op, over) =>
        op.type === DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE &&
        over.type === DOCUMENT_OP_TYPES.INSERT_CONTENT
          ? Result.err(
              new BatchRejection({
                reason: BATCH_REJECTION_REASONS.BLOCK_CONFLICT,
                message:
                  "A concurrent operation changed a paragraph this operation addresses.",
                opType: op.type,
                overType: over.type,
              }),
            )
          : PAIR_RULES.transformRestorePair(op, over),
    });
    const outcome = simulateUnder(
      { ...HONEST, kernel },
      commentUndoOverPasteSplit,
    );
    expect(
      outcome.restoreRefusals.some((pair) =>
        pair.includes("restoreCommentState and insertContent"),
      ),
    ).toBe(true);
  });

  test("a comment dropping pending typing keeps an independent revision decision", async () => {
    const outcome = simulate(...decisionAfterCommentRefusesTyping);
    expect(outcome.independentDrops).toEqual([]);
    // The submitted typing is withheld until the authority rejects it; the
    // queued batch that depends on it is dropped at once.
    expect(outcome.dropped).toEqual(["edit-14", "edit-12"]);
    expect(outcome.sequenced).toContain("edit-16");
    expect(outcome.diverged).toEqual([]);
    const authority = await bytes(outcome.authority);
    for (const document of outcome.documents) {
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
      expect(await bytes(document)).toEqual(authority);
    }
  });

  test("notes added concurrently take the same places in the note list in either order", () => {
    const outcome = simulate(...concurrentNotes);
    expect(outcome.diverged).toEqual([]);
    expect(outcome.proven).toBe(outcome.rebased);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test("a format inside a concurrent direct erase leaves one run in either order", () => {
    const outcome = simulate(...formatInsideErase);
    expect(outcome.rejected).toEqual([]);
    expect(outcome.dropped).toEqual([]);
    expect(outcome.diverged).toEqual([]);
    expect(outcome.rebased).toBeGreaterThan(0);
    expect(outcome.proven).toBe(outcome.rebased);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test("a missing letter beside the conditional join is caught", async () => {
    const scenario: Scenario = [
      3,
      [
        focused(0, { kind: "format", a: 1, b: 0 }),
        focused(1, { kind: "erase", a: 1, b: 0 }),
        focused(2, { kind: "type", a: 1, b: 0 }),
        ...submitAll,
      ],
    ];
    await assertExamples(convergence(), [[scenario]]);

    // In the opposite order erase the next letter too, keeping the same
    // left edge. Joining the two plain runs cannot repair that difference.
    const widenErase = (op: DocumentOp): DocumentOp =>
      op.type === DOCUMENT_OP_TYPES.DELETE_RANGE
        ? { ...op, to: { ...op.to, offset: op.to.offset + 1 } }
        : op;
    const broken = convergenceOver({
      ...HONEST,
      kernel: {
        ...SEQUENCING_KERNEL,
        transformBatch: (batch, over, options) =>
          SEQUENCING_KERNEL.transformBatch(batch, over, options).map((moved) =>
            options?.order === "before"
              ? Object.assign({}, moved, { ops: moved.ops.map(widenErase) })
              : moved,
          ),
      },
    });
    const result = await checkExamples(broken(), [[scenario]]);
    expect(result.failed).toBe(true);
    expect(String(result.errorInstance)).toMatch(/do not commute/u);
  });

  test(
    "a format effect without its cut run is caught",
    async () => {
      // The test-only break: sequenced formats record no cut run, so the
      // erase rebased over one leaves the run cut.
      const broken = convergenceOver({
        ...HONEST,
        kernel: {
          ...SEQUENCING_KERNEL,
          applyBatch: (document, ops) =>
            applyBatch(document, ops).map((applied) =>
              Object.assign({}, applied, {
                effects: applied.effects.map((effect) =>
                  effect.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS
                    ? { type: DOCUMENT_OP_TYPES.SET_RUN_PROPS }
                    : effect,
                ),
              }),
            ),
        },
      });
      const result = await checkExamples(broken(), [[formatInsideErase]]);
      expect(result.failed).toBe(true);
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
    },
    propertyTestTimeout(60_000),
  );

  test(
    "concurrent canonical edits converge on the authority's bytes and commute where accepted",
    async () => {
      await assertProperty(
        namedProperty(
          "sequencing.convergence",
          "Sequenced edits converge",
          convergence(),
        ),
        {
          numRuns: NUM_RUNS,
          id: "canonical sequencing convergence",
          examples: PINNED.map((scenario) => [scenario]),
        },
      );
      // On a fixed sample, which starts with the pinned scenarios, the
      // schedules race: accepted batches are rebased over concurrent ones,
      // block-scoped, comment and tracked deletion ones among them, and the
      // commuted order is proven for them.
      const counts = noCounts();
      await checkCoverageSample(convergence(counts), NUM_RUNS + PINNED.length, {
        map: (value, index) => {
          const pinned = PINNED[index];
          return pinned === undefined ? value : ([pinned] satisfies [Scenario]);
        },
      });
      expect(counts.rebased).toBeGreaterThan(0);
      expect(counts.scopedRebased).toBeGreaterThan(0);
      expect(counts.commentRebased).toBeGreaterThan(0);
      expect(counts.proven).toBeGreaterThan(0);
      expect(counts.trackedPairs).toBeGreaterThan(0);
    },
    propertyTestTimeout(180_000),
  );

  test("concurrent tracked changes that meet are accepted in the authority's order", () => {
    const accepted = (scenario: Scenario) => {
      const outcome = simulate(...scenario);
      // Nothing is refused or dropped, every batch the authority accepted
      // commutes or forms a declared tracked pair, and every peer ends on
      // the authority's document.
      expect(outcome.rejected).toEqual([]);
      expect(outcome.dropped).toEqual([]);
      expect(outcome.diverged).toEqual([]);
      for (const document of outcome.documents)
        expect(equalForStaleness(document, outcome.authority)).toBe(true);
      return outcome;
    };
    // Adjacent tracked deletions: whichever wraps first records the cut
    // between them.
    expect(
      accepted(adjacentSuggestedErases).trackedOrder.cutAtTrackedChange,
    ).toBeGreaterThan(0);
    // Nested, adjacent and equal ranges: the deletion sequenced first holds
    // the shared content.
    const phases = accepted(concurrentSuggestedErases);
    expect(phases.trackedOrder.overlappingDeletions).toBeGreaterThan(0);
    expect(phases.trackedPairs).toBeGreaterThan(0);
    // A format cutting runs inside a tracked range.
    expect(
      accepted(formatAcrossSuggestedErase).trackedOrder.cutAtTrackedChange,
    ).toBeGreaterThan(0);
    // A peer with two pending batches gets the authority's document as a
    // replacement; answers lost to a reconnection are answered again.
    const pending = accepted(trackedPending);
    expect(pending.replaced.suggestedDeletions).toBeGreaterThan(0);
    expect(pending.resubmitted).toBe(2);
    expect(pending.trackedOrder.cutAtTrackedChange).toBeGreaterThan(0);
    expect(pending.trackedOrder.deletionAtTrackedEdge).toBeGreaterThan(0);
  });

  test("a format ending at a tracked split follows the authority's cut in either order", () => {
    for (const first of [0, 1]) {
      const submission: readonly Step[] = [
        { type: "submit", peer: first },
        { type: "submit", peer: 1 - first },
        // Deliver the first broadcast to the other peer before its answer.
        { type: "deliver", seed: 2 - first },
      ];
      const split = suggested(0, { kind: "split", a: 5, b: 0 });
      const touching = simulate(2, [
        split,
        focused(1, { kind: "format", a: 2, b: 2 }),
        ...submission,
      ]);
      expect(touching.enqueued).toHaveLength(2);
      expect(touching.sequenced).toHaveLength(2);
      expect(touching.rejected).toEqual([]);
      expect(touching.dropped).toEqual([]);
      expect(touching.diverged).toEqual([]);
      expect(touching.trackedOrder.cutAtTrackedChange).toBeGreaterThan(0);
      expect(Object.values(touching.replaced).some((count) => count > 0)).toBe(
        true,
      );
      for (const document of touching.documents)
        expect(equalForStaleness(document, touching.authority)).toBe(true);

      const separate = simulate(2, [
        split,
        focused(1, { kind: "format", a: 1, b: 1 }),
        ...submission,
      ]);
      expect(separate.sequenced).toHaveLength(2);
      expect(separate.diverged).toEqual([]);
      expect(separate.trackedOrder.cutAtTrackedChange).toBe(0);
      expect(separate.proven).toBeGreaterThan(0);
    }
  });

  test("a tracked deletion at a direct paragraph join follows the authority's cut", () => {
    const submit: readonly Step[] = [
      { type: "submit", peer: 0 },
      { type: "submit", peer: 1 },
      { type: "deliver", seed: 2 },
    ];
    const join = focused(0, { kind: "join", a: 0, b: 0 });
    const touching = simulate(2, [
      join,
      suggestedErase(1, { a: 15, b: 0 }),
      ...submit,
    ]);
    expect(touching.sequenced).toHaveLength(2);
    expect(touching.rejected).toEqual([]);
    expect(touching.dropped).toEqual([]);
    expect(touching.diverged).toEqual([]);
    expect(touching.trackedOrder.cutAtTrackedChange).toBeGreaterThan(0);
    expect(Object.values(touching.replaced).some((count) => count > 0)).toBe(
      true,
    );
    for (const document of touching.documents)
      expect(equalForStaleness(document, touching.authority)).toBe(true);

    const interior = simulate(2, [
      join,
      suggestedErase(1, { a: 7, b: 0 }),
      ...submit,
    ]);
    expect(interior.sequenced).toHaveLength(2);
    expect(interior.diverged).toEqual([]);
    expect(interior.trackedOrder.cutAtTrackedChange).toBe(0);
    expect(interior.proven).toBeGreaterThan(0);
  });

  test(
    "concurrent tracked changes in one paragraph are never refused for the cuts they record",
    async () => {
      // The bar: no declared tracked pair is refused (checked for every
      // scenario); other refusals stay typed.
      await assertProperty(
        namedProperty(
          "sequencing.tracked-pairs",
          "Sequenced tracked pairs converge",
          convergence(noCounts(), trackedScenarioArbitrary),
        ),
        {
          numRuns: NUM_RUNS,
          id: "canonical sequencing tracked pairs",
          examples: [
            [trackedPending],
            [exactJoinBesideSuggestedReplace],
            [replacementAmongRevisions],
          ],
        },
      );
      const counts = noCounts();
      await checkCoverageSample(
        convergence(counts, trackedScenarioArbitrary),
        NUM_RUNS + 2,
        {
          map: (value, index) => {
            const pinned = [trackedPending, concurrentSuggestedErases][index];
            return pinned === undefined
              ? value
              : ([pinned] satisfies [Scenario]);
          },
        },
      );
      expect(
        TRACKED_ORDER_KINDS.filter((kind) => counts.trackedOrder[kind] === 0),
      ).toEqual([]);
      expect(counts.pairs.suggestedDeletions.accepted).toBeGreaterThan(0);
      expect(counts.pairs.suggestedEdits.accepted).toBeGreaterThan(0);
      expect(counts.replaced.suggestedDeletions).toBeGreaterThan(0);
      expect(counts.resubmitted).toBeGreaterThan(0);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "a client that drops every batch after a dropped one is caught",
    async () => {
      // The test-only break: no pending batch rebases over its own actor's
      // batch, which only a dropped batch's inverse is, so a drop takes
      // every later pending batch with it.
      const broken = convergenceOver({
        ...HONEST,
        kernel: {
          ...SEQUENCING_KERNEL,
          transformBatch: (batch, over, options) =>
            over.some(({ actor }) => actor === batch.actor)
              ? Result.err(
                  new BatchRejection({
                    reason: BATCH_REJECTION_REASONS.UNSUPPORTED_PAIR,
                    message: "Break: no rebase over an own batch.",
                  }),
                )
              : SEQUENCING_KERNEL.transformBatch(batch, over, options),
        },
      });
      const result = await checkExamples(broken(), [[independentAfterDropped]]);
      expect(result.failed).toBe(true);
      expect(String(result.errorInstance)).toContain("dropped by");
    },
    propertyTestTimeout(60_000),
  );

  test("a pending batch dropped while rebasing takes only the batches that depend on it", () => {
    const outcome = simulate(...independentAfterDropped);
    // The split inside the suggested erase is dropped; the typing in
    // another paragraph after it is rebased as if it had never been made.
    expect(outcome.dropped).toEqual(["edit-11"]);
    expect(outcome.sequenced).toContain("edit-12");
    expect(outcome.independentDrops).toEqual([]);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test("typing beside a refused paragraph insertion is kept", () => {
    const outcome = simulate(...typingBesideRefusedInsertion);
    expect(outcome.dropped).toEqual(["edit-10"]);
    expect(outcome.sequenced).toContain("edit-11");
    expect(outcome.independentDrops).toEqual([]);
    expect(outcome.diverged).toEqual([]);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test("a decision of another paragraph is kept when an undone tracked split is dropped", () => {
    const outcome = simulate(...decisionAfterDroppedSplit);
    // The undo of the split is dropped; the decision after it is not.
    expect(outcome.dropped).toEqual(["edit-15"]);
    expect(outcome.sequenced).toContain("edit-17");
    expect(outcome.independentDrops).toEqual([]);
    expect(outcome.diverged).toEqual([]);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test("an undo that puts back a change a concurrent peer decided is refused", () => {
    const outcome = simulate(...undoAgainstRepeatedDecision);
    expect(outcome.diverged).toEqual([]);
    expect(outcome.rejected).toContain(BATCH_REJECTION_REASONS.PART_CONFLICT);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test(
    "an undo let through over a concurrent decision of its change is caught",
    async () => {
      // The test-only break: no operation holds a revision, so an undo that
      // puts a change back passes a concurrent decision of it.
      const broken = convergenceOver({
        ...HONEST,
        kernel: kernelUnder({ ...PAIR_RULES, heldRevisionIds: () => [] }),
      });
      const result = await checkExamples(broken(), [
        [undoAgainstRepeatedDecision],
      ]);
      expect(result.failed).toBe(true);
      // Caught by the commutation check, not by anything else.
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
      // Without the break the same scenario passes.
      await assertExamples(convergence(), [[undoAgainstRepeatedDecision]]);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "concurrent typing in one paragraph is never refused",
    async () => {
      // Every typed edit is accepted: the bar for typing pairs is no refusal.
      await assertProperty(
        convergence(noCounts(), typingScenarioArbitrary, true),
        { numRuns: NUM_RUNS, id: "canonical sequencing concurrent typing" },
      );
      const counts = noCounts();
      await checkCoverageSample(
        convergence(counts, typingScenarioArbitrary, true),
        NUM_RUNS,
      );
      expect(counts.pairs.typingTyping.accepted).toBeGreaterThan(0);
      expect(counts.typingRefusals).toEqual([]);
      expect(counts.proven).toBeGreaterThan(0);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "typing among formats, erases, comments and replies in one paragraph converges and commutes where accepted",
    async () => {
      await assertProperty(
        namedProperty(
          "sequencing.same-paragraph-convergence",
          "Sequenced edits in one paragraph converge",
          convergence(noCounts(), sameParagraphScenarioArbitrary),
        ),
        {
          numRuns: NUM_RUNS,
          id: "canonical sequencing same-paragraph convergence",
          examples: [[sameParagraphTyping]],
        },
      );
      // On a fixed sample, which starts with the pinned scenario, typing is
      // rebased over every kind of concurrent edit of its paragraph, and two
      // replies to one parent over each other; typing pairs are never
      // refused, unless one side cuts or rejoins an identified record at the
      // shared point.
      const counts = noCounts();
      await checkCoverageSample(
        convergence(counts, sameParagraphScenarioArbitrary),
        NUM_RUNS + 1,
        {
          map: (value, index) =>
            index === 0 ? ([sameParagraphTyping] satisfies [Scenario]) : value,
        },
      );
      expect(
        TYPING_PAIR_KINDS.filter((kind) => counts.pairs[kind].accepted === 0),
      ).toEqual([]);
      expect(counts.typingRefusals).toEqual([]);
    },
    propertyTestTimeout(180_000),
  );

  test("concurrent typing, formatting, deletion, comments and replies in one paragraph are never refused", () => {
    const outcome = simulate(...sameParagraphTyping);
    // Every edit compiled, none was refused or dropped, and each pair the
    // scenario sets up was rebased, accepted and proven to commute.
    expect(outcome.enqueued.length).toBe(SAME_PARAGRAPH_EDITS);
    expect(outcome.rejected).toEqual([]);
    expect(outcome.dropped).toEqual([]);
    expect(outcome.diverged).toEqual([]);
    expect(
      TYPING_PAIR_KINDS.filter((kind) => outcome.pairs[kind].accepted === 0),
    ).toEqual([]);
    for (const document of outcome.documents)
      expect(equalForStaleness(document, outcome.authority)).toBe(true);
  });

  test(
    "an inverted tie between concurrent insertions at one point is caught",
    async () => {
      // The test-only break: an inline insertion pair always takes the
      // later side's tie-break, so at one gap both orders put the other
      // insertion first.
      const broken = convergenceOver({
        ...HONEST,
        kernel: kernelUnder({
          ...PAIR_RULES,
          transformInlinePair: (pair) =>
            PAIR_RULES.transformInlinePair({ ...pair, order: "after" }),
        }),
      });
      const result = await checkExamples(broken(), [[sameParagraphTyping]]);
      expect(result.failed).toBe(true);
      // Caught by the commutation check, not by anything else.
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
      // Without the break the same scenario passes.
      await assertExamples(convergence(), [[sameParagraphTyping]]);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "a non-commuting pair outside the declared tracked kinds is caught",
    async () => {
      // The test-only break: no pair is declared order-dependent, so the two
      // adjacent suggesting erases, accepted in the authority's order, no
      // longer have a declared reason to differ in the other order.
      const broken = convergenceOver({
        ...HONEST,
        trackedOrderPair: () => undefined,
      });
      const result = await checkExamples(broken(), [[adjacentSuggestedErases]]);
      expect(result.failed).toBe(true);
      // Caught by the commutation check, not by anything else.
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
      // Without the break the same scenario passes.
      await assertExamples(convergence(), [[adjacentSuggestedErases]]);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "a transform that skips the table structure check is caught",
    async () => {
      // The test-only break: no operation counts as a table structure edit,
      // so the footprint check lets two edits of one table's rows through.
      const broken = convergenceOver({
        ...HONEST,
        kernel: kernelUnder({ ...PAIR_RULES, isTableExclusive: () => false }),
      });
      const result = await checkExamples(broken(), [[concurrentRows]]);
      expect(result.failed).toBe(true);
      // Caught by the commutation check, not by anything else.
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
      // Without the break the same scenario passes.
      await assertExamples(convergence(), [[concurrentRows]]);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "a comment anchor left in place over a concurrent deletion is caught",
    async () => {
      // The test-only break: a comment's anchor no longer moves over a
      // concurrent text or structure operation.
      const broken = convergenceOver({
        ...HONEST,
        kernel: kernelUnder({
          ...PAIR_RULES,
          moveCommentAnchor: ({ op }) => Result.ok([op]),
        }),
      });
      const result = await checkExamples(broken(), [[commentOverErase]]);
      expect(result.failed).toBe(true);
      // Caught by the commutation check, not by anything else.
      expect(String(result.errorInstance)).toMatch(/do not commute/u);
      // Without the break the same scenario passes.
      await assertExamples(convergence(), [[commentOverErase]]);
    },
    propertyTestTimeout(180_000),
  );

  test(
    "a comment id outside the submitter's lease is refused",
    async () => {
      await assertProperty(
        fc.property(
          fc.nat({ max: 1023 }),
          fc.constantFrom("comment" as const, "pointComment" as const),
          (offset, kind) => {
            const base = canonicalBase();
            const sequencer = createSequencer(base);
            const own = sequencer.grantIdLease("actor-0");
            const other = sequencer.grantIdLease("actor-1");
            if (own.isErr()) throw own.error;
            if (other.isErr()) throw other.error;
            const block = other.value.blocks.find(
              ({ kind: leased }) => leased === ID_LEASE_KINDS.COMMENT,
            );
            if (block === undefined) throw new Error("No comment lease block.");
            const ops = compileCanonicalEdit(
              base,
              {
                actor: "actor-0",
                tag: "0",
                lease: own.value,
                allocate: createEditorIntentIdAllocator(),
              },
              { kind, a: 24, b: 0, suggest: false },
              1,
            );
            const created = ops?.at(0);
            if (created?.type !== DOCUMENT_OP_TYPES.CREATE_COMMENT)
              throw new Error("The comment edit did not compile.");
            // The same comment under an id another actor leases.
            const forged = {
              ...created,
              comment: {
                ...created.comment,
                id: block.start + (offset % (block.end - block.start)),
              },
            };
            const result = sequencer.submit(
              wire({
                schema: DOCUMENT_OP_SCHEMA_VERSION,
                opId: "forged",
                actor: "actor-0",
                baseRev: 0,
                ops: [forged],
              }),
            );
            expect(result.type).toBe("reject");
            if (result.type !== "reject") return;
            expect(result.reason.reason).toBe(
              BATCH_REJECTION_REASONS.OUTSIDE_ID_LEASE,
            );
            expect(result.reason.idKind).toBe(ID_LEASE_KINDS.COMMENT);
            // The honest comment is accepted.
            const honest = sequencer.submit(
              wire({
                schema: DOCUMENT_OP_SCHEMA_VERSION,
                opId: "honest",
                actor: "actor-0",
                baseRev: 0,
                ops: [created],
              }),
            );
            expect(honest.type).toBe("ack");
          },
        ),
        { numRuns: 20, id: "comment ids outside the submitter's lease" },
      );
    },
    propertyTestTimeout(60_000),
  );
});
