/**
 * Phase B of a listed-order batch: run bound operations sequentially through
 * `translateBoundOperation` and single-call compilation, advancing the
 * translator and incremental projection after every applied operation.
 */
import { panic } from "better-result";

import {
  BatchAddressTranslator,
  type BatchAppliedIdentity,
  type DocumentOp,
  type OpStory,
} from "@stll/docx-core/ops";

import { editingBookmarksOf } from "../../ai-edits/blockContentHash";
import type { NoteReferenceLabels } from "../../ai-edits/note-references";
import { collectNoteReferenceLabels } from "../../ai-edits/snapshot";
import type {
  FolioAIEditNormalization,
  FolioAIEditSkippedOperation,
  FolioAIEditSkipReason,
} from "../../ai-edits/types";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationBatch,
  FolioDocumentOperationResult,
} from "../../document-operations";
import type { CanonicalRefusalGround } from "../../types/canonicalCapabilities";
import type { Document } from "../../types/document";
import type {
  CanonicalProjection,
  CanonicalSession,
} from "../canonicalSession";
import {
  bindListedOperation,
  type BindListedOperationOptions,
  blockIdOfOperation,
  type BoundListedOperation,
  createLazyNoteReferenceReader,
} from "./bind";
import {
  type ResolvedLiveCleanRange,
  translateBoundOperation,
} from "./translate";

export type AppliedStepOutcome =
  | {
      status: "applied";
      nextDocument: Document;
      stepBatches: readonly (readonly DocumentOp[])[];
      flatOps: readonly DocumentOp[];
      blockIds: readonly string[];
      paragraphIdentity?: BatchAppliedIdentity;
      entry: FolioDocumentOperationResult["applied"][number];
      normalizations: readonly FolioAIEditNormalization[];
      deletionSpans?: readonly { from: number; to: number }[];
      nextRevisionId: number;
      stagedVerified: boolean;
      listNormalized?: boolean;
    }
  | {
      status: "skipped";
      skip: FolioAIEditSkippedOperation;
      refusal?: CanonicalRefusalGround;
    };

export type ApplyOneListedOperation = (args: {
  originalOperation: FolioDocumentOperation;
  translatedOperation: FolioDocumentOperation;
  resolvedRange?: ResolvedLiveCleanRange;
  listStart: BoundListedOperation["listStart"];
  document: Document;
  liveProjection: CanonicalProjection;
  liveNoteReferences: NoteReferenceLabels;
  liveReservedBlockIds: ReadonlySet<string>;
  nextRevisionId: number;
  reuseStaging: boolean;
}) => AppliedStepOutcome;

export type RunListedBatchOptions = {
  batch: FolioDocumentOperationBatch;
  story: OpStory;
  session: CanonicalSession;
  snapshotDocument: Document;
  snapshotProjection: CanonicalProjection;
  snapshotAnchors: BindListedOperationOptions["snapshotAnchors"];
  suggestedSupportedTypes: BindListedOperationOptions["suggestedSupportedTypes"];
  checkUndefinedReference: BindListedOperationOptions["checkUndefinedReference"];
  checkAuthorIssue?: (operation: FolioDocumentOperation) => string | undefined;
  restateBesideEmptyControl: BindListedOperationOptions["restateBesideEmptyControl"];
  holdsParagraph: BindListedOperationOptions["holdsParagraph"];
  initialNextRevisionId: number;
  applyOne: ApplyOneListedOperation;
};

export type RunListedBatchResult = {
  disposition: "normal" | "refused";
  skipped: FolioAIEditSkippedOperation[];
  refusals: Map<string, CanonicalRefusalGround>;
  normalizations: FolioAIEditNormalization[];
  appliedById: Map<string, FolioDocumentOperationResult["applied"][number]>;
  deletionSpansById: Map<string, readonly { from: number; to: number }[]>;
  batches: (readonly DocumentOp[])[];
  normalizeAfterBatchIndices: Set<number>;
  reuseStaging: boolean;
  nextRevisionId: number;
};

const skipAllRemaining = (
  batch: FolioDocumentOperationBatch,
  skipped: FolioAIEditSkippedOperation[],
  reason: FolioAIEditSkipReason,
  message?: string,
): void => {
  const alreadySkipped = new Set(skipped.map(({ id }) => id));
  for (const { id } of batch.operations) {
    if (!alreadySkipped.has(id)) {
      skipped.push({
        id,
        reason,
        ...(message === undefined ? {} : { message }),
      });
    }
  }
};

/** Bind all operations against snapshot, then translate and apply in listed order. */
export const runListedBatch = ({
  batch,
  story,
  session,
  snapshotDocument,
  snapshotProjection,
  snapshotAnchors,
  suggestedSupportedTypes,
  checkUndefinedReference,
  checkAuthorIssue,
  restateBesideEmptyControl,
  holdsParagraph,
  initialNextRevisionId,
  applyOne,
}: RunListedBatchOptions): RunListedBatchResult => {
  const skipped: FolioAIEditSkippedOperation[] = [];
  const refusals = new Map<string, CanonicalRefusalGround>();
  const normalizations: FolioAIEditNormalization[] = [];
  const appliedById = new Map<
    string,
    FolioDocumentOperationResult["applied"][number]
  >();
  const deletionSpansById = new Map<
    string,
    readonly { from: number; to: number }[]
  >();
  const batches: (readonly DocumentOp[])[] = [];
  const normalizeAfterBatchIndices = new Set<number>();
  let nonEmptyBatchCount = 0;
  let reuseStaging = true;
  let nextRevisionId = initialNextRevisionId;

  const snapshotBookmarks = editingBookmarksOf(snapshotProjection.doc);
  const getSnapshotNoteReferences = createLazyNoteReferenceReader(
    snapshotProjection.doc,
  );

  // Phase A: bind every operation once against the snapshot (contract 2).
  const boundEntries: (BoundListedOperation | null)[] = [];
  for (const operation of batch.operations) {
    const bound = bindListedOperation({
      operation,
      batch,
      snapshotAnchors,
      snapshotProjection,
      snapshotBookmarks,
      getSnapshotNoteReferences,
      suggestedSupportedTypes,
      checkUndefinedReference,
      restateBesideEmptyControl,
      holdsParagraph,
    });
    if (bound.status === "skipped") {
      skipped.push(bound.skip);
      if (bound.refusal !== undefined)
        refusals.set(operation.id, bound.refusal);
      boundEntries.push(null);
      continue;
    }
    const authorIssue = checkAuthorIssue?.(operation);
    if (authorIssue !== undefined) {
      skipped.push({
        id: operation.id,
        reason: "invalidResult",
        message: authorIssue,
      });
      boundEntries.push(null);
      continue;
    }
    boundEntries.push(bound.entry);
  }

  if (batch.atomic && skipped.length > 0) {
    skipAllRemaining(batch, skipped, "atomicBatchRejected");
    return {
      disposition: "normal",
      skipped,
      refusals,
      normalizations,
      appliedById,
      deletionSpansById,
      batches,
      normalizeAfterBatchIndices,
      reuseStaging,
      nextRevisionId,
    };
  }

  // Phase B: translate and apply each bound operation in listed order.
  let document = snapshotDocument;
  let liveProjection = snapshotProjection;
  const getLiveNoteReferences = (): NoteReferenceLabels =>
    collectNoteReferenceLabels(liveProjection.doc);
  const translator = BatchAddressTranslator.fromDocument(document, story, {
    isAddressableParagraph: (id) =>
      snapshotProjection.paragraph(id) !== undefined,
  });
  const liveReservedBlockIds = new Set(session.reservedBlockIds);

  for (const [entryIndex, entry] of boundEntries.entries()) {
    if (entry === null) continue;
    const { operation, snapshotBlockId, listStart } = entry;
    const translated = translateBoundOperation({
      entry,
      translator,
      liveProjection,
      getLiveNoteReferences,
    });
    if (translated.status === "skipped") {
      skipped.push({
        id: operation.id,
        reason: translated.reason,
        ...(translated.message === undefined
          ? {}
          : { message: translated.message }),
      });
      if (batch.atomic) break;
      continue;
    }

    const outcome = applyOne({
      originalOperation: operation,
      translatedOperation: translated.operation,
      ...(translated.resolvedRange === undefined
        ? {}
        : { resolvedRange: translated.resolvedRange }),
      listStart,
      document,
      liveProjection,
      liveNoteReferences: getLiveNoteReferences(),
      liveReservedBlockIds,
      nextRevisionId,
      reuseStaging,
    });
    if (outcome.status === "skipped") {
      skipped.push(outcome.skip);
      if (outcome.refusal !== undefined)
        refusals.set(operation.id, outcome.refusal);
      if (batch.atomic) break;
      continue;
    }

    for (const id of outcome.blockIds) liveReservedBlockIds.add(id);
    const prevDocument = document;
    document = outcome.nextDocument;
    batches.push(...outcome.stepBatches);
    for (const stepBatch of outcome.stepBatches) {
      if (stepBatch.length > 0) nonEmptyBatchCount += 1;
    }
    if (
      outcome.listNormalized === true &&
      nonEmptyBatchCount > 0 &&
      entryIndex + 1 < boundEntries.length
    ) {
      normalizeAfterBatchIndices.add(nonEmptyBatchCount - 1);
    }
    if (reuseStaging) reuseStaging = outcome.stagedVerified;
    nextRevisionId = Math.max(nextRevisionId, outcome.nextRevisionId);
    normalizations.push(...outcome.normalizations);
    if (outcome.deletionSpans !== undefined)
      deletionSpansById.set(operation.id, outcome.deletionSpans);
    appliedById.set(operation.id, outcome.entry);

    if (entryIndex + 1 < boundEntries.length) {
      const nextProjection = session.projectDraft(
        document,
        story,
        liveProjection,
      );
      if (nextProjection.isErr()) {
        // Every operation gets a result: clear applied and skip all unskipped ops.
        appliedById.clear();
        skipAllRemaining(
          batch,
          skipped,
          "invalidResult",
          nextProjection.error.message,
        );
        return {
          disposition: "refused",
          skipped,
          refusals,
          normalizations,
          appliedById,
          deletionSpansById,
          batches: [],
          normalizeAfterBatchIndices: new Set<number>(),
          reuseStaging: false,
          nextRevisionId,
        };
      }
      liveProjection = nextProjection.value;
      const projectionAfter = liveProjection;
      translator.record({
        ops: outcome.flatOps,
        before: prevDocument,
        after: document,
        hasLiveParagraph: (id) => projectionAfter.paragraph(id) !== undefined,
        candidateRemovedIds: [blockIdOfOperation(translated.operation)],
        ...(operation.type === "insertAfterBlock" ||
        ((operation.type === "insertTable" ||
          operation.type === "insertSignatureTable") &&
          operation.position !== "before")
          ? { insertedAfterSnapshotId: snapshotBlockId }
          : {}),
        ...(outcome.paragraphIdentity === undefined
          ? {}
          : { paragraphIdentity: outcome.paragraphIdentity }),
      });
    }
  }

  if (batch.atomic && skipped.length > 0) {
    appliedById.clear();
    skipAllRemaining(batch, skipped, "atomicBatchRejected");
  }

  // Invariant: every listed operation appears in either `appliedById` or `skipped`.
  const skippedIds = new Set(skipped.map(({ id }) => id));
  for (const { id } of batch.operations) {
    if (!appliedById.has(id) && !skippedIds.has(id)) {
      panic(
        "Listed-order batch left an operation with neither applied nor skipped",
        {
          id,
        },
      );
    }
  }

  return {
    disposition: "normal",
    skipped,
    refusals,
    normalizations,
    appliedById,
    deletionSpansById,
    batches,
    normalizeAfterBatchIndices,
    reuseStaging,
    nextRevisionId,
  };
};
