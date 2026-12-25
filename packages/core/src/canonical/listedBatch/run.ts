/**
 * Phase B of a listed-order batch: run bound operations sequentially through
 * `translateBoundOperation` and single-call compilation, advancing the
 * translator and incremental projection after every applied operation.
 */
import { panic } from "better-result";

import type { DocumentOp, OpStory } from "@stll/docx-core/ops";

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
  CanonicalSessionError,
  CanonicalStagedBatch,
} from "../canonicalSession";
import { BatchAddressTranslator, type BatchAppliedIdentity } from "./address";
import {
  bindListedOperation,
  type BindListedOperationOptions,
  blockIdOfOperation,
  type BoundListedOperation,
  createLazyNoteReferenceReader,
  type RestatedOperation,
} from "./bind";
import {
  type ResolvedLiveCleanRange,
  snapshotSpansOf,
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
  resolvedColumnIndex?: number;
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
  /**
   * An insertion before the empty control that starts a list, restated beside
   * what stands there now: the operations before it may have put blocks at
   * the start of the list. `listBlockId` names a paragraph the list holds.
   */
  restateAtListStart: (options: {
    operation: FolioDocumentOperation;
    listBlockId: string;
    projection: CanonicalProjection;
  }) => RestatedOperation;
  holdsParagraph: BindListedOperationOptions["holdsParagraph"];
  initialNextRevisionId: number;
  applyOne: ApplyOneListedOperation;
  /** How a result the session cannot show or stage refuses an operation. */
  sessionRefusal: (error: CanonicalSessionError) => StepRefusal;
  /** Why a separate call would refuse the step, checked after each one. */
  verifyStep?: (args: {
    beforeDocument: Document;
    beforeProjection: CanonicalProjection;
    afterDocument: Document;
    afterProjection: CanonicalProjection;
    operation: FolioDocumentOperation;
    entry: FolioDocumentOperationResult["applied"][number];
    deletionSpans?: readonly { from: number; to: number }[];
    /** What the batch applied so far, this step included. */
    batches: readonly CanonicalStagedBatch[];
  }) => StepRefusal | null;
};

export type StepRefusal = {
  reason: FolioAIEditSkipReason;
  message: string;
  ground?: CanonicalRefusalGround;
};

export type RunListedBatchResult = {
  skipped: FolioAIEditSkippedOperation[];
  refusals: Map<string, CanonicalRefusalGround>;
  normalizations: FolioAIEditNormalization[];
  appliedById: Map<string, FolioDocumentOperationResult["applied"][number]>;
  /** The words each tracked replacement deletes, by their snapshot positions. */
  deletionSpansById: Map<string, readonly { from: number; to: number }[]>;
  batches: CanonicalStagedBatch[];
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
  restateAtListStart,
  holdsParagraph,
  initialNextRevisionId,
  applyOne,
  sessionRefusal,
  verifyStep,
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
  const batches: CanonicalStagedBatch[] = [];
  let reuseStaging = true;
  let nextRevisionId = initialNextRevisionId;

  const snapshotBookmarks = editingBookmarksOf(snapshotProjection.doc);
  const getSnapshotNoteReferences = createLazyNoteReferenceReader(
    snapshotProjection.doc,
  );
  const translator = BatchAddressTranslator.fromDocument(
    snapshotDocument,
    story,
    {
      isAddressableParagraph: (id) =>
        snapshotProjection.paragraph(id) !== undefined,
    },
  );

  // Phase A: bind every operation once against the snapshot (batch rule "Binding").
  const boundEntries: (BoundListedOperation | null)[] = [];
  for (const operation of batch.operations) {
    const bound = bindListedOperation({
      operation,
      batch,
      snapshotAnchors,
      snapshotProjection,
      bindTableStructure: (id) => translator.bindTableStructure(id),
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
      skipped,
      refusals,
      normalizations,
      appliedById,
      deletionSpansById,
      batches,
      reuseStaging,
      nextRevisionId,
    };
  }

  // Phase B: translate and apply each bound operation in listed order.
  let document = snapshotDocument;
  let liveProjection = snapshotProjection;
  const getLiveNoteReferences = (): NoteReferenceLabels =>
    collectNoteReferenceLabels(liveProjection.doc);
  const liveReservedBlockIds = new Set(session.reservedBlockIds);

  for (const [entryIndex, entry] of boundEntries.entries()) {
    if (entry === null) continue;
    const { operation, snapshotBlockId } = entry;
    let { listStart } = entry;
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

    let translatedOperation = translated.operation;
    if (translated.atListStart === true) {
      const blockId = blockIdOfOperation(translatedOperation);
      const held =
        liveProjection.paragraph(blockId) ??
        panic("A list start names no paragraph", { blockId });
      const $held = liveProjection.doc.resolve(held.start - 1);
      listStart = { blockId, position: $held.start() };
    } else if (listStart !== undefined) {
      const restated = restateAtListStart({
        operation:
          batch.operations[entryIndex] ??
          panic("A bound operation is not in its batch", { id: operation.id }),
        listBlockId: blockIdOfOperation(translated.operation),
        projection: liveProjection,
      });
      if (restated.isErr()) {
        const { reason, detail, ground } = restated.error;
        skipped.push({
          id: operation.id,
          reason,
          ...(detail === undefined ? {} : { message: detail }),
        });
        if (ground !== undefined) refusals.set(operation.id, ground);
        if (batch.atomic) break;
        continue;
      }
      ({ operation: translatedOperation, listStart } = restated.value);
    }

    const outcome = applyOne({
      originalOperation: operation,
      translatedOperation,
      ...(translated.resolvedRange === undefined
        ? {}
        : { resolvedRange: translated.resolvedRange }),
      ...(translated.resolvedColumnIndex === undefined
        ? {}
        : { resolvedColumnIndex: translated.resolvedColumnIndex }),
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

    const nonEmptyStepBatches = outcome.stepBatches.filter(
      (stepBatch) => stepBatch.length > 0,
    );
    const isLastEntry = entryIndex + 1 === boundEntries.length;
    const shouldNormalizeAfter =
      outcome.listNormalized === true && !isLastEntry;
    const stagedStep = nonEmptyStepBatches.map(
      (ops, index): CanonicalStagedBatch =>
        shouldNormalizeAfter && index === nonEmptyStepBatches.length - 1
          ? { ops, normalizeAfter: true }
          : { ops },
    );
    let stepRefusal: StepRefusal | null = null;
    let nextProjection: CanonicalProjection | undefined;
    // The last operation's result is projected when the batch is staged.
    if (verifyStep !== undefined || !isLastEntry) {
      const projected = session.projectDraft(
        outcome.nextDocument,
        story,
        liveProjection,
      );
      if (projected.isErr()) stepRefusal = sessionRefusal(projected.error);
      else {
        nextProjection = projected.value;
        stepRefusal =
          verifyStep?.({
            beforeDocument: document,
            beforeProjection: liveProjection,
            afterDocument: outcome.nextDocument,
            afterProjection: nextProjection,
            operation,
            entry: outcome.entry,
            ...(outcome.deletionSpans === undefined
              ? {}
              : { deletionSpans: outcome.deletionSpans }),
            batches: [...batches, ...stagedStep],
          }) ?? null;
      }
    }
    if (stepRefusal !== null) {
      const { reason, message, ground } = stepRefusal;
      skipped.push({ id: operation.id, reason, message });
      if (ground !== undefined) refusals.set(operation.id, ground);
      // The refused step may stand in the shared staging already.
      reuseStaging = false;
      if (batch.atomic) break;
      continue;
    }

    for (const id of outcome.blockIds) liveReservedBlockIds.add(id);
    const prevDocument = document;
    document = outcome.nextDocument;
    batches.push(...stagedStep);
    if (reuseStaging) reuseStaging = outcome.stagedVerified;
    nextRevisionId = Math.max(nextRevisionId, outcome.nextRevisionId);
    normalizations.push(...outcome.normalizations);
    if (outcome.deletionSpans !== undefined)
      deletionSpansById.set(
        operation.id,
        snapshotSpansOf({
          spans: outcome.deletionSpans,
          entry,
          translator,
          liveProjection,
          snapshotProjection,
        }),
      );
    appliedById.set(operation.id, outcome.entry);

    if (nextProjection !== undefined && !isLastEntry) {
      liveProjection = nextProjection;
      const projectionAfter = liveProjection;
      translator.record({
        ops: outcome.flatOps,
        before: prevDocument,
        after: document,
        hasLiveParagraph: (id) => projectionAfter.paragraph(id) !== undefined,
        candidateRemovedIds: [blockIdOfOperation(translatedOperation)],
        ...(operation.type === "insertAfterBlock" ||
        ((operation.type === "insertTable" ||
          operation.type === "insertSignatureTable") &&
          operation.position !== "before")
          ? { insertedAfterSnapshotId: snapshotBlockId }
          : {}),
        ...(operation.type === "insertTableRow" &&
        operation.position !== "before" &&
        entry.tableBinding !== undefined
          ? { insertedAfterRowKey: entry.tableBinding.rowKey }
          : {}),
        ...(operation.type === "insertTableColumn" &&
        operation.position !== "before" &&
        entry.tableBinding !== undefined
          ? { insertedAfterColKey: entry.tableBinding.colEndKey }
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
    skipped,
    refusals,
    normalizations,
    appliedById,
    deletionSpansById,
    batches,
    reuseStaging,
    nextRevisionId,
  };
};
