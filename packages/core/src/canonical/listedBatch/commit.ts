/**
 * Final commit stage for a listed-order batch: staging, tracked fidelity
 * backstop, receipts, dry-run handling, publish, and undo handle.
 */
import { panic, type Result } from "better-result";
import type { EditorState } from "prosemirror-state";

import type { OpStory } from "@stll/docx-core/ops";

import { changedFolioParagraphs } from "../../ai-edits/snapshot";
import type {
  FolioAIEditSkippedOperation,
  FolioAIEditSkipReason,
} from "../../ai-edits/types";
import type {
  FolioDocumentOperationBatch,
  FolioDocumentOperationResult,
  FolioDocumentOperationStory,
  FolioDocumentOperationUndoHandle,
} from "../../document-operations";
import type { CanonicalRefusalGround } from "../../types/canonicalCapabilities";
import type { Document } from "../../types/document";
import type { CanonicalAdmission } from "../canonicalLockGuard";
import { keepStandingRevisionReceipts } from "../canonicalRevisionReceipts";
import type {
  CanonicalCommit,
  CanonicalProjection,
  CanonicalSelection,
  CanonicalSession,
  CanonicalSessionError,
  CanonicalStagedBatch,
} from "../canonicalSession";
import { verifyTrackedOperations } from "../canonicalTrackedBatchFidelity";
import type { RunListedBatchResult } from "./run";

export type ListedBatchStaging = {
  prepare: (
    state: EditorState,
    selection: CanonicalSelection,
  ) => Result<CanonicalCommit, CanonicalSessionError>;
  prepareBatches: (
    state: EditorState,
    batches: readonly CanonicalStagedBatch[],
    selection: CanonicalSelection,
  ) => Result<CanonicalCommit, CanonicalSessionError>;
};

export type CommitListedBatchOptions = {
  batch: FolioDocumentOperationBatch;
  story: OpStory;
  publicStory: FolioDocumentOperationStory;
  session: CanonicalSession;
  state: EditorState;
  snapshotDocument: Document;
  snapshotProjection: CanonicalProjection;
  snapshotRead: Parameters<typeof changedFolioParagraphs>[0]["read"];
  lockAdmission: CanonicalAdmission;
  run: RunListedBatchResult;
  operationStaging: ListedBatchStaging;
  stagingRefusalReason: (
    reason: CanonicalSessionError["reason"],
    ground: CanonicalRefusalGround,
  ) => FolioAIEditSkipReason;
  buildResult: (args: {
    applied: FolioDocumentOperationResult["applied"];
    skipped: readonly FolioAIEditSkippedOperation[];
    refusals: ReadonlyMap<string, CanonicalRefusalGround>;
    undoHandle: FolioDocumentOperationUndoHandle | null;
    nextRevisionId: number;
    disposition?: "normal" | "refused";
  }) => FolioDocumentOperationResult;
  publish: (commit: CanonicalCommit) => boolean;
  registerUndoHandle: (args: {
    startVersion: number;
    story: OpStory;
  }) => FolioDocumentOperationUndoHandle;
  getState: (story: OpStory) => EditorState | null;
  snapshotState: (
    state: EditorState,
  ) => Parameters<typeof changedFolioParagraphs>[0]["after"];
  /**
   * Run the batch again checking each operation as a separate call would be,
   * for one that fails as a whole. Absent once that has been done.
   */
  retryStepwise?: (
    failed: "staging" | "fidelity",
  ) => FolioDocumentOperationResult;
};

/** Stage, verify, and publish one listed-order batch as a single transaction. */
export const commitListedBatch = ({
  batch,
  story,
  publicStory,
  session,
  state,
  snapshotDocument,
  snapshotProjection,
  snapshotRead,
  lockAdmission,
  run,
  operationStaging,
  stagingRefusalReason,
  buildResult,
  publish,
  registerUndoHandle,
  getState,
  snapshotState,
  retryStepwise,
}: CommitListedBatchOptions): FolioDocumentOperationResult => {
  const {
    skipped,
    refusals,
    appliedById,
    deletionSpansById,
    batches,
    reuseStaging,
    nextRevisionId,
  } = run;

  if (batch.atomic && skipped.length > 0) {
    return buildResult({
      applied: [],
      skipped,
      refusals,
      undoHandle: null,
      nextRevisionId,
    });
  }
  if (batches.every(({ ops }) => ops.length === 0)) {
    return buildResult({
      applied: batch.operations.flatMap(({ id }) =>
        appliedById.has(id) ? [{ id }] : [],
      ),
      skipped,
      refusals,
      undoHandle: null,
      nextRevisionId,
    });
  }

  const prepared = snapshotProjection
    .selectionAt(state)
    .andThen((selection) =>
      reuseStaging
        ? operationStaging.prepare(state, selection)
        : operationStaging.prepareBatches(state, batches, selection),
    );
  if (prepared.isErr()) {
    // Separate calls keep the operations before the one that cannot stand.
    if (retryStepwise !== undefined && appliedById.size > 1)
      return retryStepwise("staging");
    const { reason, ground, message } = prepared.error;
    const skipReason = stagingRefusalReason(reason, ground);
    for (const { id } of appliedById.values()) {
      if (reason !== "noChange") refusals.set(id, ground);
      skipped.push({ id, reason: skipReason, message });
    }
    return buildResult({
      applied: [],
      skipped,
      refusals,
      undoHandle: null,
      nextRevisionId,
    });
  }

  // A stepwise run has judged, and recorded the comments of, each operation.
  if (
    batch.mode !== "direct" &&
    batch.mode !== "suggested" &&
    retryStepwise !== undefined
  ) {
    const trackedOperations = [...appliedById.values()];
    const verdict = verifyTrackedOperations({
      story,
      admission: lockAdmission,
      before: { document: snapshotDocument, projection: state.doc },
      after: {
        document: prepared.value.document,
        projection: prepared.value.projection.doc,
      },
      applied: trackedOperations,
      operations: batch.operations,
      sourceRanges: deletionSpansById,
    });
    if (trackedOperations.length > 1 && verdict.type !== "kept")
      return retryStepwise("fidelity");
    if (verdict.type === "refused") {
      const { message } = verdict;
      for (const { id } of trackedOperations)
        skipped.push({ id, reason: "invalidResult", message });
      return buildResult({
        applied: [],
        skipped,
        refusals,
        undoHandle: null,
        nextRevisionId,
        disposition: "refused",
      });
    }
  }

  keepStandingRevisionReceipts({
    document: prepared.value.document,
    applied: appliedById,
  });
  const applied = batch.operations.flatMap(({ id }) => {
    const entry = appliedById.get(id);
    if (entry === undefined) return [];
    return [
      batch.dryRun
        ? {
            id,
            ...(entry.paragraphIdentity === undefined
              ? {}
              : { paragraphIdentity: entry.paragraphIdentity }),
            ...(entry.retiredCommentIds === undefined
              ? {}
              : { retiredCommentIds: entry.retiredCommentIds }),
            ...(entry.blockIds === undefined
              ? {}
              : { blockIds: entry.blockIds }),
          }
        : entry,
    ];
  });
  if (batch.dryRun) {
    return buildResult({
      applied,
      skipped,
      refusals,
      undoHandle: null,
      nextRevisionId,
    });
  }

  const startVersion = session.version;
  if (!publish(prepared.value)) {
    for (const { id } of applied)
      skipped.push({ id, reason: "documentNotEditable" });
    return buildResult({
      applied: [],
      skipped,
      refusals,
      undoHandle: null,
      nextRevisionId,
    });
  }
  const handle = registerUndoHandle({ startVersion, story });
  const committed =
    getState(story) ??
    panic("A story the batch just committed to has no state.");
  return {
    ...buildResult({
      applied,
      skipped,
      refusals,
      undoHandle: handle,
      nextRevisionId,
    }),
    paragraphs: changedFolioParagraphs({
      read: snapshotRead,
      after: snapshotState(committed),
      story: publicStory,
    }),
  };
};
