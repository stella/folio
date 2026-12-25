/**
 * Contract-level batch-vs-single-call replay comparator (`expectBatchEqualsReplay`).
 *
 * Delegates listed-order replay to the single oracle in `./contract-replay`,
 * then compares:
 * - applied and skipped operation ids with exact skip reasons;
 * - per-operation `paragraphIdentity` receipts (with created ids matched by
 *   correspondence);
 * - the full `toDocument()` across all stories (body, headers, footers,
 *   footnotes, endnotes, comments, numbering, styles, settings) with only
 *   allocated ids/stamps normalized by correspondence: live, after accepting
 *   all, and after rejecting all;
 * - per-operation revision/suggestion ownership: accepting or rejecting ONE
 *   operation's revisions (or suggestion) on forks leaves the same document on
 *   both sides;
 * - atomic batches: when replay skips, every operation is skipped (with the
 *   reason it has on its own, or `atomicBatchRejected`) and the document is
 *   untouched.
 *
 * Uses only the public `FolioDocxReviewer` surface (`@stll/folio-core/server`).
 */

import { panic } from "better-result";
import { expect } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIEditSnapshot,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
} from "@stll/folio-core/server";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";
import {
  collectBaselineIds,
  normalizeDocumentForComparison,
} from "../../../../test/consumer-scenarios/support/document-comparison";

const idKey = (id: string): string => id.toUpperCase();

type ParagraphIdentity = NonNullable<
  FolioDocumentOperationResult["applied"][number]["paragraphIdentity"]
>;

export type ExpectBatchEqualsReplayOptions = {
  bytes: ArrayBuffer | Uint8Array;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  author?: string;
  atomic?: boolean;
};

const toBuffer = (bytes: ArrayBuffer | Uint8Array): ArrayBuffer =>
  new Uint8Array(bytes).slice().buffer;

const snapshotOf = (
  reviewer: FolioDocxReviewer,
  story?: FolioEditableDocumentStoryHandle,
): FolioAIEditSnapshot => {
  if (story === undefined || story.type === "main") {
    return reviewer.snapshot();
  }
  const snap = reviewer.snapshotStory(story);
  if (snap === null) {
    throw new Error(`Missing story snapshot: ${JSON.stringify(story)}`);
  }
  return snap;
};

const applyTo = (
  reviewer: FolioDocxReviewer,
  options: {
    mode: FolioDocumentOperationMode;
    operations: readonly FolioDocumentOperation[];
    atomic?: boolean;
    story?: FolioEditableDocumentStoryHandle;
    revisionStamp?: { date: string; idSeed: number };
  },
): FolioDocumentOperationResult => {
  const snapshot = snapshotOf(reviewer, options.story);
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: options.mode,
    ...(options.atomic === undefined ? {} : { atomic: options.atomic }),
    operations: [...options.operations],
  };
  const stamp =
    options.revisionStamp === undefined
      ? {}
      : { revisionStamp: options.revisionStamp };
  return options.story === undefined || options.story.type === "main"
    ? reviewer.applyDocumentOperations(batch, {
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      })
    : reviewer.applyDocumentOperationsToStory({
        story: options.story,
        batch,
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      });
};

const acceptEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.acceptSuggestion(suggestionId);
  }
  reviewer.acceptAll();
};

const rejectEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.rejectSuggestion(suggestionId);
  }
  reviewer.rejectAll();
};

const resolveRevisions = (
  reviewer: FolioDocxReviewer,
  revisionIds: readonly number[],
  resolution: "accept" | "reject",
): void => {
  const ordered =
    resolution === "reject" ? [...revisionIds].toReversed() : revisionIds;
  for (const id of ordered) {
    if (resolution === "accept") {
      reviewer.acceptChange(id);
    } else {
      reviewer.rejectChange(id);
    }
  }
};

/**
 * Run `operations` as a batch and as restated single calls in listed order
 * (via `replayInListedOrder` from `./contract-replay`), asserting full
 * contract agreement across live, accepted, rejected, and per-operation
 * revision ownership views.
 */
export const expectBatchEqualsReplay = async ({
  bytes,
  operations,
  mode,
  story,
  author = "Reviewer",
  atomic,
}: ExpectBatchEqualsReplayOptions) => {
  const openReviewer = () =>
    FolioDocxReviewer.fromBuffer(toBuffer(bytes), {
      author,
      session: "canonical",
    });

  const batchReviewer = await openReviewer();
  const replayReviewer = await openReviewer();

  const initialDocument = batchReviewer.toDocument();
  const baseline = collectBaselineIds(initialDocument);
  const originalIds = new Set(
    snapshotOf(batchReviewer, story).blocks.map((b) => idKey(b.id)),
  );

  // 1. Run as a single batch (one timestamp for the batch).
  const batchDate = new Date(Date.UTC(2026, 0, 2, 3, 4, 0)).toISOString();
  const batchResult = applyTo(batchReviewer, {
    mode,
    operations,
    ...(atomic === undefined ? {} : { atomic }),
    ...(story === undefined ? {} : { story }),
    revisionStamp: { date: batchDate, idSeed: 100_000 },
  });

  // One undo of the batch gives the document it read back, exactly.
  if (batchResult.undoHandle !== null) {
    const undone = await openReviewer();
    const { undoHandle } = applyTo(undone, {
      mode,
      operations,
      ...(atomic === undefined ? {} : { atomic }),
      ...(story === undefined ? {} : { story }),
      revisionStamp: { date: batchDate, idSeed: 100_000 },
    });
    if (undoHandle === null) panic("An applied batch can be undone.");
    expect(undone.undoDocumentOperations(undoHandle)).toEqual({
      status: "undone",
      undoHandle,
    });
    expect(
      normalizeDocumentForComparison(undone.toDocument(), baseline),
    ).toEqual(normalizeDocumentForComparison(initialDocument, baseline));
  }

  // 2. Run as restated single calls in listed order.
  const isAtomic = atomic === true;
  const { outcomes } = replayInListedOrder({
    target: replayReviewer,
    operations,
    mode,
    ...(story === undefined ? {} : { story }),
    stampForIndex: (index) => ({
      date: batchDate,
      idSeed: 100_000 + 100 * (index + 1),
    }),
    read: () => undefined,
  });

  const replayApplied = outcomes.filter((o) => o.status === "applied");
  const replaySkipped = outcomes.filter((o) => o.status === "skipped");

  // 3. Atomic rejection: every operation is skipped (non-failing ops as
  // `atomicBatchRejected`) and the document is completely untouched.
  if (isAtomic && replaySkipped.length > 0) {
    expect(batchResult.applied).toEqual([]);
    const reasonAlone = new Map(
      replaySkipped.map(({ id, reason }) => [id, reason]),
    );
    expect(batchResult.skipped.map(({ id }) => id).toSorted()).toEqual(
      operations.map(({ id }) => id).toSorted(),
    );
    // The batch stops at an operation that cannot apply, so it may name the
    // reasons of only some, each the reason that operation has on its own.
    const named = batchResult.skipped.filter(
      ({ reason }) => reason !== "atomicBatchRejected",
    );
    expect(named).not.toEqual([]);
    expect<{ id: string; reason: string | undefined }[]>(
      named.map(({ id, reason }) => ({ id, reason })),
    ).toEqual(named.map(({ id }) => ({ id, reason: reasonAlone.get(id) })));
    expect(
      normalizeDocumentForComparison(batchReviewer.toDocument(), baseline),
    ).toEqual(normalizeDocumentForComparison(initialDocument, baseline));
    return { batchReviewer, replayReviewer, batchResult };
  }

  // 4. Compare applied & skipped ids + exact skip reasons.
  const batchSummary = [
    ...batchResult.applied.map((a) => ({ id: a.id, status: "applied" })),
    ...batchResult.skipped.map(({ id, reason }) => ({
      id,
      status: "skipped",
      reason,
    })),
  ];
  const replaySummary = [
    ...replayApplied.map((a) => ({ id: a.id, status: "applied" })),
    ...replaySkipped.map(({ id, reason }) => ({
      id,
      status: "skipped",
      reason,
    })),
  ];
  expect(batchSummary).toEqual(replaySummary);

  // 5. Compare paragraphIdentity receipt kinds (normalizing created ids).
  const normIdentity = (id: ParagraphIdentity | undefined) => {
    if (id === undefined) return undefined;
    if (id.type === "retained") {
      return {
        type: id.type,
        blockId: originalIds.has(idKey(id.blockId)) ? idKey(id.blockId) : "new",
      };
    }
    return {
      type: id.type,
      blockId: originalIds.has(idKey(id.blockId)) ? idKey(id.blockId) : "new",
      retiredBlockId: originalIds.has(idKey(id.retiredBlockId))
        ? idKey(id.retiredBlockId)
        : "new",
    };
  };
  expect(
    batchResult.applied.map((a) => ({
      id: a.id,
      identity: normIdentity(a.paragraphIdentity),
    })),
  ).toEqual(
    replayApplied.map((a) => ({
      id: a.id,
      identity: normIdentity(a.paragraphIdentity),
    })),
  );

  // 6. Compare full live `toDocument()` across all stories.
  expect(
    normalizeDocumentForComparison(batchReviewer.toDocument(), baseline),
  ).toEqual(
    normalizeDocumentForComparison(replayReviewer.toDocument(), baseline),
  );

  // 7. Compare accepted, rejected, and per-operation ownership states.
  if (mode !== "direct") {
    const batchAccepted = batchReviewer.fork();
    const replayAccepted = replayReviewer.fork();
    acceptEverything(batchAccepted);
    acceptEverything(replayAccepted);
    expect(
      normalizeDocumentForComparison(batchAccepted.toDocument(), baseline),
    ).toEqual(
      normalizeDocumentForComparison(replayAccepted.toDocument(), baseline),
    );

    const batchRejected = batchReviewer.fork();
    const replayRejected = replayReviewer.fork();
    rejectEverything(batchRejected);
    rejectEverything(replayRejected);
    expect(
      normalizeDocumentForComparison(batchRejected.toDocument(), baseline),
    ).toEqual(
      normalizeDocumentForComparison(replayRejected.toDocument(), baseline),
    );

    // Ownership: accepting or rejecting ONE operation's revisions (or
    // suggestion) leaves the same document on both sides.
    if (mode === "tracked-changes" && batchResult.applied.length >= 2) {
      const limit = Math.min(batchResult.applied.length, 20);
      for (let i = 0; i < limit; i += 1) {
        const bOp = batchResult.applied[i]!;
        const rOp = replayApplied[i]!;
        const bRevIds = bOp.revisionIds ?? [];
        const rRevIds = rOp.revisionIds ?? [];
        if (bRevIds.length === 0 && rRevIds.length === 0) continue;

        const bAccOne = batchReviewer.fork();
        const rAccOne = replayReviewer.fork();
        resolveRevisions(bAccOne, bRevIds, "accept");
        resolveRevisions(rAccOne, rRevIds, "accept");
        expect(
          normalizeDocumentForComparison(bAccOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rAccOne.toDocument(), baseline),
        );

        const bRejOne = batchReviewer.fork();
        const rRejOne = replayReviewer.fork();
        resolveRevisions(bRejOne, bRevIds, "reject");
        resolveRevisions(rRejOne, rRevIds, "reject");
        expect(
          normalizeDocumentForComparison(bRejOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rRejOne.toDocument(), baseline),
        );
      }
    } else if (mode === "suggested" && batchResult.applied.length >= 2) {
      const limit = Math.min(batchResult.applied.length, 20);
      for (let i = 0; i < limit; i += 1) {
        const opId = batchResult.applied[i]!.id;
        const bAccOne = batchReviewer.fork();
        const rAccOne = replayReviewer.fork();
        bAccOne.acceptSuggestion(opId);
        rAccOne.acceptSuggestion(opId);
        expect(
          normalizeDocumentForComparison(bAccOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rAccOne.toDocument(), baseline),
        );

        const bRejOne = batchReviewer.fork();
        const rRejOne = replayReviewer.fork();
        bRejOne.rejectSuggestion(opId);
        rRejOne.rejectSuggestion(opId);
        expect(
          normalizeDocumentForComparison(bRejOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rRejOne.toDocument(), baseline),
        );
      }
    }
  }

  return { batchReviewer, replayReviewer, batchResult };
};
