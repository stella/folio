/**
 * A batch, judged as the contract states it (docs/document-operation-batches.md):
 * each operation, sent as a call of its own to the document the ones listed
 * before it left, does what it asks (`assertBatchRequested`), and the batch
 * leaves what those calls leave (`batchDifferences`). Neither half models what
 * operations do to each other: the first meets each on a real document, the
 * second compares two real documents.
 */
import assert from "node:assert/strict";

import type { FolioDocumentStoryHandle } from "@stll/folio-core/server";

import {
  type ListedOperation,
  replayInListedOrder,
} from "./contract-replay.ts";
import type { openReviewer } from "./documents.ts";
import { batchDifferences } from "./metamorphic.ts";
import { coreBatch, type Mode, type Operation } from "./operations.ts";
import {
  assertRequestedOutcome,
  capture,
  type CaptureOptions,
  type Outcome,
  type Pre,
} from "./oracle.ts";

type Reviewer = Awaited<ReturnType<typeof openReviewer>>;

const MAIN: FolioDocumentStoryHandle = { type: "main" };

type AssertBatchRequestedOptions = {
  /** The document the batch was read at, and that state as captured. */
  before: Reviewer;
  pre: Pre;
  /** The document after the batch. */
  after: Reviewer;
  operations: readonly ListedOperation[];
  /** What the batch's receipt says of them. */
  outcome: Outcome;
  mode: Mode;
  atomic?: boolean;
  context: string;
} & CaptureOptions;

/** Every operation of a batch does what it asks, on the document it meets. */
export const assertBatchRequested = async ({
  before,
  pre,
  after,
  operations,
  outcome,
  mode,
  atomic = false,
  context,
  story = MAIN,
  step,
}: AssertBatchRequestedOptions): Promise<void> => {
  // One operation meets the document the batch was read at; a batch that
  // applied nothing leaves that document alone.
  if (operations.length < 2 || outcome.applied.length === 0)
    await assertRequestedOutcome(after, pre, outcome, context);
  if (operations.length < 2) return;
  const inTurn = before.fork();
  const { readings } = replayInListedOrder({
    target: inTurn,
    operations,
    mode,
    ...(story.type === "main" ? {} : { story }),
    atomic,
    read: (_target, call) => ({ call, left: inTurn.fork() }),
  });
  let standing = before;
  for (const [index, { call, left }] of readings.entries()) {
    if (call.status === "not sent") continue;
    await assertRequestedOutcome(
      left,
      await capture(standing, mode, {
        story,
        ...(step === undefined ? {} : { step }),
      }),
      {
        applied: call.status === "applied" ? [call.sent] : [],
        attempted: [call.sent],
      },
      `${context}, call ${String(index + 1)} of ${String(readings.length)} (${JSON.stringify(call.sent)})`,
    );
    standing = left;
  }
};

/** Apply `operations` as one core batch in `mode`, and hold it to the contract. */
export const applyChecked = async (
  reviewer: Reviewer,
  operations: readonly Operation[],
  mode: Mode,
  context: string,
): Promise<{ applied: string[]; issues: string[] }> => {
  const before = reviewer.fork();
  const pre = await capture(reviewer, mode);
  const batch = coreBatch(operations, mode);
  const result = reviewer.applyDocumentOperations(batch as never, {
    undefinedReferences: "refuse",
  });
  const applied = new Set(result.applied.map(({ id }) => id));
  const issues = result.issues.map(
    (issue) => `${issue.operationId}: ${issue.code}`,
  );
  const label = `${context} ${JSON.stringify(operations)} (refused: ${issues.join(", ") || "none"})`;
  await assertBatchRequested({
    before,
    pre,
    after: reviewer,
    operations: batch.operations as never,
    outcome: {
      applied: batch.operations.filter((operation) =>
        applied.has(operation.id),
      ),
    },
    mode,
    context: label,
  });
  if (operations.length > 1)
    assert.deepEqual(
      await batchDifferences({
        before,
        after: reviewer,
        batch: batch as never,
        result,
        story: MAIN,
      }),
      [],
      `${label}: the batch leaves otherwise than its operations one at a time`,
    );
  return { applied: [...applied], issues };
};
