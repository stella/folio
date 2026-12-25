/** A batch against its operations one at a time, through the contract's replay. */

import assert from "node:assert/strict";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "@stll/folio-core/server";

import { replayInListedOrder, stampsOfBatch } from "./contract-replay.ts";
import {
  collectBaselineIds,
  normalizeDocumentForComparison,
} from "./document-comparison.ts";
import { openReviewer } from "./documents.ts";
import { rowsOf } from "./oracle.ts";

export const view = (reviewer: Awaited<ReturnType<typeof openReviewer>>) =>
  rowsOf(reviewer).map(
    ({ text, kind, styleId, headingLevel, listReference }) => ({
      text,
      kind,
      styleId,
      headingLevel,
      listReference,
    }),
  );

type Mode = "direct" | "tracked-changes" | "suggested";

/**
 * Apply `operations` as one batch and one at a time in the order listed, to
 * independent copies: the same answers and the same document, live and with
 * every change accepted. Gives the batch's answers,
 * its texts and what accepting leaves of it.
 */
export const compareWithReplay = async (
  fixture: Uint8Array,
  mode: Mode,
  operations: readonly FolioDocumentOperation[],
) => {
  const context = `${mode}: ${operations.map(({ id }) => id).join(", ")}`;
  const batched = await openReviewer(fixture);
  const batch = batched.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...operations],
    },
    { snapshot: batched.snapshot(), undefinedReferences: "refuse" },
  );
  const inTurn = await openReviewer(fixture);
  const baseline = collectBaselineIds(inTurn.toDocument());
  const assertSameDocument = (label: string) => {
    assert.deepEqual(view(batched), view(inTurn), label);
    assert.deepEqual(
      normalizeDocumentForComparison(batched.toDocument(), baseline),
      normalizeDocumentForComparison(inTurn.toDocument(), baseline),
      label,
    );
  };
  const { outcomes } = replayInListedOrder({
    target: inTurn,
    operations,
    mode,
    stampForIndex: stampsOfBatch({ after: batched, result: batch }),
    read: () => undefined,
  });
  const reasons = new Map(batch.skipped.map(({ id, reason }) => [id, reason]));
  const answers = operations.map(({ id }) => reasons.get(id) ?? "applied");
  assert.equal(
    batch.applied.length + batch.skipped.length,
    operations.length,
    context,
  );
  assert.deepEqual(
    answers,
    outcomes.map((outcome) =>
      outcome.status === "applied" ? "applied" : outcome.reason,
    ),
    context,
  );
  assertSameDocument(context);
  const texts = view(batched).map(({ text }) => text);
  for (const reviewer of [batched, inTurn]) {
    for (const { suggestionId } of reviewer.exportPendingSuggestions())
      reviewer.acceptSuggestion(suggestionId);
    reviewer.acceptAll();
  }
  assertSameDocument(`${context}: accepted`);
  return {
    answers,
    texts,
    /** The batch's document with every change accepted. */
    accepted: batched.getContent().map(({ id: _id, ...block }) => block),
  };
};
