/**
 * Verifies the shared insertion-gap rules in `oracle.ts` and `metamorphic.ts`:
 * - swapping two insertions in a shared gap fails the oracle check;
 * - a paragraph still holding deleted words continues to part the gap.
 */
import assert from "node:assert/strict";
import { test } from "node:test";

import { fromMarkdown } from "@stll/folio-core/markdown";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "@stll/folio-core/server";

import { openReviewer, packDocument } from "../support/documents.ts";
import { pendingDeletedParagraphPartsGap } from "../support/metamorphic.ts";
import { assertRequestedOutcome, capture } from "../support/oracle.ts";

const threeParagraphs = async () =>
  packDocument(
    fromMarkdown(
      ["First clause.", "Middle clause.", "Third clause."].join("\n\n"),
    ),
  );

test("swapping two insertions in a shared gap turns the oracle red", async () => {
  const bytes = await threeParagraphs();
  const reviewer = await openReviewer(bytes);
  const blocks = reviewer.getContent();
  const first = blocks[0]?.id;
  const middle = blocks[1]?.id;
  assert.ok(first && middle);

  const pre = await capture(reviewer, "tracked-changes");
  const operations = [
    {
      id: "op-before",
      type: "insertBeforeBlock" as const,
      blockId: middle,
      text: "Before middle.",
    },
    {
      id: "op-after",
      type: "insertAfterBlock" as const,
      blockId: first,
      text: "After first.",
    },
  ];
  // Apply in the opposite order to simulate a swapped folio result.
  const swapped = [...operations].reverse();
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: swapped,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  await assert.rejects(
    () =>
      assertRequestedOutcome(
        reviewer,
        pre,
        { applied: operations, attempted: operations },
        "swapped shared gap",
      ),
    /the result is not what was asked/,
  );
});

test("a paragraph still holding deleted words parts the gap in the oracle", async () => {
  const bytes = await threeParagraphs();
  const reviewer = await openReviewer(bytes);
  const blocks = reviewer.getContent();
  const first = blocks[0]?.id;
  const middle = blocks[1]?.id;
  const third = blocks[2]?.id;
  assert.ok(first && middle && third);

  // Tracked deletion leaves `middle` holding deleted words between `first` and `third`.
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "del", type: "deleteBlock", blockId: middle }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );

  const pre = await capture(reviewer, "tracked-changes");
  const operations = [
    {
      id: "op-before",
      type: "insertBeforeBlock" as const,
      blockId: third,
      text: "Before third.",
    },
    {
      id: "op-after",
      type: "insertAfterBlock" as const,
      blockId: first,
      text: "After first.",
    },
  ];
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  assert.equal(result.applied.length, 2);
  // Folio puts "After first." before the deleted paragraph and "Before third."
  // after it; the oracle agrees because the deleted paragraph still parts the gap.
  await assertRequestedOutcome(
    reviewer,
    pre,
    { applied: operations, attempted: operations },
    "deleted paragraph parts gap",
  );
});

test("pendingDeletedParagraphPartsGap requires a non-empty separating paragraph and both sides applied", () => {
  const directBlocks = [
    { type: "paragraph", paraId: "A", content: [{ type: "run" }] },
    { type: "paragraph", paraId: "B", content: [{ type: "run" }] },
  ];
  const ops = [
    {
      id: "op-before",
      type: "insertBeforeBlock",
      blockId: "B",
      text: "X",
    },
    {
      id: "op-after",
      type: "insertAfterBlock",
      blockId: "A",
      text: "Y",
    },
  ];
  // Empty pending-deleted paragraph shares one gap with direct mode: non-skip.
  const emptyBetween = [
    directBlocks[0]!,
    {
      type: "paragraph",
      paraId: "D",
      content: [],
      pPrMark: { kind: "del" },
    },
    directBlocks[1]!,
  ];
  assert.equal(
    pendingDeletedParagraphPartsGap(
      directBlocks,
      emptyBetween,
      { type: "main" },
      ops,
      new Set(["op-before", "op-after"]),
    ),
    false,
  );
  // Non-empty pending-deleted paragraph with one refused side: non-skip.
  const wordsBetween = [
    directBlocks[0]!,
    {
      type: "paragraph",
      paraId: "D",
      content: [{ type: "deletion" }],
      pPrMark: { kind: "del" },
    },
    directBlocks[1]!,
  ];
  assert.equal(
    pendingDeletedParagraphPartsGap(
      directBlocks,
      wordsBetween,
      { type: "main" },
      ops,
      new Set(["op-before"]),
    ),
    false,
  );
  // Non-empty pending-deleted paragraph with both sides applied: parts the gap.
  assert.equal(
    pendingDeletedParagraphPartsGap(
      directBlocks,
      wordsBetween,
      { type: "main" },
      ops,
      new Set(["op-before", "op-after"]),
    ),
    true,
  );
});
