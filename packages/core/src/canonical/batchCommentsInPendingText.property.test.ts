/**
 * Comments, formatting and replacements over text another reviewer has
 * pending: a comment cuts the pending record in two, and a replacement can
 * take a comment out with its words. The steps after either still take free
 * ids and find their own words, as calls of their own do.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import type { FolioAITextRangeHandle } from "../ai-edits/types";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";

setDefaultTimeout(propertyTestTimeout(120_000));

const HELD = "10000001";
const WORDS = "The parties agree to these terms.";
const REWRITTEN = "The heirs accept some of those terms.";

const createPendingDocument = async (): Promise<ArrayBuffer> => {
  const plain = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: HELD,
            content: [
              { type: "run", content: [{ type: "text", text: WORDS }] },
            ],
          },
          { type: "paragraph", paraId: "10000002", content: [] },
        ],
      },
    },
  });
  const earlier = await FolioDocxReviewer.fromBuffer(plain, {
    author: "Earlier reviewer",
    session: "canonical",
  });
  const { skipped } = earlier.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "rewrite", type: "replaceBlock", blockId: HELD, text: REWRITTEN },
        { id: "add", type: "insertAfterBlock", blockId: HELD, text: "Added." },
      ],
    },
    { snapshot: earlier.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
  return await earlier.toBuffer();
};

const rangeOver = (
  startOffset: number,
  endOffset: number,
): FolioAITextRangeHandle => ({
  type: "textRange",
  story: "main",
  blockId: HELD,
  startOffset,
  endOffset,
  selectedTextHash: hashFolioAIBlockText(
    REWRITTEN.slice(startOffset, endOffset),
  ),
});

/** The replacement takes the comment out; the last range follows its word. */
const REPLACED_COMMENTED_WORD: FolioDocumentOperation[] = [
  {
    id: "op-1",
    type: "commentOnRange",
    range: rangeOver(0, 3),
    comment: { text: "Check." },
  },
  { id: "op-2", type: "replaceRange", range: rangeOver(0, 3), replace: "new" },
  {
    id: "op-3",
    type: "formatRange",
    range: rangeOver(4, 9),
    formatting: { italic: true },
  },
];

/** Whole words, so the ranges of one batch often meet or overlap. */
const WORD_SPANS = [...REWRITTEN.matchAll(/\w+/gu)].map(
  ({ index, 0: word }) => ({
    from: index,
    to: index + word.length,
  }),
);

const rangeArbitrary = fc
  .tuple(fc.constantFrom(...WORD_SPANS), fc.constantFrom(...WORD_SPANS))
  .map(([one, other]) =>
    rangeOver(Math.min(one.from, other.from), Math.max(one.to, other.to)),
  );

const operationsArbitrary = fc
  .array(
    fc.record({
      kind: fc.constantFrom("comment", "format", "replace"),
      range: rangeArbitrary,
    }),
    { minLength: 2, maxLength: 4 },
  )
  .map((steps) =>
    steps.map(({ kind, range }, index): FolioDocumentOperation => {
      const id = `op-${String(index + 1)}`;
      switch (kind) {
        case "comment":
          return {
            id,
            type: "commentOnRange",
            range,
            comment: { text: "Check." },
          };
        case "format":
          return {
            id,
            type: "formatRange",
            range,
            formatting: { italic: true },
          };
        case "replace":
          return { id, type: "replaceRange", range, replace: "new" };
        default: {
          const unreachable: never = kind;
          return unreachable;
        }
      }
    }),
  );

test("a batch over pending text equals its operations one at a time", async () => {
  const bytes = await createPendingDocument();
  await assertProperty(
    fc.asyncProperty(
      operationsArbitrary,
      fc.constantFrom("tracked-changes", "direct", "suggested"),
      async (operations, mode) => {
        await expectBatchEqualsReplay({ bytes, operations, mode });
      },
    ),
    {
      id: "batch-comments-in-pending-text",
      numRuns: 60,
      examples: [[REPLACED_COMMENTED_WORD, "direct"]],
    },
  );
});

test("a range that names other words is stale in a batch, as on its own", async () => {
  const bytes = await createPendingDocument();
  const range = {
    ...rangeOver(0, 3),
    selectedTextHash: hashFolioAIBlockText("Any"),
  };
  for (const mode of ["tracked-changes", "direct", "suggested"] as const)
    await expectBatchEqualsReplay({
      bytes,
      operations: [
        { id: "op-1", type: "commentOnRange", range, comment: { text: "?" } },
        { id: "op-2", type: "replaceRange", range, replace: "new" },
        {
          id: "op-3",
          type: "formatRange",
          range: rangeOver(4, 9),
          formatting: { italic: true },
        },
      ],
      mode,
    });
});

test("an operation on a block the document no longer holds misses it, as on its own", async () => {
  const bytes = await createPendingDocument();
  const blockId = "7ABCDEF0";
  const range = {
    ...rangeOver(0, 3),
    blockId,
    selectedTextHash: hashFolioAIBlockText("Any"),
  };
  const operations: FolioDocumentOperation[] = [
    { id: "op-1", type: "commentOnRange", range, comment: { text: "?" } },
    { id: "op-2", type: "formatRange", range, formatting: { italic: true } },
    { id: "op-3", type: "deleteBlock", blockId },
  ];
  for (const mode of ["tracked-changes", "direct"] as const) {
    await expectBatchEqualsReplay({ bytes, operations, mode });
    for (const operation of operations) {
      const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
      const { skipped } = reviewer.applyOperations([operation], {
        snapshot: reviewer.snapshot(),
        mode,
        undefinedReferences: "refuse",
      });
      expect(skipped.map(({ reason }) => reason)).toEqual(["missingBlock"]);
    }
  }
});
