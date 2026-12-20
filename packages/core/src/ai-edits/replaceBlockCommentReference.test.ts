/**
 * A whole-block replacement names for retirement only the comments whose
 * reference mark its block holds (`rangeCommentIdsRetiredWithBlock`), so
 * the edit never refuses one whose mark stands in a later paragraph or that
 * has none. Such a comment, holding only the replaced words, still retires
 * as any comment left with no words does.
 */
import { expect, test } from "bun:test";

import {
  paragraphsDocx,
  reviewComment,
  textRun,
} from "../__tests__/operationBatchDocuments";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import type { ParagraphContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const REFERENCES = ["next", "none"] as const;
const MODES = ["direct", "tracked-changes"] as const;

/** A range opening in the first block and ending past an empty one. */
const open = (reference: (typeof REFERENCES)[number]) => {
  const last: ParagraphContent[] = [
    { type: "commentRangeEnd", id: 1 },
    ...(reference === "next"
      ? [{ type: "commentReference", id: 1 } as const]
      : []),
    textRun("Next."),
  ];
  return paragraphsDocx(
    [[{ type: "commentRangeStart", id: 1 }, textRun("Alpha")], [], last],
    [reviewComment(1)],
  ).then((buffer) =>
    FolioDocxReviewer.fromBuffer(buffer, { session: "canonical" }),
  );
};

for (const reference of REFERENCES)
  for (const mode of MODES)
    test(`a block replacement applies over a comment it opens whose reference mark is ${reference === "next" ? "in a later paragraph" : "missing"}, ${mode}`, async () => {
      const reviewer = await open(reference);
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [
            {
              id: "replace",
              type: "replaceBlock",
              blockId: "10000000",
              text: "Zulu",
            },
          ],
        },
        { undefinedReferences: "refuse" },
      );
      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual(["replace"]);
      if (mode === "tracked-changes") {
        expect(result.receipts.at(0)?.retiredCommentIds).toEqual([1]);
        expect(reviewer.acceptAll().skipped).toEqual([]);
      }
      expect(reviewer.getComments()).toEqual([]);
    });

const SHAPES: Record<string, { first: ParagraphContent[]; text: string }> = {
  "a mark after the words": {
    first: [
      { type: "commentRangeStart", id: 1 },
      textRun("Alpha"),
      { type: "commentReference", id: 1 },
    ],
    text: "Zulu",
  },
  "a mark and no words": {
    first: [
      { type: "commentRangeStart", id: 1 },
      { type: "commentReference", id: 1 },
    ],
    text: "Zulu",
  },
  "a mark between tabs": {
    first: [
      { type: "commentRangeStart", id: 1 },
      {
        type: "run",
        content: [{ type: "text", text: "Alpha" }, { type: "tab" }],
      },
      { type: "commentReference", id: 1 },
      {
        type: "run",
        content: [{ type: "tab" }, { type: "text", text: "Beta" }],
      },
    ],
    text: "Gamma\t\tDelta",
  },
};

for (const [shape, { first, text }] of Object.entries(SHAPES))
  test(`a direct block replacement retiring a comment it opens takes the block whole, ${shape}`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await paragraphsDocx(
        [first, [], [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")]],
        [reviewComment(1)],
      ),
      { session: "canonical" },
    );
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "replace", type: "replaceBlock", blockId: "10000000", text },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(reviewer.snapshot().blocks.at(0)?.text).toBe(text);
    expect(reviewer.getComments()).toEqual([]);
  });

for (const mode of MODES)
  test(`a block replacement keeps a comment whose reference mark a pending deletion holds, ${mode}`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await paragraphsDocx(
        [
          [
            { type: "commentRangeStart", id: 1 },
            textRun("Alpha"),
            {
              type: "deletion",
              info: { id: 90, author: "B", date: "2026-01-01T00:00:00Z" },
              content: [textRun("old"), { type: "commentReference", id: 1 }],
            },
          ],
          [],
          [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")],
        ],
        [reviewComment(1)],
      ),
      { session: "canonical" },
    );
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "replace",
            type: "replaceBlock",
            blockId: "10000000",
            text: "Zulu",
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(result.receipts.at(0)?.retiredCommentIds).toBeUndefined();
    expect(reviewer.getComments().map(({ id }) => id)).toEqual([1]);
  });
