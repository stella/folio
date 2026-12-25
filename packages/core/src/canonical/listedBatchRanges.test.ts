import { panic } from "better-result";
/**
 * Where a later operation of a batch finds its words, by what an earlier one
 * did to the paragraph or table that holds them. The batch answers what its
 * operations answer one at a time (`expectBatchEqualsReplay`).
 */
import { describe, expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const AUTHOR = "AI";
const CLAUSE = "First added clause here.";

const packageOf = (markdown: string): Promise<ArrayBuffer> =>
  createDocx(fromMarkdown(markdown));

const blockIdOf = async (bytes: ArrayBuffer, text: string): Promise<string> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
  return (
    reviewer.snapshot().blocks.find((block) => block.text === text)?.id ??
    panic("The document has no such block", { text })
  );
};

const rangeOf = (blockId: string, text: string, words: string) => {
  const startOffset = text.indexOf(words);
  return {
    type: "textRange" as const,
    story: "main" as const,
    blockId,
    startOffset,
    endOffset: startOffset + words.length,
    selectedTextHash: hashFolioAIBlockText(words),
  };
};

/** The operations that name `words`, or the offset they start at. */
const editsOf = (
  blockId: string,
  text: string,
  words: string,
): FolioDocumentOperation[] => {
  const range = rangeOf(blockId, text, words);
  return [
    { id: "later", type: "replaceRange", range, replace: "yy" },
    { id: "later", type: "commentOnRange", range, comment: { text: "Note" } },
    { id: "later", type: "formatRange", range, formatting: { bold: true } },
    {
      id: "later",
      type: "splitBlock",
      blockId,
      offset: text.indexOf(words),
    },
  ];
};

const check = async (
  bytes: ArrayBuffer,
  mode: FolioDocumentOperationMode,
  operations: readonly FolioDocumentOperation[],
) => {
  const { batchResult } = await expectBatchEqualsReplay({
    bytes,
    operations,
    mode,
    author: AUTHOR,
  });
  return batchResult;
};

/** A paragraph its author added and has not had accepted. */
const pendingClause = async (): Promise<ArrayBuffer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await packageOf("One.\n\nTwo."),
    { author: AUTHOR },
  );
  const first = reviewer.snapshot().blocks[0] ?? panic("The body is empty");
  reviewer.applyOperations(
    [{ id: "add", type: "insertAfterBlock", blockId: first.id, text: CLAUSE }],
    { mode: "tracked-changes", undefinedReferences: "refuse" },
  );
  return reviewer.toBuffer();
};

describe("words beside words an earlier operation replaced", () => {
  for (const pending of [true, false])
    for (const mode of ["direct", "tracked-changes"] as const)
      test(`${pending ? "in its author's own pending paragraph" : "in settled text"}, ${mode}`, async () => {
        const bytes = pending
          ? await pendingClause()
          : await packageOf(`One.\n\n${CLAUSE}\n\nTwo.`);
        const blockId = await blockIdOf(bytes, CLAUSE);
        const replaced: FolioDocumentOperation = {
          id: "earlier",
          type: "replaceRange",
          range: rangeOf(blockId, CLAUSE, "added"),
          replace: "changed",
        };
        for (const later of ["added", "clause", "here"])
          for (const edit of editsOf(blockId, CLAUSE, later)) {
            const { applied } = await check(bytes, mode, [replaced, edit]);
            if (later !== "added")
              expect(applied.map(({ id }) => id)).toEqual(["earlier", "later"]);
          }
      }, 60_000);

  test("a point goes with the character it names, also where the removal starts", async () => {
    const bytes = await packageOf(`${CLAUSE}\n\nTwo.`);
    const blockId = await blockIdOf(bytes, CLAUSE);
    const { applied, skipped } = await check(bytes, "direct", [
      {
        id: "earlier",
        type: "replaceRange",
        range: rangeOf(blockId, CLAUSE, "added"),
        replace: "changed",
      },
      {
        id: "later",
        type: "splitBlock",
        blockId,
        offset: CLAUSE.indexOf("added"),
      },
    ]);
    expect(applied.map(({ id }) => id)).toEqual(["earlier"]);
    expect(skipped).toMatchObject([{ id: "later", reason: "removedContent" }]);
  });
});

test("words in a table part pending removal are gone for every later operation", async () => {
  const bytes = await packageOf(
    "One.\n\n| Head x | B y |\n|---|---|\n| Cell one | D two |\n| Low one | L two |\n\nEnd text.",
  );
  const blockId = await blockIdOf(bytes, "Cell one");
  const endBlockId = await blockIdOf(bytes, "D two");
  const earlier: FolioDocumentOperation[] = [
    { id: "earlier", type: "deleteTableRow", blockId },
    { id: "earlier", type: "deleteTable", blockId },
    { id: "earlier", type: "mergeTableCells", blockId, endBlockId },
  ];
  for (const structural of earlier)
    for (const text of ["Cell one", "D two"])
      for (const edit of editsOf(
        await blockIdOf(bytes, text),
        text,
        text.slice(text.indexOf(" ") + 1),
      ))
        await check(bytes, "tracked-changes", [structural, edit]);
}, 60_000);
