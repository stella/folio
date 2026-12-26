/**
 * Blocks a batch puts in one accepted gap land there as they do one at a
 * time, in batch order, past the blocks accepting removes whole: a table
 * that would take the words of a paragraph whose break is pending deletion
 * is refused whichever side it is put on, a block put before a paragraph
 * lands after the blocks the batch already put among the removed ones, and
 * a block put beside a paragraph that a direct deletion joins away lands
 * beside the paragraph now holding it.
 */

import { describe, expect, test } from "bun:test";

import type { FolioDocumentOperation } from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

type Mode = "direct" | "tracked-changes";
type Setup = (ids: readonly string[]) => FolioDocumentOperation[];

/** `texts` as paragraphs, with `setup` left pending by an earlier reviewer. */
const prepared = async (texts: readonly string[], setup: Setup) => {
  const { docx } = await ensureParaIds(
    await createDocx(fromMarkdown(texts.join("\n\n"))),
  );
  const earlier = await FolioDocxReviewer.fromBuffer(docx.slice().buffer, {
    author: "Earlier",
  });
  const ids = earlier.snapshot().blocks.map(({ id }) => id);
  for (const operation of setup(ids))
    earlier.applyOperations([operation], {
      snapshot: earlier.snapshot(),
      undefinedReferences: "refuse",
      mode: "tracked-changes",
    });
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await earlier.toBuffer(),
    { author: "Reviewer" },
  );
  return { reviewer, ids };
};

const textsOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .snapshot()
    .blocks.map(({ text }) => text)
    .filter((text) => text !== "");

type Outcome = { skipped: string[]; accepted: string[] };

/** `operations` as one batch, and one at a time in batch order. */
const batchAndOneAtATime = async (
  texts: readonly string[],
  setup: Setup,
  mode: Mode,
  operations: (ids: readonly string[]) => FolioDocumentOperation[],
): Promise<{ batch: Outcome; oneAtATime: Outcome }> => {
  const batched = await prepared(texts, setup);
  const batchSkipped = batched.reviewer
    .applyOperations(operations(batched.ids), {
      snapshot: batched.reviewer.snapshot(),
      undefinedReferences: "refuse",
      mode,
    })
    .skipped.map(({ id, reason }) => `${id}:${reason}`);
  batched.reviewer.acceptAll();
  const single = await prepared(texts, setup);
  const singleSkipped = operations(single.ids).flatMap((operation) =>
    single.reviewer
      .applyOperations([operation], {
        snapshot: single.reviewer.snapshot(),
        undefinedReferences: "refuse",
        mode,
      })
      .skipped.map(({ id, reason }) => `${id}:${reason}`),
  );
  single.reviewer.acceptAll();
  return {
    batch: { skipped: batchSkipped, accepted: textsOf(batched.reviewer) },
    oneAtATime: { skipped: singleSkipped, accepted: textsOf(single.reviewer) },
  };
};

const MODES = ["tracked-changes", "direct"] as const;

describe.each(MODES)("one accepted gap, %s", (mode) => {
  // The last paragraph's deletion retires the break of the one before it,
  // which then runs its words into whatever follows it on acceptance.
  const finalDeleted: Setup = (ids) => [
    { id: "final", type: "deleteBlock", blockId: ids.at(-1) ?? "" },
  ];
  const three = ["P0 clause.", "P1 clause.", "P2 clause."];
  const tableBefore = (ids: readonly string[]): FolioDocumentOperation => ({
    id: "table",
    type: "insertTable",
    blockId: ids[2] ?? "",
    position: "before",
    rows: [["Cell"]],
  });
  const paragraphBefore = (ids: readonly string[]): FolioDocumentOperation => ({
    id: "paragraph",
    type: "insertBeforeBlock",
    blockId: ids[2] ?? "",
    text: "Added.",
  });

  test("a table put before the paragraph a pending break runs into is refused", async () => {
    const { batch, oneAtATime } = await batchAndOneAtATime(
      three,
      finalDeleted,
      mode,
      (ids) => [tableBefore(ids)],
    );
    expect(oneAtATime.skipped).toEqual(["table:pendingParagraphMarkDeletion"]);
    expect(batch).toEqual(oneAtATime);
  });

  test("a table put there after a paragraph is refused, the paragraph apart from the words", async () => {
    const { batch, oneAtATime } = await batchAndOneAtATime(
      three,
      finalDeleted,
      mode,
      (ids) => [paragraphBefore(ids), tableBefore(ids)],
    );
    expect(oneAtATime.skipped).toEqual(["table:pendingParagraphMarkDeletion"]);
    expect(batch).toEqual(oneAtATime);
    expect(batch.accepted).toEqual(["P0 clause.", "P1 clause.", "Added."]);
  });

  test("a block put beside a paragraph a direct deletion joins away stays beside it", async () => {
    const texts = ["P0 clause.", "P1 clause.", "P2 clause.", "P3 clause."];
    const { batch, oneAtATime } = await batchAndOneAtATime(
      texts,
      (ids) => [
        {
          id: "join",
          type: "mergeBlockWithNext",
          blockId: ids[2] ?? "",
          separator: " ",
        },
      ],
      mode,
      (ids) => [
        {
          id: "before",
          type: "insertBeforeBlock",
          blockId: ids[3] ?? "",
          text: "Added.",
        },
        {
          id: "table",
          type: "insertTable",
          blockId: ids[2] ?? "",
          position: "before",
          rows: [["Cell"]],
        },
        { id: "delete", type: "deleteBlock", blockId: ids[3] ?? "" },
      ],
    );
    expect(batch.skipped).toEqual([]);
    expect(batch.accepted).toEqual(oneAtATime.accepted);
    expect(batch.accepted).toEqual([
      "P0 clause.",
      "P1 clause.",
      "Added.",
      "Cell",
      "P2 clause. ",
    ]);
  });

  test("a block put before a paragraph after removed ones follows the blocks put among them", async () => {
    const texts = ["P0 clause.", "P1 clause.", "P2 clause.", "P3 clause."];
    const { batch, oneAtATime } = await batchAndOneAtATime(
      texts,
      (ids) => [
        { id: "d1", type: "deleteBlock", blockId: ids[0] ?? "" },
        { id: "d2", type: "deleteBlock", blockId: ids[1] ?? "" },
        { id: "d3", type: "deleteBlock", blockId: ids[2] ?? "" },
      ],
      mode,
      (ids) => [
        {
          id: "table",
          type: "insertTable",
          blockId: ids[0] ?? "",
          rows: [["Cell"]],
        },
        {
          id: "middle",
          type: "insertAfterBlock",
          blockId: ids[1] ?? "",
          text: "Middle.",
        },
        {
          id: "last",
          type: "insertBeforeBlock",
          blockId: ids[3] ?? "",
          text: "Last.",
        },
      ],
    );
    expect(batch.skipped).toEqual([]);
    expect(batch).toEqual(oneAtATime);
    expect(batch.accepted).toEqual(["Cell", "Middle.", "Last.", "P3 clause."]);
  });
});
