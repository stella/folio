/**
 * A tracked merge of a paragraph whose words and break are already pending
 * deletion has no words before its separator: the separator goes in not at
 * all. Written, it would be all the join leaves, and accepting would run it
 * on into what follows, a table's first cell among them.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const open = async () =>
  FolioDocxReviewer.fromBuffer(
    await createDocx(
      fromMarkdown(["Lead words.", "Gone words.", "Kept words."].join("\n\n")),
    ),
    { author: "Editor", session: "canonical" },
  );

const apply = (
  reviewer: FolioDocxReviewer,
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations,
    },
    { undefinedReferences: "refuse" },
  ).skipped;

/** The accepted blocks: each text, a table cell's as `[row:cell] text`. */
const accepted = (reviewer: FolioDocxReviewer) => {
  reviewer.acceptAll();
  return reviewer
    .getContent()
    .map(({ text, table }) =>
      table === undefined
        ? text
        : `[${table.rowIndex}:${table.cellIndex}] ${text}`,
    );
};

const withGoneParagraph = async () => {
  const reviewer = await open();
  const [, gone, kept] = reviewer.getContent().map(({ id }) => id);
  if (gone === undefined || kept === undefined)
    throw new Error("Missing fixture");
  expect(
    apply(reviewer, [{ id: "d", type: "deleteBlock", blockId: gone }]),
  ).toEqual([]);
  return { reviewer, gone, kept };
};

test("a merge with no words before it writes no separator", async () => {
  const { reviewer, gone } = await withGoneParagraph();
  expect(
    apply(reviewer, [
      { id: "m", type: "mergeBlockWithNext", blockId: gone, separator: " " },
    ]),
  ).toEqual([]);
  expect(accepted(reviewer)).toEqual(["Lead words.", "Kept words."]);
});

test("a merge with no words before it runs no separator into a table's first cell", async () => {
  const { reviewer, gone, kept } = await withGoneParagraph();
  expect(
    apply(reviewer, [
      {
        id: "t",
        type: "insertTable",
        blockId: kept,
        rows: [
          ["Term", "Value"],
          ["Period", "12 months"],
        ],
      },
      { id: "m", type: "mergeBlockWithNext", blockId: gone, separator: " " },
      { id: "k", type: "deleteBlock", blockId: kept },
    ]),
  ).toEqual([]);
  expect(accepted(reviewer).slice(0, 3)).toEqual([
    "Lead words.",
    "[0:0] Term",
    "[0:1] Value",
  ]);
});

test("a merge the batch makes later before it brings words before the separator", async () => {
  const run = async (oneAtATime: boolean) => {
    const { reviewer, gone } = await withGoneParagraph();
    const lead = reviewer.getContent()[0]?.id;
    if (lead === undefined) throw new Error("Missing fixture");
    const operations: FolioDocumentOperation[] = [
      { id: "l", type: "mergeBlockWithNext", blockId: lead, separator: "" },
      { id: "m", type: "mergeBlockWithNext", blockId: gone, separator: " " },
    ];
    expect(
      oneAtATime
        ? operations.flatMap((operation) => apply(reviewer, [operation]))
        : apply(reviewer, operations),
    ).toEqual([]);
    return accepted(reviewer);
  };
  expect(await run(false)).toEqual(["Lead words. Kept words."]);
  expect(await run(true)).toEqual(await run(false));
});
