/**
 * A direct deletion of a container's first paragraph, with range boundaries in
 * it and a block after it: the range boundaries stand in the source gap,
 * as accepting the tracked deletion leaves them.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Paragraph, Run } from "../types/document";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const paragraph = (
  paraId: string,
  content: Paragraph["content"],
): Paragraph => ({ type: "paragraph", paraId, content });

const COMMENTED: Paragraph["content"] = [
  run("a"),
  { type: "commentRangeStart", id: 8 },
  { type: "commentRangeEnd", id: 8 },
];

const BOOKMARKED: Paragraph["content"] = [
  { type: "bookmarkStart", id: 3, name: "mark" },
  run("a"),
  { type: "bookmarkEnd", id: 3 },
];

const TABLE = {
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [
        {
          type: "tableCell",
          content: [paragraph("00000004", [run("cell")])],
        },
      ],
    },
  ],
} satisfies BlockContent;

const UNLOCKED_CONTROL = {
  type: "blockSdt",
  properties: { sdtType: "richText", id: 1, tag: "clause" },
  content: [paragraph("00000003", [run("inside the control")])],
} satisfies BlockContent;

const BLOCKS: Record<string, BlockContent> = {
  "an unsupported block": { type: "preservedBlock", xml: "<w:altChunk/>" },
  "a control opening with a paragraph": UNLOCKED_CONTROL,
  "a control opening with a table": {
    type: "blockSdt",
    properties: { sdtType: "richText", id: 1, tag: "clause" },
    content: [TABLE, paragraph("00000005", [run("after the table")])],
  },
};

const opened = async (
  words: Paragraph["content"],
  ...blocks: BlockContent[]
): Promise<FolioDocxReviewer> => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          paragraph("00000001", words),
          ...blocks,
          paragraph("00000002", [run("z")]),
        ],
        comments: [
          { id: 8, author: "A", content: [paragraph("7FFFFFF0", [])] },
        ],
      },
    },
  });
  return FolioDocxReviewer.fromBuffer(bytes, {
    author: "Editor",
    session: "canonical",
  });
};

const remove = (
  reviewer: FolioDocxReviewer,
  mode: "direct" | "tracked-changes",
) => {
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [{ id: "op", type: "deleteBlock", blockId: "00000001" }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  return result;
};

const body = (reviewer: FolioDocxReviewer): BlockContent[] =>
  reviewer.toDocument().package.document.content;

for (const [kind, words] of Object.entries({
  "a comment range": COMMENTED,
  "a bookmark": BOOKMARKED,
}))
  for (const [shape, block] of Object.entries(BLOCKS))
    test(`a direct deletion of a paragraph with ${kind} before ${shape} leaves what accepting the tracked one does`, async () => {
      const tracked = await opened(words, block);
      remove(tracked, "tracked-changes");
      tracked.acceptAll();

      const direct = await opened(words, block);
      const before = body(direct);
      const { undoHandle } = remove(direct, "direct");
      const after = body(direct);
      expect(after).toEqual(body(tracked));
      expect(after.slice(0, 2)).toEqual(
        words.filter(
          (record) =>
            record.type === "bookmarkStart" ||
            record.type === "bookmarkEnd" ||
            record.type === "commentRangeStart" ||
            record.type === "commentRangeEnd",
        ),
      );
      expect(after.at(2)?.type).toBe(block.type);

      if (undoHandle === null)
        throw new TypeError("A direct deletion can be undone.");
      direct.undoDocumentOperations(undoHandle);
      expect(body(direct)).toEqual(before);
    });

test("a table receives the retained range before a later content control", async () => {
  const tracked = await opened(BOOKMARKED, TABLE, UNLOCKED_CONTROL);
  remove(tracked, "tracked-changes");
  tracked.acceptAll();

  const direct = await opened(BOOKMARKED, TABLE, UNLOCKED_CONTROL);
  remove(direct, "direct");
  expect(body(direct)).toEqual(body(tracked));
  expect(body(direct).at(0)?.type).toBe("table");
});
