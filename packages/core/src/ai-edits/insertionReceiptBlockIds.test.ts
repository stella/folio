/**
 * Each applied receipt names the paragraphs its operation put in
 * (`blockIds`), exactly the ids a re-read finds new, in document order, in
 * both modes, and a preview the same ones. The batch replay checks the
 * same for every generated single call.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { FolioDocxReviewer } from "./headless";

const [A, B] = ["0000000A", "0000000B"] as const;

const open = async (): Promise<FolioDocxReviewer> =>
  FolioDocxReviewer.fromBuffer(
    await createDocx({
      package: {
        document: {
          content: [
            { paraId: A, text: "Alpha" },
            { paraId: B, text: "Bravo" },
          ].map(({ paraId, text }) => ({
            type: "paragraph",
            paraId,
            content: [{ type: "run", content: [{ type: "text", text }] }],
          })),
        },
      },
    }),
    { author: "Reviewer", session: "canonical" },
  );

type Sent = {
  mode: FolioDocumentOperationMode;
  operations: FolioDocumentOperation[];
  dryRun?: boolean;
};

const send = async ({ mode, operations, dryRun }: Sent) => {
  const reviewer = await open();
  const before = new Set(reviewer.snapshot().blocks.map(({ id }) => id));
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
      ...(dryRun === true && { dryRun }),
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  const put = reviewer
    .snapshot()
    .blocks.map(({ id }) => id)
    .filter((id) => !before.has(id));
  const blockIdsOf = (id: string) =>
    (
      result.applied.find((entry) => entry.id === id) ??
      panic("The operation did not apply", { id })
    ).blockIds;
  return { put, blockIdsOf };
};

describe.each(["direct", "tracked-changes"] as const)("%s", (mode) => {
  test("a block insertion names each paragraph it put in", async () => {
    const { put, blockIdsOf } = await send({
      mode,
      operations: [
        {
          id: "insert",
          type: "insertAfterBlock",
          blockId: A,
          text: "One\nTwo",
        },
      ],
    });
    expect(put).toHaveLength(2);
    expect(blockIdsOf("insert")).toEqual(put);
  });

  test("a split names its second half", async () => {
    const { put, blockIdsOf } = await send({
      mode,
      operations: [{ id: "split", type: "splitBlock", blockId: B, offset: 2 }],
    });
    expect(put).toHaveLength(1);
    expect(blockIdsOf("split")).toEqual(put);
  });

  test("a table insertion names its cells' paragraphs", async () => {
    const { put, blockIdsOf } = await send({
      mode,
      operations: [
        {
          id: "table",
          type: "insertTable",
          blockId: B,
          position: "before",
          rows: [["One", "Two"]],
        },
      ],
    });
    expect(put.length).toBeGreaterThan(0);
    expect(blockIdsOf("table")).toEqual(put);
  });

  test("an edit that puts in no paragraph names none", async () => {
    const { blockIdsOf } = await send({
      mode,
      operations: [
        { id: "replace", type: "replaceBlock", blockId: A, text: "Changed" },
        {
          id: "comment",
          type: "commentOnBlock",
          blockId: B,
          comment: { text: "Note" },
        },
      ],
    });
    expect(blockIdsOf("replace")).toBeUndefined();
    expect(blockIdsOf("comment")).toBeUndefined();
  });
});

test("a preview names the paragraphs the batch would put in", async () => {
  const operations: FolioDocumentOperation[] = [
    { id: "insert", type: "insertAfterBlock", blockId: A, text: "One" },
  ];
  const preview = await send({ mode: "direct", dryRun: true, operations });
  const committed = await send({ mode: "direct", operations });
  expect(preview.blockIdsOf("insert")).toEqual(committed.put);
});
