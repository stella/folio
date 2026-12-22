/**
 * Each applied receipt names the paragraphs its operation put in
 * (`blockIds`), exactly the ids a re-read finds new, in document order, in
 * both modes, and a preview the same ones. The batch replay checks the
 * same for every generated single call.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";
import { itemAt } from "../../../../test/itemAt";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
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
  const { blocks } = reviewer.snapshot();
  const put = blocks.map(({ id }) => id).filter((id) => !before.has(id));
  const blockIdsOf = (id: string) =>
    (
      result.applied.find((entry) => entry.id === id) ??
      panic("The operation did not apply", { id })
    ).blockIds;
  return { blocks, put, blockIdsOf };
};

test.each(["direct", "tracked-changes"] as const)(
  "a table after the last paragraph names the cell and closing paragraph (%s)",
  async (mode) => {
    const { blocks, blockIdsOf } = await send({
      mode,
      operations: [
        {
          id: "table",
          type: "insertTable",
          blockId: B,
          position: "after",
          rows: [["Cell"]],
        },
      ],
    });
    expect(blocks.map(({ text }) => text)).toEqual([
      "Alpha",
      "Bravo",
      "Cell",
      "",
    ]);
    expect(itemAt(blocks, 1).id).toBe(B);
    expect(blockIdsOf("table")).toEqual([
      itemAt(blocks, 2).id,
      itemAt(blocks, 3).id,
    ]);
  },
);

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

test("a template receipt names only paragraphs copied into the table", async () => {
  const reviewer = await open();
  const paragraph = (text: string) =>
    schema.node("paragraph", null, [schema.text(text)]);
  const template = schema.node("table", null, [
    schema.node("tableRow", null, [
      schema.node("tableCell", null, [
        paragraph("First"),
        schema.node("textBox", null, [paragraph("Package-bound")]),
        paragraph("Last"),
      ]),
    ]),
  ]);
  const result = reviewer.applyDocumentOperationsToStory({
    story: { type: "main" },
    snapshot: reviewer.snapshot(),
    undefinedReferences: "refuse",
    tableTemplates: new Map([["table", template]]),
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: [
        {
          id: "table",
          type: "insertTable",
          blockId: B,
          position: "before",
          rows: [["First\nLast"]],
        },
      ],
    },
  });
  expect(result.skipped).toEqual([]);
  const inserted = reviewer
    .snapshot()
    .blocks.filter(({ id }) => id !== A && id !== B);
  expect(inserted.map(({ text }) => text)).toEqual(["First", "Last"]);
  expect(result.applied.at(0)?.blockIds).toEqual(inserted.map(({ id }) => id));
});

test("replay rejects an empty blockIds list", async () => {
  const reviewer = await open();
  expect(() =>
    replayInListedOrder({
      target: {
        getContent: () => reviewer.getContent(),
        snapshot: () => reviewer.snapshot(),
        applyDocumentOperations: (batch, options) => {
          const result = reviewer.applyDocumentOperations(batch, options);
          for (const receipt of result.applied) receipt.blockIds = [];
          return result;
        },
      },
      operations: [
        { id: "replace", type: "replaceBlock", blockId: A, text: "Other" },
      ],
      mode: "direct",
      read: (target) => target.getContent(),
    }),
  ).toThrow(/blockIds/u);
});

test("replay compares paragraph ids independently of hex case", async () => {
  const reviewer = await open();
  let applied = false;
  const replay = replayInListedOrder({
    target: {
      getContent: () => {
        const blocks = reviewer.getContent();
        if (!applied) return blocks;
        const second = itemAt(blocks, 1);
        expect(second.id).toBe(B);
        return blocks.with(1, { ...second, id: B.toLowerCase() });
      },
      snapshot: () => reviewer.snapshot(),
      applyDocumentOperations: (batch, options) => {
        const result = reviewer.applyDocumentOperations(batch, options);
        applied = true;
        return result;
      },
    },
    operations: [
      { id: "edit", type: "replaceBlock", blockId: A, text: "Other" },
    ],
    mode: "direct",
    read: (target) => target.getContent(),
  });
  expect(replay.outcomes).toEqual([{ id: "edit", status: "applied" }]);
});
