import assert from "node:assert/strict";
import { test } from "node:test";

import { fromMarkdown } from "@stll/folio-core/markdown";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatchInput,
} from "@stll/folio-core/server";

import { openReviewer, packDocument } from "../support/documents.ts";
import { compareWithReplay } from "../support/listed-replay.ts";

const clauses = (count: number): string =>
  Array.from({ length: count }, (_, index) => `Clause ${index}.`).join("\n\n");

const MODES = ["direct", "tracked-changes", "suggested"] as const;

/** A packed document and the ids of its blocks. */
const documentOf = async (markdown: string) => {
  const fixture = await packDocument(fromMarkdown(markdown));
  const ids = (await openReviewer(fixture)).getContent().map(({ id }) => id);
  return { fixture, ids };
};

const deletionsOf = (ids: readonly string[]): FolioDocumentOperation[] =>
  ids.map((blockId) => ({
    id: `delete-${blockId}`,
    type: "deleteBlock",
    blockId,
  }));

test("a final deletion listed between two insertions equals the listed replay", async () => {
  for (let count = 3; count <= 6; count++) {
    const { fixture, ids } = await documentOf(clauses(count));
    const anchor = ids.at(-3);
    const last = ids.at(-1);
    assert.ok(anchor && last);
    const paragraph: FolioDocumentOperation = {
      id: "paragraph",
      type: "insertAfterBlock",
      blockId: anchor,
      text: "Delivery",
    };
    const table: FolioDocumentOperation = {
      id: "table",
      type: "insertTable",
      blockId: anchor,
      rows: [["Period", "12 months"]],
    };
    for (const operations of [
      [paragraph, ...deletionsOf([last]), table],
      [table, ...deletionsOf([last]), paragraph],
    ])
      await compareWithReplay(fixture, "direct", operations);
  }
});

test("a property edit beside the deletion of every later paragraph equals the listed replay", async () => {
  for (let count = 2; count <= 4; count++) {
    const { fixture, ids } = await documentOf(clauses(count));
    for (let removed = 1; removed < count; removed++) {
      const index = count - removed - 1;
      const carrier = ids.at(index);
      assert.ok(carrier);
      const deletions = deletionsOf(ids.slice(count - removed));
      for (const property of [
        {
          id: "patch",
          type: "setBlockParagraphProperties",
          blockId: carrier,
          properties: { spacing: null },
        },
        {
          id: "restyle",
          type: "replaceBlock",
          blockId: carrier,
          text: `Clause ${index}.`,
          styleId: "Heading2",
        },
      ] satisfies FolioDocumentOperation[])
        for (const operations of [
          [property, ...deletions],
          [...deletions, property],
        ])
          for (const mode of MODES)
            await compareWithReplay(fixture, mode, operations);
    }
  }
});

test("a merge and the final deletion on its mark equal the listed replay in either order", async () => {
  for (let count = 2; count <= 6; count++) {
    const { fixture, ids } = await documentOf(clauses(count));
    const carrier = ids.at(-2);
    const final = ids.at(-1);
    assert.ok(carrier && final);
    const merge: FolioDocumentOperation = {
      id: "join",
      type: "mergeBlockWithNext",
      blockId: carrier,
      mergedParagraphProperties: { spacing: { spaceBefore: 120 } },
    };
    const deletions = deletionsOf([final]);
    for (const operations of [
      [merge, ...deletions],
      [...deletions, merge],
    ])
      await compareWithReplay(fixture, "tracked-changes", operations);
  }
});

test("appending after a deleted last paragraph equals the listed replay", async () => {
  const { fixture, ids } = await documentOf(clauses(3));
  const [, middle, last] = ids;
  assert.ok(middle && last);
  await compareWithReplay(fixture, "tracked-changes", [
    {
      id: "patch",
      type: "setBlockParagraphProperties",
      blockId: middle,
      properties: { alignment: "center" },
    },
    ...deletionsOf([last]),
    {
      id: "append",
      type: "insertAfterBlock",
      blockId: last,
      text: "New last paragraph.",
    },
  ]);
});

test("final deletions and property edits in two cells equal the listed replay", async () => {
  const { fixture, ids } = await documentOf(
    "| Left one<br>Left two | Right one<br>Right two |\n| --- | --- |",
  );
  const [left, leftLast, right] = ids;
  assert.ok(left && leftLast && right);
  await compareWithReplay(fixture, "tracked-changes", [
    {
      id: "left-patch",
      type: "setBlockParagraphProperties",
      blockId: left,
      properties: { alignment: "center" },
    },
    {
      id: "right-patch",
      type: "setBlockParagraphProperties",
      blockId: right,
      properties: { alignment: "center" },
    },
    ...deletionsOf([leftLast]),
  ]);
});

test("generated terminal deletions preserve property edits and rejection in real sequential replay", async () => {
  for (let removed = 1; removed <= 3; removed++) {
    for (const properties of [
      { styleId: "Heading2" },
      { alignment: "center" },
      { spacing: { spaceBefore: 120, spaceAfter: 120 } },
      { spacing: null },
    ] as const) {
      const fixture = await packDocument(
        fromMarkdown(
          Array.from(
            { length: removed + 2 },
            (_, index) => `Clause ${index}.`,
          ).join("\n\n"),
        ),
      );
      const batch = await openReviewer(fixture);
      const originalRows = batch.getContent();
      const carrier = originalRows.at(1);
      assert.ok(carrier);
      const initialization = {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "original-spacing",
            type: "setBlockParagraphProperties",
            blockId: carrier.id,
            properties: { spacing: { spaceBefore: 240, spaceAfter: 240 } },
          },
        ],
      } as const satisfies FolioDocumentOperationBatchInput;
      assert.equal(
        batch.applyDocumentOperations(initialization, {
          undefinedReferences: "refuse",
        }).applied.length,
        1,
      );
      const before = new Uint8Array(await batch.toBuffer());
      const rejected = await openReviewer(before);
      const preRows = batch.getContent();
      const operations = [
        {
          id: "properties",
          type: "setBlockParagraphProperties",
          blockId: carrier.id,
          properties,
        },
        ...originalRows.slice(2).map(({ id }) => ({
          id: `delete-${id}`,
          type: "deleteBlock" as const,
          blockId: id,
        })),
      ] satisfies FolioDocumentOperation[];
      const request = {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations,
      } as const satisfies FolioDocumentOperationBatchInput;
      assert.equal(
        rejected.applyDocumentOperations(request, {
          snapshot: rejected.snapshot(),
          undefinedReferences: "refuse",
        }).applied.length,
        operations.length,
      );
      const { answers } = await compareWithReplay(
        before,
        "tracked-changes",
        operations,
      );
      assert.ok(answers.every((answer) => answer === "applied"));
      rejected.rejectAll();
      assert.deepEqual(rejected.getContent(), preRows);
    }
  }
});

/**
 * The paragraphs a run deleted back to its container's start or a table can
 * hold, each with properties of its own, so the paragraph the run collapses
 * into shows in what accepting leaves.
 */
const RUN_PARAGRAPHS = [
  "Plain clause.",
  "1. Numbered clause.",
  "- Bulleted clause.",
  "## Heading clause",
] as const;
const RUN_BEFORE = {
  table: ["| Term | Value |\n| --- | --- |\n| Period | 12 months |"],
  start: [],
} as const;

// Which paragraph a run deleted back to its container's start or a table
// leaves depends on the order: with the final paragraph deleted first, the
// run collapses into its first one; otherwise the final paragraph keeps its
// own properties. Directly and tracked, one order leaves one document.
test("a run deleted back to its container's start or a table equals the listed replay in either order", async () => {
  for (const [before, prefix] of Object.entries(RUN_BEFORE))
    for (let length = 2; length <= RUN_PARAGRAPHS.length; length++)
      for (let shift = 0; shift < RUN_PARAGRAPHS.length; shift++) {
        const run = Array.from(
          { length },
          (_, index) =>
            RUN_PARAGRAPHS[(index + shift) % RUN_PARAGRAPHS.length] ?? "",
        );
        const fixture = await packDocument(
          fromMarkdown([...prefix, ...run].join("\n\n")),
        );
        const deletions = deletionsOf(
          (await openReviewer(fixture))
            .getContent()
            .flatMap(({ id, table }) => (table === undefined ? [id] : [])),
        );
        assert.equal(deletions.length, length);
        for (const operations of [deletions, deletions.toReversed()]) {
          const context = `${before}, ${run.join(" | ")}`;
          const direct = await compareWithReplay(fixture, "direct", operations);
          const tracked = await compareWithReplay(
            fixture,
            "tracked-changes",
            operations,
          );
          assert.ok(
            [...direct.answers, ...tracked.answers].every(
              (answer) => answer === "applied",
            ),
            context,
          );
          assert.deepEqual(tracked.accepted, direct.accepted, context);
        }
      }
});
