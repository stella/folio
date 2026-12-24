/**
 * Blocks put before and after a paragraph the batch deletes, where that
 * paragraph ends the body or a content control follows it, in every order,
 * plain and as a move: the batch gives what the calls one by one give, no
 * words run together, and nothing lands inside the control.
 */
import { describe, expect, test } from "bun:test";

import { itemAt } from "../../../../test/itemAt";
import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Paragraph,
  ParagraphFormatting,
} from "../types/document";
import { FolioDocxReviewer } from "./headless";

const DELETED = "10000002";

const paragraph = (
  paraId: string,
  text: string,
  formatting?: ParagraphFormatting,
): Paragraph => ({
  type: "paragraph",
  paraId,
  ...(formatting === undefined ? {} : { formatting }),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const CONTROL: BlockContent = {
  type: "blockSdt",
  properties: { sdtType: "richText", id: 5 },
  content: [paragraph("10000004", "Inside")],
};

const FIRST = paragraph("10000001", "Alpha", { alignment: "center" });

const PROPERTIES = {
  "with the properties of the one before": { alignment: "center" },
  "with other properties": { indentLeft: 720 },
} as const satisfies Record<string, ParagraphFormatting>;

const AFTER = {
  "ending the body": [],
  "before a content control": [CONTROL, paragraph("10000003", "Gamma")],
} as const satisfies Record<string, readonly BlockContent[]>;

/** `d` deletes the paragraph, `b` and `a` put a block before and after it. */
const ORDERS = [
  "da",
  "db",
  "daa",
  "dbb",
  "dab",
  "dba",
  "ada",
  "adb",
  "bda",
  "bdb",
  "daaa",
  "daab",
  "aad",
  "abd",
];

const operationsOf = (order: string, move: boolean) => {
  let moves = move;
  return Array.from(order, (letter, index): FolioDocumentOperation => {
    const id = `${letter}${String(index)}`;
    if (letter === "d")
      return {
        id,
        type: "deleteBlock",
        blockId: DELETED,
        ...(move ? { moveId: "move" } : {}),
      };
    const half = moves ? { moveId: "move" } : {};
    moves = false;
    return {
      id,
      type: letter === "a" ? "insertAfterBlock" : "insertBeforeBlock",
      blockId: DELETED,
      text: `New ${String(index)}`,
      ...half,
    };
  });
};

const bytesOf = (content: BlockContent[]) =>
  createDocx({ package: { document: { content } } });

const textsOf = (reviewer: FolioDocxReviewer) =>
  reviewer.getContent().map(({ text }) => text);

for (const [place, after] of Object.entries(AFTER))
  for (const [state, formatting] of Object.entries(PROPERTIES))
    describe(`a paragraph ${place}, ${state}`, () => {
      const source = [FIRST, paragraph(DELETED, "Beta", formatting), ...after];
      const original = ["Alpha", "Beta", ...(after.length ? ["Inside"] : [])];
      if (after.length > 0) original.push("Gamma");
      for (const order of ORDERS)
        for (const mode of ["direct", "tracked-changes"] as const) {
          test(`${order}, ${mode}`, async () => {
            await expectBatchEqualsReplay({
              bytes: await bytesOf(source),
              mode,
              operations: operationsOf(order, false),
            });
          });

          test(`${order} as a move, ${mode}`, async () => {
            const bytes = await bytesOf(source);
            const run = async (move: boolean) => {
              const reviewer = await FolioDocxReviewer.fromBuffer(
                bytes.slice(0),
                { author: "Reviewer" },
              );
              const { skipped } = reviewer.applyDocumentOperations(
                {
                  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                  mode,
                  operations: operationsOf(order, move),
                },
                {
                  snapshot: reviewer.snapshot(),
                  undefinedReferences: "refuse",
                },
              );
              expect(skipped).toEqual([]);
              return reviewer;
            };
            const moved = await run(true);
            const reopened = await FolioDocxReviewer.fromBuffer(
              await moved.toBuffer(),
              { author: "Reviewer" },
            );
            for (const reviewer of [moved, reopened]) {
              if (mode === "tracked-changes") {
                const rejected = reviewer.fork();
                rejected.rejectAll();
                expect(textsOf(rejected)).toEqual(original);
              }
              reviewer.acceptAll();
              expect(textsOf(reviewer).toSorted()).toEqual(
                [
                  ...original.filter((text) => text !== "Beta"),
                  ...operationsOf(order, true).flatMap((operation) =>
                    "text" in operation && operation.text !== undefined
                      ? [operation.text]
                      : [],
                  ),
                ].toSorted(),
              );
            }
          });
        }
    });

test.each(["insertBeforeBlock", "insertAfterBlock"] as const)(
  "a block after one %s put there with other properties stands on its own",
  async (type) => {
    const operations = [
      { id: "delete", type: "deleteBlock", blockId: DELETED },
      {
        id: "restyled",
        type,
        blockId: DELETED,
        text: "Restyled",
        properties: { alignment: "right" },
      },
      { id: "last", type: "insertAfterBlock", blockId: DELETED, text: "Last" },
    ] satisfies FolioDocumentOperation[];
    const { batchReviewer, batchResult } = await expectBatchEqualsReplay({
      bytes: await bytesOf([FIRST, paragraph(DELETED, "Beta")]),
      mode: "tracked-changes",
      operations,
    });
    expect(batchResult.skipped).toEqual([]);
    batchReviewer.acceptAll();
    expect(textsOf(batchReviewer)).toEqual(["Alpha", "Restyled", "Last"]);
  },
);

describe("a place beside a content control the batch cleared a paragraph from", () => {
  const contentAfter = async (
    content: BlockContent[],
    operations: FolioDocumentOperation[],
  ) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      (await bytesOf(content)).slice(0),
      { author: "Reviewer" },
    );
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(skipped).toEqual([]);
    const { content: blocks } = reviewer.toDocument().package.document;
    const texts = textsOf(reviewer);
    let next = 0;
    return blocks.map((block) => {
      const from = next;
      next += block.type === "blockSdt" ? block.content.length : 1;
      return block.type === "blockSdt"
        ? texts.slice(from, next)
        : itemAt(texts, from);
    });
  };

  test("before it, at the start of the body, stays outside the control", async () => {
    expect(
      await contentAfter(
        [paragraph(DELETED, "Title"), CONTROL, paragraph("10000003", "Gamma")],
        operationsOf("dbb", false),
      ),
    ).toEqual(["New 1", "New 2", ["Inside"], "Gamma"]);
  });

  test("after it, past the control, stays outside the control", async () => {
    expect(
      await contentAfter(
        [
          FIRST,
          CONTROL,
          paragraph(DELETED, "Beta"),
          paragraph("10000003", "Gamma"),
        ],
        operationsOf("daa", false),
      ),
    ).toEqual(["Alpha", ["Inside"], "New 1", "New 2", "Gamma"]);
  });
});
