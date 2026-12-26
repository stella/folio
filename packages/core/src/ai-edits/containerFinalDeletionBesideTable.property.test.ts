/**
 * Deleting a container's last paragraph while putting a table after it, in
 * one direct batch, leaves what the two operations leave one at a time (the
 * table first, which brings the paragraph that closes the container) and
 * what accepting the same batch applied tracked leaves: the deleted
 * paragraph goes, not emptied (#1350). The container is the body or a text
 * box, the deletion's paragraph is its last, and the input order is either.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { paragraph, run as textRun } from "../docx/server/build";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const BODY_IDS = ["412DDC7F", "3CEFFC83", "31617F9A"] as const;
const BOX_ID = "1BF99289";

const CONTAINERS = ["body", "textBox"] as const;
type Container = (typeof CONTAINERS)[number];

/** Three body paragraphs, the second holding a one-paragraph text box. */
const source = async (): Promise<ArrayBuffer> => {
  const document = fromMarkdown("First words.\n\nSecond words.\n\nLast words.");
  for (const [index, block] of document.package.document.content.entries())
    (block as Paragraph).paraId = BODY_IDS[index] ?? panic("Expected an id");
  const boxed = paragraph("Boxed words.");
  boxed.paraId = BOX_ID;
  const holder = document.package.document.content[1] as Paragraph;
  holder.content.push({
    type: "run",
    content: [
      {
        type: "shape",
        shape: {
          type: "shape",
          shapeType: "textBox",
          id: "box",
          size: { width: 2_000_000, height: 800_000 },
          textBody: { content: [boxed] },
        },
      },
    ],
  });
  holder.content.unshift(textRun("Beside "));
  return createDocx(document);
};

const lastOf = (container: Container): string =>
  container === "body" ? itemAt(BODY_IDS, -1) : BOX_ID;

type RunResult = {
  skipped: string[];
  blocks: { id: string; text: string }[];
};

const apply = async (
  mode: FolioDocumentOperationMode,
  batches: readonly (readonly FolioDocumentOperation[])[],
  accept = false,
): Promise<RunResult> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Reviewer",
    session: "canonical",
  });
  const skipped: string[] = [];
  for (const operations of batches) {
    const result = reviewer.applyDocumentOperations(
      { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    skipped.push(...result.skipped.map(({ id, reason }) => `${id}: ${reason}`));
  }
  const read = accept
    ? await FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
        author: "Reviewer",
        session: "canonical",
      })
    : reviewer;
  if (accept) read.acceptAll();
  // Minted ids differ with the order operations run; compare texts.
  return {
    skipped,
    blocks: read.getContent().map(({ id, text }) => ({
      id: id.startsWith("0000") ? "added" : id,
      text,
    })),
  };
};

type Case = { container: Container; tableFirst: boolean };

const checkCase = async ({ container, tableFirst }: Case) => {
  const blockId = lastOf(container);
  const deletion: FolioDocumentOperation = {
    id: "delete",
    type: "deleteBlock",
    blockId,
  };
  const table: FolioDocumentOperation = {
    id: "table",
    type: "insertTable",
    blockId,
    position: "after",
    rows: [["Term", "Value"]],
  };
  const operations = tableFirst ? [table, deletion] : [deletion, table];
  const batch = await apply("direct", [operations]);
  expect(batch.skipped).toEqual([]);
  if (tableFirst) {
    expect(batch.blocks.map(({ id }) => id)).not.toContain(blockId);
    const oneAtATime = await apply("direct", [[table], [deletion]]);
    expect(batch).toEqual(oneAtATime);
    const accepted = await apply("tracked-changes", [operations], true);
    expect(batch.blocks).toEqual(accepted.blocks);
  } else {
    // Under listed-order execution (batch rules "Paragraph identity" and "Gaps"), `deletion`
    // runs first on the final paragraph (`deletedFinalHoldsPrevious`), then
    // `table` lands in the hole after the renamed predecessor.
    const oneAtATime = await apply("direct", [[deletion], [table]]);
    expect(batch).toEqual(oneAtATime);
  }
};

describe("a direct batch deleting a container's last paragraph and putting a table after it", () => {
  test(
    "removes the paragraph, as one at a time and accepted tracked",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.record({
            container: fc.constantFrom(...CONTAINERS),
            tableFirst: fc.boolean(),
          }),
          checkCase,
        ),
        {
          id: "a direct batch deleting a container's last paragraph beside a table removes it",
          numRuns: 8,
          examples: [[{ container: "textBox", tableFirst: false }]],
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});
