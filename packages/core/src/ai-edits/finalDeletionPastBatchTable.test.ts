/**
 * A batch that deletes a table and the paragraph that ends the document
 * after it leaves what the same deletions leave one at a time. With the table
 * listed first, it is gone, or tracked pending deletion, when the paragraph's
 * deletion runs, so that deletion joins the paragraph before the table
 * (tracked, once accepted) and leaves no empty paragraph behind. With the
 * paragraph listed first, the table still stands, and the paragraph keeps its
 * mark after it.
 */

import { describe, expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const MARKDOWN = [
  "Opening words.",
  "Before the table.",
  "| Term | Value |\n| --- | --- |\n| Period | 12 months |",
  "Closing words.",
].join("\n\n");

const MODES: FolioDocumentOperationMode[] = ["tracked-changes", "direct"];

const open = async () =>
  FolioDocxReviewer.fromBuffer(await createDocx(fromMarkdown(MARKDOWN)), {
    author: "Reviewer",
  });

const texts = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map(({ text }) => text);

type Ids = { cells: string[]; closing: string };

const idsOf = (reviewer: FolioDocxReviewer): Ids => {
  const blocks = reviewer.snapshot().blocks;
  const cells = blocks.flatMap(({ id, table }) =>
    table === undefined ? [] : [id],
  );
  const closing = blocks.at(-1)?.id;
  if (cells.length === 0 || closing === undefined)
    throw new Error("the fixture's table or closing paragraph is missing");
  return { cells, closing };
};

/** Each row's first cell. */
const rowAnchors = (reviewer: FolioDocxReviewer): string[] => {
  const seen = new Set<number>();
  return reviewer.snapshot().blocks.flatMap(({ id, table }) => {
    if (table === undefined || seen.has(table.rowIndex)) return [];
    seen.add(table.rowIndex);
    return [id];
  });
};

const deleteClosing = ({ closing }: Ids): FolioDocumentOperation => ({
  id: "closing",
  type: "deleteBlock",
  blockId: closing,
});

const CASES: {
  name: string;
  /** Whether the closing paragraph's mark goes with it. */
  joins: boolean;
  operations: (reviewer: FolioDocxReviewer) => FolioDocumentOperation[];
}[] = [
  {
    name: "the table, then the closing paragraph",
    joins: true,
    operations: (reviewer) => {
      const ids = idsOf(reviewer);
      return [
        { id: "table", type: "deleteTable", blockId: ids.cells[0] ?? "" },
        deleteClosing(ids),
      ];
    },
  },
  {
    name: "the closing paragraph, then the table",
    joins: false,
    operations: (reviewer) => {
      const ids = idsOf(reviewer);
      return [
        deleteClosing(ids),
        { id: "table", type: "deleteTable", blockId: ids.cells[0] ?? "" },
      ];
    },
  },
  {
    name: "every row, then the closing paragraph",
    joins: true,
    operations: (reviewer) => [
      ...rowAnchors(reviewer).map((blockId, index): FolioDocumentOperation => ({
        id: `row${index}`,
        type: "deleteTableRow",
        blockId,
      })),
      deleteClosing(idsOf(reviewer)),
    ],
  },
];

describe("a batch deleting a table and the final paragraph after it", () => {
  for (const mode of MODES)
    for (const { name, joins, operations } of CASES)
      test(`${mode}, ${name}: the batch does what one at a time does`, async () => {
        const options = { undefinedReferences: "refuse", mode } as const;
        const batch = await open();
        expect(
          batch.applyOperations(operations(batch), {
            ...options,
            snapshot: batch.snapshot(),
          }).skipped,
        ).toEqual([]);
        const accepted = async (reviewer: FolioDocxReviewer) => {
          const copy = await FolioDocxReviewer.fromBuffer(
            await reviewer.toBuffer(),
            { author: "Reviewer" },
          );
          copy.acceptAll();
          return texts(copy);
        };
        expect(await accepted(batch)).toEqual([
          "Opening words.",
          "Before the table.",
          ...(joins ? [] : [""]),
        ]);
        const bytes = await createDocx(fromMarkdown(MARKDOWN));
        await expectBatchEqualsReplay({
          bytes,
          mode,
          operations: operations(
            await FolioDocxReviewer.fromBuffer(bytes.slice(0)),
          ),
        });
      });
});
