/**
 * A batch that deletes a table and the paragraph that ends the document
 * after it, in either order, leaves what deleting the table and then the
 * paragraph one at a time leaves: the table is gone, or tracked pending
 * deletion, when the paragraph's deletion runs, so that deletion joins the
 * paragraph before the table (tracked, once accepted) and leaves no empty
 * paragraph behind.
 */

import { describe, expect, test } from "bun:test";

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
  operations: (reviewer: FolioDocxReviewer) => FolioDocumentOperation[];
}[] = [
  {
    name: "the table, then the closing paragraph",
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
    for (const { name, operations } of CASES)
      test(`${mode}, ${name}: the batch does what one at a time does`, async () => {
        const options = { undefinedReferences: "refuse", mode } as const;
        const batch = await open();
        expect(
          batch.applyOperations(operations(batch), {
            ...options,
            snapshot: batch.snapshot(),
          }).skipped,
        ).toEqual([]);
        // One at a time, the final paragraph's deletion runs last.
        const single = await open();
        const ordered = operations(single);
        for (const operation of [
          ...ordered.filter(({ id }) => id !== "closing"),
          ...ordered.filter(({ id }) => id === "closing"),
        ])
          expect(
            single.applyOperations([operation], {
              ...options,
              snapshot: single.snapshot(),
            }).skipped,
          ).toEqual([]);
        expect(texts(batch)).toEqual(texts(single));
        const accepted = async (reviewer: FolioDocxReviewer) => {
          const copy = await FolioDocxReviewer.fromBuffer(
            await reviewer.toBuffer(),
            { author: "Reviewer" },
          );
          copy.acceptAll();
          return texts(copy);
        };
        expect(await accepted(batch)).toEqual(await accepted(single));
        expect((await accepted(batch)).at(-1)).toBe("Before the table.");
      });
});
