/**
 * A direct batch deleting a run of paragraphs that ends its container leaves
 * what the same batch tracked and accepted leaves, ids and paragraph
 * properties included, in any batch order: back to the container's start or
 * to a table before it, the emptied paragraph is the final one, whose mark
 * remains, with the run's first paragraph's properties.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const ALIGNMENTS = ["center", "right", "both", "left", "distribute"] as const;

const idOf = (index: number) =>
  (0x1000_0000 + index).toString(16).toUpperCase();

type Case = {
  count: number;
  /** The first paragraph of the run the batch deletes. */
  start: number;
  /** Whether a table stands right before the run. */
  table: boolean;
  /** The run's deletions in batch order, as offsets into the run. */
  order: number[];
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    count: fc.integer({ min: 2, max: 5 }),
    start: fc.nat(),
    table: fc.boolean(),
  })
  .chain(({ count, start, table }) => {
    const first = table ? 1 + (start % (count - 1)) : start % count;
    const length = count - first;
    return fc
      .shuffledSubarray(
        Array.from({ length }, (_, index) => index),
        { minLength: length, maxLength: length },
      )
      .map((order) => ({ count, start: first, table, order }));
  });

const apply = (
  reviewer: FolioDocxReviewer,
  mode: "direct" | "tracked-changes",
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
    { undefinedReferences: "refuse" },
  );

/** The document of `count` paragraphs, each aligned its own way. */
const prepared = async ({ count, start, table }: Case) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await paragraphsDocx(
      Array.from({ length: count }, (_, index) => [
        textRun(`P${String(index)}.`),
      ]),
    ),
    { session: "canonical" },
  );
  const setup: FolioDocumentOperation[] = Array.from(
    { length: count },
    (_, index) => ({
      id: `align-${String(index)}`,
      type: "setBlockParagraphProperties",
      blockId: idOf(index),
      properties: {
        alignment: ALIGNMENTS.at(index % ALIGNMENTS.length) ?? "left",
      },
    }),
  );
  if (table)
    setup.push({
      id: "table",
      type: "insertTable",
      blockId: idOf(start - 1),
      rows: [["T", "V"]],
    });
  expect(apply(reviewer, "direct", setup).skipped).toEqual([]);
  return reviewer;
};

const blocksOf = (reviewer: FolioDocxReviewer) =>
  reviewer.getContent().map((block) => ({
    id: block.id,
    text: block.text,
    directAlignment:
      "directAlignment" in block ? block.directAlignment : undefined,
  }));

test(
  "a paragraph emptied before a terminal deletion supplies no paragraph properties",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 2, max: 4 }),
        fc.boolean(),
        async (length, reverse) => {
          const drawn = {
            count: length + 1,
            start: 1,
            table: false,
            order: [],
          };
          const operations = Array.from(
            { length },
            (_, index): FolioDocumentOperation => ({
              id: `delete-${String(index)}`,
              type: "deleteBlock",
              blockId: idOf(index + 1),
            }),
          );
          if (reverse) operations.reverse();
          const direct = await prepared(drawn);
          const tracked = await prepared(drawn);
          for (const [mode, reviewer] of [
            ["direct", direct],
            ["tracked-changes", tracked],
          ] as const) {
            const cleared = apply(reviewer, mode, [
              {
                id: "empty",
                type: "replaceInBlock",
                blockId: idOf(0),
                find: "P0.",
                replace: "",
              },
            ]);
            expect(cleared.applied).toHaveLength(1);
            expect(apply(reviewer, mode, operations).skipped).toEqual([]);
          }
          expect(tracked.acceptAll().skipped).toEqual([]);
          expect(blocksOf(direct)).toEqual([
            { id: idOf(length), text: "", directAlignment: ALIGNMENTS[length] },
          ]);
          expect(blocksOf(tracked)).toEqual(blocksOf(direct));
        },
      ),
      {
        id: "an already emptied paragraph does not supply formatting",
        numRuns: 8,
      },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "a direct deletion run ending its container settles as the accepted tracked one",
  async () => {
    await assertProperty(
      fc.asyncProperty(caseArbitrary, async (drawn) => {
        const deletions = drawn.order.map((offset): FolioDocumentOperation => ({
          id: `delete-${String(offset)}`,
          type: "deleteBlock",
          blockId: idOf(drawn.start + offset),
        }));
        const direct = await prepared(drawn);
        expect(apply(direct, "direct", deletions).skipped).toEqual([]);
        const tracked = await prepared(drawn);
        expect(apply(tracked, "tracked-changes", deletions).skipped).toEqual(
          [],
        );
        expect(tracked.acceptAll().skipped).toEqual([]);
        expect(blocksOf(direct)).toEqual(blocksOf(tracked));
      }),
      {
        id: "direct deletion run to its container's start reads as accepted",
        numRuns: 40,
        examples: [
          [{ count: 3, start: 0, table: false, order: [0, 1, 2] }],
          [{ count: 3, start: 1, table: true, order: [1, 0] }],
        ],
      },
    );
  },
  propertyTestTimeout(120_000),
);
