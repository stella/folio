/**
 * A direct batch deleting a run of paragraphs that ends its container leaves
 * what the same batch tracked and accepted leaves, ids and paragraph
 * properties included, in any batch order: back to the container's start or
 * to a table before it, the emptied paragraph is the final one, whose mark
 * remains, with the run's first paragraph's properties.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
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
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
            await expectBatchEqualsReplay({
              bytes: await reviewer.toBuffer(),
              mode,
              operations,
            });
            const res = apply(reviewer, mode, operations);
            if (!reverse || mode === "direct") expect(res.skipped).toEqual([]);
          }
          expect(tracked.acceptAll().skipped).toEqual([]);
          if (!reverse) {
            expect(blocksOf(direct)).toEqual([
              {
                id: idOf(length),
                text: "",
                directAlignment: ALIGNMENTS[length],
              },
            ]);
            expect(blocksOf(tracked)).toEqual(blocksOf(direct));
          }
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
        const seed = await prepared(drawn);
        const seedBytes = await seed.toBuffer();
        const { batchReviewer: directReviewer, batchResult: directResult } =
          await expectBatchEqualsReplay({
            bytes: seedBytes,
            mode: "direct",
            operations: deletions,
          });
        const { batchReviewer: trackedReviewer, batchResult: trackedResult } =
          await expectBatchEqualsReplay({
            bytes: seedBytes,
            mode: "tracked-changes",
            operations: deletions,
          });
        expect(directResult.skipped).toEqual([]);
        const isAscending = drawn.order.every(
          (value, index) => index === 0 || value > drawn.order[index - 1]!,
        );
        if (isAscending && trackedResult.skipped.length === 0) {
          trackedReviewer.acceptAll();
          expect(blocksOf(directReviewer)).toEqual(blocksOf(trackedReviewer));
        }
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

test(
  "a final deletion run beside a pending join keeps the joined words under the final mark",
  async () => {
    await assertProperty(
      fc.asyncProperty(fc.boolean(), fc.boolean(), async (table, reverse) => {
        const start = table ? 1 : 0;
        const final = start + 2;
        const drawn = { count: final + 1, start, table, order: [] };
        const direct = await prepared(drawn);
        const tracked = await prepared(drawn);
        for (const [mode, reviewer] of [
          ["direct", direct],
          ["tracked-changes", tracked],
        ] as const) {
          expect(
            apply(
              reviewer,
              "direct",
              [start + 1, final].map(
                (index) =>
                  ({
                    id: `align-joined-${String(index)}`,
                    type: "setBlockParagraphProperties",
                    blockId: idOf(index),
                    properties: { alignment: "distribute" },
                  }) satisfies FolioDocumentOperation,
              ),
            ).skipped,
          ).toEqual([]);
          // The join is pending in both replays: the document lists the
          // joined paragraphs apart, and each deletion removes only the
          // paragraph it names.
          expect(
            apply(reviewer, "tracked-changes", [
              {
                id: "join",
                type: "mergeBlockWithNext",
                blockId: idOf(start + 1),
              },
            ]).applied,
          ).toHaveLength(1);
          const deletionIds = reverse ? [final, start] : [start, final];
          const deletion = apply(
            reviewer,
            mode,
            deletionIds.map(
              (index) =>
                ({
                  id: `delete-${String(index)}`,
                  type: "deleteBlock",
                  blockId: idOf(index),
                }) satisfies FolioDocumentOperation,
            ),
          );
          expect(deletion.skipped).toEqual([]);
          expect(deletion.applied).toHaveLength(deletionIds.length);
        }
        expect(tracked.acceptAll().skipped).toEqual([]);
        expect(direct.acceptAll().skipped).toEqual([]);
        expect(blocksOf(direct).at(-1)).toEqual({
          id: idOf(final),
          text: `P${String(start + 1)}.`,
          directAlignment: "distribute",
        });
        expect(blocksOf(tracked)).toEqual(blocksOf(direct));
      }),
      {
        id: "a final deletion run beside a pending join",
        numRuns: 8,
      },
    );
  },
  propertyTestTimeout(60_000),
);

test("the terminal deletion's formatting survives either order of reviewing the two joins", async () => {
  for (const table of [false, true]) {
    const start = table ? 1 : 0;
    const final = start + 2;
    const reviewer = await prepared({
      count: final + 1,
      start,
      table,
      order: [],
    });
    const merge = apply(reviewer, "tracked-changes", [
      {
        id: "join",
        type: "mergeBlockWithNext",
        blockId: idOf(start + 1),
        mergedParagraphProperties: { alignment: "distribute" },
      },
    ]);
    expect(merge.applied).toHaveLength(1);
    const deletion = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        atomic: true,
        operations: [
          { id: "last", type: "deleteBlock", blockId: idOf(final) },
          { id: "first", type: "deleteBlock", blockId: idOf(start) },
        ],
      },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      },
    );
    expect(deletion.skipped).toEqual([]);
    expect(deletion.applied).toHaveLength(2);
    // The joined words stay under the final mark, with the properties the
    // merge gave it.
    const expected = {
      id: idOf(final),
      text: `P${String(start + 1)}.`,
      directAlignment: "distribute",
    } as const;
    const reopen = async (target: FolioDocxReviewer) =>
      FolioDocxReviewer.fromBuffer(await target.toBuffer(), {
        session: "canonical",
      });
    const markOn = (target: FolioDocxReviewer, index: number) => {
      const revision = target
        .getChanges()
        .find(
          ({ blockId, type }) =>
            blockId === idOf(index) && type === "paragraphMarkDeleted",
        )?.id;
      if (revision === undefined) throw new Error("Missing a pending join");
      return revision;
    };

    const together = await reopen(reviewer);
    expect(together.acceptAll().skipped).toEqual([]);
    expect(blocksOf(together).at(-1)).toEqual(expected);

    for (const [first, second] of [
      [start, start + 1],
      [start + 1, start],
    ] as const) {
      const separate = await reopen(reviewer);
      expect(separate.acceptChange(markOn(separate, first))).toBe(true);
      const settled = await reopen(separate);
      expect(settled.acceptChange(markOn(settled, second))).toBe(true);
      expect(settled.acceptAll().skipped).toEqual([]);
      expect(blocksOf(settled).at(-1)).toEqual(expected);
    }

    const rejected = await reopen(reviewer);
    expect(rejected.rejectChange(markOn(rejected, start))).toBe(true);
    expect(rejected.acceptChange(markOn(rejected, start + 1))).toBe(true);
    expect(blocksOf(rejected).at(-1)?.directAlignment).toBe("distribute");

    const restoredBreak = await reopen(reviewer);
    expect(restoredBreak.acceptChange(markOn(restoredBreak, start))).toBe(true);
    expect(restoredBreak.rejectChange(markOn(restoredBreak, start + 1))).toBe(
      true,
    );
    // The joined paragraph stands again with its own properties: the
    // deletion before it took only its own paragraph.
    const restored = blocksOf(restoredBreak);
    expect(
      restored.find(({ id }) => id === idOf(start + 1))?.directAlignment,
    ).toBe(ALIGNMENTS[start + 1]);
    expect(restored.at(-1)?.directAlignment).toBe(ALIGNMENTS[final]);
  }
});
