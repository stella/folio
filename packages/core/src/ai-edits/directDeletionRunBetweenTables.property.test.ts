/**
 * A direct batch deleting a run of consecutive paragraphs and putting a table
 * on each side of that run keeps the tables apart, as the same operations do
 * one at a time: tables first, then the deletions from the last paragraph
 * back. The run's first paragraph stays, emptied, between the tables; the
 * others go. Each table is named either by the run's paragraph it borders or
 * by the paragraph outside the run on that side, and the batch's input order
 * is arbitrary (#3783 seed 1314252101).
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const TEXTS = [
  "First words.",
  "Second words.",
  "Third words.",
  "Fourth words.",
  "Fifth words.",
  "Closing words.",
] as const;
const IDS = [
  "412DDC7F",
  "3CEFFC83",
  "31617F9A",
  "5E88C024",
  "6A0C1D2E",
  "7B806329",
] as const;

const idOf = (index: number): string =>
  IDS[index] ?? panic("Expected a paragraph id");

const source = async (): Promise<ArrayBuffer> => {
  const document = fromMarkdown(TEXTS.join("\n\n"));
  for (const [index, block] of document.package.document.content.entries())
    (block as Paragraph).paraId = idOf(index);
  return createDocx(document);
};

type Case = {
  /** The run's first paragraph. */
  start: number;
  length: number;
  /** Whether the table before the run is named by the paragraph before it. */
  beforeNamedOutside: boolean;
  /** Whether the table after the run is named by the paragraph after it. */
  afterNamedOutside: boolean;
  /** A permutation of the batch's operations. */
  order: readonly number[];
};

/** Runs that leave the closing paragraph, so a paragraph follows each. */
const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    start: fc.nat({ max: 3 }),
    length: fc.integer({ min: 1, max: 3 }),
    beforeNamedOutside: fc.boolean(),
    afterNamedOutside: fc.boolean(),
  })
  .chain(
    ({ start, length: drawnLength, beforeNamedOutside, afterNamedOutside }) => {
      const length = Math.min(drawnLength, IDS.length - 1 - start);
      return fc
        .shuffledSubarray(
          Array.from({ length: length + 2 }, (_, index) => index),
          { minLength: length + 2, maxLength: length + 2 },
        )
        .map((order) => ({
          start,
          length,
          beforeNamedOutside: beforeNamedOutside && start > 0,
          afterNamedOutside,
          order,
        }));
    },
  );

type Operations = {
  tables: FolioDocumentOperation[];
  deletions: FolioDocumentOperation[];
};

const operationsOf = ({
  start,
  length,
  beforeNamedOutside,
  afterNamedOutside,
}: Case): Operations => {
  const last = start + length - 1;
  const table = (
    id: string,
    blockId: string,
    position: "before" | "after",
  ): FolioDocumentOperation => ({
    id,
    type: "insertTable",
    blockId,
    position,
    rows: [[id, "Value"]],
  });
  return {
    tables: [
      beforeNamedOutside
        ? table("table-before", idOf(start - 1), "after")
        : table("table-before", idOf(start), "before"),
      afterNamedOutside
        ? table("table-after", idOf(last + 1), "before")
        : table("table-after", idOf(last), "after"),
    ],
    deletions: Array.from({ length }, (_, offset) => ({
      id: `delete-${String(start + offset)}`,
      type: "deleteBlock",
      blockId: idOf(start + offset),
    })),
  };
};

/** The saved body, the ids of paragraphs the operations add renumbered. */
const savedBody = async (reviewer: FolioDocxReviewer): Promise<string> => {
  const xml =
    (await (
      await ZipArchive.read(await reviewer.toBuffer())
    )
      .entry("word/document.xml")
      ?.text()) ?? panic("Expected word/document.xml");
  const added = new Map<string, number>();
  return xml.replaceAll(/\bw14:paraId="(0000[0-9A-F]{4})"/gu, (_, id) => {
    const key = String(id);
    if (!added.has(key)) added.set(key, added.size);
    return `w14:paraId="added-${String(added.get(key))}"`;
  });
};

const run = async (batches: readonly (readonly FolioDocumentOperation[])[]) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Reviewer",
    session: "canonical",
  });
  const skipped: string[] = [];
  for (const operations of batches) {
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    skipped.push(...result.skipped.map(({ id, reason }) => `${id}: ${reason}`));
  }
  return {
    skipped,
    blocks: reviewer.getContent().map(({ id, text }) => ({ id, text })),
    body: await savedBody(reviewer),
  };
};

const checkCase = async (drawn: Case) => {
  const { tables, deletions } = operationsOf(drawn);
  const all = [...tables, ...deletions];
  const inDrawnOrder = drawn.order.map(
    (index) => all[index] ?? panic("Missing operation in permutation"),
  );
  // Every drawn permutation matches single-call replay in listed order.
  await expectBatchEqualsReplay({
    bytes: await source(),
    mode: "direct",
    operations: inDrawnOrder,
    author: "Reviewer",
  });
  // When tables precede deletions in listed order, they keep the tables apart
  // with the run's last paragraph emptied as divider.
  const ordered = [...tables, ...deletions];
  const batch = await run([ordered]);
  expect(batch.skipped).toEqual([]);
  expect(batch.body).not.toMatch(/<\/w:tbl>\s*<w:tbl>/u);
  const deleted = new Set<string>(
    IDS.slice(drawn.start, drawn.start + drawn.length),
  );
  const survivors = batch.blocks.filter(({ id }) => deleted.has(id));
  expect(survivors).toEqual([
    { id: idOf(drawn.start + drawn.length - 1), text: "" },
  ]);
  const oneAtATime = await run(ordered.map((operation) => [operation]));
  expect(oneAtATime.skipped).toEqual([]);
  expect(batch.body).toEqual(oneAtATime.body);
};

describe("a direct batch deleting a run of paragraphs between two tables it puts", () => {
  test(
    "keeps the tables apart, as its operations do one at a time",
    async () => {
      await assertProperty(fc.asyncProperty(caseArbitrary, checkCase), {
        id: "a direct batch deleting a run of paragraphs between two tables keeps them apart",
        numRuns: 40,
        examples: [
          // #3783 seed 1314252101: the run opens the story.
          [
            {
              start: 0,
              length: 2,
              beforeNamedOutside: false,
              afterNamedOutside: false,
              order: [2, 3, 1, 0],
            },
          ],
        ],
      });
    },
    propertyTestTimeout(60_000),
  );
});

/**
 * Merges, deletions and tables put beside paragraphs, over distinct
 * paragraphs or not, in any input order.
 */
const mixedBatchArbitrary: fc.Arbitrary<FolioDocumentOperation[]> = fc
  .array(
    fc.oneof(
      fc.nat({ max: 4 }).map((block) => ({ type: "merge" as const, block })),
      fc.nat({ max: 4 }).map((block) => ({ type: "delete" as const, block })),
      fc.record({
        type: fc.constant("table" as const),
        block: fc.nat({ max: IDS.length - 1 }),
        side: fc.constantFrom("before" as const, "after" as const),
      }),
    ),
    { minLength: 2, maxLength: 5 },
  )
  .map((steps) =>
    steps.map((step, index): FolioDocumentOperation => {
      const id = `op-${String(index)}`;
      const blockId = idOf(step.block);
      switch (step.type) {
        case "merge":
          return { id, type: "mergeBlockWithNext", blockId, separator: " " };
        case "delete":
          return { id, type: "deleteBlock", blockId };
        case "table":
          return {
            id,
            type: "insertTable",
            blockId,
            position: step.side,
            rows: [[id, "Value"]],
          };
        default: {
          const unexpected: never = step;
          return panic("Unexpected step", { step: unexpected });
        }
      }
    }),
  );

const OVERLAPPING = "removedContent";

/**
 * What a direct batch refuses because another of its operations claims the
 * same place takes no part in how the rest resolve: the batch leaves what
 * it leaves without those operations, refusing the rest alike (#3783 seeds
 * -358363964, 1048286712).
 */
const checkRefusedTakeNoPart = async (
  operations: readonly FolioDocumentOperation[],
) => {
  const batch = await run([operations]);
  const overlapping = new Set(
    batch.skipped.flatMap((skip) => {
      const [id, reason] = skip.split(": ");
      return reason === OVERLAPPING && id !== undefined ? [id] : [];
    }),
  );
  if (overlapping.size === 0) return;
  const without = await run([
    operations.filter(({ id }) => !overlapping.has(id)),
  ]);
  expect(without.skipped).toEqual(
    batch.skipped.filter((skip) => !overlapping.has(skip.split(": ")[0] ?? "")),
  );
  expect(without.body).toEqual(batch.body);
};

const table = (
  id: string,
  block: number,
  position: "before" | "after",
): FolioDocumentOperation => ({
  id,
  type: "insertTable",
  blockId: idOf(block),
  position,
  rows: [[id, "Value"]],
});

describe("an operation a direct batch refuses as overlapping another", () => {
  test(
    "takes no part in how the batch's other operations resolve",
    async () => {
      await assertProperty(
        fc.asyncProperty(mixedBatchArbitrary, checkRefusedTakeNoPart),
        {
          id: "an operation a direct batch refuses as overlapping takes no part in the rest",
          numRuns: 60,
          examples: [
            // #3783 seed -358363964: a table after the merged paragraph.
            [
              [
                {
                  id: "op-0",
                  type: "mergeBlockWithNext",
                  blockId: idOf(0),
                  separator: " ",
                },
                { id: "op-1", type: "deleteBlock", blockId: idOf(1) },
                table("op-2", 0, "after"),
                table("op-3", 1, "after"),
              ],
            ],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});

const merge = (id: string, block: number): FolioDocumentOperation => ({
  id,
  type: "mergeBlockWithNext",
  blockId: idOf(block),
  separator: " ",
});

const deletion = (id: string, block: number): FolioDocumentOperation => ({
  id,
  type: "deleteBlock",
  blockId: idOf(block),
});

describe("a direct batch beside a deletion run", () => {
  test("applies tables put after a merged and deleted paragraph in listed order", async () => {
    // Under batch contract §3.3, an insertion after a paragraph a join retired
    // restates beside the joined paragraph (and through its deletion hole), so
    // all four operations apply in listed order.
    const operations = [
      merge("op-0", 0),
      deletion("op-1", 1),
      table("op-2", 0, "after"),
      table("op-3", 1, "after"),
    ];
    const { batchResult } = await expectBatchEqualsReplay({
      bytes: await source(),
      mode: "direct",
      operations,
      author: "Reviewer",
    });
    expect(batchResult.skipped).toEqual([]);
  });

  test("removes the run whole when a table past it goes first", async () => {
    // Tables after the first and the third paragraph, then one batch deleting
    // the second table and the two paragraphs between them: a paragraph
    // follows the run once the table goes. Listed the other way round, the
    // run's last paragraph goes while both tables stand, and keeps its mark.
    const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
      author: "Reviewer",
      session: "canonical",
    });
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [table("left", 0, "after"), table("right", 2, "after")],
      },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      },
    );
    const right =
      reviewer.getContent().find(({ text }) => text === "right")?.id ??
      panic("Expected the second table's cell");
    const deletions = [deletion("delete-1", 1), deletion("delete-2", 2)];
    const removal: FolioDocumentOperation = {
      id: "delete-table",
      type: "deleteTable",
      blockId: right,
    };
    const bytes = await reviewer.toBuffer();
    for (const operations of [
      [removal, ...deletions],
      [...deletions, removal],
    ])
      // oxlint-disable-next-line no-await-in-loop -- one listing at a time
      await expectBatchEqualsReplay({
        bytes,
        mode: "direct",
        operations,
        author: "Reviewer",
      });
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [removal, ...deletions],
      },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      },
    );
    expect(result.skipped).toEqual([]);
    const ids = reviewer.getContent().map(({ id }) => id);
    expect(ids).not.toContain(idOf(1));
    expect(ids).not.toContain(idOf(2));
  });

  test("removes a run's first paragraph whole when a later deletion of the run is refused", async () => {
    const batch = await run([
      [
        table("left", 1, "before"),
        deletion("delete-1", 1),
        {
          id: "delete-2",
          type: "deleteBlock",
          blockId: idOf(2),
          precondition: {
            blockContentHash: "00000000000000000000000000000000",
          },
        },
        table("right", 2, "after"),
      ],
    ]);
    expect(batch.skipped.map((skip) => skip.split(": ")[0])).toEqual([
      "delete-2",
    ]);
    expect(batch.blocks.map(({ id }) => id)).not.toContain(idOf(1));
    expect(batch.blocks).toContainEqual({ id: idOf(2), text: TEXTS[2] });
    expect(batch.body).not.toMatch(/<\/w:tbl>\s*<w:tbl>/u);
  });

  test.each([
    ["reverse", [TEXTS.length - 1, TEXTS.length - 2]],
    ["forward", [TEXTS.length - 2, TEXTS.length - 1]],
  ] as const)(
    "tracked batch deleting a run ending in an added-mark paragraph before an inserted table keeps a divider (%s order)",
    async (_, order) => {
      const [first, second] = order;
      const runMode = async (mode: "direct" | "tracked-changes") => {
        const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
          author: "AI",
        });
        const insertResult = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            atomic: true,
            operations: [
              table("t1", TEXTS.length - 3, "after"),
              table("t2", TEXTS.length - 1, "after"),
            ],
          },
          {
            snapshot: reviewer.snapshot(),
            undefinedReferences: "refuse",
          },
        );
        expect(insertResult.skipped).toEqual([]);
        const deleteResult = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            atomic: false,
            operations: [deletion("d1", first), deletion("d2", second)],
          },
          {
            snapshot: reviewer.snapshot(),
            undefinedReferences: "refuse",
          },
        );
        expect(deleteResult.skipped).toEqual([]);
        if (mode === "tracked-changes") reviewer.acceptAll();
        return reviewer.getContent().map(({ text }) => text);
      };

      const direct = await runMode("direct");
      const trackedAccepted = await runMode("tracked-changes");
      expect(trackedAccepted).toEqual(direct);
    },
  );
});
