/**
 * A batch of paragraph-structure operations (merges with and without the
 * merged paragraph's properties, splits, deletions, property sets) and
 * tables put before or after its paragraphs, over a small numbered document,
 * in every mode and after up to two earlier calls that left changes pending,
 * leaves what its operations leave one at a time, each its own call, in the
 * order the batch runs them: from the last paragraph back, with tables in a
 * gap ahead of the paragraph removal that would join the tables around that
 * gap. Tables in one gap go in one call, in batch order. Every operation the batch
 * applies applies alone too, every one it refuses for the document's state
 * is refused alone for the same reason, and the two save the same package,
 * up to revision and added paragraph ids and dates; with tables and changes
 * pending, once accepted and once rejected.
 *
 * A case opens and saves up to a dozen packages, a few hundred milliseconds
 * at most; the budget is 60 s for the stated runs, scaled by the nightly
 * factor.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { paragraphNumberingFromSlots } from "../docx";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIBlockParagraphProperties } from "./types";

const TEXTS = [
  "# Terms",
  "Numbered clause one",
  "Unnumbered body text.",
  "Numbered clause two",
  "Closing words.",
] as const;
const IDS = [
  "412DDC7F",
  "3CEFFC83",
  "31617F9A",
  "5E88C024",
  "6A0C1D2E",
] as const;
const NUMBERED = new Set([1, 3]);
/** The paragraphs operations name; the closing one keeps the story's end. */
const TARGETS = [0, 1, 2, 3];

/**
 * A heading, two clauses numbered directly from instance 7 with body text
 * between, and a closing paragraph.
 */
const source = async (): Promise<ArrayBuffer> => {
  const document = fromMarkdown(TEXTS.join("\n\n"));
  document.package.numbering = {
    abstractNums: [
      {
        abstractNumId: 7,
        multiLevelType: "singleLevel",
        levels: [
          {
            ilvl: 0,
            start: 1,
            numFmt: "decimal",
            lvlText: "(%1)",
            suffix: "space",
            pPr: { indentLeft: 0, indentFirstLine: 0 },
          },
        ],
      },
    ],
    nums: [{ numId: 7, abstractNumId: 7 }],
  };
  for (const [index, block] of document.package.document.content.entries()) {
    const paragraph = block as Paragraph;
    paragraph.paraId = IDS[index] ?? panic("Expected a paragraph id");
    if (NUMBERED.has(index))
      paragraph.formatting = {
        ...paragraph.formatting,
        numPr: paragraphNumberingFromSlots({ numId: 7, ilvl: 0 }),
      };
  }
  return createDocx(document);
};

const PROPERTIES: readonly FolioAIBlockParagraphProperties[] = [
  { numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }) },
  { styleId: null, numbering: { kind: "levelOnly", ilvl: 1 } },
  { alignment: "center" },
  { styleId: "Heading1" },
];

type Properties = (typeof PROPERTIES)[number];

/** One operation on paragraph `block` (an index into `IDS`). */
type Step =
  | { type: "merge"; block: number; properties: Properties | undefined }
  | {
      type: "split";
      block: number;
      first: Properties | undefined;
      second: Properties | undefined;
    }
  | { type: "delete"; block: number }
  | { type: "properties"; block: number; properties: Properties }
  | { type: "table"; block: number; side: "before" | "after" };

type Case = {
  mode: FolioDocumentOperationMode;
  /** Operations of earlier calls, each its own, which the batch finds pending. */
  prior: readonly Step[];
  steps: readonly Step[];
};

const propertiesArbitrary = fc.constantFrom(...PROPERTIES);
const maybeProperties = fc.option(propertiesArbitrary, { nil: undefined });

const stepArbitrary = (block: number): fc.Arbitrary<Step> =>
  fc.oneof(
    fc.record({
      type: fc.constant("merge" as const),
      block: fc.constant(block),
      properties: maybeProperties,
    }),
    fc.record({
      type: fc.constant("split" as const),
      block: fc.constant(block),
      first: maybeProperties,
      second: maybeProperties,
    }),
    fc.record({
      type: fc.constant("delete" as const),
      block: fc.constant(block),
    }),
    fc.record({
      type: fc.constant("properties" as const),
      block: fc.constant(block),
      properties: propertiesArbitrary,
    }),
    tableArbitrary(block),
  );

/** A table put before or after paragraph `block`, the closing one included. */
const tableArbitrary = (block: number): fc.Arbitrary<Step> =>
  fc.record({
    type: fc.constant("table" as const),
    block: fc.constant(block),
    side: fc.constantFrom<("before" | "after")[]>("before", "after"),
  });

/**
 * Two or three operations on distinct paragraphs and up to two tables put
 * beside any paragraph, in any input order.
 */
const caseArbitrary: fc.Arbitrary<Case> = fc.record({
  mode: fc.constantFrom("direct", "tracked-changes", "suggested"),
  prior: fc.array(fc.constantFrom(...TARGETS).chain(stepArbitrary), {
    maxLength: 2,
  }),
  steps: fc
    .tuple(
      fc
        .shuffledSubarray(TARGETS, { minLength: 2, maxLength: 3 })
        .chain((blocks) => fc.tuple(...blocks.map(stepArbitrary))),
      fc.array(fc.nat({ max: IDS.length - 1 }).chain(tableArbitrary), {
        maxLength: 2,
      }),
    )
    .chain(([paragraphs, tables]) => {
      const all = [...paragraphs, ...tables];
      return fc.shuffledSubarray(all, {
        minLength: all.length,
        maxLength: all.length,
      });
    }),
});

const operationOf = (
  step: Step,
  index: number | `prior-${number}`,
): FolioDocumentOperation => {
  const id = `op-${index}`;
  const blockId = IDS[step.block] ?? panic("Expected a paragraph id");
  switch (step.type) {
    case "merge":
      return {
        id,
        type: "mergeBlockWithNext",
        blockId,
        separator: " ",
        ...(step.properties && { mergedParagraphProperties: step.properties }),
      };
    case "split":
      return {
        id,
        type: "splitBlock",
        blockId,
        offset: 3,
        ...(step.first && { firstParagraphProperties: step.first }),
        ...(step.second && { secondParagraphProperties: step.second }),
      };
    case "delete":
      return { id, type: "deleteBlock", blockId };
    case "properties":
      return {
        id,
        type: "setBlockParagraphProperties",
        blockId,
        properties: step.properties,
      };
    case "table":
      return {
        id,
        type: "insertTable",
        blockId,
        position: step.side,
        rows: [[`Cell ${String(index)}`, "Value"]],
      };
  }
};

/**
 * Apply each prior call on a fresh reviewer and then compare the batch
 * against restated single calls in listed order via `expectBatchEqualsReplay`.
 */
const checkCase = async ({ mode, prior, steps }: Case) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Reviewer",
    session: "canonical",
  });
  for (const [index, step] of prior.entries()) {
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [operationOf(step, `prior-${index}`)],
      },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
        revisionStamp: {
          date: new Date(Date.UTC(2026, 0, 2, 3, 4, index)).toISOString(),
          idSeed: 100 * (index + 1),
        },
      },
    );
  }
  const operations = steps.map(operationOf);
  await expectBatchEqualsReplay({
    bytes: await reviewer.toBuffer(),
    mode,
    operations,
    author: "Reviewer",
  });
};

const merge = (block: number, properties?: Properties): Step => ({
  type: "merge",
  block,
  properties,
});

const LEVEL_ONLY = {
  styleId: null,
  numbering: { kind: "levelOnly", ilvl: 1 },
} as const satisfies Properties;

const table = (block: number, side: "before" | "after"): Step => ({
  type: "table",
  block,
  side,
});

/**
 * Tables beside a paragraph the batch deletes: after it and after the one
 * before it, which lands once the deletion has run; before and after it;
 * after it and the one before it once earlier calls split it and deleted
 * that one (#1356 flow 32ab93066d473a27). Beside a merge carrying properties
 * after earlier merges carrying them, the second refused (#1356 flow
 * 9d2ba4fb6c7a7388). Before the paragraph after the one a merge joins, which
 * the batch deletes: the merge then meets the table and is refused.
 */
const tableCases = (mode: FolioDocumentOperationMode): [Case][] => [
  [
    {
      mode,
      prior: [],
      steps: [merge(0), table(2, "before"), { type: "delete", block: 1 }],
    },
  ],
  [
    {
      mode,
      prior: [],
      steps: [
        table(1, "after"),
        table(2, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
  [
    {
      mode,
      prior: [],
      steps: [
        table(2, "before"),
        table(2, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
  [
    {
      mode,
      prior: [
        { type: "split", block: 3, first: undefined, second: undefined },
        { type: "delete", block: 2 },
      ],
      steps: [
        table(2, "after"),
        { type: "delete", block: 3 },
        table(3, "after"),
      ],
    },
  ],
  [
    {
      mode,
      prior: [
        merge(1, {
          numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
        }),
        merge(0, { alignment: "center" }),
      ],
      steps: [
        merge(1, { alignment: "center" }),
        table(0, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
];

/**
 * Merges in a chain: each carrying the merged paragraph's properties; plain,
 * where the earlier join's change would go back to the paragraph's own
 * properties; and over a paragraph an earlier call deleted, carrying the
 * properties the later merge already set. Tables beside deletions
 * (`tableCases`).
 */
const MODES = ["direct", "tracked-changes"] as const;

const examples: [Case][] = MODES.flatMap(tableCases).concat(
  MODES.flatMap((mode): [Case][] => [
    [
      {
        mode,
        prior: [],
        steps: [
          merge(0, LEVEL_ONLY),
          merge(1, {
            numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
          }),
        ],
      },
    ],
    [{ mode, prior: [], steps: [merge(1), merge(2)] }],
    [
      {
        mode,
        prior: [{ type: "delete", block: 2 }],
        steps: [
          merge(1, LEVEL_ONLY),
          merge(3, LEVEL_ONLY),
          {
            type: "properties",
            block: 0,
            properties: {
              numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
            },
          },
        ],
      },
    ],
  ]),
);

/**
 * Not yet a case: a table beside a pending join whose paragraph the batch
 * splits. The batch places it by the join as it read it; one at a time, the
 * split moves the join's first paragraph first.
 */
const placeable = ({ mode, prior, steps }: Case): boolean =>
  mode === "direct" ||
  !steps.some(({ type }) => type === "table") ||
  !steps.some(
    (step) =>
      step.type === "split" &&
      prior.some(
        (earlier) =>
          (earlier.type === "merge" || earlier.type === "delete") &&
          earlier.block === step.block,
      ),
  );

describe("a batch of paragraph-structure operations", () => {
  test(
    "leaves what its applied operations leave one at a time",
    async () => {
      await assertProperty(
        fc.asyncProperty(caseArbitrary.filter(placeable), checkCase),
        {
          id: "a batch of paragraph-structure operations equals its applied operations one at a time",
          numRuns: 60,
          examples,
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});

describe("a merge whose merged paragraph a later merge of the batch joins on", () => {
  test("tracked: is refused, as it is after that merge alone", async () => {
    // Under listed-order execution (batch contract §1), listing `merge(1)`
    // before `merge(0)` runs `merge(1)` first and refuses `merge(0)` with
    // `pendingParagraphPropertyChange`, matching single calls in listed order.
    const operations = [
      merge(1, {
        numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      }),
      merge(0, LEVEL_ONLY),
    ].map(operationOf);
    const { batchResult } = await expectBatchEqualsReplay({
      bytes: await source(),
      mode: "tracked-changes",
      operations,
      author: "Reviewer",
    });
    expect(batchResult.applied.map(({ id }) => id)).toEqual(["op-0"]);
    expect(
      batchResult.skipped.map(({ id, reason }) => `${id}: ${reason}`),
    ).toEqual(["op-1: pendingParagraphPropertyChange"]);
  });
});
