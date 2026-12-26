/**
 * The blocks one batch puts beside shared anchors land in the gaps the same
 * insertions land in made one at a time, and the blocks a batch puts beside
 * one anchor keep the batch's order: a later insertion after a block lands
 * after what the batch already put there. That holds tracked and directly alike,
 * and accepting the tracked batch gives what the direct one gives.
 *
 * Small documents of three or four paragraphs, some with a table, start
 * from pending changes another reviewer left: an emptied paragraph whose
 * break is pending deletion (it reads as one paragraph with the next), a
 * tracked join of two paragraphs, or the story's last paragraph deleted, so
 * the break of the one before it goes. A batch puts two or three paragraphs
 * or tables before or after a few anchors (paragraphs, pending ones
 * included, and a table cell, which puts blocks beside its table), and may
 * delete a paragraph too.
 *
 * Where each insertion lands is read from the live document as the
 * insertions run one at a time, in batch order: its gap is the number of
 * the document's blocks before it, those before a block it is put before
 * that accepting removes whole aside (both sides of those are one place).
 * The expected order merges the document's blocks with the inserted ones by
 * gap, then batch order, and keeps the blocks the accepted batch still has.
 *
 * A case opens the document about six times, some 0.3 s; the budget is
 * 120 s for the stated runs, scaled by the nightly factor.
 */

import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import type { FolioDocumentOperation } from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

type Setup = "none" | "emptiedJoin" | "trackedJoin" | "finalDeleted";
type Insertion = {
  kind: "paragraph" | "table";
  side: "before" | "after";
  /** Which of the case's anchors (`anchorsOf`) it names. */
  anchor: number;
};
type Case = {
  paragraphs: number;
  /** The paragraph a table follows, if any. */
  tableAfter: number | undefined;
  setup: Setup;
  /** The paragraph the setup changes. */
  target: number;
  insertions: Insertion[];
  /** The anchor the batch deletes too, if any. */
  deletes: number | undefined;
};

const LABEL = /\b(?:P\d|I\d|TBL)\b/gu;

const open = async ({ paragraphs, tableAfter }: Case) => {
  const parts: string[] = [];
  for (let index = 0; index < paragraphs; index++) {
    parts.push(`P${index} clause.`);
    if (index === tableAfter)
      parts.push("| TBL a | TBL b |\n| --- | --- |\n| TBL c | TBL d |");
  }
  const { docx } = await ensureParaIds(
    await createDocx(fromMarkdown(parts.join("\n\n"))),
  );
  return FolioDocxReviewer.fromBuffer(docx.slice().buffer, {
    author: "Earlier",
  });
};

/** The case's document with the pending changes its setup leaves, reopened. */
const prepared = async (setup: Case) => {
  const earlier = await open(setup);
  const ids = earlier
    .snapshot()
    .blocks.filter(({ table }) => table === undefined)
    .map(({ id }) => id);
  const target = ids[Math.min(setup.target, ids.length - 1)] ?? "";
  // A join of a paragraph a table follows is refused, which leaves no change.
  const apply = (operation: FolioDocumentOperation) =>
    earlier.applyOperations([operation], {
      snapshot: earlier.snapshot(),
      undefinedReferences: "refuse",
      mode: "tracked-changes",
    });
  switch (setup.setup) {
    case "none":
      break;
    case "emptiedJoin":
      apply({ id: "empty", type: "deleteBlock", blockId: target });
      for (const change of earlier.getChanges())
        if (change.type !== "paragraphMarkDeleted")
          earlier.acceptChange(change);
      break;
    case "trackedJoin":
      apply({
        id: "join",
        type: "mergeBlockWithNext",
        blockId: target,
        separator: " ",
      });
      break;
    case "finalDeleted":
      apply({ id: "final", type: "deleteBlock", blockId: ids.at(-1) ?? "" });
      break;
  }
  return FolioDocxReviewer.fromBuffer(await earlier.toBuffer(), {
    author: "Reviewer",
  });
};

/** The anchors a case names: its paragraphs, then the table's first cell. */
const anchorsOf = (reviewer: FolioDocxReviewer) => {
  const blocks = reviewer.snapshot().blocks;
  const cell = blocks.find(({ table }) => table !== undefined);
  return [
    ...blocks.filter(({ table }) => table === undefined).map(({ id }) => id),
    ...(cell === undefined ? [] : [cell.id]),
  ];
};

const operationOf = (
  { kind, side, anchor }: Insertion,
  index: number,
  anchors: readonly string[],
): FolioDocumentOperation => {
  const blockId = anchors[anchor % anchors.length] ?? "";
  const id = `I${index}`;
  return kind === "table"
    ? {
        id,
        type: "insertTable",
        blockId,
        position: side,
        rows: [[`${id} term`]],
      }
    : {
        id,
        type: side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
        blockId,
        text: `${id} alone.`,
        // The table's cell puts blocks beside its table.
        tablePlacement: "besideTable",
      };
};

/** Each block's labels in order, a table's cells read once. */
const labelsOf = (reviewer: FolioDocxReviewer): string[] => {
  const labels: string[] = [];
  for (const { text } of reviewer.snapshot().blocks)
    for (const label of text.match(LABEL) ?? [])
      if (label !== labels.at(-1)) labels.push(label);
  return labels;
};

/** Apply `operations` to the case's prepared document in `mode`. */
const run = async (
  setup: Case,
  mode: "direct" | "tracked-changes",
  operations: (anchors: readonly string[]) => FolioDocumentOperation[],
) => {
  const reviewer = await prepared(setup);
  const before = reviewer
    .snapshot()
    .blocks.map(({ id, text }) => ({ id, label: text.match(LABEL)?.[0] }));
  const markDeleted = new Set(
    reviewer
      .getChanges()
      .flatMap((change) =>
        change.type === "paragraphMarkDeleted" && change.blockId !== undefined
          ? [change.blockId]
          : [],
      ),
  );
  const anchors = anchorsOf(reviewer);
  const result = reviewer.applyOperations(operations(anchors), {
    snapshot: reviewer.snapshot(),
    undefinedReferences: "refuse",
    mode,
  });
  return {
    reviewer,
    before,
    anchors,
    markDeleted,
    skipped: result.skipped.map(({ id }) => id),
  };
};

/**
 * The batch's operations made one at a time, in batch order, tracked: the
 * gap each insertion lands in (how many of the document's blocks stand
 * before it, the blocks earlier ones put there aside; put before a block,
 * in the gap before the blocks right before it that accepting removes
 * whole), undefined for one refused at its turn; whether the deletion then
 * applies; and the labels of the document's own blocks that accepting the
 * prepared document leaves, read without the batch.
 */
const oneAtATime = async (setup: Case) => {
  const accepted = await prepared(setup);
  accepted.acceptAll();
  const kept = new Set(accepted.snapshot().blocks.map(({ id }) => id));
  const surviving = new Set(labelsOf(accepted));
  const reviewer = await prepared(setup);
  const anchors = anchorsOf(reviewer);
  const original = reviewer.snapshot().blocks;
  const ids = new Set(original.map(({ id }) => id));
  const goesWhole = new Set(
    original.flatMap(({ id, text }) =>
      text === "" && !kept.has(id) ? [id] : [],
    ),
  );
  const gaps = setup.insertions.map((insertion, at) => {
    const { skipped } = reviewer.applyOperations(
      [operationOf(insertion, at, anchors)],
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
        mode: "tracked-changes",
      },
    );
    if (skipped.length > 0) return undefined;
    const blocks = reviewer.snapshot().blocks;
    let end = blocks.findIndex(({ text }) => text.includes(`I${at} `));
    if (insertion.side === "before")
      while (end > 0 && goesWhole.has(blocks[end - 1]?.id ?? "")) end -= 1;
    return blocks.slice(0, end).filter(({ id }) => ids.has(id)).length;
  });
  const index = setup.deletes;
  const deleted =
    index === undefined
      ? undefined
      : original.find(({ id }) => id === anchors[index % anchors.length]);
  // Whether the deletion applies once the insertions stand where the batch
  // puts them: in its order, which in one gap is not the order separate
  // insertions after one block take.
  const landed = await prepared(setup);
  landed.applyOperations(
    setup.insertions.flatMap((insertion, at) =>
      gaps[at] === undefined ? [] : [operationOf(insertion, at, anchors)],
    ),
    {
      snapshot: landed.snapshot(),
      undefinedReferences: "refuse",
      mode: "tracked-changes",
    },
  );
  const deletes =
    deleted !== undefined &&
    landed.applyOperations(
      [{ id: "delete", type: "deleteBlock", blockId: deleted.id }],
      {
        snapshot: landed.snapshot(),
        undefinedReferences: "refuse",
        mode: "tracked-changes",
      },
    ).skipped.length === 0;
  // The deletion takes its paragraph's own words, and nothing else: a table
  // cell's label stays with the table's other cells.
  const label = deleted?.text.match(LABEL)?.[0];
  const carriers = original.filter(
    ({ text }) => text.match(LABEL)?.[0] === label,
  );
  if (deletes && label !== undefined && carriers.length === 1)
    surviving.delete(label);
  return { gaps, deletes, surviving };
};

/** The batch's blocks once accepted, and the order the gaps they land in give. */
const replay = async (setup: Case) => {
  const { gaps, deletes } = await oneAtATime(setup);
  // An insertion refused at its turn, a table beside a pending break say, is
  // left out of the batch.
  const reader = await prepared(setup);
  const blocks = reader.snapshot().blocks.length;
  reader.acceptAll();
  const endsWordless = reader.snapshot().blocks.length < blocks;
  // Nor is a table after a block the batch put before a last paragraph with
  // no words, which took over the deleted break (the fixed case below).
  const takesBreak = (gap: number, before: number) =>
    endsWordless &&
    gap === blocks - 1 &&
    setup.insertions.some(
      ({ kind }, at) => at < before && kind === "paragraph" && gaps[at] === gap,
    );
  const kept = setup.insertions.flatMap((insertion, at) => {
    const gap = gaps[at];
    return gap === undefined ||
      (insertion.kind === "table" && takesBreak(gap, at))
      ? []
      : [{ insertion, at, gap }];
  });
  const operations = (anchors: readonly string[]) => [
    ...kept.map(({ insertion, at }) => operationOf(insertion, at, anchors)),
    ...(setup.deletes === undefined || !deletes
      ? []
      : [
          {
            id: "delete",
            type: "deleteBlock",
            blockId: anchors[setup.deletes % anchors.length] ?? "",
          } satisfies FolioDocumentOperation,
        ]),
  ];
  const tracked = await run(setup, "tracked-changes", operations);
  const direct = await run(setup, "direct", operations);
  tracked.reviewer.acceptAll();
  direct.reviewer.acceptAll();
  const accepted = labelsOf(tracked.reviewer);
  // Compare both tracked-changes and direct batches against restated single
  // calls in listed order (`expectBatchEqualsReplay`).
  const sourceReviewer = await prepared(setup);
  const sourceBytes = await sourceReviewer.toBuffer();
  const sourceAnchors = anchorsOf(sourceReviewer);
  // Whole first, refused operations included: what the batch leaves out
  // below bears only on the order read from the gaps.
  const whole = [
    ...setup.insertions.map((insertion, at) =>
      operationOf(insertion, at, sourceAnchors),
    ),
    ...(setup.deletes === undefined
      ? []
      : [
          {
            id: "delete",
            type: "deleteBlock",
            blockId: sourceAnchors[setup.deletes % sourceAnchors.length] ?? "",
          } satisfies FolioDocumentOperation,
        ]),
  ];
  for (const mode of ["tracked-changes", "direct"] as const)
    await expectBatchEqualsReplay({
      bytes: sourceBytes,
      mode,
      operations: whole,
    });
  const ops = operations(sourceAnchors);
  const trackedReplay = await expectBatchEqualsReplay({
    bytes: sourceBytes,
    mode: "tracked-changes",
    operations: ops,
  });
  const directReplay = await expectBatchEqualsReplay({
    bytes: sourceBytes,
    mode: "direct",
    operations: ops,
  });
  trackedReplay.replayReviewer.acceptAll();
  return {
    kept,
    tracked,
    direct,
    accepted,
    directAccepted: labelsOf(direct.reviewer),
    expected: labelsOf(trackedReplay.replayReviewer),
    directReplay: directReplay.batchResult,
  };
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    paragraphs: fc.integer({ min: 3, max: 4 }),
    table: fc.boolean(),
    setup: fc.constantFrom<Setup[]>(
      "none",
      "emptiedJoin",
      "trackedJoin",
      "finalDeleted",
    ),
    target: fc.integer({ min: 0, max: 2 }),
    insertions: fc.array(
      fc.record({
        kind: fc.constantFrom<Insertion["kind"][]>(
          "paragraph",
          "paragraph",
          "table",
        ),
        side: fc.constantFrom<Insertion["side"][]>("before", "after"),
        // A few anchors, so insertions share them.
        anchor: fc.integer({ min: 0, max: 4 }),
      }),
      { minLength: 2, maxLength: 3 },
    ),
    deletes: fc.option(fc.integer({ min: 0, max: 3 }), { nil: undefined }),
  })
  .map(({ paragraphs, table, setup, target, insertions, deletes }) => ({
    paragraphs,
    tableAfter: table ? 1 : undefined,
    setup,
    target,
    deletes,
    insertions,
  }));

const paragraph = (side: Insertion["side"], anchor: number): Insertion => ({
  kind: "paragraph",
  side,
  anchor,
});
const table = (side: Insertion["side"], anchor: number): Insertion => ({
  kind: "table",
  side,
  anchor,
});
const plain = {
  paragraphs: 3,
  tableAfter: undefined,
  setup: "none",
  target: 0,
  deletes: undefined,
} as const;

const examples: [Case][] = [
  // A paragraph then a table after one the batch deletes, its join into the
  // next pending: the paragraph ends the join there, so the table stays
  // after it, not after the join (#3772).
  [
    {
      ...plain,
      setup: "trackedJoin",
      target: 1,
      insertions: [paragraph("after", 1), table("after", 1)],
      deletes: 1,
    },
  ],
  // Direct: a table put before the paragraph the batch deletes goes after
  // the one before it, so the deletion runs with a paragraph before it.
  [
    {
      ...plain,
      tableAfter: 1,
      insertions: [table("before", 1), paragraph("after", 0)],
      deletes: 1,
    },
  ],
  // An emptied paragraph whose join leaves the next one, and a table after
  // that one: a table and paragraphs after either keep the batch's order.
  [
    {
      ...plain,
      paragraphs: 4,
      setup: "emptiedJoin",
      target: 2,
      insertions: [
        table("after", 3),
        paragraph("after", 2),
        paragraph("after", 3),
      ],
    },
  ],
  // Tracked join: a paragraph before the joining paragraph after one put
  // after it stays before it.
  [
    {
      ...plain,
      setup: "trackedJoin",
      target: 1,
      insertions: [paragraph("after", 1), paragraph("before", 1)],
    },
  ],
  // Tracked join: a table after the joining paragraph follows the paragraph
  // the batch already put after it.
  [
    {
      ...plain,
      setup: "trackedJoin",
      insertions: [
        paragraph("after", 0),
        paragraph("before", 0),
        table("after", 0),
      ],
    },
  ],
  // Tracked join: a paragraph after the joining paragraph, then a table
  // before the one it joins, are both admitted.
  [
    {
      ...plain,
      setup: "trackedJoin",
      insertions: [paragraph("after", 0), table("before", 1)],
    },
  ],
  // The last paragraph deleted: a paragraph before it ends the join for one
  // put after the paragraph before it later in the batch.
  [
    {
      ...plain,
      setup: "finalDeleted",
      insertions: [
        paragraph("after", 1),
        paragraph("before", 2),
        paragraph("after", 1),
      ],
    },
  ],
  // Direct: a paragraph after an emptied paragraph lands after the one its
  // join leaves, and the last paragraph's deletion still follows it.
  [
    {
      ...plain,
      setup: "emptiedJoin",
      insertions: [paragraph("before", 0), paragraph("after", 0)],
      deletes: 2,
    },
  ],
  // Direct: a table put before the paragraph a join leaves goes before the
  // join, whose first paragraph the batch deletes after it lands.
  [
    {
      ...plain,
      setup: "trackedJoin",
      insertions: [paragraph("before", 0), table("before", 1)],
      deletes: 0,
    },
  ],
  // Direct: a paragraph deleted between a table and one the batch puts
  // before the next paragraph keeps the two tables apart.
  [
    {
      ...plain,
      paragraphs: 4,
      tableAfter: 1,
      insertions: [paragraph("before", 0), table("before", 3)],
      deletes: 2,
    },
  ],
  // Direct: blocks after a paragraph and before the next, with the one
  // between them deleted, stay on their sides.
  [
    {
      ...plain,
      insertions: [
        paragraph("before", 2),
        paragraph("after", 0),
        paragraph("after", 0),
      ],
      deletes: 1,
    },
  ],
  // An emptied paragraph before a table: a paragraph put before the table
  // from its cell stops at a table the batch put after the emptied one.
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [table("after", 1), paragraph("before", 3)],
    },
  ],
  // An emptied paragraph before a table: one put before the table from its
  // cell after one put after the emptied paragraph shares that one's gap,
  // not the gap of one put before the emptied paragraph.
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [
        paragraph("before", 1),
        paragraph("after", 1),
        paragraph("before", 3),
      ],
    },
  ],
  // An emptied paragraph before a table: a paragraph and a table after it
  // are both admitted, and a block put before the table after the paragraph
  // the batch put there follows that one.
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [paragraph("after", 1), table("after", 1)],
    },
  ],
  // An emptied paragraph before a table: tables put before that table from
  // its cell and after the paragraph form one gap and keep batch order.
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [table("before", 3), table("after", 1)],
    },
  ],
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [
        table("before", 3),
        table("after", 1),
        paragraph("after", 0),
      ],
    },
  ],
  [
    {
      ...plain,
      setup: "emptiedJoin",
      target: 1,
      tableAfter: 1,
      insertions: [paragraph("after", 1), paragraph("before", 3)],
    },
  ],
  // Direct: tables put after the paragraph before a deleted one, and right
  // after it or before the paragraph after it, leave it a paragraph to go
  // by: the batch's paragraph before it goes after it.
  [
    {
      ...plain,
      paragraphs: 4,
      setup: "emptiedJoin",
      insertions: [
        paragraph("before", 2),
        table("after", 0),
        table("before", 3),
      ],
      deletes: 2,
    },
  ],
  [
    {
      ...plain,
      insertions: [
        paragraph("before", 1),
        table("after", 1),
        table("after", 0),
      ],
      deletes: 1,
    },
  ],
  // Tracked: a table after a table and a paragraph before the deleted last
  // paragraph after it take revision ids of their own as they replay.
  [
    {
      ...plain,
      setup: "finalDeleted",
      tableAfter: 1,
      insertions: [table("after", 3), paragraph("before", 2)],
      deletes: 2,
    },
  ],
  // Direct: a paragraph before a deleted one a table follows, and one after
  // the paragraph before it, keep the batch's order past it.
  [
    {
      ...plain,
      tableAfter: 1,
      insertions: [paragraph("before", 1), paragraph("after", 0)],
      deletes: 1,
    },
  ],
];

test(
  "a batch puts blocks in the gaps they land in one at a time, in batch order, tracked and direct alike",
  async () => {
    await assertProperty(
      fc.asyncProperty(caseArbitrary, async (setup) => {
        const reviewed = await replay(setup);
        // A deletion made one at a time after the insertions goes in the
        // batch, which must apply it too.
        // A refusal can leave one insertion sharing its gap with a deletion.
        fc.pre(reviewed.kept.length > 0);
        expect(reviewed.tracked.skipped).toEqual([]);
        expect(reviewed.direct.skipped).toEqual([]);
        expect(reviewed.directAccepted).toEqual(reviewed.accepted);
        expect(reviewed.accepted).toEqual(reviewed.expected);
      }),
      {
        id: "a batch puts blocks in the gaps they land in one at a time, in batch order, tracked and direct alike",
        // Reserve additional draws for batches with only one admitted block.
        numRuns: 80,
        examples,
      },
    );
  },
  propertyTestTimeout(120_000),
);

// Seed 5150: the last paragraph emptied, its join pending, deleted as a
// paragraph goes before it and a table after the one before it. The paragraph
// lands after the words and takes over their deleted break. The table goes
// right after the words, in a batch as on its own.
test.each(["tracked-changes", "direct"] as const)(
  "a table listed after a block that took over a deleted break goes right after the words (%s)",
  async (mode) => {
    const setup: Case = {
      ...plain,
      setup: "emptiedJoin",
      target: 2,
      insertions: [paragraph("before", 2), table("after", 1)],
      deletes: 2,
    };
    const send = async (together: boolean) => {
      const reviewer = await prepared(setup);
      const anchors = anchorsOf(reviewer);
      const operations: FolioDocumentOperation[] = [
        ...setup.insertions.map((insertion, at) =>
          operationOf(insertion, at, anchors),
        ),
        { id: "delete", type: "deleteBlock", blockId: anchors[2] ?? "" },
      ];
      const batches = together
        ? [operations]
        : operations.map((operation) => [operation]);
      const skipped = batches.flatMap((batch) =>
        reviewer
          .applyOperations(batch, {
            snapshot: reviewer.snapshot(),
            undefinedReferences: "refuse",
            mode,
          })
          .skipped.map(({ id, reason }) => ({ id, reason })),
      );
      reviewer.acceptAll();
      const texts = reviewer
        .snapshot()
        .blocks.flatMap(({ text }) => (text === "" ? [] : [text]));
      return { skipped, texts };
    };
    expect(await send(true)).toEqual(await send(false));
    expect((await send(false)).texts).toEqual([
      "P0 clause.",
      "P1 clause.",
      "I1 term",
      "I0 alone.",
    ]);
  },
);

// The reported case: the words of the paragraph before the last one were
// deleted and accepted, so it stands emptied with its break pending deletion,
// read as one paragraph with the last one. Put after it, a paragraph lands
// after the last one, and one put after the last one afterwards follows it.
test.each(["tracked-changes", "direct"] as const)(
  "blocks after an emptied paragraph and after the one its join leaves keep the batch's order (%s)",
  async (mode) => {
    const setup: Case = {
      ...plain,
      paragraphs: 4,
      setup: "emptiedJoin",
      target: 2,
      insertions: [paragraph("after", 2), paragraph("after", 3)],
    };
    const reviewer = await prepared(setup);
    const anchors = anchorsOf(reviewer);
    const result = reviewer.applyOperations(
      setup.insertions.map((insertion, at) =>
        operationOf(insertion, at, anchors),
      ),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse", mode },
    );
    expect(result.skipped).toEqual([]);
    reviewer.acceptAll();
    // Under batch rule "Gaps", `insertAfter(P2)` lands right after `P2`
    // (joined into `P3`), and `insertAfter(P3)` lands right after `P3`, ahead
    // of `I0` (matching single calls in listed order).
    expect(
      reviewer
        .snapshot()
        .blocks.flatMap(({ text }) => (text === "" ? [] : [text])),
    ).toEqual([
      "P0 clause.",
      "P1 clause.",
      "P3 clause.",
      "I1 alone.",
      "I0 alone.",
    ]);
  },
);
