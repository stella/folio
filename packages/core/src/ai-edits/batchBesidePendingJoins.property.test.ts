/**
 * Two paragraphs one batch puts beside paragraphs another reviewer left
 * pending read, pending and accepted, as the same two insertions made one at
 * a time in batch order: where they land and whose properties they copy. Two
 * landing in one gap keep the batch's order there
 * (`batchInsertionGaps.property.test.ts`).
 *
 * Three or four paragraphs, headings and body text in turn, each left in one
 * state: kept, blanked directly, deleted (words and mark pending), emptied
 * (words accepted, mark pending) or joined (words kept, mark pending). A
 * paragraph whose mark is pending runs into the next once accepted, so a
 * batch reads the joins its earlier insertions end or start again.
 *
 * A case opens the document six times, some 0.25 s; the budget is 120 s for
 * the stated runs, scaled by the nightly factor.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";
import assert from "node:assert/strict";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { FolioDocumentOperation } from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

/** What another reviewer left of a paragraph (see the file comment). */
const STATES = ["kept", "blank", "deleted", "emptied", "joined"] as const;
type State = (typeof STATES)[number];

type Insertion = { side: "before" | "after"; anchor: number; text?: string };
type Case = { states: State[]; insertions: [Insertion, Insertion] };

/** The case's paragraphs, left in their states and reopened. */
const prepared = async ({ states }: Case) => {
  const { docx } = await ensureParaIds(
    await createDocx(
      fromMarkdown(
        states
          .map((_, index) => `${index % 2 === 0 ? "## " : ""}P${index} words.`)
          .join("\n\n"),
      ),
    ),
  );
  const earlier = await FolioDocxReviewer.fromBuffer(docx.slice().buffer, {
    author: "Earlier",
  });
  const ids = earlier.snapshot().blocks.map(({ id }) => id);
  for (const [index, state] of states.entries()) {
    const blockId = ids[index] ?? "";
    if (state === "kept") continue;
    const { skipped } = earlier.applyOperations(
      [
        state === "blank"
          ? { id: "blank", type: "replaceBlock", blockId, text: "" }
          : { id: "delete", type: "deleteBlock", blockId },
      ],
      {
        snapshot: earlier.snapshot(),
        undefinedReferences: "refuse",
        mode: state === "blank" ? "direct" : "tracked-changes",
      },
    );
    expect(skipped).toEqual([]);
    if (state === "blank" || state === "deleted") continue;
    const words = earlier
      .getChanges()
      .find(
        (change) => change.type === "deletion" && change.blockId === blockId,
      );
    if (words === undefined) throw new TypeError(`No deletion in ${blockId}`);
    expect(
      state === "emptied"
        ? earlier.acceptChange(words)
        : earlier.rejectChange(words),
    ).toBe(true);
  }
  return FolioDocxReviewer.fromBuffer(await earlier.toBuffer(), {
    author: "Reviewer",
  });
};

const operationOf = (
  { side, anchor, text }: Insertion,
  index: number,
  ids: readonly string[],
): FolioDocumentOperation => ({
  id: `I${index}`,
  type: side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
  blockId: ids[anchor % ids.length] ?? "",
  text: text ?? `I${index} alone.`,
});

const read = (reviewer: FolioDocxReviewer) =>
  reviewer
    .snapshot()
    .blocks.map(({ id, text, styleId }) => ({ id, text, styleId }));

/**
 * The case's document after `batches` ran, in turn, pending and accepted; the
 * ids of the operations refused.
 */
const after = async (setup: Case, batches: readonly (readonly number[])[]) => {
  const reviewer = await prepared(setup);
  const ids = reviewer.snapshot().blocks.map(({ id }) => id);
  const skipped = batches.flatMap((batch) =>
    reviewer
      .applyOperations(
        batch.map((at) =>
          operationOf(
            setup.insertions[at] ?? panic("A case lost an insertion."),
            at,
            ids,
          ),
        ),
        {
          snapshot: reviewer.snapshot(),
          undefinedReferences: "refuse",
          mode: "tracked-changes",
        },
      )
      .skipped.map(({ id }) => id),
  );
  const live = read(reviewer);
  const markDeleted = new Set(
    reviewer
      .getChanges()
      .flatMap(({ type, blockId }) =>
        type === "paragraphMarkDeleted" && blockId !== null ? [blockId] : [],
      ),
  );
  reviewer.acceptAll();
  return { skipped, live, markDeleted, accepted: read(reviewer) };
};

type Block = ReturnType<typeof read>[number];

const LABEL = /\b(?:P\d|I\d)\b/gu;
/** What a paragraph with no words reads as among the labels. */
const BLANK = "¶";

/** Each block's labels: the words it holds, or `BLANK`. */
const blockLabels = ({ text }: Block): string[] =>
  text === "" ? [BLANK] : (text.match(LABEL) ?? []);

const labelsOf = (blocks: readonly Block[]): string[] =>
  blocks.flatMap(blockLabels);

/**
 * Each block's properties, a document's own block named by its id and an
 * inserted one by its text, in a stable order. The mark of a deleted last
 * paragraph holds the properties of the inserted block whose break its
 * deletion takes, the last one there: it must equal that block's, and reads
 * as such, since a batch can order the blocks of one gap otherwise than one
 * at a time.
 */
const propertiesOf = (
  {
    live,
    markDeleted,
  }: { live: readonly Block[]; markDeleted: ReadonlySet<string> },
  original: ReadonlySet<string>,
) =>
  live
    .map(({ id, text, styleId }, index) => {
      // Past the deleted paragraphs without words that stand between.
      const taker =
        text === "" && original.has(id) && !markDeleted.has(id)
          ? live
              .slice(0, index)
              .findLast(
                (block) =>
                  !(
                    block.text === "" &&
                    original.has(block.id) &&
                    markDeleted.has(block.id)
                  ),
              )
          : undefined;
      const takes =
        taker !== undefined &&
        !original.has(taker.id) &&
        markDeleted.has(taker.id);
      return {
        block: original.has(id) ? id : text,
        styleId:
          takes && styleId === taker.styleId
            ? "the last inserted block's"
            : styleId,
      };
    })
    .toSorted((left, right) => left.block.localeCompare(right.block));

/**
 * What the batch must read as (`batchInsertionGaps.property.test.ts`): the
 * gap each insertion lands in one at a time, in batch order, read right after
 * it ran (the document's blocks before it; put before a block, before the
 * blocks right before it that accepting removes whole, unless a pending join
 * runs into them from words before, as `insertionGap` reads it); accepted, the
 * document's surviving words with the inserted ones by gap, then batch order;
 * and each block's properties as one at a time.
 */
const expectedOf = async (setup: Case) => {
  const before = await after(setup, []);
  const afterFirst = await after(setup, [[0]]);
  const inOrder = await after(setup, [[0], [1]]);
  const original = new Set(before.live.map(({ id }) => id));
  const kept = new Set(before.accepted.map(({ id }) => id));
  const goesWhole = new Set(
    before.live.flatMap(({ id, text }) =>
      text === "" && !kept.has(id) ? [id] : [],
    ),
  );
  const gapOf = (blocks: readonly Block[], at: number) => {
    let end = blocks.findIndex(({ text }) => text === `I${at} alone.`);
    if (setup.insertions[at]?.side === "before") {
      let start = end;
      while (start > 0 && goesWhole.has(blocks[start - 1]?.id ?? ""))
        start -= 1;
      if (!before.markDeleted.has(blocks[start - 1]?.id ?? "")) end = start;
    }
    return blocks.slice(0, end).filter(({ id }) => original.has(id)).length;
  };
  const gaps = [gapOf(afterFirst.live, 0), gapOf(inOrder.live, 1)];
  const surviving = new Set(
    before.accepted.flatMap(({ text }) => text.match(LABEL) ?? []),
  );
  // A paragraph with no words stays blank where it does one at a time: a
  // join keeps the identity of the paragraph it runs into.
  const blank = new Set(
    inOrder.accepted.flatMap(({ id, text }) => (text === "" ? [id] : [])),
  );
  // Under batch contract §3.3, insertions beside different anchors in the same
  // gap place `after` before `before` (matching single calls in listed order).
  const orderedIndices = [0, 1].toSorted(
    (a, b) =>
      (setup.insertions[a]?.side === "after" ? 0 : 1) -
        (setup.insertions[b]?.side === "after" ? 0 : 1) || a - b,
  );
  const labels: string[] = [];
  for (const [index, block] of [...before.live, undefined].entries()) {
    for (const at of orderedIndices)
      if (gaps[at] === index) labels.push(`I${at}`);
    if (block === undefined) continue;
    const label = block.text.match(LABEL)?.[0];
    if (label === undefined ? blank.has(block.id) : surviving.has(label))
      labels.push(label ?? BLANK);
  }
  return {
    inOrder,
    labels,
    properties: propertiesOf(inOrder, original),
    original,
  };
};

const insertionArbitrary = fc.record({
  side: fc.constantFrom<Insertion["side"][]>("before", "after"),
  anchor: fc.integer({ min: 0, max: 3 }),
});

const caseArbitrary: fc.Arbitrary<Case> = fc.record({
  states: fc.array(fc.constantFrom(...STATES), { minLength: 3, maxLength: 4 }),
  insertions: fc.tuple(insertionArbitrary, insertionArbitrary),
});

const examples: [Case][] = [
  // An emptied paragraph joins the block put before a deleted one after it.
  [
    {
      states: ["emptied", "deleted", "kept"],
      insertions: [
        { side: "before", anchor: 1 },
        { side: "after", anchor: 0 },
      ],
    },
  ],
  // Two blocks before a joined paragraph and the blank one it runs into.
  [
    {
      states: ["joined", "blank", "kept"],
      insertions: [
        { side: "before", anchor: 1 },
        { side: "before", anchor: 0 },
      ],
    },
  ],
  // A join an earlier insertion ends, copied after.
  [
    {
      states: ["kept", "deleted", "deleted"],
      insertions: [
        { side: "before", anchor: 2 },
        { side: "after", anchor: 1 },
      ],
    },
  ],
  // A source retaining its words keeps its formatting when the new
  // survivor carries a different style.
  [
    {
      states: ["joined", "kept", "emptied"],
      insertions: [
        { side: "before", anchor: 2 },
        { side: "after", anchor: 0 },
      ],
    },
  ],
  // A join an earlier insertion ends.
  [
    {
      states: ["joined", "kept", "kept"],
      insertions: [
        { side: "after", anchor: 0 },
        { side: "before", anchor: 0 },
      ],
    },
  ],
  // Blocks on both sides of a blank paragraph a join runs into.
  [
    {
      states: ["joined", "blank", "emptied"],
      insertions: [
        { side: "before", anchor: 2 },
        { side: "after", anchor: 0 },
      ],
    },
  ],
  // A join the second block, run first, ends.
  [
    {
      states: ["joined", "joined", "joined", "deleted"],
      insertions: [
        { side: "before", anchor: 0 },
        { side: "before", anchor: 3 },
      ],
    },
  ],
  // A join the first block ends, with words after the second's place in it.
  [
    {
      states: ["joined", "deleted", "kept", "deleted"],
      insertions: [
        { side: "before", anchor: 3 },
        { side: "before", anchor: 1 },
      ],
    },
  ],
  // One gap with nothing pending: the batch keeps its own order there.
  [
    {
      states: ["kept", "kept", "kept"],
      insertions: [
        { side: "before", anchor: 1 },
        { side: "after", anchor: 0 },
      ],
    },
  ],
  // An emptied paragraph joining one with words: after the latter, then
  // after the former, which then reads as one with the first block.
  [
    {
      states: ["emptied", "joined", "kept"],
      insertions: [
        { side: "after", anchor: 1 },
        { side: "after", anchor: 0 },
      ],
    },
  ],
  // After a paragraph with words joining across a deleted one, then before
  // the deleted one: the join starts again at it.
  [
    {
      states: ["joined", "deleted", "kept"],
      insertions: [
        { side: "after", anchor: 0 },
        { side: "before", anchor: 1 },
      ],
    },
  ],
];

test(
  "two blocks a batch puts beside pending joins read as the two put one at a time in batch order",
  async () => {
    await assertProperty(
      fc.asyncProperty(caseArbitrary, async (setup) => {
        const { inOrder, labels, properties, original } =
          await expectedOf(setup);
        // A block refused at its turn (one that would follow a paragraph
        // whose properties are pending) leaves nothing to compare.
        fc.pre(inOrder.skipped.length === 0);
        const batch = await after(setup, [[0, 1]]);
        expect(batch.skipped).toEqual([]);
        // Under listed-order execution (batch contract §3.3):
        // - Two `insertAfter` on the same anchor stay in listed order
        //   (`I0`, `I1`), whereas naive single calls to the same anchor put
        //   `I1` before `I0`.
        // - Insertions beside different anchors keep the order single calls
        //   give them (`inOrder.accepted`).
        const [first, second] = setup.insertions;
        const batchLabels = labelsOf(batch.accepted);
        const turnLabels = labelsOf(inOrder.accepted);
        const bothAfter = first.side === "after" && second.side === "after";
        if (
          bothAfter &&
          JSON.stringify(batchLabels) !== JSON.stringify(turnLabels)
        ) {
          assert.deepStrictEqual(
            batchLabels,
            labels,
            "same-anchor insertAfter should stay in listed order",
          );
        } else {
          assert.deepStrictEqual(
            batchLabels,
            turnLabels,
            "the accepted words differ from one at a time in listed order",
          );
          expect(batch.accepted.map(blockLabels)).toEqual(
            inOrder.accepted.map(blockLabels),
          );
        }
        assert.deepStrictEqual(
          propertiesOf(batch, original),
          properties,
          "a block's properties differ from one at a time",
        );
      }),
      {
        id: "two blocks a batch puts beside pending joins read as the two put one at a time in batch order",
        numRuns: 60,
        examples,
      },
    );
  },
  propertyTestTimeout(120_000),
);

test("an empty insertion ends a pending join without lending a style", async () => {
  for (const earlier of ["", "earlier words"]) {
    const setup: Case = {
      states: ["joined", "joined", "kept"],
      insertions: [
        { side: "after", anchor: 1, text: earlier },
        { side: "before", anchor: 0 },
      ],
    };
    const separate = await after(setup, [[0], [1]]);
    const batch = await after(setup, [[0, 1]]);
    expect(separate.skipped).toEqual([]);
    expect(batch.skipped).toEqual([]);
    const content = ({ text, styleId }: Block) => ({ text, styleId });
    expect(batch.live.map(content)).toEqual(separate.live.map(content));
    expect(batch.accepted.map(content)).toEqual(separate.accepted.map(content));
  }
});

test("grouping adjacent empty anchors preserves each insertion's source style", async () => {
  // Alternate which anchor has a heading style. Execution can group the
  // insertions in one gap even though their original gaps were distinct.
  for (const first of [0, 1]) {
    const setup: Case = {
      states:
        first === 0
          ? ["emptied", "emptied", "kept", "deleted"]
          : ["kept", "emptied", "emptied", "blank"],
      insertions: [
        { side: "after", anchor: first },
        { side: "after", anchor: first + 1 },
      ],
    };
    const separate = await after(setup, [[0], [1]]);
    const batch = await after(setup, [[0, 1]]);
    expect(separate.skipped).toEqual([]);
    expect(batch.skipped).toEqual([]);
    const content = ({ text, styleId }: Block) => ({ text, styleId });
    expect(batch.accepted.map(content)).toEqual(separate.accepted.map(content));
  }
});
