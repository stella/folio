/**
 * Two paragraphs one batch puts beside paragraphs another reviewer left
 * pending read, pending and accepted, as the same two insertions made one at
 * a time, in one order or the other: where they land and whose properties
 * they copy.
 *
 * Three or four paragraphs, headings and body text in turn, each left in one
 * state: kept, blanked directly, deleted (words and mark pending), emptied
 * (words accepted, mark pending) or joined (words kept, mark pending). A
 * paragraph whose mark is pending runs into the next once accepted, so a
 * batch reads the joins its earlier insertions end or start again.
 *
 * A case opens the document five times, some 0.25 s; the budget is 120 s for
 * the stated runs, scaled by the nightly factor.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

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

type Insertion = { side: "before" | "after"; anchor: number };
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
  { side, anchor }: Insertion,
  index: number,
  ids: readonly string[],
): FolioDocumentOperation => ({
  id: `I${index}`,
  type: side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
  blockId: ids[anchor % ids.length] ?? "",
  text: `I${index} alone.`,
});

const view = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map(({ text, styleId }) => ({ text, styleId }));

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
        { undefinedReferences: "refuse", mode: "tracked-changes" },
      )
      .skipped.map(({ id }) => id),
  );
  const pending = view(reviewer);
  reviewer.acceptAll();
  return { skipped, read: { pending, accepted: view(reviewer) } };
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
  "two blocks a batch puts beside pending joins read as the two put one at a time",
  async () => {
    await assertProperty(
      fc.asyncProperty(caseArbitrary, async (setup) => {
        const inOrder = await after(setup, [[0], [1]]);
        const reversed = await after(setup, [[1], [0]]);
        // A block refused alone (one that would follow a paragraph whose
        // properties are pending) leaves nothing to compare.
        fc.pre(inOrder.skipped.length === 0 && reversed.skipped.length === 0);
        const batch = await after(setup, [[0, 1]]);
        expect(batch.skipped).toEqual([]);
        expect([inOrder.read, reversed.read]).toContainEqual(batch.read);
      }),
      {
        id: "two blocks a batch puts beside pending joins read as the two put one at a time",
        numRuns: 60,
        examples,
      },
    );
  },
  propertyTestTimeout(120_000),
);
