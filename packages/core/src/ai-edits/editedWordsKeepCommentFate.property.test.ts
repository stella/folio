/**
 * Edits made one after another decide a comment's fate the same way directly
 * and tracked. A tracked edit leaves the words it struck in the comment's
 * range, so a later one can replace the last word the accepted text shows
 * there while the range still stands around struck words: the new words then
 * go outside the range, and accepting retires the comment as the direct edit
 * did.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createDocx } from "../docx/rezip";
import type { Document, Run } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import { createFolioAITextRangeHandle } from "./snapshot";
import type { FolioAIEditOperation } from "./types";

const SOURCE = "Goods agreement term.";
const PARA_ID = "12345678";
const NOTE = "Note";

const textRun = (text: string) =>
  ({ type: "run", content: [{ type: "text", text }] }) satisfies Run;

/** A paragraph whose `[start, end)` carries a comment. */
const commented = (start: number, end: number) =>
  ({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              textRun(SOURCE.slice(0, start)),
              { type: "commentRangeStart", id: 0 },
              textRun(SOURCE.slice(start, end)),
              { type: "commentRangeEnd", id: 0 },
              { type: "commentReference", id: 0 },
              textRun(SOURCE.slice(end)),
            ],
          },
          { type: "paragraph", paraId: "12345679", content: [textRun("End.")] },
        ],
        comments: [
          {
            id: 0,
            author: "Reviewer",
            content: [
              {
                type: "paragraph",
                paraId: "23456789",
                content: [textRun(NOTE)],
              },
            ],
          },
        ],
      },
    },
  }) satisfies Document;

/**
 * An edit drawn against the text shown when it runs, which is the same in
 * every mode: `block`, `from` and `length` are taken within that text.
 */
type Step = {
  type: "replace" | "split" | "comment";
  block: number;
  from: number;
  length: number;
  text: string;
};
const step: fc.Arbitrary<Step> = fc.record({
  type: fc.constantFrom("replace", "replace", "replace", "split", "comment"),
  block: fc.nat({ max: 2 }),
  from: fc.nat({ max: 24 }),
  length: fc.integer({ min: 1, max: 24 }),
  text: fc.constantFrom("", "Q", "ZZ", "QZ QZ"),
});

type OperationOptions = {
  reviewer: FolioDocxReviewer;
  step: Step;
  index: number;
};
const operationOf = ({
  reviewer,
  step: { type, block, from, length, text },
  index,
}: OperationOptions): FolioAIEditOperation | undefined => {
  const blocks = reviewer.snapshot().blocks.slice(0, -1);
  const target = blocks[block % blocks.length];
  if (target === undefined || target.text === "") return undefined;
  const id = `step-${index}`;
  const startOffset = from % target.text.length;
  if (type === "split")
    return target.text.length < 2
      ? undefined
      : {
          id,
          type: "splitBlock",
          blockId: target.id,
          offset: 1 + (from % (target.text.length - 1)),
        };
  const range = createFolioAITextRangeHandle({
    blockId: target.id,
    text: target.text,
    startOffset,
    endOffset: Math.min(target.text.length, startOffset + length),
  });
  if (range === null) throw new TypeError("The range lies in the block's text");
  return type === "comment"
    ? { id, type: "commentOnRange", range, comment: { text: `Note ${index}` } }
    : { id, type: "replaceRange", range, replace: text && `${text}${index}` };
};

const MODES = ["direct", "tracked-changes", "suggested"] as const;
type Mode = (typeof MODES)[number];

const open = (bytes: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(bytes, { session: "canonical" });

const viewOf = (reviewer: FolioDocxReviewer) => ({
  texts: reviewer.snapshot().blocks.map(({ text }) => text),
  comments: reviewer
    .getComments()
    .map(({ text }) => text)
    .toSorted(),
  covered: reviewer
    .getComments()
    .map(({ text, anchoredText }) => `${text}: ${anchoredText}`)
    .toSorted(),
});

type RunOptions = { bytes: ArrayBuffer; steps: readonly Step[]; mode: Mode };

const edited = async ({ bytes, steps, mode }: RunOptions) => {
  const reviewer = await open(bytes);
  for (const [index, drawn] of steps.entries()) {
    const operation = operationOf({ reviewer, step: drawn, index });
    if (operation === undefined) continue;
    const { skipped } = reviewer.applyOperations([operation], {
      snapshot: reviewer.snapshot(),
      mode,
      undefinedReferences: "refuse",
    });
    expect(skipped).toEqual([]);
  }
  return reviewer;
};

/** What stays once every change is accepted, read again after a save. */
const accepted = async (options: RunOptions) => {
  const reviewer = await edited(options);
  if (options.mode === "suggested")
    for (const { suggestionId } of reviewer.exportPendingSuggestions())
      reviewer.acceptSuggestion(suggestionId);
  reviewer.acceptAll();
  const live = viewOf(reviewer);
  expect(viewOf(await open(await reviewer.toBuffer()))).toEqual(live);
  return live;
};

test(
  "edits one after another leave the comments of the direct edits",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.nat({ max: SOURCE.length - 1 }),
        fc.integer({ min: 1, max: SOURCE.length }),
        fc.array(step, { minLength: 1, maxLength: 5 }),
        async (start, length, steps) => {
          const bytes = await createDocx(
            commented(start, Math.min(SOURCE.length, start + length)),
          );
          for (let count = 1; count <= steps.length; count++) {
            const made = steps.slice(0, count);
            const direct = await accepted({
              bytes,
              steps: made,
              mode: "direct",
            });
            let sameWords = true;
            for (const mode of ["tracked-changes", "suggested"] as const) {
              const view = await accepted({ bytes, steps: made, mode });
              expect(view.texts).toEqual(direct.texts);
              expect(view.comments).toEqual(direct.comments);
              sameWords &&=
                JSON.stringify(view.covered) === JSON.stringify(direct.covered);
            }
            // New text stays before words struck earlier that follow it, in the
            // order they were typed, and so inside a range those still end: its
            // comment then covers more than the direct edits leave it, and
            // later edits start from different comments.
            if (!sameWords) return;
          }
        },
      ),
      {
        id: "edits one after another leave the comments of the direct edits",
        numRuns: 40,
      },
    );
  },
  propertyTestTimeout(60_000),
);
