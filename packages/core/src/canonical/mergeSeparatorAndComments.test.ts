/**
 * A merge's separator beside commented words: accepted, a tracked merge keeps
 * the comments the direct one keeps, in the same words. A comment whose last
 * word an earlier change replaced is retired with it, so the separator joins
 * none of its range.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import type { FolioAIEditOperation } from "../ai-edits/types";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

type Mode = "direct" | "tracked-changes" | "suggested";

const CLAUSE = "The Buyer pays in full.";

const open = async (bytes: ArrayBuffer | Uint8Array) => {
  const input = (await prepareCanonicalDocxInput(bytes))
    .unwrap()
    .slice().buffer;
  return FolioDocxReviewer.fromBuffer(input, {
    author: "Test",
    session: "canonical",
  });
};

type ApplyOptions = {
  reviewer: FolioDocxReviewer;
  operation: FolioAIEditOperation;
  mode: Mode;
};
const apply = ({ reviewer, operation, mode }: ApplyOptions) => {
  expect(
    reviewer.applyOperations([operation], {
      snapshot: reviewer.snapshot(),
      mode,
      undefinedReferences: "refuse",
    }).skipped,
  ).toEqual([]);
  if (mode === "suggested")
    expect(reviewer.acceptSuggestion(operation.id)).toBe(true);
};

const commented = async (quote: string) => {
  const reviewer = await open(
    await createDocx(fromMarkdown(`Opening.\n\n${CLAUSE}\n\nClosing.`)),
  );
  const clause = reviewer.snapshot().blocks.find(({ text }) => text === CLAUSE);
  if (clause === undefined) throw new TypeError("The fixture holds the clause");
  apply({
    reviewer,
    mode: "direct",
    operation: {
      id: "comment",
      type: "commentOnBlock",
      blockId: clause.id,
      quote,
      comment: { text: "Check the amount." },
    },
  });
  return { bytes: await reviewer.toBuffer(), clause: clause.id };
};

/** No words in common with the clause, so a replacement keeps none of it. */
const REPLACEMENTS = ["Schedule", "x"] as const;
/** The halves replaced, in order. */
const REPLACED = {
  neither: [],
  first: [0],
  second: [1],
  "the first, then the second,": [0, 1],
  "the second, then the first,": [1, 0],
} as const;

type RunOptions = {
  bytes: ArrayBuffer;
  clause: string;
  mode: Mode;
  offset: number;
  replaced: readonly (0 | 1)[];
  separator: string;
};
const run = async ({
  bytes,
  clause,
  mode,
  offset,
  replaced,
  separator,
}: RunOptions) => {
  const reviewer = await open(bytes);
  apply({
    reviewer,
    mode,
    operation: { id: "split", type: "splitBlock", blockId: clause, offset },
  });
  const at = reviewer.snapshot().blocks.findIndex(({ id }) => id === clause);
  for (const half of replaced) {
    const block = reviewer.snapshot().blocks.at(at + half);
    if (block === undefined) throw new TypeError("The split leaves two halves");
    apply({
      reviewer,
      mode,
      operation: {
        id: `replace-${half}`,
        type: "replaceBlock",
        blockId: block.id,
        text: REPLACEMENTS[half],
      },
    });
  }
  const first = reviewer.snapshot().blocks.at(at);
  if (first === undefined) throw new TypeError("The split leaves a first half");
  apply({
    reviewer,
    mode,
    operation: {
      id: "merge",
      type: "mergeBlockWithNext",
      blockId: first.id,
      separator,
    },
  });
  reviewer.acceptAll();
  const saved = await open(await reviewer.toBuffer());
  return {
    texts: saved.snapshot().blocks.map(({ text }) => text),
    comments: saved
      .getComments()
      .map(({ text, anchoredText }) => ({ text, anchoredText })),
  };
};

const QUOTES = {
  "its first words": "The Buyer",
  "its last words": "in full.",
  "all its words": CLAUSE,
} as const;

for (const mode of ["tracked-changes", "suggested"] as const)
  for (const [words, quote] of Object.entries(QUOTES))
    for (const [name, replaced] of Object.entries(REPLACED))
      test(`${mode}: a split clause commented on ${words}, ${name} replaced, merges with the comments of the direct merge`, async () => {
        const { bytes, clause } = await commented(quote);
        for (const offset of [1, 9, CLAUSE.length - 1])
          for (const separator of ["", " ", "; "]) {
            const options = { bytes, clause, offset, replaced, separator };
            const direct = await run({ ...options, mode: "direct" });
            expect(await run({ ...options, mode })).toEqual(direct);
            if (name === "neither") expect(direct.comments).toHaveLength(1);
          }
      });

test("replacing every commented word retires the comment before the merge", async () => {
  const { bytes, clause } = await commented(QUOTES["its first words"]);
  for (const mode of ["direct", "tracked-changes", "suggested"] as const)
    expect(
      await run({
        bytes,
        clause,
        mode,
        offset: 9,
        replaced: REPLACED.first,
        separator: " ",
      }),
    ).toMatchObject({ comments: [] });
});
