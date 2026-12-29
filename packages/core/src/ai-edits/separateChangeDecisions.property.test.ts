/**
 * A decision on one listed change leaves the text of every other change
 * alone, in every order, whether the changes came from one request or from
 * several calls. Everything one request makes carries the same author and
 * date, so neither tells two changes apart: only their ids do.
 */
import { afterAll, beforeAll, expect, setSystemTime, test } from "bun:test";
import * as fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

// No space parts the words, so changes in one paragraph can meet.
const WORDS = [
  ["Alpha.", "Aleph.", "Adder."],
  ["Beta.", "Birch.", "Basil."],
  ["Gamma.", "Ginger.", "Grape."],
] as const;
const ORIGINAL = WORDS.flat();

const START = new Date("2026-02-03T04:05:06Z");

let source: ArrayBuffer;

beforeAll(async () => {
  setSystemTime(START);
  const { docx } = await ensureParaIds(
    new Uint8Array(
      await createDocx(
        fromMarkdown(WORDS.map((words) => words.join("")).join("\n\n")),
      ),
    ),
  );
  source = new Uint8Array(docx).buffer;
});

afterAll(() => {
  setSystemTime();
});

type Step =
  | {
      type: "insertAfterBlock" | "insertBeforeBlock";
      block: number;
      paragraphs: number;
    }
  | { type: "deleteBlock" | "mergeBlockWithNext"; block: number }
  | { type: "splitBlock"; block: number; word: number }
  | {
      type: "replaceInBlock";
      block: number;
      word: number;
      insert: boolean;
    };

const blockArb = fc.nat({ max: WORDS.length - 1 });

const stepArb: fc.Arbitrary<Step> = fc.oneof(
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constantFrom("insertAfterBlock", "insertBeforeBlock"),
      block: blockArb,
      paragraphs: fc.integer({ min: 1, max: 2 }),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constantFrom("deleteBlock", "mergeBlockWithNext"),
      block: blockArb,
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("splitBlock"),
      block: blockArb,
      word: fc.nat({ max: 3 }),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("replaceInBlock"),
      block: blockArb,
      word: fc.nat({ max: 2 }),
      insert: fc.boolean(),
    }),
  },
);

const added = (step: number, paragraph: number) => `New${step}x${paragraph}.`;

const tokensIn = (text: string): string[] =>
  text.match(/(?:New\dx\d|[A-Z][a-z]+)\./gu) ?? [];

const textOf = (reviewer: FolioDocxReviewer): string =>
  reviewer
    .getContent()
    .map(({ text }) => text)
    .join("\n");

const operationOf = (
  step: Step,
  index: number,
  blocks: readonly string[],
  /** The text a block holds as the request finds it. */
  textIn: (blockId: string) => string,
): FolioDocumentOperation => {
  const id = `step-${index}`;
  const blockId = itemAt(blocks, step.block);
  switch (step.type) {
    case "deleteBlock":
    case "mergeBlockWithNext":
      return { id, type: step.type, blockId };
    case "splitBlock":
      // Between words, so that none is cut in two.
      return {
        id,
        type: step.type,
        blockId,
        offset: tokensIn(textIn(blockId))
          .slice(0, step.word + 1)
          .join("").length,
      };
    case "replaceInBlock":
      return {
        id,
        type: step.type,
        blockId,
        find: itemAt(ORIGINAL, step.block * 3 + step.word),
        replace: step.insert ? added(index, 0) : "",
      };
    default:
      return {
        id,
        type: step.type,
        blockId,
        text: Array.from({ length: step.paragraphs }, (_, paragraph) =>
          added(index, paragraph),
        ).join("\n"),
      };
  }
};

/**
 * The changes listed with each word as they were proposed: the only ones
 * whose decision may remove it. A word both inserted and deleted has two.
 */
const ownersOf = (reviewer: FolioDocxReviewer): Map<string, Set<number>> => {
  const owners = new Map<string, Set<number>>();
  for (const { id, type, text } of reviewer.getChanges()) {
    if (type !== "insertion" && type !== "deletion") continue;
    for (const token of tokensIn(text))
      owners.set(token, (owners.get(token) ?? new Set()).add(id));
  }
  return owners;
};

const propose = async (
  steps: readonly Step[],
  delivery: "batch" | "calls" | "callsApart",
  reopened: boolean,
): Promise<FolioDocxReviewer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
  });
  const blocks = reviewer.getContent().map(({ id }) => id);
  const numbered = steps.map((step, index) => ({ step, index }));
  const requests =
    delivery === "batch" ? [numbered] : numbered.map((entry) => [entry]);
  for (const [index, request] of requests.entries()) {
    // Calls of one second carry one date; calls apart carry their own.
    if (delivery === "callsApart")
      setSystemTime(new Date(START.getTime() + index * 1000));
    const content = reviewer.getContent();
    const textIn = (blockId: string) =>
      content.find(({ id }) => id === blockId)?.text ?? "";
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: request.map(({ step, index: at }) =>
          operationOf(step, at, blocks, textIn),
        ),
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
  }
  setSystemTime(START);
  return reopened
    ? FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
        author: "Reviewer",
      })
    : reviewer;
};

test(
  "a decision on one change leaves the text of every other change alone",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(stepArb, { minLength: 2, maxLength: 4 }),
        fc.constantFrom("batch", "calls", "callsApart"),
        fc.boolean(),
        fc.array(
          fc.record({
            pick: fc.nat({ max: 99 }),
            decision: fc.constantFrom("accept", "reject"),
          }),
          { minLength: 16, maxLength: 16 },
        ),
        async (steps, delivery, reopened, decisions) => {
          const reviewer = await propose(steps, delivery, reopened);
          const owners = ownersOf(reviewer);
          let standing = new Set(tokensIn(textOf(reviewer)));
          for (const { pick, decision } of decisions) {
            const listed = reviewer.getChanges();
            const change = listed.at(pick % Math.max(listed.length, 1));
            if (change === undefined) break;
            if (decision === "accept") reviewer.acceptChange(change.id);
            else reviewer.rejectChange(change.id);
            const left = new Set(tokensIn(textOf(reviewer)));
            const foreign = [...standing].filter(
              (token) =>
                !left.has(token) && owners.get(token)?.has(change.id) !== true,
            );
            expect({ decision, change, foreign }).toEqual({
              decision,
              change,
              foreign: [],
            });
            standing = left;
          }
        },
      ),
      {
        id: "a decision on one change leaves the text of every other change alone",
        numRuns: 150,
      },
    );
  },
  propertyTestTimeout(120_000),
);

test("two replacements whose deletions are accepted stay two changes", async () => {
  const replace = (word: number): Step => ({
    type: "replaceInBlock",
    block: 0,
    word,
    insert: true,
  });
  const reviewer = await propose([replace(0), replace(1)], "batch", false);
  const texts = (type: string) =>
    reviewer
      .getChanges()
      .filter((change) => change.type === type)
      .map(({ text }) => text);
  for (const word of ["Alpha.", "Aleph."]) {
    const deletion = reviewer.getChanges().find(({ text }) => text === word);
    if (deletion === undefined) throw new Error(`${word} is deleted.`);
    reviewer.acceptChange(deletion.id);
  }
  expect(texts("deletion")).toEqual([]);
  expect(texts("insertion")).toEqual([added(0, 0), added(1, 0)]);
  reviewer.rejectChange(itemAt(reviewer.getChanges(), 0).id);
  expect(textOf(reviewer).split("\n")[0]).toBe(`${added(1, 0)}Adder.`);
});

test("accepting a nested deletion keeps a later replacement addressable by its original ids", async () => {
  for (const block of [1, 2]) {
    const reviewer = await propose(
      [
        { type: "replaceInBlock", block: 0, word: 1, insert: true },
        { type: "deleteBlock", block: 0 },
        { type: "replaceInBlock", block, word: 0, insert: true },
      ],
      "calls",
      false,
    );
    const changes = reviewer.getChanges();
    const removal = changes.find(
      ({ type, text }) => type === "deletion" && text === added(0, 0),
    );
    const insertion = changes.find(({ text }) => text === added(2, 0));
    const original = itemAt(ORIGINAL, block * 3);
    const deletion = changes.find(({ text }) => text === original);
    if (!removal || !insertion || !deletion)
      throw new Error(
        "Both replacements and the nested deletion must be listed.",
      );
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      {
        author: "Reviewer",
      },
    );
    for (const copy of [reviewer, reopened]) {
      expect(copy.acceptChange(removal.id)).toBe(true);
      expect(copy.getChanges()).toContainEqual(insertion);
      expect(copy.getChanges()).toContainEqual(deletion);
      expect(copy.rejectChange(insertion.id)).toBe(true);
      expect(copy.rejectChange(deletion.id)).toBe(true);
      expect(textOf(copy)).toContain(original);
      expect(textOf(copy)).not.toContain(added(2, 0));
    }
  }
});
