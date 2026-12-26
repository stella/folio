import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const PROPERTY_BUDGET = 120_000;
const BLOCK_ID = "12345678";

setDefaultTimeout(propertyTestTimeout(PROPERTY_BUDGET));

// Words that share leading and trailing letters, so the smallest change of
// one into another keeps some of them ("defined" to "updated" keeps "ed").
const VOCABULARY = [
  "remarks",
  "revised",
  "defined",
  "updated",
  "thanks",
  "done",
  "order",
  "signed",
  "invoiced",
  "period",
] as const;

const SHAPES = {
  separate: "separate",
  commentFirst: "comment-first",
  replaceFirst: "replace-first",
} as const;
type Shape = (typeof SHAPES)[keyof typeof SHAPES];
type Mode = "direct" | "tracked-changes";

type TextSpan = { start: number; end: number };

type Case = {
  words: readonly string[];
  /** What the comment covers and what the edit replaces, in the joined text. */
  comment: TextSpan;
  replaced: TextSpan;
  replacement: string;
};

/** Where each word of `words`, joined by single spaces, starts and ends. */
const wordSpans = (words: readonly string[]): TextSpan[] => {
  const spans: TextSpan[] = [];
  let offset = 0;
  for (const word of words) {
    spans.push({ start: offset, end: offset + word.length });
    offset += word.length + 1;
  }
  return spans;
};

/** Whole words, or any characters: a comment can start inside a word. */
const textSpan = (words: readonly string[]): fc.Arbitrary<TextSpan> => {
  const spans = wordSpans(words);
  const length = words.join(" ").length;
  const ordered = ([left, right]: [number, number]) => ({
    first: Math.min(left, right),
    last: Math.max(left, right),
  });
  return fc.oneof(
    fc
      .tuple(
        fc.nat({ max: words.length - 1 }),
        fc.nat({ max: words.length - 1 }),
      )
      .map(ordered)
      .map(({ first, last }) => ({
        start: spans[first]?.start ?? panic("A generated word must exist"),
        end: spans[last]?.end ?? panic("A generated word must exist"),
      })),
    fc
      .tuple(fc.nat({ max: length - 1 }), fc.nat({ max: length - 1 }))
      .map(ordered)
      .map(({ first, last }) => ({ start: first, end: last + 1 })),
  );
};

const cases: fc.Arbitrary<Case> = fc
  .array(fc.constantFrom(...VOCABULARY), { minLength: 2, maxLength: 4 })
  .chain((words) =>
    fc.record({
      words: fc.constant(words),
      comment: textSpan(words),
      replaced: textSpan(words),
      replacement: fc
        .array(fc.constantFrom(...VOCABULARY), { minLength: 1, maxLength: 2 })
        .map((replacement) => replacement.join(" ")),
    }),
  )
  .filter(
    ({ words, replaced, replacement }) =>
      words.join(" ").slice(replaced.start, replaced.end) !== replacement,
  );

const sourceBuffer = async (text: string): Promise<ArrayBuffer> => {
  const document = fromMarkdown(text);
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph")
    return panic("The generated paragraph is missing");
  paragraph.paraId = BLOCK_ID;
  const prepared = await prepareCanonicalDocxInput(await createDocx(document));
  if (prepared.isErr()) throw prepared.error;
  return prepared.value.slice().buffer;
};

const open = (buffer: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buffer.slice(0), {
    session: "canonical",
    author: "Reviewer",
  });

const commentsOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getComments()
    .map(({ text, anchoredText }) => ({ text, anchoredText }));

type Outcome = {
  /** The comments as the edit leaves them, tracked changes pending. */
  live: ReturnType<typeof commentsOf>;
  /** The comments once every tracked change is accepted. */
  resolved: ReturnType<typeof commentsOf>;
  /** Those of the saved live document, reopened. */
  liveReopened: ReturnType<typeof commentsOf>;
  /** Those of the saved resolved document, reopened. */
  resolvedReopened: ReturnType<typeof commentsOf>;
};

type RunOptions = {
  buffer: ArrayBuffer;
  mode: Mode;
  shape: Shape;
  input: Case;
};

const run = async ({
  buffer,
  mode,
  shape,
  input,
}: RunOptions): Promise<Outcome | "overlapping"> => {
  const text = input.words.join(" ");
  const { comment: covered, replaced } = input;
  const comment: FolioDocumentOperation = {
    id: "comment",
    type: "commentOnRange",
    range: {
      type: "textRange",
      story: "main",
      blockId: BLOCK_ID,
      startOffset: covered.start,
      endOffset: covered.end,
      selectedTextHash: hashFolioAIBlockText(
        text.slice(covered.start, covered.end),
      ),
    },
    comment: { text: "Note" },
  };
  const replace: FolioDocumentOperation = {
    id: "replace",
    type: "replaceRange",
    range: {
      type: "textRange",
      story: "main",
      blockId: BLOCK_ID,
      startOffset: replaced.start,
      endOffset: replaced.end,
      selectedTextHash: hashFolioAIBlockText(
        text.slice(replaced.start, replaced.end),
      ),
    },
    replace: input.replacement,
  };
  const batches = (() => {
    switch (shape) {
      case SHAPES.separate:
        return [[comment], [replace]];
      case SHAPES.commentFirst:
        return [[comment, replace]];
      case SHAPES.replaceFirst:
        return [[replace, comment]];
      default: {
        const unreachable: never = shape;
        return panic(`Unknown batch shape ${String(unreachable)}`);
      }
    }
  })();
  const reviewer = await open(buffer);
  for (const operations of batches) {
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        atomic: true,
        operations,
      },
      { undefinedReferences: "refuse" },
    );
    // A batch admits a comment beside its edit, not one cutting across it.
    if (
      shape !== SHAPES.separate &&
      result.skipped.some(({ reason }) => reason === "removedContent")
    )
      return "overlapping";
    expect(result.skipped).toEqual([]);
  }
  const live = commentsOf(reviewer);
  const liveReopened = commentsOf(await open(await reviewer.toBuffer()));
  if (mode === "tracked-changes") reviewer.acceptAll();
  const resolved = commentsOf(reviewer);
  const resolvedReopened = commentsOf(await open(await reviewer.toBuffer()));
  return { live, resolved, liveReopened, resolvedReopened };
};

test("insertion at a comment's opening collapsed by deletion stays outside it", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom(...VOCABULARY),
      fc.constantFrom(...VOCABULARY),
      fc.boolean(),
      fc.boolean(),
      fc.boolean(),
      async (removed, kept, hasPrefix, startsInside, keepsOpeningText) => {
        const prefix = hasPrefix ? "Earlier: " : "";
        const opening = keepsOpeningText ? "Opening " : "";
        const suffix = ` ${kept}`;
        const text = `${prefix}${opening}${removed}${suffix}.`;
        const commentStart = prefix.length + Number(startsInside);
        const commentEnd = text.length - 1;
        const replacement = `${prefix}${opening}Replacement${suffix}.`;
        const deletionStart = prefix.length + opening.length;
        const buffer = await sourceBuffer(text);
        const edited = async (mode: Mode) => {
          const reviewer = await open(buffer);
          const apply = (operation: FolioDocumentOperation) => {
            const receipt = reviewer.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode,
                operations: [operation],
              },
              { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
            );
            expect(receipt.applied).toHaveLength(1);
            expect(receipt.skipped).toEqual([]);
          };
          apply({
            id: "comment",
            type: "commentOnRange",
            range: {
              type: "textRange",
              story: "main",
              blockId: BLOCK_ID,
              startOffset: commentStart,
              endOffset: commentEnd,
              selectedTextHash: hashFolioAIBlockText(
                text.slice(commentStart, commentEnd),
              ),
            },
            comment: { text: "Note" },
          });
          apply({
            id: "delete",
            type: "replaceRange",
            range: {
              type: "textRange",
              story: "main",
              blockId: BLOCK_ID,
              startOffset: deletionStart,
              endOffset: deletionStart + removed.length,
              selectedTextHash: hashFolioAIBlockText(removed),
            },
            replace: "",
          });
          apply({
            id: "insert",
            type: "replaceBlock",
            blockId: BLOCK_ID,
            text: replacement,
          });
          return reviewer;
        };
        const direct = await edited("direct");
        const tracked = await edited("tracked-changes");
        const rejected = tracked.fork();
        expect(tracked.acceptAll().skipped).toEqual([]);
        const anchoredText = keepsOpeningText
          ? `${opening.slice(Number(startsInside))}Replacement${suffix}`
          : suffix;
        const expected = [{ text: "Note", anchoredText }];
        expect(commentsOf(direct)).toEqual(expected);
        expect(commentsOf(tracked)).toEqual(expected);
        expect(tracked.getContent().at(0)?.text).toBe(replacement);
        expect(commentsOf(await open(await tracked.toBuffer()))).toEqual(
          expected,
        );
        expect(rejected.rejectAll().skipped).toEqual([]);
        expect(rejected.getContent().at(0)?.text).toBe(text);
        expect(commentsOf(rejected)).toEqual([
          { text: "Note", anchoredText: text.slice(commentStart, commentEnd) },
        ]);
      },
    ),
    {
      id: "insertion at a comment's opening collapsed by deletion stays outside it",
      numRuns: 20,
    },
  );
});

test("a whole-block replacement retires a range anchored on the replaced split half", async () => {
  const splitCases = fc
    .array(fc.constantFrom(...VOCABULARY), { minLength: 2, maxLength: 4 })
    .chain((words) =>
      fc.record({
        words: fc.constant(words),
        splitAfter: fc.integer({ min: 0, max: words.length - 2 }),
      }),
    );
  await assertProperty(
    fc.asyncProperty(splitCases, async ({ words, splitAfter }) => {
      const text = words.join(" ");
      const spans = wordSpans(words);
      const splitOffset =
        (spans[splitAfter]?.end ?? panic("The split word must exist")) + 1;
      const buffer = await sourceBuffer(text);
      const replace = async (mode: Mode) => {
        const reviewer = await open(buffer);
        const comment = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode: "direct",
            atomic: true,
            operations: [
              {
                id: "comment",
                type: "commentOnRange",
                range: {
                  type: "textRange",
                  story: "main",
                  blockId: BLOCK_ID,
                  startOffset: 0,
                  endOffset: splitOffset,
                  selectedTextHash: hashFolioAIBlockText(
                    text.slice(0, splitOffset),
                  ),
                },
                comment: { text: "Note" },
              },
            ],
          },
          { undefinedReferences: "refuse" },
        );
        expect(comment.skipped).toEqual([]);
        const split = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode: "direct",
            atomic: true,
            operations: [
              {
                id: "split",
                type: "splitBlock",
                blockId: BLOCK_ID,
                offset: splitOffset,
              },
            ],
          },
          { undefinedReferences: "refuse" },
        );
        expect(split.skipped).toEqual([]);
        expect(reviewer.getComments().at(0)?.blockId).toBe(BLOCK_ID);
        expect(
          reviewer.toDocument().package.document.comments?.at(0)?.anchorKind,
        ).toBe("range");
        const before = commentsOf(reviewer);
        const replaced = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            atomic: true,
            operations: [
              {
                id: "replace",
                type: "replaceBlock",
                blockId: BLOCK_ID,
                text: "ZXQ",
              },
            ],
          },
          { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
        );
        expect(replaced.skipped).toEqual([]);
        return { reviewer, before };
      };
      expect(commentsOf((await replace("direct")).reviewer)).toEqual([]);
      const accepted = await replace("tracked-changes");
      expect(accepted.reviewer.acceptAll().skipped).toEqual([]);
      expect(commentsOf(accepted.reviewer)).toEqual([]);
      const rejected = await replace("tracked-changes");
      expect(rejected.reviewer.rejectAll().skipped).toEqual([]);
      expect(commentsOf(rejected.reviewer)).toEqual(rejected.before);
    }),
    {
      id: "a whole-block replacement retires a range anchored on the replaced split half",
      numRuns: 20,
    },
  );
});

test("a comment goes with its words whatever the batch and mode", async () => {
  await assertProperty(
    fc.asyncProperty(cases, async (input) => {
      const text = input.words.join(" ");
      const buffer = await sourceBuffer(text);
      const outcomes = new Map<string, Outcome>();
      for (const mode of ["direct", "tracked-changes"] as const)
        for (const shape of Object.values(SHAPES)) {
          const outcome = await run({ buffer, mode, shape, input });
          if (outcome !== "overlapping")
            outcomes.set(`${mode} ${shape}`, outcome);
        }
      const reference =
        outcomes.get(`direct ${SHAPES.separate}`) ??
        panic("The reference outcome must run");
      for (const [label, outcome] of outcomes) {
        // The comment and then the edit, in one batch or two, tracked or
        // direct, leave one result. A comment listed after a tracked edit
        // goes on the words the redline keeps, which may stand on the other
        // side of the new ones: `readings` below checks that order.
        if (label !== `tracked-changes ${SHAPES.replaceFirst}`)
          expect({ label, resolved: outcome.resolved }).toEqual({
            label,
            resolved: reference.resolved,
          });
        // Every live comment saves and reopens as the reviewer shows it.
        expect({ label, comments: outcome.liveReopened }).toEqual({
          label,
          comments: outcome.live,
        });
        expect({ label, comments: outcome.resolvedReopened }).toEqual({
          label,
          comments: outcome.resolved,
        });
      }
      const tracked = [...outcomes]
        .filter(
          ([label]) =>
            label.startsWith("tracked-changes") &&
            label !== `tracked-changes ${SHAPES.replaceFirst}`,
        )
        .map(([, { live }]) => live);
      for (const live of tracked) expect(live).toEqual(tracked[0]);
      // A comment every character of which the edit takes, with no letter
      // left to keep, retires; one with words outside the edit keeps them.
      const { comment: covered, replaced } = input;
      const coveredText = text.slice(covered.start, covered.end);
      const keptBefore = text.slice(
        covered.start,
        Math.max(covered.start, Math.min(covered.end, replaced.start)),
      );
      const keptAfter = text.slice(
        Math.min(covered.end, Math.max(covered.start, replaced.end)),
        covered.end,
      );
      const ownOrder = outcomes.get(`tracked-changes ${SHAPES.replaceFirst}`);
      const readings = [reference, ...(ownOrder ? [ownOrder] : [])].map(
        ({ resolved }) => resolved,
      );
      const takenWhole =
        replaced.start <= covered.start && covered.end <= replaced.end;
      if (
        takenWhole &&
        ![...coveredText].some((character) =>
          input.replacement.includes(character),
        )
      )
        for (const resolved of readings) expect(resolved).toEqual([]);
      if (!takenWhole) {
        for (const resolved of readings) {
          const anchored = (resolved.at(0)?.anchoredText ?? "").trim();
          expect(resolved).toHaveLength(1);
          expect(anchored.startsWith(keptBefore.trim())).toBe(true);
          expect(anchored.endsWith(keptAfter.trim())).toBe(true);
        }
      }
    }),
    {
      id: "a comment goes with its words whatever the batch and mode",
      numRuns: 20,
      // A repeated word: the direct edit keeps the first "done" and writes
      // the second after it, a word diff may keep the second and write the
      // first before it, on the other side of the comment's edge.
      examples: [
        [
          {
            words: ["period", "done"],
            comment: { start: 0, end: 11 },
            replaced: { start: 7, end: 11 },
            replacement: "done done",
          },
        ],
        [
          {
            words: ["done", "period"],
            comment: { start: 0, end: 11 },
            replaced: { start: 0, end: 4 },
            replacement: "done done",
          },
        ],
      ],
    },
  );
});

// Head's replacement reads Tail's pending deletion as standing, so the
// comment keeps "Schedule" as the same edit made directly in Head's view does.
test("replacing both halves of a split range keeps in the comment the words each author's view leaves there", async () => {
  const reviewer = await open(await sourceBuffer("The buyer pays."));
  const operate = (
    target: FolioDocxReviewer,
    mode: Mode,
    operation: FolioDocumentOperation,
  ) => {
    const result = target.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        atomic: true,
        operations: [operation],
      },
      { snapshot: target.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.applied).toHaveLength(1);
  };
  operate(reviewer, "direct", {
    id: "comment",
    type: "commentOnRange",
    range: {
      type: "textRange",
      story: "main",
      blockId: BLOCK_ID,
      startOffset: 0,
      endOffset: 9,
      selectedTextHash: hashFolioAIBlockText("The buyer"),
    },
    comment: { text: "Note" },
  });
  operate(reviewer, "direct", {
    id: "split",
    type: "splitBlock",
    blockId: BLOCK_ID,
    offset: 1,
  });
  const tail = reviewer.toDocument().package.document.content.at(1);
  if (tail?.type !== "paragraph" || tail.paraId === undefined)
    return panic("The split must produce an addressable second paragraph.");
  const reopen = async (target: FolioDocxReviewer, author: string) =>
    FolioDocxReviewer.fromBuffer(await target.toBuffer(), {
      session: "canonical",
      author,
    });
  const last = await reopen(reviewer, "Tail");
  operate(last, "tracked-changes", {
    id: "tail",
    type: "replaceBlock",
    blockId: tail.paraId,
    text: "x",
  });
  const first = await reopen(last, "Head");
  operate(first, "tracked-changes", {
    id: "head",
    type: "replaceBlock",
    blockId: BLOCK_ID,
    text: "Schedule",
  });
  for (const order of [
    ["Head", "Tail"],
    ["Tail", "Head"],
  ])
    for (const keepHead of [false, true])
      for (const keepTail of [false, true]) {
        const copy = await reopen(first, "Review");
        for (const author of order) {
          const reject = author === "Head" ? keepHead : keepTail;
          for (const change of copy
            .getChanges()
            .filter((entry) => entry.author === author))
            expect(
              reject ? copy.rejectChange(change) : copy.acceptChange(change),
            ).toBe(true);
        }
        const anchoredText =
          (keepHead ? "T" : "Schedule") + (keepTail ? "he buyer" : "");
        expect(commentsOf(copy)).toEqual([{ text: "Note", anchoredText }]);
      }
});
