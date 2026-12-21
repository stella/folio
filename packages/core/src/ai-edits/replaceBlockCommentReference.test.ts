/**
 * A whole-block replacement names for retirement only the comments whose
 * reference mark its block holds (`blockCommentRetirement`), so
 * the edit never refuses one whose mark stands in a later paragraph or that
 * has none. Such a comment, holding only the replaced words, still retires
 * as any comment left with no words does.
 */
import { expect, test } from "bun:test";

import {
  paragraphsDocx,
  reviewComment,
  textRun,
} from "../__tests__/operationBatchDocuments";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import type { ParagraphContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const REFERENCES = ["next", "none"] as const;
const MODES = ["direct", "tracked-changes"] as const;

/** A range opening in the first block and ending past an empty one. */
const open = (reference: (typeof REFERENCES)[number]) => {
  const last: ParagraphContent[] = [
    { type: "commentRangeEnd", id: 1 },
    ...(reference === "next"
      ? [{ type: "commentReference", id: 1 } as const]
      : []),
    textRun("Next."),
  ];
  return paragraphsDocx(
    [[{ type: "commentRangeStart", id: 1 }, textRun("Alpha")], [], last],
    [reviewComment(1)],
  ).then((buffer) =>
    FolioDocxReviewer.fromBuffer(buffer, { session: "canonical" }),
  );
};

for (const reference of REFERENCES)
  for (const mode of MODES)
    test(`a block replacement applies over a comment it opens whose reference mark is ${reference === "next" ? "in a later paragraph" : "missing"}, ${mode}`, async () => {
      const reviewer = await open(reference);
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [
            {
              id: "replace",
              type: "replaceBlock",
              blockId: "10000000",
              text: "Zulu",
            },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual(["replace"]);
      if (mode === "tracked-changes") {
        expect(result.receipts.at(0)?.retiredCommentIds).toEqual([1]);
        expect(reviewer.acceptAll().skipped).toEqual([]);
      }
      expect(reviewer.getComments()).toEqual([]);
    });

const SHAPES: Record<string, { first: ParagraphContent[]; text: string }> = {
  "a mark after the words": {
    first: [
      { type: "commentRangeStart", id: 1 },
      textRun("Alpha"),
      { type: "commentReference", id: 1 },
    ],
    text: "Zulu",
  },
  "a mark and no words": {
    first: [
      { type: "commentRangeStart", id: 1 },
      { type: "commentReference", id: 1 },
    ],
    text: "Zulu",
  },
  "a mark before the words": {
    first: [
      { type: "commentRangeStart", id: 1 },
      { type: "commentReference", id: 1 },
      textRun("Alpha"),
    ],
    text: "Zulu",
  },
  "a mark between tabs": {
    first: [
      { type: "commentRangeStart", id: 1 },
      {
        type: "run",
        content: [{ type: "text", text: "Alpha" }, { type: "tab" }],
      },
      { type: "commentReference", id: 1 },
      {
        type: "run",
        content: [{ type: "tab" }, { type: "text", text: "Beta" }],
      },
    ],
    text: "Gamma\t\tDelta",
  },
};

for (const [shape, { first, text }] of Object.entries(SHAPES))
  test(`a direct block replacement retiring a comment it opens takes the block whole, ${shape}`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await paragraphsDocx(
        [first, [], [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")]],
        [reviewComment(1)],
      ),
      { session: "canonical" },
    );
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "replace", type: "replaceBlock", blockId: "10000000", text },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(reviewer.snapshot().blocks.at(0)?.text).toBe(text);
    expect(reviewer.getComments()).toEqual([]);
  });

for (const mode of MODES)
  test(`a block replacement keeps a comment whose reference mark a pending deletion holds, ${mode}`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await paragraphsDocx(
        [
          [
            { type: "commentRangeStart", id: 1 },
            textRun("Alpha"),
            {
              type: "deletion",
              info: { id: 90, author: "B", date: "2026-01-01T00:00:00Z" },
              content: [textRun("old"), { type: "commentReference", id: 1 }],
            },
          ],
          [],
          [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")],
        ],
        [reviewComment(1)],
      ),
      { session: "canonical" },
    );
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "replace",
            type: "replaceBlock",
            blockId: "10000000",
            text: "Zulu",
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(result.receipts.at(0)?.retiredCommentIds).toBeUndefined();
    expect(reviewer.getComments().map(({ id }) => id)).toEqual([1]);
  });

/** The body's words and markers, and the comments, as a reader compares them. */
const contentOf = (reviewer: FolioDocxReviewer) => ({
  paragraphs: reviewer
    .toDocument()
    .package.document.content.map((block) =>
      block.type === "paragraph" ? block.content : block,
    ),
  comments: reviewer.getComments().map(({ id }) => id),
});

const decideEach = (
  reviewer: FolioDocxReviewer,
  decision: "accept" | "reject",
  pick: 0 | -1,
): void => {
  let change = reviewer.getChanges().at(pick);
  while (change !== undefined) {
    const decided =
      decision === "accept"
        ? reviewer.acceptChange(change)
        : reviewer.rejectChange(change);
    expect(decided).toBe(true);
    change = reviewer.getChanges().at(pick);
  }
};

const DECISIONS = {
  "all at once": (reviewer, decision) => {
    const { skipped } =
      decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
    expect(skipped).toEqual([]);
  },
  "one by one": (reviewer, decision) => decideEach(reviewer, decision, 0),
  "one by one from the last": (reviewer, decision) =>
    decideEach(reviewer, decision, -1),
} satisfies Record<
  string,
  (reviewer: FolioDocxReviewer, decision: "accept" | "reject") => void
>;

for (const [shape, { first, text }] of Object.entries(SHAPES))
  for (const reopened of [false, true])
    for (const [way, decide] of Object.entries(DECISIONS))
      test(`a tracked block replacement retiring a comment it opens leaves nothing pending, ${shape}, decided ${way}${reopened ? " after a reopen" : ""}`, async () => {
        const openSource = async () =>
          FolioDocxReviewer.fromBuffer(
            await paragraphsDocx(
              [
                first,
                [],
                [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")],
              ],
              [reviewComment(1)],
            ),
            { session: "canonical" },
          );
        const replaced = async () => {
          const reviewer = await openSource();
          const result = reviewer.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode: "tracked-changes",
              operations: [
                {
                  id: "replace",
                  type: "replaceBlock",
                  blockId: "10000000",
                  text,
                },
              ],
            },
            { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
          );
          expect(result.skipped).toEqual([]);
          expect(result.receipts.at(0)?.retiredCommentIds).toEqual([1]);
          // The range end's own deletion shows nothing, so it is no change.
          expect(
            reviewer
              .getChanges()
              .map(({ type }) => type)
              .toSorted(),
          ).toEqual(["deletion", "insertion"]);
          return reopened
            ? FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
                session: "canonical",
              })
            : reviewer;
        };

        const rejected = await replaced();
        decide(rejected, "reject");
        expect(contentOf(rejected)).toEqual(contentOf(await openSource()));

        const accepted = await replaced();
        decide(accepted, "accept");
        expect(accepted.snapshot().blocks.at(0)?.text).toBe(text);
        const { paragraphs, comments } = contentOf(accepted);
        expect(JSON.stringify(paragraphs)).not.toMatch(
          /"(?:deletion|insertion|comment\w+)"/u,
        );
        expect(comments).toEqual([]);
      });

for (const [shape, { first, text }] of Object.entries(SHAPES))
  test(`an accepted suggestion retiring a comment it opens leaves nothing pending once its changes are rejected one by one, ${shape}`, async () => {
    const openSource = async () =>
      FolioDocxReviewer.fromBuffer(
        await paragraphsDocx(
          [first, [], [{ type: "commentRangeEnd", id: 1 }, textRun("Next.")]],
          [reviewComment(1)],
        ),
        { session: "canonical" },
      );
    const reviewer = await openSource();
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "suggested",
        operations: [
          { id: "replace", type: "replaceBlock", blockId: "10000000", text },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    const suggestionId = result.applied.at(0)?.suggestionId;
    if (suggestionId === undefined) throw new TypeError("No suggestion staged");
    expect(reviewer.acceptSuggestion(suggestionId)).toBe(true);
    decideEach(reviewer, "reject", 0);
    expect(contentOf(reviewer)).toEqual(contentOf(await openSource()));
  });

/** Each comment's mark stands on its own side of a change already pending. */
const SEPARATED: Record<string, ParagraphContent> = {
  insertion: {
    type: "insertion",
    info: { id: 90, author: "Other", date: "2026-01-01T00:00:00Z" },
    content: [textRun("new")],
  },
  deletion: {
    type: "deletion",
    info: { id: 90, author: "Other", date: "2026-01-01T00:00:00Z" },
    content: [textRun("old")],
  },
};

const COMMENT_DECISIONS = [
  ["reject", "accept"],
  ["accept", "reject"],
  ["reject", "reject"],
  ["accept", "accept"],
] as const;

// The replacement strikes both range ends in one record, which shows nothing.
for (const [between, pending] of Object.entries(SEPARATED))
  for (const reopened of [false, true])
    for (const [first, second] of COMMENT_DECISIONS)
      for (const order of ["first to last", "last to first"] as const)
        test(`a replacement retiring two comments around a pending ${between} leaves each to its own decision: ${first}, ${second}, decided ${order}${reopened ? " after a reopen" : ""}`, async () => {
          const source = await FolioDocxReviewer.fromBuffer(
            await paragraphsDocx(
              [
                [
                  { type: "commentRangeStart", id: 1 },
                  textRun("Al"),
                  { type: "commentReference", id: 1 },
                  pending,
                  { type: "commentRangeStart", id: 2 },
                  textRun("pha"),
                  { type: "commentReference", id: 2 },
                ],
                [],
                [
                  { type: "commentRangeEnd", id: 1 },
                  { type: "commentRangeEnd", id: 2 },
                  textRun("Next."),
                ],
              ],
              [reviewComment(1), reviewComment(2)],
            ),
            { session: "canonical" },
          );
          const result = source.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode: "tracked-changes",
              operations: [
                {
                  id: "replace",
                  type: "replaceBlock",
                  blockId: "10000000",
                  text: "Zulu",
                },
              ],
            },
            { snapshot: source.snapshot(), undefinedReferences: "refuse" },
          );
          expect(result.receipts.at(0)?.retiredCommentIds).toEqual([1, 2]);
          const reviewer = reopened
            ? await FolioDocxReviewer.fromBuffer(await source.toBuffer(), {
                session: "canonical",
              })
            : source;

          const steps = [
            { text: "Al", decision: first, comment: 1 },
            { text: "pha", decision: second, comment: 2 },
          ];
          const ordered =
            order === "first to last" ? steps : steps.toReversed();
          for (const { text, decision } of ordered) {
            const change = reviewer
              .getChanges()
              .find((held) => held.type === "deletion" && held.text === text);
            if (change === undefined) throw new TypeError(`No change: ${text}`);
            expect(
              decision === "accept"
                ? reviewer.acceptChange(change)
                : reviewer.rejectChange(change),
            ).toBe(true);
          }

          const kept = steps.filter(({ decision }) => decision === "reject");
          const { paragraphs, comments } = contentOf(reviewer);
          expect(comments).toEqual(kept.map(({ comment }) => comment));
          // Nothing pending hides in the paragraph no listed change reaches.
          expect(paragraphs.at(-1)).toEqual([
            ...kept.map(({ comment }) => ({
              type: "commentRangeEnd",
              id: comment,
            })),
            expect.objectContaining({ type: "run" }),
          ]);
          const body = paragraphs.at(0);
          const standing = Array.isArray(body)
            ? body.filter(({ type }) => type.startsWith("comment"))
            : [];
          expect(standing).toEqual(
            kept.flatMap(({ comment }) => [
              { type: "commentRangeStart", id: comment },
              { type: "commentReference", id: comment },
            ]),
          );
          decideEach(reviewer, "reject", 0);
          expect(JSON.stringify(contentOf(reviewer).paragraphs)).not.toMatch(
            /"(?:deletion|insertion)"/u,
          );
        });

test("a comment's range end struck in a locked control does not hold back its mark's deletion", async () => {
  const struck = (id: number, content: ParagraphContent[]) =>
    ({
      type: "deletion",
      info: { id, author: "Other", date: "2026-01-01T00:00:00Z" },
      content,
    }) as ParagraphContent;
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await paragraphsDocx(
      [
        [
          struck(10, [
            { type: "commentRangeStart", id: 1 },
            textRun("Alpha"),
            { type: "commentReference", id: 1 },
          ]),
        ],
        [
          {
            type: "inlineSdt",
            properties: { sdtType: "richText", lock: "contentLocked" },
            content: [
              struck(11, [{ type: "commentRangeEnd", id: 1 }]),
              textRun("Held"),
            ],
          },
        ],
      ],
      [reviewComment(1)],
    ),
    { session: "canonical" },
  );
  const change = reviewer.getChanges().find(({ id }) => id === 10);
  if (change === undefined) throw new TypeError("No change of the mark");
  expect(reviewer.rejectChange(change)).toBe(true);
  expect(reviewer.snapshot().blocks.at(0)?.text).toBe("Alpha");
});
