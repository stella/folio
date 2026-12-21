/**
 * `numbering: { kind: "newList", format }` (issue #1092): an operation can start a
 * list in a package with no numbering part, or a second list beside an
 * existing one, and the saved package defines every instance it references.
 */

import { describe, expect, test } from "bun:test";

import { paragraphNumberingReferenceId } from "@stll/docx-core/model";

import {
  type FolioDocumentOperation,
  parseFolioDocumentOperationBatch,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { parseDocx } from "../docx/parser";
import { createDocx, createEmptyDocx, repackDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type { HeaderFooter } from "../types/document";
import {
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
} from "./headless";

const reviewerOf = async (
  markdown: string,
  session?: HeadlessReviewerSession,
): Promise<FolioDocxReviewer> => {
  const { docx } = await ensureParaIds(
    await createDocx(fromMarkdown(markdown)),
  );
  return FolioDocxReviewer.fromBuffer(docx, {
    author: "Agent",
    ...(session === undefined ? {} : { session }),
  });
};

const blockId = (reviewer: FolioDocxReviewer, text: string): string => {
  const block = reviewer
    .getContent()
    .find((candidate) => candidate.text === text);
  if (!block) {
    throw new Error(`no block reads "${text}"`);
  }
  return block.id;
};

const listInstancesByText = async (
  reviewer: FolioDocxReviewer,
): Promise<Record<string, number>> => {
  const reparsed = await parseDocx(await reviewer.toBuffer(), {
    preloadFonts: false,
    detectVariables: false,
  });
  const instances: Record<string, number> = {};
  for (const block of reparsed.package.document.content) {
    if (block.type !== "paragraph") continue;
    const numId = paragraphNumberingReferenceId(block.formatting?.numPr);
    const text = block.content
      .flatMap((item) =>
        item.type === "run"
          ? item.content.flatMap((part) =>
              part.type === "text" ? [part.text] : [],
            )
          : [],
      )
      .join("");
    if (numId !== undefined) instances[text] = numId;
  }
  return instances;
};

const twoNewLists = (reviewer: FolioDocxReviewer): FolioDocumentOperation[] => [
  {
    id: "left",
    type: "insertAfterBlock",
    blockId: blockId(reviewer, "Left."),
    text: "Left list",
    numbering: { kind: "newList", format: "bullet" },
  },
  {
    id: "right",
    type: "insertAfterBlock",
    blockId: blockId(reviewer, "Right."),
    text: "Right list",
    numbering: { kind: "newList", format: "bullet" },
  },
];

/** Apply, save, check every reference is defined, and read the labels back. */
const savedLabels = async (
  reviewer: FolioDocxReviewer,
  operations: FolioDocumentOperation[],
): Promise<string[]> => {
  const result = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "tracked-changes",
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.status).toBe("committed");
  expect(result.issues).toEqual([]);

  const saved = await reviewer.toBuffer();
  const reparsed = await parseDocx(saved, {
    preloadFonts: false,
    detectVariables: false,
  });
  const defined = new Set(
    (reparsed.package.numbering?.nums ?? []).map(({ numId }) => numId),
  );
  for (const block of reparsed.package.document.content) {
    if (block.type !== "paragraph") continue;
    const numId = paragraphNumberingReferenceId(block.formatting?.numPr);
    if (numId !== undefined) expect(defined.has(numId)).toBe(true);
  }
  return (await FolioDocxReviewer.fromBuffer(saved))
    .getContent()
    .map(({ text, displayLabel }) => `${displayLabel ?? ""} ${text}`.trim());
};

describe("an operation that starts a new list", () => {
  test.each([
    ["lowerLetter", 0, "(%1)", 3, "(c)", "(d)"],
    ["upperLetter", 0, "%1)", 3, "C)", "D)"],
    ["lowerRoman", 1, "(%2)", 4, "(iv)", "(v)"],
    ["upperRoman", 0, "%1)", 4, "IV)", "V)"],
    ["decimalZero", 0, "%1)", 3, "03)", "04)"],
  ] as const)(
    "keeps the tracked %s format and start at level %i after reopening",
    async (numFmt, level, lvlText, start, first, second) => {
      for (const session of ["canonical"] as const) {
        const reviewer = await reviewerOf("Intro.", session);
        const labels = await savedLabels(reviewer, [
          {
            id: "list",
            type: "insertAfterBlock",
            blockId: blockId(reviewer, "Intro."),
            text: "First\nSecond",
            formattingScope: "allParagraphs",
            numbering: {
              kind: "newList",
              format: "numbered",
              level,
              numFmt,
              lvlText,
              start,
            },
          },
        ]);
        expect(labels, session).toEqual([
          "Intro.",
          `${first} First`,
          `${second} Second`,
        ]);
      }
    },
  );

  test("defines the list in a package without a numbering part", async () => {
    const reviewer = await reviewerOf("Intro.\n\nTail.");
    const labels = await savedLabels(reviewer, [
      {
        id: "list",
        type: "insertAfterBlock",
        blockId: blockId(reviewer, "Intro."),
        text: "First\nSecond",
        formattingScope: "allParagraphs",
        numbering: { kind: "newList", format: "numbered" },
      },
    ]);

    expect(labels).toEqual(["Intro.", "1. First", "2. Second", "Tail."]);
  });

  test("starts a second list at one without renumbering the first", async () => {
    const reviewer = await reviewerOf("1. Alpha\n2. Beta\n\nTail.");
    const labels = await savedLabels(reviewer, [
      {
        id: "list",
        type: "insertAfterBlock",
        blockId: blockId(reviewer, "Tail."),
        text: "Gamma\nDelta",
        formattingScope: "allParagraphs",
        numbering: { kind: "newList", format: "numbered" },
      },
    ]);

    expect(labels).toEqual([
      "1. Alpha",
      "2. Beta",
      "Tail.",
      "1. Gamma",
      "2. Delta",
    ]);
  });

  test("starts a bullet list", async () => {
    const reviewer = await reviewerOf("Intro.");
    const labels = await savedLabels(reviewer, [
      {
        id: "list",
        type: "insertAfterBlock",
        blockId: blockId(reviewer, "Intro."),
        text: "First\nSecond",
        formattingScope: "allParagraphs",
        numbering: { kind: "newList", format: "bullet" },
      },
    ]);

    expect(labels).toEqual(["Intro.", "• First", "• Second"]);
  });

  // A batch runs in batch order.
  test.each([{ session: "canonical" }] as const)(
    "allocates a $session batch in the same order as one-at-a-time replay",
    async ({ session }) => {
      const batch = await reviewerOf("Left.\n\nMiddle.\n\nRight.", session);
      const replay = await reviewerOf("Left.\n\nMiddle.\n\nRight.", session);
      const operations = twoNewLists(batch);
      batch.applyDocumentOperations(
        { version: 1, mode: "direct", operations },
        { snapshot: batch.snapshot(), undefinedReferences: "refuse" },
      );

      const replayOperations = twoNewLists(replay);
      for (const operation of replayOperations) {
        replay.applyDocumentOperations(
          { version: 1, mode: "direct", operations: [operation] },
          { snapshot: replay.snapshot(), undefinedReferences: "refuse" },
        );
      }

      expect(await listInstancesByText(batch)).toEqual(
        await listInstancesByText(replay),
      );
    },
  );

  test("allocates direct and accepted tracked batches alike after save and reopen", async () => {
    const direct = await reviewerOf("Left.\n\nMiddle.\n\nRight.");
    const tracked = await reviewerOf("Left.\n\nMiddle.\n\nRight.");
    direct.applyDocumentOperations(
      { version: 1, mode: "direct", operations: twoNewLists(direct) },
      { snapshot: direct.snapshot(), undefinedReferences: "refuse" },
    );
    tracked.applyDocumentOperations(
      {
        version: 1,
        mode: "tracked-changes",
        operations: twoNewLists(tracked),
      },
      { snapshot: tracked.snapshot(), undefinedReferences: "refuse" },
    );
    tracked.acceptAll();

    const reopenedDirect = await FolioDocxReviewer.fromBuffer(
      await direct.toBuffer(),
    );
    const reopenedTracked = await FolioDocxReviewer.fromBuffer(
      await tracked.toBuffer(),
    );
    expect(await listInstancesByText(reopenedTracked)).toEqual(
      await listInstancesByText(reopenedDirect),
    );
  });

  test("numbers existing paragraphs, one list per operation", async () => {
    const reviewer = await reviewerOf("One\n\nProse.\n\nTwo");
    const labels = await savedLabels(reviewer, [
      {
        id: "first",
        type: "setBlockParagraphProperties",
        blockId: blockId(reviewer, "One"),
        properties: { numbering: { kind: "newList", format: "numbered" } },
      },
      {
        id: "second",
        type: "setBlockParagraphProperties",
        blockId: blockId(reviewer, "Two"),
        properties: {
          numbering: { kind: "newList", format: "numbered", level: 0 },
        },
      },
    ]);

    expect(labels).toEqual(["1. One", "Prose.", "1. Two"]);
  });

  test("does not allocate for paragraph properties refused by a pending mark deletion", async () => {
    const prepared = await reviewerOf("Left.\n\nRefused.\n\nTail.");
    const leftBlockId = blockId(prepared, "Left.");
    const refusedBlockId = blockId(prepared, "Refused.");
    const deletion = prepared.applyDocumentOperations(
      {
        version: 1,
        mode: "tracked-changes",
        operations: [
          {
            id: "delete-refused-mark",
            type: "deleteBlock",
            blockId: refusedBlockId,
          },
        ],
      },
      { snapshot: prepared.snapshot(), undefinedReferences: "refuse" },
    );
    expect(deletion.status).toBe("committed");

    const source = await prepared.toBuffer();
    const batch = await FolioDocxReviewer.fromBuffer(source, {
      author: "Agent",
    });
    const sequential = await FolioDocxReviewer.fromBuffer(source, {
      author: "Agent",
    });
    const operations: FolioDocumentOperation[] = [
      {
        id: "refused-list",
        type: "setBlockParagraphProperties",
        blockId: refusedBlockId,
        properties: { numbering: { kind: "newList", format: "numbered" } },
      },
      {
        id: "persisted-list",
        type: "insertAfterBlock",
        blockId: leftBlockId,
        text: "Persisted list",
        numbering: { kind: "newList", format: "numbered" },
      },
    ];

    const batchResult = batch.applyDocumentOperations(
      { version: 1, mode: "tracked-changes", operations },
      { snapshot: batch.snapshot(), undefinedReferences: "refuse" },
    );
    const refusedResult = sequential.applyDocumentOperations(
      { version: 1, mode: "tracked-changes", operations: [operations[0]!] },
      { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
    );
    sequential.applyDocumentOperations(
      { version: 1, mode: "tracked-changes", operations: [operations[1]!] },
      { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
    );

    expect(batchResult.skipped).toEqual([
      expect.objectContaining({
        id: "refused-list",
        reason: "pendingParagraphMarkDeletion",
      }),
    ]);
    expect(refusedResult.skipped).toEqual(batchResult.skipped);
    expect((await listInstancesByText(batch))["Refused."]).toBeUndefined();
    expect(await listInstancesByText(batch)).toEqual(
      await listInstancesByText(sequential),
    );
  });

  test.each([
    [
      { kind: "newList", format: "roman" },
      "$.operations[0].properties.numbering.format",
    ],
    [
      { kind: "newList", format: "numbered", level: 9 },
      "$.operations[0].properties.numbering.level",
    ],
    [
      { kind: "newList", format: "bullet", numId: 3 },
      "$.operations[0].properties.numbering.numId",
    ],
    [
      { kind: "newList", format: "bullet", start: "old" },
      "$.operations[0].properties.numbering.start",
    ],
  ])("rejects %j", (numbering, path) => {
    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "1",
            type: "setBlockParagraphProperties",
            blockId: "a",
            properties: { numbering },
          },
        ],
      }),
    ).toThrow(
      expect.objectContaining({
        _tag: "InvalidFolioDocumentOperationBatchError",
        path,
      }),
    );
  });
});

const HEADER = {
  type: "header",
  relationshipId: "rId_header_story",
} as const satisfies FolioEditableDocumentStoryHandle;
const FOOTER = {
  type: "footer",
  relationshipId: "rId_footer_story",
} as const satisfies FolioEditableDocumentStoryHandle;
const MAIN = {
  type: "main",
} as const satisfies FolioEditableDocumentStoryHandle;

const storyOf = (
  type: "header" | "footer",
  text: string,
  paraId: string,
): HeaderFooter => ({
  type,
  hdrFtrType: "default",
  content: [
    {
      type: "paragraph",
      paraId,
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
});

/** A body, a header and a footer, one paragraph each and no numbering part. */
const storiesDocx = async (): Promise<ArrayBuffer> => {
  const document = await parseDocx(await createEmptyDocx(), {
    detectVariables: false,
    preloadFonts: false,
  });
  document.package.headers = new Map([
    [HEADER.relationshipId, storyOf("header", "Header.", "21000001")],
  ]);
  document.package.footers = new Map([
    [FOOTER.relationshipId, storyOf("footer", "Footer.", "21000002")],
  ]);
  document.package.document.finalSectionProperties = {
    ...document.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: HEADER.relationshipId }],
    footerReferences: [{ type: "default", rId: FOOTER.relationshipId }],
  };
  const { docx } = await ensureParaIds(
    await repackDocx(document, { updateModifiedDate: false }),
  );
  return docx;
};

/** Every list item's text and the list id it reads, story by story. */
const listIdsByText = (reviewer: FolioDocxReviewer): Record<string, number> => {
  const ids: Record<string, number> = {};
  for (const story of [MAIN, HEADER, FOOTER]) {
    const blocks =
      story.type === "main"
        ? reviewer.getContent()
        : (reviewer.snapshotStory(story)?.blocks ?? []);
    for (const block of blocks) {
      if (block.kind === "listItem" && block.listReference !== undefined)
        ids[block.text] = block.listReference.numId;
    }
  }
  return ids;
};

describe("new lists in different stories", () => {
  const stories = [MAIN, HEADER, FOOTER] as const;
  const pairs = stories.flatMap((first) =>
    stories.flatMap((second) =>
      first === second ? [] : [[first, second] as const],
    ),
  );

  test.each(pairs)(
    "a list started in %j and then in %j keep distinct ids across a save",
    async (first, second) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(await storiesDocx(), {
        author: "Agent",
      });
      const start = (
        story: FolioEditableDocumentStoryHandle,
        text: string,
      ): void => {
        const anchor =
          story.type === "main"
            ? reviewer.getContent().at(0)
            : reviewer.snapshotStory(story)?.blocks.at(0);
        if (anchor === undefined) throw new Error("the story has no block");
        const result = reviewer.applyDocumentOperationsToStory({
          story,
          undefinedReferences: "refuse",
          batch: {
            version: 1,
            mode: "direct",
            operations: [
              {
                id: text,
                type: "insertAfterBlock",
                blockId: anchor.id,
                text,
                numbering: { kind: "newList", format: "numbered" },
              },
            ],
          },
        });
        expect(result.skipped).toEqual([]);
      };
      start(first, "First list");
      start(second, "Second list");

      const live = listIdsByText(reviewer);
      expect(live["First list"]).not.toBe(live["Second list"]);
      const reopened = await FolioDocxReviewer.fromBuffer(
        await reviewer.toBuffer(),
      );
      expect(listIdsByText(reopened)).toEqual(live);
    },
  );
});
