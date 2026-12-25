import { expect, spyOn, test } from "bun:test";

import * as nativeOps from "@stll/docx-core/ops";

import { FolioDocxReviewer } from "../ai-edits/headless";
import * as commentAnchorIndex from "../docx/commentAnchorIndex";
import { createDocx } from "../docx/rezip";
import * as capture from "../docx/verbatimCapture";
import * as parser from "../docx/xmlParser";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { createEmptyDocument } from "../utils/createDocument";

/** An operation and the comments its receipt says it retired. */
type RetiredComments = [
  operationId: string,
  commentIds: readonly (number | undefined)[] | undefined,
];

const structuralSaveWork = async (reviewer: FolioDocxReviewer) => {
  const parses = spyOn(parser, "parseXmlDocument");
  const fragments = spyOn(capture, "isSafeCapturedXmlDocument");
  try {
    expect((await reviewer.save({ repack: "refuse" })).type).toBe("selective");
    return {
      parsedCharacters: parses.mock.calls.reduce(
        (sum, [xml]) => sum + xml.length,
        0,
      ),
      validatedCharacters: fragments.mock.calls.reduce(
        (sum, [xml]) => sum + xml.length,
        0,
      ),
    };
  } finally {
    fragments.mockRestore();
    parses.mockRestore();
  }
};

test("tracked insertion batches bound story visits, review resolutions and structural save work", async () => {
  const template = createEmptyDocument();
  const input = await createDocx({
    ...template,
    package: {
      ...template.package,
      document: { ...template.package.document, content: [] },
    },
  });
  const work = async (count: number) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(input, {
      session: "canonical",
    });
    const snapshot = reviewer.snapshot();
    const anchor = snapshot.blocks.at(0);
    if (anchor === undefined) throw new Error("Expected the blank paragraph");
    const walks = spyOn(nativeOps, "storyParagraphs");
    const apply = spyOn(nativeOps, "applyDocumentOps");
    try {
      const result = reviewer.applyOperations(
        Array.from({ length: count }, (_, i) => ({
          id: String(i),
          type:
            i === 0 ? ("replaceBlock" as const) : ("insertAfterBlock" as const),
          blockId: anchor.id,
          text: String(i),
        })),
        { undefinedReferences: "refuse", mode: "tracked-changes", snapshot },
      );
      expect(result.skipped).toEqual([]);
      expect(result.applied.length).toBe(count);
      // Every block in this fixture is a paragraph. Count the lengths of the
      // actual lists traversed, including the native Accept All and Reject All.
      const visits = walks.mock.calls.reduce(
        (total, [body]) => total + body.content.length,
        0,
      );
      const resolutions = apply.mock.calls
        .flatMap(([, ops]) => ops)
        .filter(
          (op) => op.type === nativeOps.DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        ).length;
      return { visits, resolutions, ...(await structuralSaveWork(reviewer)) };
    } finally {
      apply.mockRestore();
      walks.mockRestore();
    }
  };
  const small = await work(16);
  const large = await work(64);
  expect(small.resolutions).toBeGreaterThan(0);
  expect(large.resolutions).toBe(small.resolutions);
  expect(small.visits).toBeGreaterThan(0);
  expect(large.visits).toBeLessThanOrEqual(5 * small.visits);
  expect(small.parsedCharacters).toBeGreaterThan(0);
  expect(large.parsedCharacters).toBeLessThanOrEqual(
    5 * small.parsedCharacters,
  );
  expect(small.validatedCharacters).toBeGreaterThan(0);
  expect(large.validatedCharacters).toBeLessThanOrEqual(
    5 * small.validatedCharacters,
  );
});

test("commentOnBlock reuses unchanged block projections instead of re-walking the story", async () => {
  const commentWork = async (paragraphCount: number) => {
    const markdown = Array.from(
      { length: paragraphCount },
      (_, index) => `Clause ${String(index + 1)}. The supplier shall deliver.`,
    ).join("\n\n");
    const bytes = await createDocx(fromMarkdown(markdown));
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      session: "canonical",
    });
    const target = reviewer
      .snapshot()
      .blocks.at(Math.floor(paragraphCount / 2));
    if (target === undefined) throw new Error("Expected a middle paragraph");
    const visits = spyOn(commentAnchorIndex, "visitCommentMarkerItems");
    try {
      const result = reviewer.applyOperations(
        [
          {
            id: "c1",
            type: "commentOnBlock",
            blockId: target.id,
            comment: { text: "Check this." },
          },
        ],
        {
          undefinedReferences: "refuse",
          mode: "tracked-changes",
          snapshot: reviewer.snapshot(),
        },
      );
      expect(result.skipped).toEqual([]);
      expect(result.applied).toHaveLength(1);
      return visits.mock.calls.reduce(
        (sum, [blocks]) => sum + blocks.length,
        0,
      );
    } finally {
      visits.mockRestore();
    }
  };
  const small = await commentWork(16);
  const large = await commentWork(160);
  expect(small).toBeGreaterThan(0);
  expect(large).toBe(small);
});

test("tracked deletion batches keep per-operation story walk work independent of document size", async () => {
  const deletionWork = async (paragraphCount: number) => {
    const markdown = Array.from(
      { length: paragraphCount },
      (_, index) => `Clause ${String(index + 1)}. The supplier shall deliver.`,
    ).join("\n\n");
    const bytes = await createDocx(fromMarkdown(markdown));
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      session: "canonical",
    });
    const snapshot = reviewer.snapshot();
    // Delete 8 non-final paragraphs in the middle of the story.
    const start = Math.floor(paragraphCount / 3);
    const targets = snapshot.blocks.slice(start, start + 8);
    const walks = spyOn(nativeOps, "storyParagraphs");
    try {
      const result = reviewer.applyOperations(
        targets.map((block, index) => ({
          id: `del-${String(index)}`,
          type: "deleteBlock" as const,
          blockId: block.id,
        })),
        { undefinedReferences: "refuse", mode: "tracked-changes", snapshot },
      );
      expect(result.skipped).toEqual([]);
      expect(result.applied).toHaveLength(targets.length);
      return walks.mock.calls.reduce(
        (total, [body]) => total + body.content.length,
        0,
      );
    } finally {
      walks.mockRestore();
    }
  };
  const small = await deletionWork(24);
  const large = await deletionWork(120);
  // Document grew 5x while the batch deleted the same 8 paragraphs: story
  // walks must not scale quadratically (stay well below 2x of linear 5x).
  expect(large).toBeLessThanOrEqual(6 * Math.max(small, 24));
});

test("a batch of replacements around one comment is checked as a whole, once", async () => {
  const work = async (count: number) => {
    const bytes = await createDocx(
      fromMarkdown(
        Array.from(
          { length: count },
          (_, index) => `Clause ${String(index)}. The supplier shall deliver.`,
        ).join("\n\n"),
      ),
    );
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      session: "canonical",
    });
    const commented = reviewer.snapshot().blocks.at(count / 2);
    if (commented === undefined) throw new Error("Expected a middle paragraph");
    const { applied: comments } = reviewer.applyOperations(
      [
        {
          id: "comment",
          type: "commentOnBlock",
          blockId: commented.id,
          quote: "supplier",
          comment: { text: "Which one?" },
        },
      ],
      { undefinedReferences: "refuse", mode: "direct" },
    );
    const snapshot = reviewer.snapshot();
    const apply = spyOn(nativeOps, "applyDocumentOps");
    try {
      const { applied, skipped } = reviewer.applyOperations(
        // The paragraph before the comment grows, so the comment's words stand
        // elsewhere when the batch reaches them.
        snapshot.blocks.map(({ id }) => ({
          id,
          type: "replaceInBlock" as const,
          blockId: id,
          find: "supplier",
          replace: "vendor firm",
        })),
        { undefinedReferences: "refuse", mode: "tracked-changes", snapshot },
      );
      expect(skipped).toEqual([]);
      expect(applied).toHaveLength(count);
      expect<RetiredComments[]>(
        applied.flatMap(({ id, retiredCommentIds }) =>
          retiredCommentIds === undefined ? [] : [[id, retiredCommentIds]],
        ),
      ).toEqual([[commented.id, [comments.at(0)?.commentId]]]);
      return apply.mock.calls
        .flatMap(([, ops]) => ops)
        .filter(
          ({ type }) => type === nativeOps.DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        ).length;
    } finally {
      apply.mockRestore();
    }
  };
  const small = await work(8);
  expect(small).toBeGreaterThan(0);
  expect(await work(32)).toBe(small);
});

test("a replacement names the comment it takes out where earlier ones moved or rewrote its paragraph", async () => {
  const bytes = await createDocx(
    fromMarkdown("The supplier shall deliver goods.\n\nClosing words."),
  );
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
    session: "canonical",
  });
  const blockId = reviewer.snapshot().blocks.at(0)?.id;
  if (blockId === undefined) throw new Error("Expected a paragraph");
  const { applied: comments } = reviewer.applyOperations(
    [
      {
        id: "comment",
        type: "commentOnBlock",
        blockId,
        quote: "deliver",
        comment: { text: "When?" },
      },
    ],
    { undefinedReferences: "refuse", mode: "direct" },
  );
  const commentId = comments.at(0)?.commentId;
  if (commentId === undefined) throw new Error("Expected a comment");
  const grow = {
    id: "grow",
    type: "replaceInBlock",
    blockId,
    find: "supplier",
    replace: "vendor and its agents",
  } as const;
  for (const taking of [
    {
      id: "take",
      type: "replaceInBlock",
      blockId,
      find: "deliver",
      replace: "ship",
    },
    { id: "take", type: "replaceBlock", blockId, text: "Nothing is due." },
  ] as const) {
    const batched = reviewer.fork();
    const apply = spyOn(nativeOps, "applyDocumentOps");
    try {
      const { applied, skipped } = batched.applyOperations([grow, taking], {
        undefinedReferences: "refuse",
        mode: "tracked-changes",
        snapshot: batched.snapshot(),
      });
      expect(skipped).toEqual([]);
      expect<RetiredComments[]>(
        applied.map(({ id, retiredCommentIds }) => [id, retiredCommentIds]),
      ).toEqual([
        ["grow", undefined],
        ["take", [commentId]],
      ]);
      // Accepted once and rejected once: no operation was checked alone.
      expect(
        apply.mock.calls.filter(([, ops]) =>
          ops.some(
            ({ type }) => type === nativeOps.DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          ),
        ).length,
      ).toBeLessThanOrEqual(4);
    } finally {
      apply.mockRestore();
    }
  }
});
