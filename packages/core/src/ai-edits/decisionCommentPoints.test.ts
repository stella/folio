import { expect, test } from "bun:test";

import { createDocx } from "../docx/rezip";
import { run as textRun } from "../docx/server/build";
import type { Comment } from "../types/content";
import type { ParagraphContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const reviewComment = (id: number, text = "Comment"): Comment => ({
  id,
  author: "B",
  content: [{ type: "paragraph", content: [textRun(text)] }],
});
const paragraphsDocx = (
  paragraphs: ParagraphContent[][],
  comments: Comment[],
) =>
  createDocx({
    package: {
      document: {
        content: paragraphs.map((content, index) => ({
          type: "paragraph",
          paraId: String(10000000 + index),
          content,
        })),
        comments,
      },
    },
  });
const openReviewer = (buffer: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buffer);
const reopened = async (reviewer: FolioDocxReviewer) =>
  openReviewer(await reviewer.toBuffer());
const marked = (id: number, revision: ParagraphContent): ParagraphContent[] => [
  { type: "commentRangeStart", id },
  revision,
  { type: "commentRangeEnd", id },
  { type: "commentReference", id },
];
for (const decision of ["accept", "reject"] as const) {
  const target = {
    type: decision === "reject" ? "insertion" : "deletion",
    info: { id: 5, author: "A" },
    content: [textRun("word")],
  } as const satisfies ParagraphContent;
  const input = () =>
    paragraphsDocx(
      [
        [
          textRun("Start "),
          ...marked(1, target),
          textRun(" and "),
          ...marked(2, textRun("word")),
          textRun("."),
        ],
      ],
      [reviewComment(1, "Keep me"), reviewComment(2, "Other")],
    );
  test(
    decision +
      " keeps an exact point and leaves the other anchor alone only on request",
    async () => {
      const reviewer = await openReviewer(await input());
      expect(reviewer.resolveChanges([5], decision, "keep-point").status).toBe(
        "resolved",
      );
      const doc = await reopened(reviewer);
      expect(doc.getChanges()).toEqual([]);
      expect(
        doc.getComments().map(({ id, anchoredText }) => [id, anchoredText]),
      ).toEqual([
        [1, ""],
        [2, "word"],
      ]);
      expect(doc.toDocument().package.document.content[0]).toMatchObject({
        type: "paragraph",
        content: [
          textRun("Start "),
          { type: "commentRangeStart", id: 1 },
          { type: "commentRangeEnd", id: 1 },
          { type: "commentReference", id: 1 },
          textRun(" and "),
          ...marked(2, textRun("word")),
          textRun("."),
        ],
      });
      const usual = await openReviewer(await input());
      expect(usual.resolveChanges([5], decision).status).toBe("resolved");
      expect((await reopened(usual)).getComments().map(({ id }) => id)).toEqual(
        [2],
      );
    },
  );
  test(
    decision + " refuses when the range itself is inside removed content",
    async () => {
      const reviewer = await openReviewer(
        await paragraphsDocx(
          [
            [
              textRun("before"),
              { ...target, content: marked(1, textRun("word")) },
              textRun("after"),
            ],
          ],
          [reviewComment(1)],
        ),
      );
      const before = reviewer.getChanges();
      expect(reviewer.resolveChanges([5], decision, "keep-point")).toEqual({
        status: "refused",
        reason: "comment-anchor",
      });
      const again = await reopened(reviewer);
      expect(again.getChanges()).toEqual(before);
      expect(again.getComments()).toHaveLength(1);
    },
  );
}
test("keeping two exhausted ranges preserves the reply thread", async () => {
  const reviewer = await openReviewer(
    await paragraphsDocx(
      [
        [
          ...marked(1, {
            type: "insertion",
            info: { id: 5, author: "A" },
            content: [textRun("one")],
          }),
          textRun(" rest "),
          ...marked(2, {
            type: "insertion",
            info: { id: 6, author: "A" },
            content: [textRun("two")],
          }),
        ],
      ],
      [reviewComment(1), reviewComment(2)],
    ),
  );
  expect(reviewer.replyTo(1, { text: "Reply" })).not.toBeNull();
  const before = reviewer.getComments();
  expect(reviewer.resolveChanges([5, 6], "reject", "keep-point").status).toBe(
    "resolved",
  );
  const doc = await reopened(reviewer);
  expect(
    doc
      .getComments()
      .map(({ id, anchoredText, replies, blockId }) => [
        id,
        anchoredText,
        replies.map(({ text }) => text),
        blockId,
      ]),
  ).toEqual(
    before.map(({ id, replies, blockId }) => [
      id,
      "",
      replies.map(({ text }) => text),
      blockId,
    ]),
  );
});
test("an existing orphan stays read only and unanchored", async () => {
  const reviewer = await openReviewer(
    await paragraphsDocx(
      [
        [
          ...marked(1, {
            type: "insertion",
            info: { id: 5, author: "A" },
            content: [textRun("one")],
          }),
          textRun(" rest "),
        ],
      ],
      [reviewComment(1), reviewComment(3, "Orphan")],
    ),
  );
  const before = reviewer
    .toDocument()
    .package.document.comments?.find(({ id }) => id === 3);
  expect(before).toBeDefined();
  expect(reviewer.resolveChanges([5], "reject", "keep-point").status).toBe(
    "resolved",
  );
  const doc = await reopened(reviewer);
  expect(
    doc.toDocument().package.document.comments?.find(({ id }) => id === 3),
  ).toEqual(before);
});
