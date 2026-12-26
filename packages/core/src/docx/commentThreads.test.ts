import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Comment } from "../types/content";
import { createEmptyDocument } from "../utils/createDocument";
import { visitCommentMarkers } from "./commentAnchorIndex";
import { applyReplyThreadMarkers } from "./commentReplyMarkers";
import { commentThreads } from "./commentThreads";
import { pruneOrphanedComments } from "./hostCommentThreads";
import { createReply } from "./replyToComment";

const comment = (id: number, parentId?: number): Comment => ({
  id,
  author: "Reviewer",
  content: [{ type: "paragraph", content: [] }],
  ...(parentId === undefined ? {} : { parentId }),
});

const shape = (comments: readonly Comment[]) => {
  const { roots, repliesByThread } = commentThreads(comments);
  return roots.map(({ id }) => [
    id,
    (repliesByThread.get(id) ?? []).map((reply) => reply.id),
  ]);
};

describe("comment threads", () => {
  test("a reply at any depth is listed under its thread's root", () => {
    expect(
      shape([comment(4, 3), comment(1), comment(2, 1), comment(3, 2)]),
    ).toEqual([[1, [4, 2, 3]]]);
  });

  test("a cycle of replies shows as one thread under its first comment", () => {
    const comments = [comment(5, 3), comment(2, 3), comment(3, 2)];
    expect(shape(comments)).toEqual([[2, [5, 3]]]);
    expect(
      pruneOrphanedComments(comments).map(({ id, parentId }) => [id, parentId]),
    ).toEqual([
      [5, 3],
      [2, undefined],
      [3, 2],
    ]);
  });

  test("replies below a tracked change stay in that change's thread", () => {
    const { roots, repliesByThread } = commentThreads([
      comment(2, 90),
      comment(3, 2),
    ]);
    expect(roots).toEqual([]);
    expect(repliesByThread.get(90)?.map(({ id }) => id)).toEqual([2, 3]);
  });

  test("a reply below a tracked change keeps a parent the package can state", () => {
    expect(
      createReply({
        comments: [comment(2, 90), comment(3, 2)],
        parentCommentId: 3,
        input: { author: "Reviewer", text: "Agreed" },
        id: 4,
      })?.parentId,
    ).toBe(2);
  });

  test("a nested reply without an anchor stands beside its thread's anchored comment", () => {
    const document = createEmptyDocument();
    document.package.document.content = [
      {
        type: "paragraph",
        content: [
          { type: "commentRangeStart", id: 1 },
          { type: "run", content: [{ type: "text", text: "Rent" }] },
          { type: "commentRangeEnd", id: 1 },
          { type: "commentReference", id: 1 },
        ],
      },
    ];
    document.package.document.comments = [
      comment(1),
      comment(2, 1),
      comment(3, 2),
    ];
    applyReplyThreadMarkers(document);
    const block = document.package.document.content[0];
    const starts =
      block?.type === "paragraph"
        ? block.content.flatMap((item) =>
            item.type === "commentRangeStart" ? [item.id] : [],
          )
        : [];
    expect(starts.toSorted((a, b) => a - b)).toEqual([1, 2, 3]);
    expect(applyReplyThreadMarkers(document)).toBe(0);
  });

  test("a reply anchored inside a tracked change gets no second anchor", () => {
    const document = createEmptyDocument();
    document.package.document.content = [
      {
        type: "paragraph",
        content: [
          { type: "commentRangeStart", id: 1 },
          { type: "run", content: [{ type: "text", text: "Rent" }] },
          { type: "commentRangeEnd", id: 1 },
          { type: "commentReference", id: 1 },
          {
            type: "deletion",
            info: { id: 50, author: "Reviewer" },
            content: [
              { type: "commentRangeStart", id: 3 },
              { type: "run", content: [{ type: "text", text: "due" }] },
              { type: "commentRangeEnd", id: 3 },
              { type: "commentReference", id: 3 },
            ],
          },
        ],
      },
    ];
    document.package.document.comments = [
      comment(1),
      comment(2, 1),
      comment(3, 2),
    ];
    applyReplyThreadMarkers(document);
    const ids: number[] = [];
    visitCommentMarkers(document.package.document.content, ({ item }) => {
      if (item.type === "commentRangeStart") ids.push(item.id);
    });
    expect(ids.toSorted((a, b) => a - b)).toEqual([1, 2, 3]);
  });

  test("a reply to a nested reply attaches to the thread's root", () => {
    expect(
      createReply({
        comments: [comment(1), comment(2, 1), comment(3, 2)],
        parentCommentId: 3,
        input: { author: "Reviewer", text: "Agreed" },
        id: 4,
      })?.parentId,
    ).toBe(1);
  });

  test(
    "every comment is a root or listed in exactly one thread, whatever its stated parent",
    async () => {
      await fc.assert(
        fc.property(
          fc.array(fc.option(fc.nat(12), { nil: undefined }), {
            maxLength: 12,
          }),
          (parents) => {
            const comments = parents.map((parentId, id) =>
              comment(id, parentId === id ? undefined : parentId),
            );
            const { roots, repliesByThread, threadIdOf } =
              commentThreads(comments);
            const listed = [...roots, ...[...repliesByThread.values()].flat()];
            expect(
              listed.map(({ id }) => id).toSorted((a, b) => a - b),
            ).toEqual(comments.map(({ id }) => id));
            const ids = new Set(comments.map(({ id }) => id));
            const rootIds = new Set(roots.map(({ id }) => id));
            for (const threadId of repliesByThread.keys()) {
              expect(rootIds.has(threadId) || !ids.has(threadId)).toBe(true);
            }
            for (const { id, parentId } of comments) {
              if (parentId !== undefined && ids.has(parentId)) {
                expect(threadIdOf(id)).toBe(threadIdOf(parentId));
              }
            }
          },
        ),
        propertyConfig(),
      );
    },
    propertyTestTimeout(10_000),
  );
});
