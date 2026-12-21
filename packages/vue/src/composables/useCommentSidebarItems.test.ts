import { describe, expect, test } from "bun:test";
import { ref } from "vue";

import type { Comment } from "@stll/folio-core/types/content";

import { useCommentSidebarItems } from "./useCommentSidebarItems";
import type { TrackedChangeEntry } from "./useTrackedChanges";

const comment = (id: number, parentId?: number): Comment => ({
  id,
  author: "Reviewer",
  content: [],
  ...(parentId === undefined ? {} : { parentId }),
});

const replacement: TrackedChangeEntry = {
  type: "replacement",
  text: "new",
  deletedText: "old",
  author: "Reviewer",
  from: 1,
  to: 7,
  revisionId: 10,
  insertionRevisionId: 11,
};

const repliesOf = (comments: Comment[], id: string) =>
  useCommentSidebarItems({
    comments: ref(comments),
    trackedChanges: ref([replacement]),
  })
    .value.find((item) => item.id === id)
    ?.replies?.map((reply) => reply.id);

describe("replies on a replacement's card", () => {
  test("replies to either half are listed together in list order", () => {
    const comments = [
      comment(1, 11),
      comment(2, 10),
      comment(3, 1),
      comment(4, 10),
    ];
    expect(repliesOf(comments, "tc-10-0")).toEqual([1, 2, 3, 4]);
  });

  test("a comment thread whose root shares a revision's id keeps its replies", () => {
    const comments = [comment(11), comment(12, 11), comment(13, 10)];
    expect(repliesOf(comments, "tc-10-0")).toEqual([13]);
    expect(repliesOf(comments, "comment-11")).toEqual([12]);
  });
});
