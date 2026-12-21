/**
 * How a comment list reads as threads: one card per root, every other comment
 * listed flat under the root its reply chain reaches.
 *
 * A package may state replies to replies at any depth. Threads are derived
 * from the stated parents, which are rewritten only to break a cycle.
 */

import type { Comment } from "../types/content";

export function getCommentParentId(
  comment: Comment,
): number | null | undefined {
  const runtimeComment: { parentId?: number | null } = comment;
  return runtimeComment.parentId;
}

export type CommentThreads = {
  /** The comments with a card of their own, in list order. */
  roots: Comment[];
  /**
   * Every other comment, in list order, by its thread: the root's id, or the
   * stated parent id that names no comment (a tracked change's revision).
   */
  repliesByThread: ReadonlyMap<number, readonly Comment[]>;
  /** The thread a comment belongs to; `undefined` for an id not in the list. */
  threadIdOf: (commentId: number) => number | undefined;
};

/**
 * Threads of `comments`. Where stated parents form a cycle, its first comment
 * in list order is the root, so no comment is left without a card.
 */
export function commentThreads(comments: readonly Comment[]): CommentThreads {
  const byId = new Map(comments.map((comment) => [comment.id, comment]));
  const threadIds = new Map<number, number>();

  const resolve = (start: Comment): void => {
    const path: number[] = [];
    const onPath = new Set<number>();
    let current = start;
    let threadId = start.id;
    for (;;) {
      const { id } = current;
      const known = threadIds.get(id);
      if (known !== undefined) {
        threadId = known;
        break;
      }
      if (onPath.has(id)) {
        const cycle = new Set(path.slice(path.indexOf(id)));
        threadId = comments.find((comment) => cycle.has(comment.id))?.id ?? id;
        break;
      }
      path.push(id);
      onPath.add(id);
      const parentId = getCommentParentId(current);
      if (parentId === null || parentId === undefined) {
        threadId = id;
        break;
      }
      const parent = byId.get(parentId);
      if (parent === undefined) {
        threadId = parentId;
        break;
      }
      current = parent;
    }
    for (const id of path) {
      threadIds.set(id, threadId);
    }
  };

  const roots: Comment[] = [];
  const repliesByThread = new Map<number, Comment[]>();
  for (const comment of comments) {
    if (!threadIds.has(comment.id)) {
      resolve(comment);
    }
    const threadId = threadIds.get(comment.id);
    if (threadId === undefined || threadId === comment.id) {
      roots.push(comment);
      continue;
    }
    const replies = repliesByThread.get(threadId);
    if (replies === undefined) {
      repliesByThread.set(threadId, [comment]);
    } else {
      replies.push(comment);
    }
  }
  return {
    roots,
    repliesByThread,
    threadIdOf: (commentId) => threadIds.get(commentId),
  };
}

/**
 * `comments` with the root of each cycle of replies stating no parent, since a
 * document whose replies cycle does not open.
 */
export function withoutReplyCycles(comments: readonly Comment[]): Comment[] {
  const rootIds = new Set(commentThreads(comments).roots.map(({ id }) => id));
  return comments.map((comment) => {
    const parentId = getCommentParentId(comment);
    if (
      !rootIds.has(comment.id) ||
      parentId === null ||
      parentId === undefined
    ) {
      return comment;
    }
    const { parentId: _cyclic, ...root } = comment;
    return root;
  });
}
