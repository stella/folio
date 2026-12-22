/**
 * Create a threaded reply to an existing comment.
 *
 * Produces a new `Comment` whose `parentId` points at the target comment and
 * whose last paragraph carries a fresh `w14:paraId`, and guarantees the parent
 * has a paraId too — the two ids Word uses to link a reply to its thread in
 * `commentsExtended.xml` (`w15:paraId` / `w15:paraIdParent`). The reply's
 * `document.xml` range markers are synthesized at save time by
 * {@link applyReplyThreadMarkers}, so no anchor work is needed here.
 */

import { panic } from "better-result";

import { setDocumentBodyComments } from "@stll/docx-core/model";
import { freshCommentId } from "@stll/docx-core/ops";

import type { Comment, Document } from "../types/document";
import { deterministicHexId } from "../utils/hexId";
import { commentTextParagraph } from "./commentTextParagraph";
import { withThreadParaId } from "./commentThreadContent";
import { commentThreads } from "./commentThreads";

export type CreateCommentReplyInput = {
  author: string;
  text: string;
  initials?: string;
  /** ISO date; defaults to now. */
  date?: string;
};

const usedParaIds = (comments: readonly Comment[]): Set<string> => {
  const ids = new Set<string>();
  for (const comment of comments) {
    for (const paragraph of comment.content) {
      if (paragraph.paraId) {
        ids.add(paragraph.paraId.toUpperCase());
      }
    }
  }
  return ids;
};

/**
 * A paragraph id no comment paragraph holds, derived from `seed`, so the same
 * reply to the same comments gets the same id.
 */
const freshParaId = (used: Set<string>, seed: string): string => {
  let attempt = 0;
  let id = deterministicHexId(seed);
  while (used.has(id.toUpperCase())) {
    attempt += 1;
    id = deterministicHexId(`${seed}:${String(attempt)}`);
  }
  used.add(id.toUpperCase());
  return id;
};

/**
 * Build a reply to `parentCommentId` against an existing comment list and
 * return it, replacing the root in the working list if it needs a paragraph
 * ID. The caller appends the reply. Returns `null` when
 * the parent comment does not exist, or is malformed (no paragraphs) so it
 * cannot anchor a thread. A reply to a reply re-parents onto the same thread as
 * the target (Word threads are flat: every reply links to the root).
 */
export type CreateReplyOptions = {
  comments: Comment[];
  parentCommentId: number;
  input: CreateCommentReplyInput;
  /** The reply's id, which the document's owner of the shared id space issued. */
  id: number;
};

export const createReply = ({
  comments,
  parentCommentId,
  input,
  id,
}: CreateReplyOptions): Comment | null => {
  const parent = comments.find((comment) => comment.id === parentCommentId);
  if (!parent) {
    return null;
  }
  // Replies are a flat list under the thread root, so a reply to a reply
  // attaches to the root its chain reaches rather than nesting. A thread under
  // a tracked change has no root comment; the reply keeps its target's parent.
  const threadId = commentThreads(comments).threadIdOf(parent.id);
  const threadRootId = comments.some(({ id: other }) => other === threadId)
    ? (threadId ?? parent.id)
    : (parent.parentId ?? parent.id);

  // The root's last paragraph is the thread key; a comment with no paragraphs
  // (malformed / empty) cannot anchor a reply, so refuse rather than index into
  // an empty array.
  const threadRoot =
    comments.find((comment) => comment.id === threadRootId) ?? parent;
  const rootLastParagraph = (threadRoot.content ?? []).at(-1);
  if (!rootLastParagraph) {
    return null;
  }

  const used = usedParaIds(comments);
  // The root's last paragraph must carry a paraId so the reply can reference it
  // via `w15:paraIdParent`; a doc authored without paraIds gets one now.
  if (!rootLastParagraph.paraId) {
    const paraId = freshParaId(used, `comment:${String(threadRootId)}`);
    comments[comments.indexOf(threadRoot)] = {
      ...threadRoot,
      content: withThreadParaId(threadRoot.content, paraId),
    };
  }

  const replyParagraph = commentTextParagraph(input.text);
  replyParagraph.paraId = freshParaId(used, `comment:${String(id)}`);

  return {
    id,
    author: input.author,
    date: input.date ?? new Date().toISOString(),
    parentId: threadRootId,
    content: [replyParagraph],
    ...(input.initials !== undefined ? { initials: input.initials } : {}),
  };
};

/**
 * Append a reply to `parentCommentId` in `doc`'s comment list, mutating the
 * document model in place, and return the created reply. Returns `null` when the
 * parent comment does not exist or cannot anchor a thread (see
 * {@link createReply}).
 */
export const replyToComment = (
  doc: Document,
  parentCommentId: number,
  input: CreateCommentReplyInput,
): Comment | null => {
  const comments = [...(doc.package.document.comments ?? [])];
  const id = freshCommentId(doc);
  // A package can name ids only as far as its parse limits allow, far
  // fewer than the id space holds.
  if (id.isErr()) return panic(id.error.message);
  const reply = createReply({
    comments,
    parentCommentId,
    input,
    id: id.value,
  });
  if (!reply) {
    return null;
  }
  const document = { ...doc.package.document };
  comments.push(reply);
  setDocumentBodyComments(document, comments);
  doc.package = { ...doc.package, document };
  return reply;
};
