/**
 * Reply-range marker synthesis for serialization.
 *
 * Word anchors every comment — including a REPLY — with
 * `commentRangeStart` / `commentRangeEnd` markers plus a
 * `commentReference` run in `document.xml`. A reply shares its parent
 * thread's text, so a freshly created reply (see {@link replyToComment})
 * has no markers of its own yet. Before serialization we walk the
 * comment-bearing surfaces and, for each reply that lacks its own
 * markers, duplicate the parent's markers — range start, range end and
 * reference — next to the parent's, so the reply gets an identical anchor
 * and its mark is painted where the parent's is.
 *
 * This is the save-time counterpart to `normalizeCommentReferences`
 * (parse time): it produces BALANCED ranges referencing valid comment
 * ids, so a later parse+normalize leaves them intact rather than
 * re-anchoring them. Idempotent — a reply that already has a marker
 * (parsed from a Word thread, or synthesized on a prior save) is skipped.
 *
 * Approach adapted from `injectReplyRangeMarkers` in
 * eigenpal/docx-editor (Apache-2.0).
 */

import type {
  BlockContent,
  Comment,
  Document,
  Endnote,
  Footnote,
  HeaderFooter,
  Paragraph,
} from "../types/document";
import { visitInlineContentSlotsInContent } from "./paragraphTraversal";

type ReplyThreadSurfaces = {
  body: BlockContent[];
  comments: readonly Comment[];
  headers?: Map<string, HeaderFooter>;
  footers?: Map<string, HeaderFooter>;
  footnotes?: readonly Footnote[];
  endnotes?: readonly Endnote[];
};

const surfacesFromDocument = (doc: Document): ReplyThreadSurfaces => ({
  body: doc.package.document.content,
  comments: doc.package.document.comments ?? [],
  ...(doc.package.headers !== undefined
    ? { headers: doc.package.headers }
    : {}),
  ...(doc.package.footers !== undefined
    ? { footers: doc.package.footers }
    : {}),
  ...(doc.package.footnotes !== undefined
    ? { footnotes: doc.package.footnotes }
    : {}),
  ...(doc.package.endnotes !== undefined
    ? { endnotes: doc.package.endnotes }
    : {}),
});

// Malformed input can omit a container's children; guard every content / rows /
// cells access with the same `?? []` so a walk never crashes on a bad model.
const surfaceBlockGroups = (
  surfaces: ReplyThreadSurfaces,
): BlockContent[][] => {
  const groups: BlockContent[][] = [surfaces.body ?? []];
  for (const header of surfaces.headers?.values() ?? []) {
    groups.push(header.content ?? []);
  }
  for (const footer of surfaces.footers?.values() ?? []) {
    groups.push(footer.content ?? []);
  }
  for (const footnote of surfaces.footnotes ?? []) {
    groups.push(footnote.content ?? []);
  }
  for (const endnote of surfaces.endnotes ?? []) {
    groups.push(endnote.content ?? []);
  }
  return groups;
};

const eachParagraph = (
  blocks: BlockContent[],
  visit: (paragraph: Paragraph) => void,
): void => {
  for (const block of blocks ?? []) {
    if (block.type === "paragraph") {
      visit(block);
      continue;
    }
    if (block.type === "table") {
      for (const row of block.rows ?? []) {
        for (const cell of row.cells ?? []) {
          eachParagraph(cell.content ?? [], visit);
        }
      }
      continue;
    }
    if (block.type !== "blockSdt" && block.type !== "blockCustomXml") {
      continue;
    }
    eachParagraph(block.content ?? [], visit);
  }
};

/** Comment ids with any anchor (a range start OR a `commentReference` run). */
const scanAnchoredIds = (surfaces: ReplyThreadSurfaces): Set<number> => {
  const anchoredIds = new Set<number>();
  for (const group of surfaceBlockGroups(surfaces)) {
    eachParagraph(group, (paragraph) => {
      for (const item of paragraph.content ?? []) {
        // Nested content too: an anchor may stand inside a tracked change.
        visitInlineContentSlotsInContent([item], (slot) => {
          if (
            slot.item.type === "commentRangeStart" ||
            slot.item.type === "commentReference"
          ) {
            anchoredIds.add(slot.item.id);
          }
        });
      }
    });
  }
  return anchoredIds;
};

/** Replies whose parent is another comment (the threaded-discussion shape). */
const commentParentedReplies = (comments: readonly Comment[]): Comment[] => {
  const commentIds = new Set(comments.map((comment) => comment.id));
  return comments.filter(
    (comment) =>
      comment.parentId !== undefined && commentIds.has(comment.parentId),
  );
};

/** Match the order fromProseDoc uses when several ranges share a boundary. */
const orderCoLocatedRanges = (content: Paragraph["content"]): void => {
  for (let start = 0; start < content.length;) {
    const type = content[start]?.type;
    if (type !== "commentRangeStart" && type !== "commentRangeEnd") {
      start += 1;
      continue;
    }
    let end = start + 1;
    while (content[end]?.type === type) end += 1;
    const ordered = content.slice(start, end).toSorted((left, right) => {
      if (
        (left.type === "commentRangeStart" ||
          left.type === "commentRangeEnd") &&
        (right.type === "commentRangeStart" || right.type === "commentRangeEnd")
      ) {
        return left.id - right.id;
      }
      return 0;
    });
    content.splice(start, end - start, ...ordered);
    start = end;
  }
};

const injectIntoParagraph = (
  paragraph: Paragraph,
  replyIdsByParent: Map<number, number[]>,
): number => {
  const content = paragraph.content ?? [];
  const touchesReplyParent = content.some(
    (item) =>
      (item.type === "commentRangeStart" ||
        item.type === "commentRangeEnd" ||
        item.type === "commentReference") &&
      replyIdsByParent.has(item.id),
  );
  if (!touchesReplyParent) {
    return 0;
  }

  const next: Paragraph["content"] = [];
  let injected = 0;
  for (const item of content) {
    next.push(item);
    if (item.type === "commentRangeStart") {
      for (const replyId of replyIdsByParent.get(item.id) ?? []) {
        next.push({ type: "commentRangeStart", id: replyId });
        injected += 1;
      }
    } else if (item.type === "commentRangeEnd") {
      for (const replyId of replyIdsByParent.get(item.id) ?? []) {
        next.push({ type: "commentRangeEnd", id: replyId });
      }
    } else if (item.type === "commentReference") {
      // Beside the parent's own reference, which is where Word stacks the
      // marks of a thread: the reply is a marker of its own, not something
      // the serializer infers from the range end.
      for (const replyId of replyIdsByParent.get(item.id) ?? []) {
        next.push({ type: "commentReference", id: replyId });
        injected += 1;
      }
    }
  }
  orderCoLocatedRanges(next);
  paragraph.content = next;
  return injected;
};

const synthesizeReplyRangeMarkers = (surfaces: ReplyThreadSurfaces): number => {
  const replies = commentParentedReplies(surfaces.comments);
  if (replies.length === 0) {
    return 0;
  }

  const anchoredIds = scanAnchoredIds(surfaces);

  const parentOf = new Map(replies.map(({ id, parentId }) => [id, parentId]));
  // The nearest comment above a reply that has an anchor to stand beside.
  const anchoredAbove = (reply: Comment): number | undefined => {
    const seen = new Set([reply.id]);
    let above = reply.parentId;
    while (above !== undefined && !anchoredIds.has(above)) {
      if (seen.has(above)) {
        return undefined;
      }
      seen.add(above);
      above = parentOf.get(above);
    }
    return above;
  };

  // Only replies that have no anchor of their own need synthesis.
  const replyIdsByParent = new Map<number, number[]>();
  for (const reply of replies) {
    const above = anchoredIds.has(reply.id) ? undefined : anchoredAbove(reply);
    if (above === undefined) {
      continue;
    }
    const siblings = replyIdsByParent.get(above) ?? [];
    siblings.push(reply.id);
    replyIdsByParent.set(above, siblings);
  }
  if (replyIdsByParent.size === 0) {
    return 0;
  }

  let injected = 0;
  const visit = (paragraph: Paragraph): void => {
    injected += injectIntoParagraph(paragraph, replyIdsByParent);
  };
  for (const group of surfaceBlockGroups(surfaces)) {
    eachParagraph(group, visit);
  }
  return injected;
};

/**
 * Synthesize reply range markers into a document model in place, so every
 * reply comment picks up its parent's anchor before `document.xml` is
 * serialized. Idempotent and safe to call on both save paths. Returns the
 * number of markers injected.
 */
export const applyReplyThreadMarkers = (doc: Document): number =>
  synthesizeReplyRangeMarkers(surfacesFromDocument(doc));

/**
 * Whether the model holds a reply comment that has no anchor of its own yet —
 * i.e. one that still needs {@link applyReplyThreadMarkers} to run. The
 * selective-save path uses this to bail to a full repack, which is the path
 * that owns marker synthesis (selective only patches individually-changed
 * paragraphs, so it cannot add a reply's markers to the parent's paragraph).
 */
export const hasUnsynthesizedReplyRanges = (doc: Document): boolean => {
  const surfaces = surfacesFromDocument(doc);
  const replies = commentParentedReplies(surfaces.comments);
  if (replies.length === 0) {
    return false;
  }
  const anchoredIds = scanAnchoredIds(surfaces);
  return replies.some((reply) => !anchoredIds.has(reply.id));
};
