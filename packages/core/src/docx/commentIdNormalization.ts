/**
 * One comment per `w:id`, because that is all the body can address.
 *
 * `w:commentReference`, `w:commentRangeStart` and `w:commentRangeEnd` name a
 * comment by its `w:id`, so two `w:comment` elements sharing an id make every
 * marker that names it ambiguous. Word opens such a package and resolves each
 * marker to the first definition, so folio keeps the first and drops the rest:
 * no marker can address a later one, and re-numbering it would invent a
 * comment nothing anchors. Microsoft's own conformance corpus ships a file
 * that does this.
 *
 * Reply links survive unchanged. `w15:paraIdParent` resolves to a comment id
 * before this runs, and that id still belongs to the definition that stayed.
 */

import {
  PARSE_WARNING_CODES,
  type PreservedMarkup,
} from "@stll/docx-core/model";

import type { Comment } from "../types/document";

/** The code this normalisation is reported under, owned here, not at the caller. */
export const DUPLICATE_COMMENT_ID_WARNING: "duplicate-comment-id" =
  PARSE_WARNING_CODES.duplicateCommentId;

export type NormalizeCommentIdsResult = {
  droppedDuplicateComments: number;
  /**
   * The list's other children, placed among the comments that stayed: a child
   * captured after a dropped duplicate moves down with the comments after it.
   */
  preserved: PreservedMarkup | undefined;
};

export const normalizeCommentIds = (
  comments: Comment[],
  preserved: PreservedMarkup | undefined,
): NormalizeCommentIdsResult => {
  const seen = new Set<number>();
  // keptBefore[position]: how many comments before `position` stayed.
  const keptBefore = [0];
  let kept = 0;
  for (const comment of comments) {
    if (!seen.has(comment.id)) {
      seen.add(comment.id);
      comments[kept] = comment;
      kept += 1;
    }
    keptBefore.push(kept);
  }
  const droppedDuplicateComments = comments.length - kept;
  comments.length = kept;
  return {
    droppedDuplicateComments,
    preserved:
      preserved?.children === undefined || droppedDuplicateComments === 0
        ? preserved
        : {
            ...preserved,
            children: preserved.children.map((child) => ({
              ...child,
              index: keptBefore.at(child.index) ?? kept,
            })),
          },
  };
};
