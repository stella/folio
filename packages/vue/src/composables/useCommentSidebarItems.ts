/**
 * Vue port of packages/react/src/hooks/useCommentSidebarItems.tsx.
 *
 * Returns a flat list of sidebar items derived from comments + tracked
 * changes. Items here carry just the data + anchor info; rendering is
 * left to the consumer (UnifiedSidebar.vue picks the right Vue
 * component per item kind). React's hook returns ReactSidebarItem with
 * a `render: (props) => ReactNode` closure baked in; Vue avoids that
 * because SFCs render via `<component :is="...">`-style dispatch.
 */
import { computed, type ComputedRef, type Ref } from "vue";

import { commentThreads } from "@stll/folio-core/docx/commentThreads";
import type { Comment } from "@stll/folio-core/types/content";

import { revisionIdsOf } from "../utils/comments";
import type { TrackedChangeEntry } from "./useTrackedChanges";

export type CommentSidebarItem = {
  id: string;
  anchorPos: number;
  anchorKey?: string;
  priority?: number;
  isTemporary?: boolean;
  fixedY?: number;
  estimatedHeight?: number;
  kind: "add-comment" | "comment" | "tracked-change";
  comment?: Comment;
  replies?: readonly Comment[];
  change?: TrackedChangeEntry;
};

export type UseCommentSidebarItemsOptions = {
  comments: Ref<Comment[]>;
  trackedChanges: Ref<TrackedChangeEntry[]>;
  showResolved?: Ref<boolean>;
  isAddingComment?: Ref<boolean>;
  addCommentYPosition?: Ref<number | null>;
};

export function useCommentSidebarItems({
  comments,
  trackedChanges,
  showResolved,
  isAddingComment,
  addCommentYPosition,
}: UseCommentSidebarItemsOptions): ComputedRef<CommentSidebarItem[]> {
  return computed<CommentSidebarItem[]>(() => {
    const items: CommentSidebarItem[] = [];

    if (isAddingComment?.value && addCommentYPosition?.value != null) {
      items.push({
        id: "new-comment-input",
        anchorPos: 0,
        fixedY: addCommentYPosition.value,
        priority: -1000,
        isTemporary: true,
        estimatedHeight: 120,
        kind: "add-comment",
      });
    }

    const { roots, repliesByThread, threadIdOf } = commentThreads(
      comments.value,
    );

    for (const comment of roots) {
      if (comment.done && !showResolved?.value) continue;
      items.push({
        id: `comment-${comment.id}`,
        anchorPos: 0,
        anchorKey: `comment-${comment.id}`,
        priority: 0,
        estimatedHeight: comment.done ? 28 : 80,
        kind: "comment",
        comment,
        replies: repliesByThread.get(comment.id) ?? [],
      });
    }

    // Comment and revision ids may coincide: a thread that has a root comment
    // belongs to that comment's card.
    const rootIds = new Set(roots.map(({ id }) => id));
    trackedChanges.value.forEach((change, idx) => {
      const revisionIds = new Set(revisionIdsOf(change));
      // Replies thread under the change by any revision id its card stands for
      // (set in useCommentManagement.handleTrackedChangeReply), mirroring
      // React's useCommentSidebarItems.tsx.
      items.push({
        id: `tc-${change.revisionId}-${idx}`,
        anchorPos: change.from,
        anchorKey: `revision-${change.revisionId}`,
        priority: 1,
        estimatedHeight: 80,
        kind: "tracked-change",
        change,
        replies: comments.value.filter(({ id }) => {
          const threadId = threadIdOf(id);
          return (
            threadId !== undefined &&
            revisionIds.has(threadId) &&
            !rootIds.has(threadId)
          );
        }),
      });
    });

    return items;
  });
}
