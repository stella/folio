import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "@stll/docx-core/ops";

import { commentThreads } from "../docx/commentThreads";
import type { Document, ParagraphContent } from "../types/document";

const hasPointMarkers = (nodes: readonly ParagraphContent[], id: number) => {
  const i = nodes.findIndex(
    (node) => node.type === "commentRangeStart" && node.id === id,
  );
  const end = nodes[i + 1],
    ref = nodes[i + 2];
  return (
    i >= 0 &&
    end?.type === "commentRangeEnd" &&
    end.id === id &&
    ref?.type === "commentReference" &&
    ref.id === id
  );
};

/**
 * The inverse of retiring a thread contains the paragraph AFTER deciding the
 * revision and BEFORE removing its markers. Reuse those markers only when they
 * are already a complete point at the same seam. Never infer a new position
 * from a nearby word or move an annotation between paragraphs. They restore
 * what the decision left before its batch settles, so they belong at the end
 * of that batch: a decision is one batch of one operation.
 */
export const decisionCommentPoints = (
  before: Document,
  commit: {
    document: Document;
    batches: readonly (readonly DocumentOp[])[];
  },
): DocumentOp[] | null => {
  const previous = before.package.document.comments ?? [];
  const surviving = new Set(
    commit.document.package.document.comments?.map((c) => c.id),
  );
  const lost = new Set(
    previous.filter((c) => !surviving.has(c.id)).map((c) => c.id),
  );
  if (lost.size === 0) return [];
  const ops = commit.batches.at(0) ?? [];
  const op = ops.at(0);
  if (
    commit.batches.length !== 1 ||
    ops.length !== 1 ||
    op?.type !== DOCUMENT_OP_TYPES.RESOLVE_REVISION ||
    op.story !== OP_STORIES.MAIN
  )
    return null;
  const selected = new Set(op.revisionIds);
  // A reply may repeat its parent's markers around the same text. Ignore those
  // markers for shape checking only. The inverse retains the complete thread.
  const replies = new Set(
    previous
      .filter((c) => c.parentId !== undefined && lost.has(c.id))
      .map((c) => c.id),
  );
  const rootsOnly = (nodes: readonly ParagraphContent[]) =>
    replies.size === 0
      ? nodes
      : nodes.filter(
          (node) =>
            !(
              (node.type === "commentRangeStart" ||
                node.type === "commentRangeEnd" ||
                node.type === "commentReference") &&
              replies.has(node.id)
            ),
        );

  const eligible = new Map<number, string>();
  for (const block of before.package.document.content) {
    if (block.type !== "paragraph" || block.paraId === undefined) continue;
    const nodes = rootsOnly(block.content);
    for (const [i, node] of nodes.entries()) {
      if (node.type !== "commentRangeStart" || !lost.has(node.id)) continue;
      const revision = nodes[i + 1],
        end = nodes[i + 2],
        ref = nodes[i + 3];
      if (
        revision?.type !==
          (op.decision === "accept" ? "deletion" : "insertion") ||
        !selected.has(revision.info.id) ||
        end?.type !== "commentRangeEnd" ||
        end.id !== node.id ||
        ref?.type !== "commentReference" ||
        ref.id !== node.id ||
        eligible.has(node.id)
      )
        return null;
      eligible.set(node.id, block.paraId);
    }
  }
  if (eligible.size === 0) return null;
  const edit = applyDocumentOps(before, ops);
  if (edit.isErr()) return null;
  const restore: DocumentOp[] = [];
  for (const step of edit.value.inverse) {
    if (step.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE) continue;
    const { records, anchors, boundaries } = step.state;
    const anchor = anchors.at(0);
    if (
      anchors.length !== 1 ||
      anchor?.story !== OP_STORIES.MAIN ||
      (boundaries?.length ?? 0) > 0 ||
      step.expected.records.length !== 0
    )
      return null;
    const roots = records.filter(
      ({ comment }) => comment.parentId === undefined,
    );
    const root = roots.at(0)?.comment;
    if (
      roots.length !== 1 ||
      !root ||
      root.anchorKind !== "range" ||
      eligible.get(root.id) !== anchor.blockId ||
      !hasPointMarkers(rootsOnly(anchor.content), root.id)
    )
      return null;
    const { threadIdOf } = commentThreads(
      records.map(({ comment }) => comment),
    );
    for (const { comment } of records)
      if (
        comment.suggestionId !== undefined ||
        threadIdOf(comment.id) !== root.id ||
        !lost.delete(comment.id)
      )
        return null;
    const point = { ...root, anchorKind: "point" as const };
    restore.push({
      ...step,
      state: {
        ...step.state,
        records: records.map((record) =>
          record.comment === root
            ? { index: record.index, comment: point }
            : record,
        ),
      },
    });
  }
  return lost.size === 0 ? restore : null;
};
