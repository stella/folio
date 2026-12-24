import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";

import { isAnnotationMarkerNode } from "../prosemirror/annotationMarkers";
import { isZeroWidthAnchor } from "../prosemirror/zeroWidthAnchors";
import {
  commentAnchorIdsForNode,
  isCommentAnchorCarrier,
} from "./comment-lifecycle";
import { comparisonApplying } from "./note-references";
import type {
  FolioAIEditAppliedOperation,
  FolioAIEditOperation,
} from "./types";

const deletionOperations: ReadonlySet<FolioAIEditOperation["type"]> = new Set([
  "deleteBlock",
  "deleteNote",
  "deleteTable",
  "deleteTableRow",
  "deleteTableColumn",
  "replaceBlock",
  "replaceInBlock",
  "replaceRange",
  "splitBlock",
]);

type Deletion = { owner: string | undefined };
// Null means coverage survives or belongs to more than one operation.
type AnchorCoverage = Map<number, string | null>;

const objectAttr = (value: unknown, key: string): unknown =>
  typeof value === "object" && value !== null
    ? Reflect.get(value, key)
    : undefined;

const deletedCell = (node: PMNode): unknown => {
  const marker: unknown = node.attrs["cellMarker"];
  return objectAttr(marker, "kind") === "del"
    ? objectAttr(marker, "info")
    : undefined;
};

const deletedParagraphMark = (node: PMNode): unknown => {
  const marker: unknown = node.attrs["pPrMark"];
  return objectAttr(marker, "kind") === "del"
    ? objectAttr(marker, "info")
    : undefined;
};

type TextSpan = { from: number; to: number };

/** An inline node whose comment marks say what text a comment covers. */
const coversText = (node: PMNode): boolean =>
  node.isInline && !isZeroWidthAnchor(node) && !isAnnotationMarkerNode(node);

type RetiredCommentReceiptsOptions = {
  before: Pick<EditorState, "doc">;
  after: PMNode;
  applied: readonly FolioAIEditAppliedOperation[];
  operations: readonly Pick<FolioAIEditOperation, "id" | "type">[];
  /** Canonical inline changes can relocate markers before later steps run. */
  sourceRanges?: ReadonlyMap<string, readonly TextSpan[]>;
  /** Anchors in the accepted story on either side of the batch. */
  acceptedCommentIds: (side: "before" | "after") => ReadonlySet<number> | null;
};

const candidatesOf = (coverage: AnchorCoverage) =>
  [...coverage].flatMap(([commentId, owner]) =>
    owner === null ? [] : [{ commentId, owner }],
  );

/** Report full anchor removal only where one operation owns the deletion. */
export const addRetiredCommentReceipts = ({
  before,
  after,
  applied,
  operations,
  sourceRanges,
  acceptedCommentIds,
}: RetiredCommentReceiptsOptions): void => {
  if (comparisonApplying() || before.doc === after) return;
  const deletions = new Set(
    operations
      .filter(({ type }) => deletionOperations.has(type))
      .map(({ id }) => id),
  );
  const byRevision = new Map<number, string>();
  // A deletion that folds into an earlier one has no revision of its own,
  // even when the same replacement records a new insertion. Its source
  // ranges prove which original words it took.
  const sourceRangeOwners: string[] = [];
  for (const { id, revisionIds = [] } of applied) {
    if (!deletions.has(id)) continue;
    if (sourceRanges?.has(id) === true) sourceRangeOwners.push(id);
    for (const revisionId of revisionIds) byRevision.set(revisionId, id);
  }
  if (byRevision.size === 0 && sourceRangeOwners.length === 0) return;
  const from = before.doc.content.findDiffStart(after.content);
  if (from === null) return;
  const changedEnd = before.doc.content.findDiffEnd(after.content);
  if (changedEnd === null) return;
  // Taking back the author's own insertion can remove the last visible
  // marked word outright. The changed interval in the result is then empty.
  const touchesAnchor = (doc: PMNode, to: number) => {
    let touched = false;
    doc.nodesBetween(from, Math.max(from, to), (node) => {
      touched ||=
        node.type.name === "commentReference" ||
        node.marks.some(({ type }) => type.name === "comment");
      return !touched;
    });
    return touched;
  };
  if (
    !touchesAnchor(after, changedEnd.b) &&
    !touchesAnchor(before.doc, changedEnd.a)
  )
    return;

  const coverage: AnchorCoverage = new Map();
  const points: AnchorCoverage = new Map();
  // Comments whose ranged text the result holds, deleted or not.
  const ranged = new Set<number>();
  const recordCoverage = (
    anchors: AnchorCoverage,
    commentId: number,
    deletion: Deletion | undefined,
  ) => {
    const previous = anchors.get(commentId);
    if (previous === null) return;
    if (deletion === undefined) {
      anchors.set(commentId, null);
      return;
    }
    const { owner } = deletion;
    if (owner === undefined) return;
    anchors.set(
      commentId,
      previous === undefined || previous === owner ? owner : null,
    );
  };
  const deletionOf = (revisionId: unknown): Deletion => ({
    owner:
      typeof revisionId === "number" ? byRevision.get(revisionId) : undefined,
  });
  const visit = (
    node: PMNode,
    ancestorDeletion: Deletion | undefined,
    pointDeletion: Deletion | undefined,
  ): void => {
    const revision: unknown =
      node.type.name === "tableRow" ? node.attrs["trDel"] : deletedCell(node);
    const structure =
      ancestorDeletion ??
      (revision == null
        ? undefined
        : deletionOf(objectAttr(revision, "revisionId")));
    // A paragraph-mark deletion supplies ownership for point references.
    const paragraphMark = deletedParagraphMark(node);
    const point =
      structure ??
      pointDeletion ??
      (paragraphMark === undefined
        ? undefined
        : deletionOf(objectAttr(paragraphMark, "id")));
    if (node.type.name === "commentReference") {
      for (const commentId of commentAnchorIdsForNode(node))
        recordCoverage(points, commentId, point);
    } else if (coversText(node)) {
      const mark = node.marks.find(({ type }) => type.name === "deletion");
      const deletion =
        structure ??
        (mark === undefined ? undefined : deletionOf(mark.attrs["revisionId"]));
      for (const comment of node.marks) {
        if (comment.type.name !== "comment") continue;
        const id: unknown = comment.attrs["commentId"];
        if (typeof id !== "number") continue;
        ranged.add(id);
        recordCoverage(coverage, id, deletion);
      }
    }
    node.forEach((child) => visit(child, structure, point));
  };
  visit(after, undefined, undefined);

  const candidates = candidatesOf(coverage);
  // Every ranged word is deleted by no revision of this batch: a folded
  // deletion may own it, checked against its source ranges below.
  const foldedComments = new Set(
    [...ranged].filter((commentId) => !coverage.has(commentId)),
  );
  for (const commentId of foldedComments)
    for (const owner of sourceRangeOwners)
      candidates.push({ commentId, owner });
  const possiblePoints = candidatesOf(points).filter(
    ({ commentId }) => !coverage.has(commentId),
  );
  if (possiblePoints.length > 0) {
    // Ranged content under a comment's mark; annotation markers, as in the
    // coverage above, cover nothing.
    const rangedBefore = new Set<number>();
    before.doc.descendants((node) => {
      if (isCommentAnchorCarrier(node)) {
        if (node.type.name !== "commentReference")
          for (const id of commentAnchorIdsForNode(node)) rangedBefore.add(id);
      } else if (node.isInline && !isAnnotationMarkerNode(node))
        for (const mark of node.marks) {
          const id: unknown = mark.attrs["commentId"];
          if (mark.type.name === "comment" && typeof id === "number")
            rangedBefore.add(id);
        }
      return true;
    });
    for (const candidate of possiblePoints)
      if (!rangedBefore.has(candidate.commentId)) candidates.push(candidate);
  }
  if (candidates.length === 0) return;

  // Canonical replacement can relocate the marker onto a later revision.
  // Require that revision's operation to cover the original visible anchor.
  const originalCoverage = new Map<number, TextSpan[]>();
  if (
    sourceRanges !== undefined &&
    candidates.some(({ owner }) => sourceRanges.has(owner))
  ) {
    const inspected = new Set(candidates.map(({ commentId }) => commentId));
    before.doc.descendants((node, position) => {
      if (
        !coversText(node) ||
        node.marks.some(({ type }) => type.name === "deletion")
      )
        return true;
      for (const id of commentAnchorIdsForNode(node)) {
        if (!inspected.has(id)) continue;
        const span = { from: position, to: position + node.nodeSize };
        const earlier = originalCoverage.get(id);
        if (earlier === undefined) originalCoverage.set(id, [span]);
        else earlier.push(span);
      }
      return true;
    });
  }
  const ownsOriginalCoverage = (commentId: number, owner: string): boolean => {
    const ranges = sourceRanges?.get(owner);
    if (ranges === undefined) return true;
    const originalSpans = originalCoverage.get(commentId);
    if (originalSpans === undefined) return false;
    let rangeIndex = 0;
    for (const { from: start, to: end } of originalSpans) {
      let range = ranges.at(rangeIndex);
      while (range !== undefined && range.to <= start)
        range = ranges.at(++rangeIndex);
      if (range === undefined || range.from > start || range.to < end)
        return false;
    }
    return true;
  };

  const covering = candidates.filter(({ commentId, owner }) =>
    ownsOriginalCoverage(commentId, owner),
  );
  // A comment two folded deletions cover belongs to neither alone.
  const owned = covering.filter(
    ({ commentId }) =>
      !foldedComments.has(commentId) ||
      covering.filter((candidate) => candidate.commentId === commentId)
        .length === 1,
  );
  if (owned.length === 0) return;
  const originallyAccepted = acceptedCommentIds("before");
  const finallyAccepted = acceptedCommentIds("after");
  if (originallyAccepted === null || finallyAccepted === null) return;

  const byOperation = new Map<string, number[]>();
  for (const { commentId, owner } of owned) {
    if (!originallyAccepted.has(commentId) || finallyAccepted.has(commentId))
      continue;
    const ids = byOperation.get(owner);
    if (ids === undefined) byOperation.set(owner, [commentId]);
    else ids.push(commentId);
  }
  // An operation may already have retired comments outright.
  for (const entry of applied) {
    const ids = byOperation.get(entry.id);
    if (ids !== undefined)
      entry.retiredCommentIds = [
        ...new Set([...(entry.retiredCommentIds ?? []), ...ids]),
      ].sort((a, b) => a - b);
  }
};
