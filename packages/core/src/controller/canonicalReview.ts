import type { EditorState } from "prosemirror-state";
import { CellSelection, TableMap } from "prosemirror-tables";

import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";

import {
  getTrackedChangeGroupIdsFromDoc,
  getTrackedChangeGroupsForIds,
  getTrackedChangesFromDoc,
} from "../ai-edits/read";
import {
  CANONICAL_ADMISSION,
  hasLockedControls,
} from "../canonical/canonicalLockGuard";
import { canonicalRevisionLocks } from "../canonical/canonicalRevisionLocks";
import { isTableCellMergeRevisionContinuation } from "../docx/tableParser";
import { expectTableCellAttrs } from "../prosemirror/attrs";
import { findChangeAtPosition } from "../prosemirror/projectionReview";
import { findAIEditRevisionRange } from "../prosemirror/revisionRangeQueries";
import { getTableCellMergeChange } from "../prosemirror/tableCellMergeRevision";
import { readModel } from "../types/documentModel";
import type { FolioEditor } from "./folioEditor";

export type ReviewRange = { from: number; to: number };

const revisionIdsAtRange = (
  state: EditorState,
  selection: ReviewRange,
): number[] => {
  const { doc } = state;
  const cells = selection instanceof CellSelection;
  const caret = !cells && selection.from === selection.to;
  const hits = cells
    ? selection.ranges.map((r) => ({ from: r.$from.pos, to: r.$to.pos }))
    : [findChangeAtPosition(state, selection.from, selection.to)];
  const ids = new Set<number>();
  const mergeIds = new Set<number>();
  for (const change of getTrackedChangesFromDoc(state.doc)) {
    const groupIds = getTrackedChangeGroupIdsFromDoc(state.doc, change.id);
    const range = findAIEditRevisionRange(state, groupIds);
    if (!range) continue;
    const intersects = hits.some(({ from, to }) =>
      from === to
        ? range.from <= from && range.to >= to
        : range.from < to && range.to > from,
    );
    if (!intersects) continue;
    for (const id of groupIds) {
      ids.add(id);
      if (change.type === "cellMerged") mergeIds.add(id);
    }
  }
  if (!mergeIds.size) return [...ids];
  // Keep the mark's choice of side at shared edges, including revisions
  // that span several cells. A bare merge keeps its existing target.
  if (caret)
    return ids.size === mergeIds.size
      ? [...ids]
      : [...ids].filter((id) => !mergeIds.has(id));

  // Follow physical cells, since a split may reuse one revision id.
  type Group = { members: number[]; covered: boolean };
  const ends = new Map<string, Group>();
  doc.descendants((node, from) => {
    if (node.type.name !== "tableCell" && node.type.name !== "tableHeader")
      return;
    const attrs = expectTableCellAttrs(node);
    const marker = attrs.cellMarker;
    if (marker?.kind !== "merge") return;
    const cell = doc.resolve(from);
    const start = cell.start(-1);
    const rect = TableMap.get(cell.node(-1)).findCell(from - start);
    const { revisionId, author, date } = marker.info;
    const key = JSON.stringify([start, rect.left, rect.right, author, date]);
    const continuation =
      isTableCellMergeRevisionContinuation(marker.verticalMerge) ||
      isTableCellMergeRevisionContinuation(marker.verticalMergeOriginal);
    const above = continuation ? ends.get(key + rect.top) : undefined;
    const group: Group = above ?? { members: [], covered: true };
    group.members.push(revisionId);
    // Empty continuations can share the restart cell's projection.
    const hidden = attrs._docxVMergeContinuationCells;
    if (Array.isArray(hidden))
      for (const value of hidden) {
        const merge = getTableCellMergeChange(value);
        if (merge) group.members.push(merge.info.id);
      }
    group.covered &&= hits.some(
      (r) => r.from <= from + 2 && r.to >= from + node.nodeSize - 2,
    );
    ends.set(key + rect.bottom, group);
  });
  for (const group of ends.values())
    if (!group.covered) for (const id of group.members) ids.delete(id);
  return [...ids];
};

export type CanonicalReviewEditor = Pick<
  FolioEditor,
  "getCanonicalStoryProjection" | "getDocument"
>;

type CanonicalReviewLockOptions = {
  editor: CanonicalReviewEditor | null | undefined;
  state: EditorState;
  story: OpStory;
  target:
    | { type: "range"; selection: ReviewRange }
    | { type: "revisions"; ids: readonly number[] };
};

type HeldReviewRevisionIds = Record<"accept" | "reject", ReadonlySet<number>>;

const NO_HELD_REVISIONS: HeldReviewRevisionIds = {
  accept: new Set(),
  reject: new Set(),
};

/** Predict the session's lock decision for the groups its review will settle. */
export const canonicalReviewHeldRevisionIds = ({
  editor,
  state,
  story,
  target,
}: CanonicalReviewLockOptions): HeldReviewRevisionIds => {
  if (!editor?.getCanonicalStoryProjection(OP_STORIES.MAIN))
    return NO_HELD_REVISIONS;
  const model = editor.getDocument();
  if (!model) return NO_HELD_REVISIONS;
  const document = readModel(model);
  if (!hasLockedControls(document)) return NO_HELD_REVISIONS;
  const ids =
    target.type === "range"
      ? revisionIdsAtRange(state, target.selection)
      : target.ids;
  const groups = getTrackedChangeGroupsForIds(state.doc, ids);
  const heldIds = (decision: "accept" | "reject") =>
    new Set(
      canonicalRevisionLocks({
        document,
        story,
        groups,
        decision,
        admission: CANONICAL_ADMISSION.edit,
      }).held.flatMap((group) => group.ids),
    );
  return { accept: heldIds("accept"), reject: heldIds("reject") };
};

type ResolveCanonicalReviewRangeOptions = {
  editor:
    | Pick<
        FolioEditor,
        "getCanonicalDocument" | "getState" | "resolveCanonicalRevisions"
      >
    | null
    | undefined;
  resolution: "accept" | "reject";
} & (ReviewRange | { selection: ReviewRange });

/** Null when the editor holds no canonical session, which leaves the review as it is. */
export const resolveCanonicalReviewRange = (
  options: ResolveCanonicalReviewRangeOptions,
): boolean | null => {
  const { editor, resolution } = options;
  const selection = "selection" in options ? options.selection : options;
  if (!editor?.getCanonicalDocument()) return null;
  const state = editor.getState();
  if (!state) return false;
  const ids = revisionIdsAtRange(state, selection);
  return ids.length > 0 && editor.resolveCanonicalRevisions(ids, resolution);
};
