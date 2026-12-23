import type { EditorView } from "prosemirror-view";
/**
 * useTrackedChanges — Vue composable wrapping the framework-agnostic
 * extractTrackedChanges from core. Returns a computed result that
 * re-derives whenever the editor view's transaction count changes.
 */
import type { Ref } from "vue";

import type { CanonicalReviewEditor } from "@stll/folio-core/controller/canonicalReview";
import {
  extractTrackedChanges,
  type TrackedChangesResult,
} from "@stll/folio-core/prosemirror/utils/extractTrackedChanges";

import { useTrackedChangesFromState } from "./trackedChangesInternal";

export type { TrackedChangesResult };
export { extractTrackedChanges };
export type { TrackedChangeEntry } from "../utils/comments";

/**
 * Pass the editor view ref + a stateTick that bumps on every PM
 * transaction (the same tick the Toolbar listens to). The computed
 * re-runs whenever the tick advances. Lock verdicts require the canonical
 * editor as the third argument. Two-argument calls return the change list
 * without lock verdicts.
 */
export function useTrackedChanges(
  editorView: Ref<EditorView | null>,
  stateTick: Ref<number>,
  editor?: CanonicalReviewEditor,
) {
  return useTrackedChangesFromState(
    () => editorView.value?.state ?? null,
    stateTick,
    editor,
  );
}
