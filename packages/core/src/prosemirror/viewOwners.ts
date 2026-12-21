import type { Slice } from "prosemirror-model";
import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { PasteEdit } from "./clipboardIntent";
import type { DocumentEditOutcome } from "./documentEdit";
import type { EditorCommandDecision } from "./executeEditorCommand";

/**
 * How a view's session takes its edits: the commands run in it and the
 * clipboard pastes made into it. Either returns undefined where no session
 * owns the view, and the edit then meets the view's gate.
 */
export type ViewOwners = {
  command: (command: Command) => EditorCommandDecision | undefined;
  clipboard: (slice: Slice, edit: PasteEdit) => DocumentEditOutcome | undefined;
};

const owners = new WeakMap<EditorView, ViewOwners>();

/** A view takes both owners in one call, so it never holds one alone. */
export const registerViewOwners = (
  view: EditorView,
  viewOwners: ViewOwners,
): (() => void) => {
  owners.set(view, viewOwners);
  return () => {
    owners.delete(view);
  };
};

export const viewOwnersOf = (view: EditorView): ViewOwners | undefined =>
  owners.get(view);
