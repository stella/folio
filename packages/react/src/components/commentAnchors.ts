import type { EditorState, TextSelection } from "prosemirror-state";

/** Only toolbar blur may restore a collapsed body selection. */
export function toolbarSelectionToRestore(
  state: EditorState,
  saved: TextSelection | null,
  wasFocused: boolean,
): TextSelection | null {
  return !wasFocused && state.selection.empty && saved?.$from.doc === state.doc
    ? saved
    : null;
}
