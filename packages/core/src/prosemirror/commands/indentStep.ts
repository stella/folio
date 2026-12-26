import type { Command, EditorState } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { executeEditorCommand } from "../executeEditorCommand";
import { type IndentStepDirection, tabKeyAction } from "../paragraphIndentStep";
import {
  decreaseIndent,
  decreaseListLevel,
  increaseIndent,
  increaseListLevel,
} from "./paragraph";

/**
 * The registry command Increase or Decrease Indent runs at a selection. A
 * selection holding a list paragraph is the list's, by the rule Tab follows;
 * any other steps the left indent. The choice reads the selection, not the
 * list command's result: a list already at its deepest level must not take a
 * paragraph indent instead.
 */
export const indentStepCommand = (
  state: EditorState,
  direction: IndentStepDirection,
): Command => {
  const inList = tabKeyAction(state, direction).kind === "list";
  if (direction === "increase")
    return inList ? increaseListLevel : increaseIndent();
  return inList ? decreaseListLevel : decreaseIndent();
};

/** Run Increase or Decrease Indent through the view's command owner. */
export const applyIndentStep = (
  view: EditorView,
  direction: IndentStepDirection,
): boolean =>
  executeEditorCommand(view, indentStepCommand(view.state, direction));
