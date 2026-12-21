import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";
import { viewOwnersOf } from "./viewOwners";

/** What a view's command owner made of a command it took. */
export type EditorCommandDecision =
  | { type: "ran"; result: boolean }
  | { type: "refused"; reason: CanonicalRefusalGround };

export const hasEditorCommandOwner = (view: EditorView): boolean =>
  viewOwnersOf(view) !== undefined;

/** The owner's decision on a command, or undefined when none takes it. */
export const decideEditorCommand = (
  view: EditorView,
  command: Command,
): EditorCommandDecision | undefined => viewOwnersOf(view)?.command(command);

const succeeded = (decision: EditorCommandDecision): boolean =>
  decision.type === "ran" && decision.result;

/** Keep commands on their selected view; a handled refusal must not fall through. */
export const executeEditorCommand = (
  view: EditorView,
  command: Command,
): boolean => {
  const decision = viewOwnersOf(view)?.command(command);
  if (decision !== undefined) return succeeded(decision);
  return command(view.state, (transaction) => view.dispatch(transaction), view);
};

/** Legacy command chains stop at the first owner decision, including refusal. */
export const executeFirstEditorCommand = (
  view: EditorView,
  commands: readonly Command[],
): boolean => {
  for (const command of commands) {
    const decision = viewOwnersOf(view)?.command(command);
    if (decision !== undefined) return succeeded(decision);
    if (command(view.state, (transaction) => view.dispatch(transaction), view))
      return true;
  }
  return false;
};
