import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";

/** What a view's command owner made of a command it took. */
export type EditorCommandDecision =
  | { type: "ran"; result: boolean }
  | { type: "refused"; reason: CanonicalRefusalGround };

/** An owner takes a command, or returns undefined to let it run as it is. */
type EditorCommandOwner = (
  command: Command,
) => EditorCommandDecision | undefined;

const owners = new WeakMap<EditorView, EditorCommandOwner>();

/** The view's controller owns canonical command interpretation. */
export const registerEditorCommandOwner = (
  view: EditorView,
  execute: EditorCommandOwner,
) => {
  owners.set(view, execute);
  return (): void => {
    owners.delete(view);
  };
};

export const hasEditorCommandOwner = (view: EditorView): boolean =>
  owners.has(view);

/** The owner's decision on a command, or undefined when none takes it. */
export const decideEditorCommand = (
  view: EditorView,
  command: Command,
): EditorCommandDecision | undefined => owners.get(view)?.(command);

const succeeded = (decision: EditorCommandDecision): boolean =>
  decision.type === "ran" && decision.result;

/** Keep commands on their selected view; a handled refusal must not fall through. */
export const executeEditorCommand = (
  view: EditorView,
  command: Command,
): boolean => {
  const decision = owners.get(view)?.(command);
  if (decision !== undefined) return succeeded(decision);
  return command(view.state, (transaction) => view.dispatch(transaction), view);
};

/** Legacy command chains stop at the first owner decision, including refusal. */
export const executeFirstEditorCommand = (
  view: EditorView,
  commands: readonly Command[],
): boolean => {
  for (const command of commands) {
    const decision = owners.get(view)?.(command);
    if (decision !== undefined) return succeeded(decision);
    if (command(view.state, (transaction) => view.dispatch(transaction), view))
      return true;
  }
  return false;
};
