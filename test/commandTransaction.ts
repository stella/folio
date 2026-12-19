import type { Command, EditorState, Transaction } from "prosemirror-state";

/**
 * Runs `command` on `state` and keeps the last transaction it dispatches. A
 * variable assigned inside the dispatch callback instead reads as `never`
 * afterwards: the compiler does not see the callback run.
 */
export const runCommand = (command: Command, state: EditorState) => {
  const dispatched: Transaction[] = [];
  const applied = command(state, (transaction) => {
    dispatched.push(transaction);
  });
  return { applied, transaction: dispatched.at(-1) };
};
