import type { Slice } from "prosemirror-model";
import type { EditorView } from "prosemirror-view";

import type { DocumentEditOutcome } from "./documentEdit";

/** Async clipboard reads resolve against the current owning session and selection. */
const handlers = new WeakMap<
  EditorView,
  (slice: Slice, plain: boolean) => DocumentEditOutcome
>();

export const registerClipboardIntentHandler = (
  view: EditorView,
  handler: (slice: Slice, plain: boolean) => DocumentEditOutcome,
): void => {
  handlers.set(view, handler);
};

/** Paste through the session owning `view`; undefined when none owns it. */
export const dispatchClipboardIntent = (
  view: EditorView,
  slice: Slice,
): DocumentEditOutcome | undefined => handlers.get(view)?.(slice, true);
