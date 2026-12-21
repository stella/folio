import type { Slice } from "prosemirror-model";
import type { EditorView } from "prosemirror-view";

import type { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import type { DocumentEditOutcome } from "./documentEdit";

/** The edits a session takes as a paste of a slice. */
export type PasteEdit =
  | typeof DOCUMENT_EDIT_KIND.plainTextPaste
  | typeof DOCUMENT_EDIT_KIND.insertPicture;

/** Whether a paste reads its slice as plain text. */
export const PASTE_READS_PLAIN: {
  readonly plainTextPaste: true;
  readonly insertPicture: false;
} = {
  plainTextPaste: true,
  insertPicture: false,
} as const satisfies Record<PasteEdit, boolean>;

type ClipboardIntentHandler = (
  slice: Slice,
  edit: PasteEdit,
) => DocumentEditOutcome;

/** Async clipboard reads resolve against the current owning session and selection. */
const handlers = new WeakMap<EditorView, ClipboardIntentHandler>();

export const registerClipboardIntentHandler = (
  view: EditorView,
  handler: ClipboardIntentHandler,
): void => {
  handlers.set(view, handler);
};

/** Paste through the session owning `view`; undefined when none owns it. */
export const dispatchClipboardIntent = (
  view: EditorView,
  slice: Slice,
  edit: PasteEdit,
): DocumentEditOutcome | undefined => handlers.get(view)?.(slice, edit);
