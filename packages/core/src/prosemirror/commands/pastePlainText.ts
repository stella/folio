/**
 * Paste without formatting
 *
 * Inserts clipboard text as unformatted paragraphs, dropping every source mark
 * (bold, colour, font, links) so the pasted text takes on the destination
 * paragraph's own style. This is the "paste without formatting" escape hatch,
 * distinct from the default rich paste that preserves source formatting.
 */

import { Fragment, Slice } from "prosemirror-model";
import type { Schema } from "prosemirror-model";
import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { DOCUMENT_EDIT_KIND } from "../../types/documentEditKind";
import { dispatchClipboardIntent } from "../clipboardIntent";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
} from "../documentEdit";
import { pasteAsSuggestion } from "../suggestionCommands";

const PARAGRAPH_BREAK = /(?:\r\n?|\n)+/;

/**
 * Dispatched on the editor view DOM when the clipboard read behind a
 * "paste without formatting" keystroke fails (e.g. clipboard-read permission
 * denied). The command owns no UI, so the host shell listens for this bubbling
 * event and decides how to surface it (toast, telemetry, or no-op) rather than
 * the keystroke silently doing nothing.
 */
export const CLIPBOARD_READ_ERROR_EVENT = "folio:clipboard-read-error";

/**
 * Build a mark-free slice from plain text, one paragraph per run of newlines.
 *
 * Pure and DOM-free so it is unit-testable and reusable from both the keymap
 * command and the context menu. The slice is opened at both ends
 * ({@link Slice.maxOpen}) so its first and last paragraphs merge into the
 * surrounding block on {@link Transaction.replaceSelection}, matching how the
 * editor's default text paste flows into the current line.
 */
export function buildPlainTextSlice(text: string, schema: Schema): Slice {
  const paragraphType = schema.nodes["paragraph"];
  if (!paragraphType) {
    // No paragraph node (e.g. an inline-only schema): fall back to flat text.
    return text
      ? new Slice(Fragment.from(schema.text(text)), 0, 0)
      : Slice.empty;
  }

  const paragraphs = text
    .split(PARAGRAPH_BREAK)
    .map((block) =>
      paragraphType.create(null, block ? schema.text(block) : null),
    );

  return Slice.maxOpen(Fragment.fromArray(paragraphs));
}

/**
 * Put plain text in place of the selection: through the session that owns the
 * view, or as a suggestion when suggesting, as a paste from the keyboard is.
 */
export const pastePlainTextSlice = (
  view: EditorView,
  slice: Slice,
): DocumentEditOutcome => {
  const owned = dispatchClipboardIntent(
    view,
    slice,
    DOCUMENT_EDIT_KIND.plainTextPaste,
  );
  if (owned !== undefined) return owned;
  // Only an editor without a session suggests through its own mode plugin,
  // which dispatches the suggestion itself.
  if (pasteAsSuggestion(view, slice)) return { type: "applied" };
  return dispatchDocumentEdit(
    view,
    view.state.tr
      .replaceSelection(slice)
      .scrollIntoView()
      .setMeta("paste", true)
      .setMeta("uiEvent", "paste"),
    DOCUMENT_EDIT_KIND.plainTextPaste,
  );
};

/**
 * Read the clipboard and insert it as unformatted text at the current selection.
 *
 * Dry-runnable per the ProseMirror command convention: applicability does not
 * depend on the (asynchronously read) clipboard contents, so the command is
 * "available" whenever the runtime exposes a clipboard reader. A probe with no
 * `dispatch` (menus/toolbars) returns `true` without touching the clipboard or
 * the document. Only when `dispatch` is provided does it read the clipboard and
 * insert; it then returns `true` (claiming the key) so the browser's own
 * "paste without formatting" shortcut does not also fire. A failed read (denied
 * permission, unsupported) is surfaced to the host via a
 * {@link CLIPBOARD_READ_ERROR_EVENT} on the view DOM so the keystroke is never a
 * silent no-op.
 */
export const pasteWithoutFormatting: Command = (state, dispatch, view) => {
  if (typeof navigator === "undefined" || !navigator.clipboard?.readText) {
    return false;
  }
  // Dry run: report availability without side effects.
  if (!dispatch) {
    return true;
  }
  // Executing needs the view so the async clipboard result dispatches against
  // fresh state once it resolves; a captured stale state would misplace it.
  if (!view) {
    return false;
  }

  const { schema } = state;
  void navigator.clipboard
    .readText()
    .then((text) => {
      // The clipboard read is async: the editor may have been torn down while
      // it was in flight, so re-check before dispatching against a dead view.
      if (!text || view.isDestroyed) {
        return undefined;
      }
      pastePlainTextSlice(view, buildPlainTextSlice(text, schema));
      return undefined;
    })
    .catch((error: unknown) => {
      // Surface the failure to the shell instead of swallowing it; guard the
      // constructor so importing this module stays safe in non-DOM contexts.
      if (typeof CustomEvent === "function" && !view.isDestroyed) {
        view.dom.dispatchEvent(
          new CustomEvent(CLIPBOARD_READ_ERROR_EVENT, {
            detail: { error },
            bubbles: true,
          }),
        );
      }
      return undefined;
    });

  return true;
};
