import type { EditorView } from "prosemirror-view";

import { DOCUMENT_EDIT_KIND } from "../../types/documentEditKind";
import { type DocumentEditOutcome, executeDocumentEdit } from "../documentEdit";
import { replaceRangeText } from "./replaceRangeText";

/** Put a symbol in place of the selection, as typing it would. */
export const replaceSelectionWithSymbol = (
  view: EditorView,
  symbol: string,
): DocumentEditOutcome => {
  const { from, to } = view.state.selection;
  return executeDocumentEdit(
    view,
    DOCUMENT_EDIT_KIND.insertSymbol,
    replaceRangeText({ from, to, text: symbol }),
  );
};
