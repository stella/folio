import { dispatchDocumentEdit } from "@stll/folio-core/prosemirror/documentEdit";

export const select = (view, selection) =>
  view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
export const mark = (state, view) =>
  view.dispatch(state.tr.setMeta("folio", true).setStoredMarks(null));
export const empty = (view) => view.dispatch(view.state.tr);
export const owned = (view) =>
  dispatchDocumentEdit(view, view.state.tr.insertText("x"), "insertSymbol");
