export const insertSymbol = (view, symbol) => {
  view.dispatch(view.state.tr.insertText(symbol));
};
export const fromVariable = (view) => {
  const tr = view.state.tr;
  view.dispatch(tr);
};
export const stepAfterSelection = (view, selection) =>
  view.dispatch(view.state.tr.setSelection(selection).insertText("x"));
export const passedThrough = (api, tr) => api.dispatch(tr);
export const optional = (view) => view?.dispatch(view.state.tr.delete(1, 2));
export const builtElsewhere = (view, plan) =>
  view.dispatch(plan.tr.setMeta("folio", true));
