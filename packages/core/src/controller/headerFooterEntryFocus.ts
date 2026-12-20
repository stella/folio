import type { EditorView } from "prosemirror-view";

const ENTRY_FRAMES = 30;

// The view may mount late. During the first repaint the body can also take
// focus back, but a toolbar or a different editor owns its own focus.
export function focusHeaderFooterOnEntry(getView: () => EditorView | null) {
  let remaining = ENTRY_FRAMES;
  let entered = false;
  const tick = () => {
    const view = getView();
    if (view) {
      if (!view.editable || view.isDestroyed) return;
      if (!view.hasFocus()) {
        const doc = view.dom.ownerDocument;
        const active = doc.activeElement;
        const editor = view.dom.closest(".paged-editor");
        const body = active?.closest(".paged-editor__hidden-pm");
        if (active && active !== doc.body && (!body || !editor?.contains(body)))
          return;
        if (entered && !body) return;
        view.focus();
      }
      entered = view.hasFocus();
    }
    remaining -= 1;
    if (remaining > 0) frame = requestAnimationFrame(tick);
  };
  let frame = requestAnimationFrame(tick);
  return () => cancelAnimationFrame(frame);
}
