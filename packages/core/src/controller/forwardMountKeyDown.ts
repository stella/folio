import type { EditorView } from "prosemirror-view";

const INTERACTIVE_TARGET_SELECTOR =
  "input, textarea, select, button, a, [role='button'], [contenteditable='true'], [data-hf-r-id], [data-note-kind][data-note-id]";

export type ForwardMountKeyDownOptions = {
  view: EditorView;
  event: KeyboardEvent;
  applyPendingSelection?: () => void;
};

/**
 * Forward the single `keydown` event that triggered a deferred EditorView
 * mount to the freshly mounted view, unless the event targeted an interactive
 * control or a secondary story host.
 *
 * Focuses `view.dom`, applies any pending selection, and lets ProseMirror's
 * `handleKeyDown` inspect the original event once. If handled, calls
 * `event.preventDefault()`; otherwise leaves the event alone so the browser
 * delivers native text, dead keys, AltGr characters, or IME composition to
 * the now-focused editor.
 */
export const forwardMountKeyDown = ({
  view,
  event,
  applyPendingSelection,
}: ForwardMountKeyDownOptions): boolean => {
  const target = event.target;
  if (target instanceof Node && view.dom.contains(target)) {
    return false;
  }
  if (
    target instanceof HTMLElement &&
    target.closest(INTERACTIVE_TARGET_SELECTOR)
  ) {
    return false;
  }
  view.focus();
  applyPendingSelection?.();
  const handledByDom =
    view.someProp("handleDOMEvents", (handlers) =>
      handlers.keydown?.(view, event),
    ) ?? false;
  if (handledByDom || event.defaultPrevented) {
    return true;
  }
  const handled =
    view.someProp("handleKeyDown", (handler) => handler(view, event)) ?? false;
  if (handled) {
    event.preventDefault();
  }
  return handled;
};
