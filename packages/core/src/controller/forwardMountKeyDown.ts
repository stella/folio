import type { EditorView } from "prosemirror-view";

const INTERACTIVE_TARGET_SELECTOR =
  "input, textarea, select, button, a, [role='button'], [contenteditable]:not([contenteditable='false']), [role='dialog'], [data-hf-r-id], [data-note-kind][data-note-id]";

export type ForwardMountKeyDownOptions = {
  view: EditorView;
  event: KeyboardEvent;
  applyPendingSelection?: () => void;
};

const isInteractiveMountTarget = (
  view: EditorView,
  target: EventTarget | null,
): boolean => {
  if (!(target instanceof Element)) return false;
  if (view.dom.contains(target)) return true;
  // One around the whole editor, such as a dialog that shows it, does not count.
  const owner = target.closest(INTERACTIVE_TARGET_SELECTOR);
  return owner !== null && !owner.contains(view.dom);
};

/**
 * Forward the `paste` that mounted the view: it went to the container, before
 * `view.dom` existed. Text input and compositions need no forwarding: browsers
 * send them to editable elements only, after a `keydown` that mounts the view.
 */
export const forwardMountPaste = (view: EditorView, event: Event): void => {
  if (
    !(event instanceof ClipboardEvent) ||
    event.type !== "paste" ||
    isInteractiveMountTarget(view, event.target)
  ) {
    return;
  }
  view.focus();
  event.preventDefault();
  event.stopPropagation();
  view.dom.dispatchEvent(
    new ClipboardEvent("paste", {
      clipboardData: event.clipboardData,
      bubbles: true,
      cancelable: true,
    }),
  );
};

/**
 * Forward the single `keydown` event that triggered a deferred EditorView
 * mount to the freshly mounted view, unless the event targeted an interactive
 * control or a secondary story host.
 *
 * Focuses `view.dom`, applies any pending selection, and lets ProseMirror's
 * `handleDOMEvents.keydown` and `handleKeyDown` inspect the original event
 * once. If handled, calls `event.preventDefault()`; otherwise leaves the event
 * alone so the browser delivers native text, dead keys, AltGr characters, or
 * IME composition to the now-focused editor.
 */
export const forwardMountKeyDown = ({
  view,
  event,
  applyPendingSelection,
}: ForwardMountKeyDownOptions): boolean => {
  if (isInteractiveMountTarget(view, event.target)) {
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
