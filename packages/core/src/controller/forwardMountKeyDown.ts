import type { EditorView } from "prosemirror-view";

const INTERACTIVE_TARGET_SELECTOR =
  "input, textarea, select, button, a, [role='button'], [contenteditable='true'], [data-hf-r-id], [data-note-kind][data-note-id]";

export type ForwardMountKeyDownOptions = {
  view: EditorView;
  event: KeyboardEvent;
  applyPendingSelection?: () => void;
};

const isInteractiveMountTarget = (
  view: EditorView,
  target: EventTarget | null,
): boolean =>
  (target instanceof Node && view.dom.contains(target)) ||
  (target instanceof HTMLElement &&
    target.closest(INTERACTIVE_TARGET_SELECTOR) !== null);

/**
 * Forward a mount-triggering `paste` or text `beforeinput` event that fired on
 * the outer container (before `view.dom` existed) to the freshly mounted view,
 * unless it targeted an interactive control or secondary story host.
 */
export const forwardMountContainerEvent = (
  view: EditorView,
  event: Event,
): void => {
  if (isInteractiveMountTarget(view, event.target)) {
    return;
  }
  if (event.type === "paste") {
    view.focus();
    event.preventDefault();
    event.stopPropagation();
    const forwarded =
      typeof ClipboardEvent === "function" && event instanceof ClipboardEvent
        ? new ClipboardEvent("paste", {
            clipboardData: event.clipboardData,
            bubbles: true,
            cancelable: true,
          })
        : new Event("paste", { bubbles: true, cancelable: true });
    view.dom.dispatchEvent(forwarded);
    return;
  }
  if (
    event.type === "beforeinput" &&
    typeof InputEvent === "function" &&
    event instanceof InputEvent &&
    event.inputType === "insertText" &&
    event.data !== null
  ) {
    view.focus();
    event.preventDefault();
    event.stopPropagation();
    view.dom.dispatchEvent(
      new InputEvent("beforeinput", {
        inputType: event.inputType,
        data: event.data,
        bubbles: true,
        cancelable: true,
      }),
    );
    return;
  }
  if (event.type === "compositionstart") {
    view.focus();
  }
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
