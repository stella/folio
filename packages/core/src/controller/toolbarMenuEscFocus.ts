const TRIGGER_SELECTOR =
  'button[aria-haspopup], button[aria-expanded], [role="combobox"]';

const findTrigger = (toolbar: HTMLElement, target: EventTarget | null) => {
  if (!(target instanceof Element)) return null;
  const el = target.closest<HTMLElement>(TRIGGER_SELECTOR);
  return el && toolbar.contains(el) ? el : null;
};

/**
 * Word Esc focus rule for toolbar menus:
 * mouse-opened + Esc -> focusEditor(); keyboard-opened + Esc -> trigger button.
 */
export function observeToolbarMenuEscFocus({
  toolbar,
  focusEditor,
}: {
  toolbar: HTMLElement;
  focusEditor: () => void;
}): () => void {
  const doc = toolbar.ownerDocument;
  const win = doc.defaultView ?? doc;
  let openedBy: "mouse" | "keyboard" | null = null;
  let lastTrigger: HTMLElement | null = null;

  const onPointerDown = (e: PointerEvent) => {
    const trigger = findTrigger(toolbar, e.target);
    if (!trigger) return;
    openedBy = "mouse";
    lastTrigger = trigger;
  };
  const onToolbarKeyDown = (e: KeyboardEvent) => {
    if (!/^(Enter| |ArrowDown|ArrowUp)$/u.test(e.key)) return;
    const trigger = findTrigger(toolbar, e.target);
    if (!trigger) return;
    openedBy = "keyboard";
    lastTrigger = trigger;
  };
  const onKeyDown = (e: Event) => {
    const ke = e as KeyboardEvent;
    if (ke.key !== "Escape" || ke.isComposing || ke.defaultPrevented) return;
    if (!openedBy || !lastTrigger) return;
    if (lastTrigger.getAttribute("aria-expanded") !== "true") {
      openedBy = null;
      lastTrigger = null;
      return;
    }
    const mode = openedBy;
    const trigger = lastTrigger;
    let stopCatch = () => {};
    if (mode === "mouse") {
      const catchFocus = () => {
        stopCatch();
        openedBy = null;
        lastTrigger = null;
        focusEditor();
      };
      stopCatch = () => {
        trigger.removeEventListener("focus", catchFocus);
        win.removeEventListener("keydown", stopCatch, true);
      };
      trigger.addEventListener("focus", catchFocus, { once: true });
      win.addEventListener("keydown", stopCatch, { capture: true, once: true });
    }
    const settle = (final: boolean) => {
      if (trigger.getAttribute("aria-expanded") === "true") {
        if (!final) requestAnimationFrame(() => settle(true));
        else stopCatch();
        return;
      }
      stopCatch();
      openedBy = null;
      lastTrigger = null;
      if (mode === "mouse") {
        focusEditor();
      } else if (trigger.isConnected && doc.activeElement !== trigger) {
        trigger.focus();
      }
    };
    queueMicrotask(() => settle(false));
  };

  toolbar.addEventListener("pointerdown", onPointerDown, true);
  toolbar.addEventListener("keydown", onToolbarKeyDown, true);
  win.addEventListener("keydown", onKeyDown, true);
  return () => {
    toolbar.removeEventListener("pointerdown", onPointerDown, true);
    toolbar.removeEventListener("keydown", onToolbarKeyDown, true);
    win.removeEventListener("keydown", onKeyDown, true);
  };
}
