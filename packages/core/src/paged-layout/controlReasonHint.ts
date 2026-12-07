import { panic } from "better-result";

/**
 * The hint that says why a control cannot act. Both adapters render it right
 * after the control, as its next sibling:
 *
 *   <button aria-disabled="true" aria-label="Bold">…icon…</button>
 *   <span class="…" aria-hidden="true" hidden>        ← hint
 *     <span>Bold (Ctrl+B)</span>                      ← optional label line
 *     <span id="…">Start editing to use this</span>   ← reason
 *   </span>
 *
 * The reason is the control's accessible description (`aria-describedby`),
 * read on focus whether or not the hint shows; the hint is `aria-hidden` so
 * its text is announced once, as the description. It shows on hover and on
 * focus, and Escape hides it. It sits outside the control so the control's
 * inert opacity does not fade it, and it is fixed-positioned under the
 * control so a scrolling toolbar (`overflow-x: auto`) does not clip it.
 */

/** Space between the control and its hint, in CSS pixels. */
const CONTROL_REASON_HINT_GAP_PX = 4;

const describedByTokens = (control: Element): string[] =>
  (control.getAttribute("aria-describedby") ?? "")
    .split(/\s+/u)
    .filter((token) => token !== "");

/**
 * Wires `hint` to the control it follows (its previous sibling) and describes
 * the control by the element `reasonId` names. Returns the teardown, which
 * removes only what this call added.
 */
export const attachControlReasonHint = (
  hint: HTMLElement,
  reasonId: string,
): (() => void) => {
  const control =
    hint.previousElementSibling ??
    panic("A control reason hint renders right after its control");

  const tokens = describedByTokens(control);
  const added = !tokens.includes(reasonId);
  if (added) {
    control.setAttribute("aria-describedby", [...tokens, reasonId].join(" "));
  }

  const show = () => {
    const rect = control.getBoundingClientRect();
    hint.style.top = `${rect.bottom + CONTROL_REASON_HINT_GAP_PX}px`;
    hint.style.left = `${rect.left}px`;
    hint.hidden = false;
  };
  const hide = () => {
    hint.hidden = true;
  };
  // The control is any element, whose listener map types `keydown` as a
  // plain Event.
  const hideOnEscape = (event: Event) => {
    if ("key" in event && event.key === "Escape") hide();
  };

  control.addEventListener("pointerenter", show);
  control.addEventListener("pointerleave", hide);
  control.addEventListener("focusin", show);
  control.addEventListener("focusout", hide);
  control.addEventListener("keydown", hideOnEscape);

  return () => {
    control.removeEventListener("pointerenter", show);
    control.removeEventListener("pointerleave", hide);
    control.removeEventListener("focusin", show);
    control.removeEventListener("focusout", hide);
    control.removeEventListener("keydown", hideOnEscape);
    if (!added) return;
    const remaining = describedByTokens(control).filter(
      (token) => token !== reasonId,
    );
    if (remaining.length === 0) {
      control.removeAttribute("aria-describedby");
    } else {
      control.setAttribute("aria-describedby", remaining.join(" "));
    }
  };
};
