import { clamp } from "../utils/units";

/**
 * The hint that says why a control cannot act. Both adapters render a marker
 * inside the control and portal the hint itself to `document.body`:
 *
 *   <button aria-disabled="true" aria-label="Bold" aria-describedby="r1">
 *     …icon… <span hidden></span>                       ← marker
 *   </button>
 *   …
 *   <span class="…" aria-hidden="true" hidden>          ← hint, in body
 *     <span>Bold (Ctrl+B)</span>                        ← optional label
 *     <span id="r1">Start editing to use this</span>    ← reason
 *   </span>
 *
 * Inside the control, the marker keeps the control the single element its
 * host renders (a Vue parent's scoped styles reach only a single root). In
 * body, the hint escapes the control's inert opacity, a scrolling toolbar's
 * clipping and a transformed ancestor's containing block.
 *
 * The reason is the control's accessible description (`aria-describedby`),
 * read on focus whether or not the hint shows; the hint is `aria-hidden` so
 * its text is announced once, as the description. Per WCAG 1.4.13 it shows
 * on hover and keyboard focus, stays while the pointer moves onto it, and
 * Escape dismisses it. Focus the reader did not move with the keyboard does
 * not show it: a menu opened with the mouse focuses its first control, whose
 * hint would lie over the controls below. A touch press, which has no hover, shows it for a few seconds
 * or until the next press elsewhere. It sits under the control (above it when
 * there is no room below), inside the viewport, and follows the control while
 * the page scrolls or resizes.
 *
 * In body the hint is outside the editor root, so on show it takes the theme
 * it is drawn with from the control: `CONTROL_REASON_THEME` as resolved
 * there, whether a stylesheet, a dark class or a host's inline override set
 * it. A press on the hint keeps focus (and the hint) where it is.
 */

/** Space between the control and its hint, in CSS pixels. */
const HINT_GAP_PX = 4;
/** Least space between the hint and the viewport's edge, in CSS pixels. */
const VIEWPORT_MARGIN_PX = 4;
/** How long a hint waits before hiding when the pointer leaves, so the pointer can reach it. */
const POINTER_LEAVE_GRACE_MS = 150;
/** How long a hint a touch press showed stays up. */
const TOUCH_HINT_MS = 4000;

/**
 * What the hint is drawn with, read from the control on show. The custom
 * properties are the ones the hint's stylesheets read.
 */
const CONTROL_REASON_THEME = [
  "--doc-text",
  "--doc-page",
  "font-family",
] as const;

const describedByTokens = (control: Element): string[] =>
  (control.getAttribute("aria-describedby") ?? "")
    .split(/\s+/u)
    .filter((token) => token !== "");

const isTouch = (event: Event): boolean =>
  "pointerType" in event && event.pointerType === "touch";

const isNode = (target: unknown): target is Node =>
  typeof target === "object" && target !== null && "nodeType" in target;

const isEscape = (event: Event): boolean =>
  "key" in event && event.key === "Escape";

const MODIFIER_KEYS: ReadonlySet<string> = new Set([
  "Alt",
  "Control",
  "Meta",
  "Shift",
]);

type LastInput = { kind: "key" | "press" | null };

/**
 * What the reader last used in a document, from its first hint on. The
 * browser's own `:focus-visible` is not enough: a trigger that has the focus
 * from the keyboard keeps it through a mouse press, and hands it on to the
 * menu the press opens.
 */
const lastInputs = new WeakMap<Document, LastInput>();

const followLastInput = (document: Document): LastInput => {
  const followed = lastInputs.get(document);
  if (followed !== undefined) return followed;
  const last: LastInput = { kind: null };
  document.addEventListener(
    "keydown",
    ({ key }) => {
      if (!MODIFIER_KEYS.has(key)) last.kind = "key";
    },
    true,
  );
  document.addEventListener(
    "pointerdown",
    () => {
      last.kind = "press";
    },
    true,
  );
  lastInputs.set(document, last);
  return last;
};

type HintPlacementOptions = {
  control: Pick<DOMRect, "left" | "top" | "bottom">;
  hint: Pick<DOMRect, "width" | "height">;
  viewport: { width: number; height: number };
};

/** Where the hint's top-left corner goes, in viewport pixels. */
export const placeControlReasonHint = ({
  control,
  hint,
  viewport,
}: HintPlacementOptions): { left: number; top: number } => {
  const below = control.bottom + HINT_GAP_PX;
  const above = control.top - HINT_GAP_PX - hint.height;
  const maxTop = viewport.height - hint.height - VIEWPORT_MARGIN_PX;
  const top = below <= maxTop || above < VIEWPORT_MARGIN_PX ? below : above;
  const left = clamp(
    control.left,
    VIEWPORT_MARGIN_PX,
    viewport.width - hint.width - VIEWPORT_MARGIN_PX,
  );
  return {
    left: Math.max(VIEWPORT_MARGIN_PX, left),
    top: Math.max(VIEWPORT_MARGIN_PX, Math.min(top, maxTop)),
  };
};

type AttachControlReasonHintOptions = {
  /** The control the hint explains. */
  control: Element;
  /** The hint element, portaled to the document's body. */
  hint: HTMLElement;
  /** The id of the element inside `hint` holding the reason. */
  reasonId: string;
};

/**
 * Wires `hint` to `control` and describes the control by the element
 * `reasonId` names. Returns the teardown, which removes only what this call
 * added.
 */
export const attachControlReasonHint = ({
  control,
  hint,
  reasonId,
}: AttachControlReasonHintOptions): (() => void) => {
  const document = control.ownerDocument;
  const view = document.defaultView;

  const tokens = describedByTokens(control);
  const added = !tokens.includes(reasonId);
  if (added) {
    control.setAttribute("aria-describedby", [...tokens, reasonId].join(" "));
  }

  // Two timers: the grace a leaving pointer gets to reach the hint, and how
  // long a touch press keeps it up. Focus or a returning pointer cancels only
  // the grace; a pointer resting on the hint cancels both.
  let graceTimer: ReturnType<typeof setTimeout> | null = null;
  let touchTimer: ReturnType<typeof setTimeout> | null = null;
  let hoverTarget: "control" | "hint" | null = null;
  const lastInput = followLastInput(document);
  const hasKeyboardFocus = () => {
    const focused = document.activeElement;
    if (focused === null || !control.contains(focused)) return false;
    return lastInput.kind === null
      ? focused.matches(":focus-visible")
      : lastInput.kind === "key";
  };
  const cancelGrace = () => {
    if (graceTimer !== null) clearTimeout(graceTimer);
    graceTimer = null;
  };
  const cancelTouch = () => {
    if (touchTimer !== null) clearTimeout(touchTimer);
    touchTimer = null;
  };

  const applyTheme = () => {
    const style = view?.getComputedStyle(control);
    if (style === undefined) return;
    for (const property of CONTROL_REASON_THEME) {
      const value = style.getPropertyValue(property).trim();
      if (value === "") hint.style.removeProperty(property);
      else hint.style.setProperty(property, value);
    }
  };

  const place = () => {
    const { left, top } = placeControlReasonHint({
      control: control.getBoundingClientRect(),
      hint: hint.getBoundingClientRect(),
      viewport: {
        width: document.documentElement.clientWidth,
        height: document.documentElement.clientHeight,
      },
    });
    hint.style.left = `${left}px`;
    hint.style.top = `${top}px`;
  };

  const hide = () => {
    cancelGrace();
    cancelTouch();
    if (hint.hidden) return;
    hint.hidden = true;
    if (hoverTarget === "hint") hoverTarget = null;
    view?.removeEventListener("scroll", place, true);
    view?.removeEventListener("resize", place);
    document.removeEventListener("keydown", dismissOnEscape, true);
    document.removeEventListener("pointerdown", hideOnPressElsewhere, true);
  };
  const hideAfterGrace = () => {
    cancelGrace();
    graceTimer = setTimeout(() => {
      graceTimer = null;
      if (hoverTarget === null && !hasKeyboardFocus()) hide();
    }, POINTER_LEAVE_GRACE_MS);
  };
  // Escape dismisses the hint wherever focus is, without moving the pointer.
  const dismissOnEscape = (event: Event) => {
    if (isEscape(event)) hide();
  };
  const hideOnPressElsewhere = (event: Event) => {
    const target = event.target;
    if (isNode(target) && (control.contains(target) || hint.contains(target))) {
      return;
    }
    hide();
  };

  const show = () => {
    cancelGrace();
    if (!hint.hidden) return;
    applyTheme();
    hint.hidden = false;
    place();
    view?.addEventListener("scroll", place, true);
    view?.addEventListener("resize", place);
    document.addEventListener("keydown", dismissOnEscape, true);
    document.addEventListener("pointerdown", hideOnPressElsewhere, true);
  };

  const showOnKeyboardFocus = () => {
    if (hasKeyboardFocus()) show();
  };

  // Touch has no hover: its enter and leave bracket the press, so a touch
  // press shows the hint for a while instead. The press itself still reaches
  // the control and reports the attempt.
  const onPointerEnter = (event: Event) => {
    if (isTouch(event)) return;
    hoverTarget = "control";
    show();
  };
  const onPointerLeave = (event: Event) => {
    if (isTouch(event) || hoverTarget !== "control") return;
    hoverTarget = null;
    hideAfterGrace();
  };
  const onPointerDown = (event: Event) => {
    if (!isTouch(event)) return;
    show();
    cancelTouch();
    touchTimer = setTimeout(hide, TOUCH_HINT_MS);
  };
  const onHintPointerEnter = (event: Event) => {
    if (isTouch(event)) return;
    hoverTarget = "hint";
    cancelGrace();
    cancelTouch();
  };
  const onHintPointerLeave = (event: Event) => {
    if (isTouch(event) || hoverTarget !== "hint") return;
    hoverTarget = null;
    hideAfterGrace();
  };
  const onFocusOut = (event: Event) => {
    const next = "relatedTarget" in event ? event.relatedTarget : null;
    if (isNode(next) && control.contains(next)) return;
    if (hoverTarget === null) hide();
  };
  // Keep the keyboard position on the control when the hint is pressed.
  const keepFocus = (event: Event) => event.preventDefault();

  control.addEventListener("pointerenter", onPointerEnter);
  control.addEventListener("pointerleave", onPointerLeave);
  control.addEventListener("pointerdown", onPointerDown);
  control.addEventListener("focusin", showOnKeyboardFocus);
  control.addEventListener("focusout", onFocusOut);
  hint.addEventListener("pointerenter", onHintPointerEnter);
  hint.addEventListener("pointerleave", onHintPointerLeave);
  hint.addEventListener("mousedown", keepFocus);
  showOnKeyboardFocus();

  return () => {
    hide();
    control.removeEventListener("pointerenter", onPointerEnter);
    control.removeEventListener("pointerleave", onPointerLeave);
    control.removeEventListener("pointerdown", onPointerDown);
    control.removeEventListener("focusin", showOnKeyboardFocus);
    control.removeEventListener("focusout", onFocusOut);
    hint.removeEventListener("pointerenter", onHintPointerEnter);
    hint.removeEventListener("pointerleave", onHintPointerLeave);
    hint.removeEventListener("mousedown", keepFocus);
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
