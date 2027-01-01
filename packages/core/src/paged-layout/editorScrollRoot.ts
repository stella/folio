/** The marked editor owns scrolling; navigation must never move host ancestors. */
import { prefersReducedMotionBehavior } from "./scrollNavigation";

const EDITOR_SCROLL_ROOT_SELECTOR = "[data-folio-scroll]";

export const getEditorScrollRoot = (
  element: HTMLElement | null,
): HTMLElement | null =>
  element?.closest<HTMLElement>(EDITOR_SCROLL_ROOT_SELECTOR) ?? null;

const measuredScrollInsets = new WeakMap<HTMLElement, number>();
const overlayHostToScroll = new WeakMap<HTMLElement, HTMLElement>();
const armedOverlayCaretReveal = new WeakSet<HTMLElement>();

/** Record the floating chrome height measured for a scroll root (null clears). */
export const setEditorScrollInset = (
  root: HTMLElement,
  inset: number | null,
  host?: HTMLElement,
): void => {
  if (inset === null) {
    measuredScrollInsets.delete(root);
    armedOverlayCaretReveal.delete(root);
    if (host) overlayHostToScroll.delete(host);
  } else {
    measuredScrollInsets.set(root, Math.max(0, inset));
    if (host) overlayHostToScroll.set(host, root);
  }
};

/** Arm a one-shot overlay caret reveal for the scroll root owning `target`. */
export const armOverlayCaretReveal = (target: HTMLElement | null): void => {
  for (let node = target; node; node = node.parentElement) {
    const mapped = overlayHostToScroll.get(node);
    if (mapped) {
      armedOverlayCaretReveal.add(mapped);
      return;
    }
    if (measuredScrollInsets.has(node)) {
      armedOverlayCaretReveal.add(node);
      return;
    }
  }
};

const parseScrollPaddingTop = (raw: string, clientHeight: number): number => {
  const trimmed = raw.trim();
  if (trimmed.endsWith("%")) {
    const pct = Number.parseFloat(trimmed);
    return Number.isFinite(pct) && pct > 0 ? (pct / 100) * clientHeight : 0;
  }
  if (trimmed.endsWith("px")) {
    const px = Number.parseFloat(trimmed);
    return Number.isFinite(px) && px > 0 ? px : 0;
  }
  return 0;
};

/**
 * Height at the root's top edge that floating chrome covers, in root pixels.
 * Uses the measured overlay inset (no per-scroll style read); in row mode
 * returns 0 so host scroll-padding is ignored.
 */
export const getEditorScrollInset = (root: HTMLElement): number => {
  const maxInset = Math.max(0, root.clientHeight);
  const measured = measuredScrollInsets.get(root);
  if (measured !== undefined) return Math.min(measured, maxInset);
  if (!root.hasAttribute("data-folio-toolbar-overlay")) return 0;
  return Math.min(
    parseScrollPaddingTop(
      getComputedStyle(root).scrollPaddingTop,
      root.clientHeight,
    ),
    maxInset,
  );
};

/**
 * The visible part of the root in its scroll content: where it starts and how
 * tall it is. Page geometry starts below the same inset, so a computation in
 * page coordinates needs only the height.
 */
export const getEditorViewport = (
  root: HTMLElement,
): { top: number; height: number } => {
  const inset = getEditorScrollInset(root);
  return {
    top: root.scrollTop + inset,
    height: Math.max(0, root.clientHeight - inset),
  };
};

/** The root's edges in client pixels, without the part floating chrome covers. */
export const getEditorVisibleBounds = (
  root: HTMLElement,
): { top: number; bottom: number } => {
  const { top, bottom } = root.getBoundingClientRect();
  return { top: Math.min(bottom, top + getEditorScrollInset(root)), bottom };
};

/** Resolve the root even when a caller holds a painted descendant or viewport. */
export const scrollEditorTo = (
  element: HTMLElement | null,
  options: ScrollToOptions,
): void => {
  getEditorScrollRoot(element)?.scrollTo(options);
};

/**
 * Scroll a box that only clips (such as the hidden editor's wrapper) back to
 * its origin. It is not the editor's scroll root; the browser scrolls it to
 * reveal a caret, and nothing it shows may move with that scroll.
 */
export const scrollClipBoxToOrigin = (box: {
  scrollLeft: number;
  scrollTop: number;
}): void => {
  if (box.scrollLeft !== 0) box.scrollLeft = 0;
  if (box.scrollTop !== 0) box.scrollTop = 0;
};

export const scrollEditorBy = (
  element: HTMLElement | null,
  delta: number,
): void => {
  const root = getEditorScrollRoot(element);
  if (root) {
    scrollEditorTo(root, { top: root.scrollTop + delta, behavior: "instant" });
  }
};

type NearestScrollOffsetOptions = {
  targetStart: number;
  targetEnd: number;
  viewportStart: number;
  viewportEnd: number;
};

const nearestScrollOffset = ({
  targetStart,
  targetEnd,
  viewportStart,
  viewportEnd,
}: NearestScrollOffsetOptions): number => {
  const above = targetStart < viewportStart;
  const below = targetEnd > viewportEnd;
  if (above && below) return 0;
  const targetSize = targetEnd - targetStart;
  const viewportSize = viewportEnd - viewportStart;
  if (
    (above && targetSize <= viewportSize) ||
    (below && targetSize > viewportSize)
  ) {
    return targetStart - viewportStart;
  }
  if (
    (below && targetSize <= viewportSize) ||
    (above && targetSize > viewportSize)
  ) {
    return targetEnd - viewportEnd;
  }
  return 0;
};

/**
 * Farthest move, in viewport heights, that the default behavior animates. A
 * longer smooth scroll passes page shells that virtualization paints one by
 * one before discarding them, and shows blank shells until it arrives.
 */
const SMOOTH_SCROLL_MAX_VIEWPORTS = 2;

const navigationScrollBehavior = (
  distance: number,
  viewportHeight: number,
): ScrollBehavior =>
  Math.abs(distance) > viewportHeight * SMOOTH_SCROLL_MAX_VIEWPORTS
    ? "instant"
    : prefersReducedMotionBehavior();

type ScrollEditorElementOptions = {
  block?: "start" | "center" | "end" | "nearest";
  /**
   * Omitted: smooth (instant under `prefers-reduced-motion`) within two
   * viewport heights, instant beyond.
   */
  behavior?: ScrollBehavior;
  /** Space to leave between the target and the visible root edge. */
  margin?: number;
  /** Measured target range when only part of the element should be revealed. */
  rect?: Pick<DOMRectReadOnly, "left" | "top" | "right" | "bottom">;
};

/** Scroll only the marked root, including when the target is inside a scaled viewport. */
export const scrollEditorElementIntoView = (
  element: HTMLElement | null,
  {
    block = "center",
    behavior,
    margin = 0,
    rect,
  }: ScrollEditorElementOptions = {},
): void => {
  const root = getEditorScrollRoot(element);
  if (!root || !element) {
    return;
  }
  const targetRect = rect ?? element.getBoundingClientRect();
  const rootRect = root.getBoundingClientRect();
  const visibleTop = rootRect.top + root.clientTop;
  const targetTop = targetRect.top - visibleTop + root.scrollTop;
  const targetBottom = targetRect.bottom - visibleTop + root.scrollTop;
  const inset = getEditorScrollInset(root);
  let top: number;
  switch (block) {
    case "start":
      top = targetTop - inset - margin;
      break;
    case "center":
      top = (targetTop + targetBottom - inset - root.clientHeight) / 2;
      break;
    case "end":
      top = targetBottom - root.clientHeight + margin;
      break;
    case "nearest": {
      const effectiveMargin = Math.min(
        margin,
        Math.max(0, (root.clientHeight - inset) / 2),
      );
      top =
        root.scrollTop +
        nearestScrollOffset({
          targetStart: targetTop,
          targetEnd: targetBottom,
          viewportStart: root.scrollTop + inset + effectiveMargin,
          viewportEnd: root.scrollTop + root.clientHeight - effectiveMargin,
        });
      break;
    }
    default: {
      const exhaustive: never = block;
      return exhaustive;
    }
  }
  const visibleLeft = rootRect.left + root.clientLeft;
  const left =
    root.scrollLeft +
    nearestScrollOffset({
      targetStart: targetRect.left,
      targetEnd: targetRect.right,
      viewportStart: visibleLeft,
      viewportEnd: visibleLeft + root.clientWidth,
    });
  if (top === root.scrollTop && left === root.scrollLeft) return;
  const clampedTop = Math.max(0, top);
  scrollEditorTo(root, {
    top: clampedTop,
    left: Math.max(0, left),
    behavior:
      behavior ??
      navigationScrollBehavior(clampedTop - root.scrollTop, root.clientHeight),
  });
};

/**
 * Reveal a caret that sits behind floating chrome when armed by local input or
 * caret navigation, without pulling a caret already scrolled far outside the
 * viewport or reacting to remote edits or manual scrolling.
 */
export const revealCaretBelowOverlay = (
  element: HTMLElement | null,
  caret: { left: number; top: number; height: number },
): boolean => {
  const root = getEditorScrollRoot(element);
  if (!root || !armedOverlayCaretReveal.delete(root)) return false;
  const inset = getEditorScrollInset(root);
  if (inset <= 0) return false;
  const visibleTop = root.getBoundingClientRect().top + root.clientTop;
  const bottom = caret.top + caret.height;
  if (bottom <= visibleTop || caret.top >= visibleTop + inset) return false;
  scrollEditorElementIntoView(root, {
    block: "nearest",
    margin: 40,
    behavior: "instant",
    rect: { left: caret.left, top: caret.top, right: caret.left + 1, bottom },
  });
  return true;
};
