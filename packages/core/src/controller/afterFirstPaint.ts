import { setCanonicalInputTimer } from "./canonicalInputTimer";

/** Bounded fallback when `requestAnimationFrame` is throttled or suppressed. */
export const DEFAULT_AFTER_FIRST_PAINT_FALLBACK_MS = 100;

/**
 * Whether page 1 was already painted by the opening preview before full layout
 * committed (`"previewPainted"`), or full layout is committing page 1 for the
 * first time (`"firstPaint"`).
 */
export type FirstPaintStage = "previewPainted" | "firstPaint";

export type AfterFirstPaintOptions = {
  fallbackMs?: number;
  targetDocument?: Pick<
    Document,
    "visibilityState" | "addEventListener" | "removeEventListener"
  >;
  requestFrame?: ((callback: FrameRequestCallback) => number) | null;
  cancelFrame?: (handle: number) => void;
  setTimer?: (
    callback: () => void,
    delayMs: number,
  ) => ReturnType<typeof setTimeout>;
  clearTimer?: (handle: ReturnType<typeof setTimeout>) => void;
};

/**
 * Schedule `callback` to run once after page 1 has painted, while still firing
 * in background tabs where `requestAnimationFrame` is paused.
 *
 * - Hidden tab (or no `requestAnimationFrame`): fires via a zero-delay timer.
 * - `"previewPainted"`: page 1 already painted via opening preview; yields one
 *   `MessageChannel` task (or a zero-delay timer when unavailable).
 * - `"firstPaint"`: schedules `requestAnimationFrame` + two zero-delay timers,
 *   races against a bounded fallback timer, and switches immediately to a
 *   zero-delay timer if `visibilitychange` transitions the tab to hidden.
 *
 * Runs at most once; returns a disposer that cancels every pending handle.
 */
export const scheduleAfterFirstPaint = (
  callback: () => void,
  stage: FirstPaintStage,
  options: AfterFirstPaintOptions = {},
): (() => void) => {
  const {
    fallbackMs = DEFAULT_AFTER_FIRST_PAINT_FALLBACK_MS,
    targetDocument = typeof document === "undefined" ? undefined : document,
    requestFrame = typeof requestAnimationFrame === "function"
      ? requestAnimationFrame
      : undefined,
    cancelFrame = typeof cancelAnimationFrame === "function"
      ? cancelAnimationFrame
      : undefined,
    setTimer = setCanonicalInputTimer,
    clearTimer = clearTimeout,
  } = options;

  let settled = false;
  let rafHandle: number | null = null;
  let postRafChannel: MessageChannel | null = null;
  let postRafTimer: ReturnType<typeof setTimeout> | null = null;
  let fallbackTimer: ReturnType<typeof setTimeout> | null = null;
  let onVisibilityChange: (() => void) | null = null;

  const cleanup = (): void => {
    if (rafHandle !== null) {
      cancelFrame?.(rafHandle);
      rafHandle = null;
    }
    if (postRafChannel !== null) {
      postRafChannel.port1.onmessage = null;
      postRafChannel.port1.close();
      postRafChannel.port2.close();
      postRafChannel = null;
    }
    if (postRafTimer !== null) {
      clearTimer(postRafTimer);
      postRafTimer = null;
    }
    if (fallbackTimer !== null) {
      clearTimer(fallbackTimer);
      fallbackTimer = null;
    }
    if (onVisibilityChange !== null) {
      targetDocument?.removeEventListener(
        "visibilitychange",
        onVisibilityChange,
      );
      onVisibilityChange = null;
    }
  };

  const fire = (): void => {
    if (settled) return;
    settled = true;
    cleanup();
    callback();
  };

  const cancel = (): void => {
    if (settled) return;
    settled = true;
    cleanup();
  };

  if (
    targetDocument?.visibilityState === "hidden" ||
    requestFrame === null ||
    requestFrame === undefined
  ) {
    postRafTimer = setTimer(fire, 0);
    return cancel;
  }

  switch (stage) {
    case "previewPainted": {
      if (typeof MessageChannel === "function") {
        const channel = new MessageChannel();
        postRafChannel = channel;
        channel.port1.onmessage = fire;
        channel.port2.postMessage(undefined);
        return cancel;
      }
      postRafTimer = setTimer(fire, 0);
      return cancel;
    }
    case "firstPaint": {
      rafHandle = requestFrame(() => {
        rafHandle = null;
        if (settled || postRafTimer !== null) return;
        // Yield one post-paint macrotask turn before mounting so the browser
        // completes paint and any host post-paint observers run before EditorView.
        postRafTimer = setTimer(() => {
          if (settled) return;
          postRafTimer = setTimer(fire, 0);
        }, 0);
      });

      fallbackTimer = setTimer(fire, fallbackMs);

      if (targetDocument !== undefined) {
        onVisibilityChange = () => {
          if (targetDocument.visibilityState !== "hidden" || settled) return;
          if (rafHandle !== null) {
            cancelFrame?.(rafHandle);
            rafHandle = null;
          }
          if (fallbackTimer !== null) {
            clearTimer(fallbackTimer);
            fallbackTimer = null;
          }
          postRafTimer ??= setTimer(fire, 0);
        };
        targetDocument.addEventListener("visibilitychange", onVisibilityChange);
      }

      return cancel;
    }
    default: {
      const exhaustive: never = stage;
      throw new Error(`Unhandled FirstPaintStage: ${String(exhaustive)}`);
    }
  }
};
