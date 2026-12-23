import { describe, expect, test } from "bun:test";

import { scheduleAfterFirstPaint } from "./afterFirstPaint";

const makeVisibilityTarget = (initial: DocumentVisibilityState) => {
  let state: DocumentVisibilityState = initial;
  const listeners = new Set<() => void>();
  return {
    get visibilityState() {
      return state;
    },
    addEventListener(
      type: string,
      listener: EventListenerOrEventListenerObject,
    ) {
      if (type === "visibilitychange" && typeof listener === "function") {
        listeners.add(listener as () => void);
      }
    },
    removeEventListener(
      type: string,
      listener: EventListenerOrEventListenerObject,
    ) {
      if (type === "visibilitychange" && typeof listener === "function") {
        listeners.delete(listener as () => void);
      }
    },
    setVisibility(next: DocumentVisibilityState) {
      state = next;
      for (const listener of [...listeners]) listener();
    },
    listenerCount: () => listeners.size,
  };
};

describe("scheduleAfterFirstPaint", () => {
  test("fires via timer in a hidden tab without requesting an animation frame", async () => {
    const targetDocument = makeVisibilityTarget("hidden");
    let rafCalls = 0;
    let calls = 0;
    scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "firstPaint",
      {
        targetDocument,
        requestFrame: () => {
          rafCalls += 1;
          return 1;
        },
        fallbackMs: 500,
      },
    );
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(rafCalls).toBe(0);
    expect(calls).toBe(1);
    expect(targetDocument.listenerCount()).toBe(0);
  });

  test("previewPainted fires via a single MessageChannel task without requesting an animation frame", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    let rafCalls = 0;
    let calls = 0;
    scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "previewPainted",
      {
        targetDocument,
        requestFrame: () => {
          rafCalls += 1;
          return 1;
        },
        fallbackMs: 500,
      },
    );
    expect(calls).toBe(0);
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(rafCalls).toBe(0);
    expect(calls).toBe(1);
    expect(targetDocument.listenerCount()).toBe(0);
  });

  test("previewPainted cancel prevents firing", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    let calls = 0;
    const cancel = scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "previewPainted",
      {
        targetDocument,
        requestFrame: () => 1,
      },
    );
    cancel();
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(calls).toBe(0);
  });

  test("firstPaint waits for rAF plus two zero-delay timers before firing", () => {
    const targetDocument = makeVisibilityTarget("visible");
    let rafCallback: FrameRequestCallback | null = null;
    const zeroTimers: Array<() => void> = [];
    let calls = 0;
    scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "firstPaint",
      {
        targetDocument,
        requestFrame: (cb) => {
          rafCallback = cb;
          return 1;
        },
        cancelFrame: () => {},
        setTimer: (cb, delayMs) => {
          if (delayMs === 0) zeroTimers.push(cb);
          return zeroTimers.length as unknown as ReturnType<typeof setTimeout>;
        },
        clearTimer: () => {},
        fallbackMs: 500,
      },
    );
    expect(calls).toBe(0);
    expect(zeroTimers).toHaveLength(0);
    rafCallback!(0);
    expect(calls).toBe(0);
    expect(zeroTimers).toHaveLength(1);
    zeroTimers.shift()!();
    expect(calls).toBe(0);
    expect(zeroTimers).toHaveLength(1);
    zeroTimers.shift()!();
    expect(calls).toBe(1);
  });

  test("fires exactly once via bounded fallback when requestAnimationFrame never runs", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    const cancelledFrames: number[] = [];
    let calls = 0;
    scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "firstPaint",
      {
        targetDocument,
        requestFrame: () => 42,
        cancelFrame: (id) => {
          cancelledFrames.push(id);
        },
        fallbackMs: 15,
      },
    );
    await new Promise((resolve) => setTimeout(resolve, 40));
    expect(calls).toBe(1);
    expect(cancelledFrames).toEqual([42]);
    expect(targetDocument.listenerCount()).toBe(0);
  });

  test("switches to a timer immediately when the tab becomes hidden", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    let calls = 0;
    scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "firstPaint",
      {
        targetDocument,
        requestFrame: () => 7,
        cancelFrame: () => {},
        fallbackMs: 500,
      },
    );
    targetDocument.setVisibility("hidden");
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(calls).toBe(1);
    expect(targetDocument.listenerCount()).toBe(0);
  });

  test("cancel prevents firing and removes all listeners", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    let calls = 0;
    const cancel = scheduleAfterFirstPaint(
      () => {
        calls += 1;
      },
      "firstPaint",
      {
        targetDocument,
        requestFrame: () => 9,
        cancelFrame: () => {},
        fallbackMs: 10,
      },
    );
    cancel();
    await new Promise((resolve) => setTimeout(resolve, 30));
    expect(calls).toBe(0);
    expect(targetDocument.listenerCount()).toBe(0);
  });

  test("fires even when synchronous layout work throws right after scheduling", async () => {
    const targetDocument = makeVisibilityTarget("visible");
    let calls = 0;
    const runWithThrowingLayout = () => {
      scheduleAfterFirstPaint(
        () => {
          calls += 1;
        },
        "firstPaint",
        {
          targetDocument,
          requestFrame: () => 11,
          cancelFrame: () => {},
          fallbackMs: 10,
        },
      );
      throw new Error("layout failure");
    };
    expect(runWithThrowingLayout).toThrow("layout failure");
    await new Promise((resolve) => setTimeout(resolve, 30));
    expect(calls).toBe(1);
  });
});
