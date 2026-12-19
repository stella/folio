import { expect, test } from "bun:test";

import {
  getTextCacheSize,
  getTotalCacheSize,
  setCachedTextWidth,
  setTextCacheSize,
} from "../cache";
import { getCanvasContext } from "../measureContainer";
import { getMeasureProvider } from "../measureProvider";
import { installFixedWidthProvider } from "./fixedWidthProvider";
import { requireTestMeasureProvider } from "./testMeasurePreload";

/** Runs `body` with a document whose canvas hands out `context`. */
const withCanvasContext = (context: object, body: () => void): void => {
  const original = Object.getOwnPropertyDescriptor(globalThis, "document");
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: { createElement: () => ({ getContext: () => context }) },
  });
  try {
    body();
  } finally {
    if (original) {
      Object.defineProperty(globalThis, "document", original);
    } else {
      Reflect.deleteProperty(globalThis, "document");
    }
  }
};

const leftBehindContext = { font: "left behind" };

// Bun runs a file's tests in order. The first leaves the measure layer changed
// on purpose; only the preload's reset can return it to its starting state.
test("a test may leave its provider, context, caches and capacity behind", () => {
  installFixedWidthProvider();
  setCachedTextWidth("left behind", "11px fixed", 0, 42);
  setTextCacheSize(1);
  withCanvasContext(leftBehindContext, () => {
    const cached: object = getCanvasContext();
    expect(cached).toBe(leftBehindContext);
  });
  expect(getMeasureProvider()).not.toBe(requireTestMeasureProvider());
  expect(getTotalCacheSize()).toBeGreaterThan(0);
});

test("the next test starts from the test provider, a new context and empty caches at their capacity", () => {
  expect(getMeasureProvider()).toBe(requireTestMeasureProvider());
  expect(getTotalCacheSize()).toBe(0);

  const freshContext = { font: "" };
  withCanvasContext(freshContext, () => {
    const created: object = getCanvasContext();
    expect(created).toBe(freshContext);
  });

  setCachedTextWidth("first", "11px fixed", 0, 1);
  setCachedTextWidth("second", "11px fixed", 0, 2);
  expect(getTextCacheSize()).toBe(2);
});
