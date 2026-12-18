import { expect, test } from "bun:test";

import { getTotalCacheSize, setCachedTextWidth } from "../cache";
import { getMeasureProvider } from "../measureProvider";
import { installFixedWidthProvider } from "./fixedWidthProvider";
import { requireTestMeasureProvider } from "./testMeasureProvider";

// Bun runs a file's tests in order. The first leaves its provider and a cached
// measurement behind on purpose; only the preload's reset can clean them up.
test("a test may leave its provider and measurements behind", () => {
  installFixedWidthProvider();
  setCachedTextWidth("left behind", "11px fixed", 0, 42);
  expect(getMeasureProvider()).not.toBe(requireTestMeasureProvider());
  expect(getTotalCacheSize()).toBeGreaterThan(0);
});

test("the next test starts from the test provider with empty caches", () => {
  expect(getMeasureProvider()).toBe(requireTestMeasureProvider());
  expect(getTotalCacheSize()).toBe(0);
});
