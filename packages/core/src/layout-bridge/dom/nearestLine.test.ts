import { expect, test } from "bun:test";

import { nearestLine } from "./nearestLine";

const line = (top: number, bottom: number) => ({
  getBoundingClientRect: () => ({ top, bottom }),
});

test("each line owns its full height beside a line with different spacing", () => {
  for (const height of [12, 26.2, 48]) {
    const upper = line(0, height);
    const lower = line(height, height + 18);
    for (const lines of [
      [upper, lower],
      [lower, upper],
    ]) {
      for (let y = 0.25; y < height + 18; y += 0.5) {
        expect(nearestLine(lines, y)).toBe(y < height ? upper : lower);
      }
    }
  }
});

test("gaps use the nearer edge and overlapping lines use their centers", () => {
  const upper = line(0, 40);
  const lower = line(46, 56);
  expect(nearestLine([upper, lower], 42)).toBe(upper);
  expect(nearestLine([upper, lower], 44)).toBe(lower);
  const overlap = line(34, 44);
  expect(nearestLine([upper, overlap], 38)).toBe(overlap);
  expect(nearestLine([], 0)).toBeNull();
});
