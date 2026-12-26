import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { paintedPageScale, paintedScale } from "./paintedScale";

let release: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  release = acquireHarnessDom();
});
afterAll(() => release());

// A 16838-twip page: its layout height has a fraction `offsetHeight` rounds
// away.
const A4_HEIGHT = (16838 / 1440) * 96;

/** A page of layout height `height`, painted at `scale`, in a container. */
const pageAt = (height: number, scale: number) => {
  const container = document.createElement("div");
  const page = document.createElement("div");
  page.className = "layout-page";
  page.style.height = `${height}px`;
  page.getBoundingClientRect = () =>
    new DOMRect(0, 0, 816 * scale, height * scale);
  Object.defineProperty(page, "offsetHeight", { value: Math.round(height) });
  const line = document.createElement("div");
  page.append(line);
  container.append(page);
  return { container, page, line };
};

test(
  "a place anywhere on a page comes back within a pixel",
  async () => {
    await assertProperty(
      fc.property(
        fc.double({ min: 200, max: 60_000, noNaN: true }),
        fc.double({ min: 0.25, max: 4, noNaN: true }),
        fc.double({ min: 0, max: 1, noNaN: true }),
        (height, scale, at) => {
          const scaled = paintedScale(pageAt(height, scale).container);
          if (scaled === undefined) return false;
          const place = height * at;
          // Within a pixel of no zoom, the scale is taken as 1; otherwise
          // the inline height keeps six significant digits.
          const bound = scaled === 1 ? 1 / scale : 5e-6 * height;
          return Math.abs((place * scale) / scaled - place) <= bound;
        },
      ),
      { id: "core:painted-scale", numRuns: 200 },
    );
  },
  propertyTestTimeout(10_000),
);

test.each([0.5, 1, 1.5, 2])(
  "a page of fractional height gives the zoom %p",
  (zoom) => {
    const { container, page, line } = pageAt(A4_HEIGHT, zoom);
    for (const scale of [
      paintedScale(container),
      paintedScale(page),
      paintedPageScale(line),
    ])
      expect(scale).toBeCloseTo(zoom, 6);
  },
);

test("a page of fractional height at no zoom gives exactly 1", () => {
  expect(paintedScale(pageAt(A4_HEIGHT, 1).container)).toBe(1);
});

test("a box rounded by the browser at no zoom is not a scale", () => {
  const { container, page } = pageAt(A4_HEIGHT, 1);
  page.getBoundingClientRect = () => new DOMRect(0, 0, 816, 1122.53125);
  expect(paintedScale(container)).toBe(1);
});

test.each([
  { name: "no painted page", scale: 0, height: A4_HEIGHT },
  { name: "a page without its layout height", scale: 1, height: 0 },
])("an element with $name has no scale", ({ scale, height }) => {
  const { container, line } = pageAt(height, scale);
  expect(paintedScale(container)).toBeUndefined();
  expect(paintedPageScale(line)).toBeUndefined();
});

test("an element holding no page has no scale, one on no page is not zoomed", () => {
  const element = document.createElement("div");
  expect(paintedScale(element)).toBeUndefined();
  expect(paintedPageScale(element)).toBe(1);
});
