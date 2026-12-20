import { afterAll, beforeAll, describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { paintedPageScale } from "./paintedPageScale";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

// A 16838-twip page: its layout height has a fraction `offsetHeight` rounds
// away. The inline value keeps six significant digits in a browser and the
// painted box is kept in 1/64 px, so the zoom is read to within a millionth.
const A4_HEIGHT = (16838 / 1440) * 96;

/** A line on a page of layout height `height`, painted at `zoom`. */
const lineOnPage = (height: number, zoom: number): HTMLElement => {
  const page = document.createElement("div");
  page.className = "layout-page";
  page.style.height = `${height}px`;
  page.getBoundingClientRect = () =>
    new DOMRect(0, 0, 794 * zoom, height * zoom);
  Object.defineProperty(page, "offsetHeight", { value: Math.round(height) });
  const line = document.createElement("div");
  page.append(line);
  return line;
};

describe("paintedPageScale", () => {
  test.each([0.5, 1, 1.5, 2])(
    "a page of fractional height gives the zoom %p",
    (zoom) => {
      expect(paintedPageScale(lineOnPage(A4_HEIGHT, zoom))).toBeCloseTo(
        zoom,
        6,
      );
    },
  );

  test("an element on no page is painted at 1", () => {
    expect(paintedPageScale(document.createElement("div"))).toBe(1);
  });

  test("a page that is not laid out is painted at 1", () => {
    expect(paintedPageScale(lineOnPage(A4_HEIGHT, 0))).toBe(1);
  });
});
