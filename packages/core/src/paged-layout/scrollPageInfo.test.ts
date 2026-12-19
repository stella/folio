import { describe, expect, test } from "bun:test";

import { computeScrollPageInfo, updateScrollPageTotal } from "./scrollPageInfo";

describe("scroll page info", () => {
  test("layout pages and height lists agree at every scaled page boundary", () => {
    const heights = [740, 670, 800];
    const pages = heights.map((h) => ({ size: { h } }));
    for (const zoom of [0.5, 1, 1.5, 2]) {
      const clientHeight = 220;
      for (const [center, currentPage] of [
        [763, 1],
        [764, 2],
        [1457, 2],
        [1458, 3],
        [2600, 3],
      ] as const) {
        const metrics = {
          clientHeight,
          zoom,
          viewportPaddingTop: 24,
          pageGap: 24,
          scrollTop: center * zoom - clientHeight / 2,
        };
        for (const pageHeights of [heights, pages]) {
          expect(computeScrollPageInfo({ ...metrics, pageHeights })).toEqual({
            currentPage,
            totalPages: pages.length,
          });
        }
        expect(
          computeScrollPageInfo({ ...metrics, pageHeights: [] }),
        ).toBeNull();
      }
    }
  });

  test("clamps current page when the document shrinks", () => {
    expect(
      updateScrollPageTotal(
        { currentPage: 10, totalPages: 10, visible: true },
        3,
      ),
    ).toEqual({
      currentPage: 3,
      totalPages: 3,
      visible: true,
    });
  });

  test("preserves current page when it remains in range", () => {
    expect(
      updateScrollPageTotal(
        { currentPage: 2, totalPages: 5, visible: true },
        4,
      ),
    ).toEqual({
      currentPage: 2,
      totalPages: 4,
      visible: true,
    });
  });
});
