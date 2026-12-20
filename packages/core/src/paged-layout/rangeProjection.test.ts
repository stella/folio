import { afterAll, beforeAll, describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  measureContentLeft,
  measureDirectiveGutter,
  projectRangesToRects,
} from "./rangeProjection";

let release: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  release = acquireHarnessDom();
});
afterAll(() => release());

describe("pages without a box", () => {
  test("project nothing instead of a place measured against no size", async () => {
    const holder = document.createElement("div");
    const pages = document.createElement("div");
    const overlay = document.createElement("div");
    overlay.dataset["testid"] = "selection-overlay";
    pages.innerHTML =
      '<div class="layout-page"><div class="layout-page-content"><span class="layout-run" data-pm-start="1" data-pm-end="5">text</span></div></div>';
    holder.append(pages, overlay);

    expect(measureDirectiveGutter(pages)).toBeNull();
    expect(measureContentLeft(pages)).toBeNull();
    expect(
      await projectRangesToRects([{ from: 1, to: 5 }], {
        pagesContainer: pages,
        layout: null,
        blocks: [],
        measures: [],
      }),
    ).toEqual([]);
  });
});
