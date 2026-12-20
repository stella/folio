import { afterAll, beforeAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { resolveHeaderFooterSelectionGeometry } from "./HeaderFooterSelectionOverlay";

let release: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  release = acquireHarnessDom();
});
afterAll(() => release());

for (const kind of ["header", "footer"] as const) {
  for (const edge of ["leading", "trailing"] as const) {
    test(`${kind} caret follows the painted run at a collapsed ${edge} edge`, () => {
      const pages = document.createElement("div");
      pages.getBoundingClientRect = () => new DOMRect(10, 20, 600, 900);
      for (const number of [1, 2]) {
        const page = document.createElement("div");
        page.className = "layout-page";
        page.dataset["pageNumber"] = String(number);
        const slot = document.createElement("div");
        slot.className = `layout-page-${kind}`;
        slot.dataset["rid"] = "shared";
        const line = document.createElement("div");
        line.className = "layout-line";
        const y = number * 200;
        line.getBoundingClientRect = () => new DOMRect(30, y, 400, 50);
        Object.defineProperty(line, "offsetWidth", { value: 200 });
        const run = document.createElement("span");
        const spaces = document.createElement("span");
        const leading = edge === "leading";
        run.dataset["pmStart"] = leading ? "5" : "1";
        run.dataset["pmEnd"] = leading ? "7" : "3";
        run.getBoundingClientRect = () => new DOMRect(40, y + 4, 60, 32);
        spaces.dataset["pmStart"] = "3";
        spaces.dataset["pmEnd"] = "5";
        spaces.dataset["collapsedSpaceAdvance"] = "4";
        spaces.setAttribute(`data-collapsed-${edge}-spaces`, "true");
        spaces.getBoundingClientRect = () =>
          new DOMRect(leading ? 40 : 100, y + 36, 0, 0);
        line.append(...(leading ? [spaces, run] : [run, spaces]));
        slot.append(line);
        page.append(slot);
        pages.append(page);
      }

      for (const pos of [3, 4, 5]) {
        const selection = {
          kind,
          rId: "shared",
          from: pos,
          to: pos,
          pageNumber: 2,
        };
        const geometry = resolveHeaderFooterSelectionGeometry(
          pages,
          selection,
          2,
        );
        expect(geometry).toEqual({
          caret: {
            x: edge === "leading" ? 15 : 45 + (pos - 3) * 4,
            y: 192,
            height: 16,
          },
          ranges: [],
        });
      }
    });
  }
}
