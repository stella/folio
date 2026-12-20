import { afterAll, beforeAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  headerFooterSelectionForPaint,
  resolveHeaderFooterSelectionGeometry,
} from "./HeaderFooterSelectionOverlay";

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
        // Painted at twice its own size.
        page.style.height = "200px";
        page.getBoundingClientRect = () =>
          new DOMRect(10, 20 + (number - 1) * 400, 600, 400);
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
        if (!leading) {
          const next = document.createElement("span");
          next.dataset["pmStart"] = "5";
          next.dataset["pmEnd"] = "7";
          next.dataset["collapsedSpaceAdvance"] = "3";
          next.dataset["collapsedTrailingSpaces"] = "true";
          next.getBoundingClientRect = spaces.getBoundingClientRect;
          line.append(next);
        }
        slot.append(line);
        page.append(slot);
        pages.append(page);
      }

      const root = document.createElement("div");
      root.dataset["folioScroll"] = "";
      Object.defineProperty(root, "clientHeight", { value: 100 });
      root.getBoundingClientRect = () => new DOMRect(10, 380, 600, 100);
      root.append(pages);
      for (const [index, slot] of pages
        .querySelectorAll<HTMLElement>("[data-rid]")
        .entries()) {
        slot.getBoundingClientRect = () =>
          new DOMRect(30, (index + 1) * 200, 400, 50);
      }
      const positions =
        edge === "leading" ? [15, 15, 15] : [45, 49, 53, 56, 59];
      for (const [offset, x] of positions.entries()) {
        const pos = 3 + offset;
        const selection = {
          kind,
          rId: "shared",
          from: pos,
          to: pos,
          pageNumber: 2,
        };
        const geometry = resolveHeaderFooterSelectionGeometry(pages, selection);
        expect(
          resolveHeaderFooterSelectionGeometry(pages, {
            kind,
            rId: "shared",
            from: pos,
            to: pos,
          }),
        ).toEqual(geometry);
        expect(
          resolveHeaderFooterSelectionGeometry(pages, {
            ...selection,
            pageNumber: 3,
          }).caret,
        ).toBeNull();
        expect(geometry).toEqual({
          caret: {
            x,
            y: 192,
            height: 16,
          },
          ranges: [],
        });
      }
    });
  }
}

test("only the focused editable story paints a caret while ranges survive blur", () => {
  const selection = { kind: "header", rId: "shared", from: 1, to: 1 } as const;
  const range = { ...selection, to: 3 };
  for (const editable of [true, false])
    for (const focused of [true, false]) {
      const view = { editable, hasFocus: () => focused };
      expect(headerFooterSelectionForPaint(selection, view)).toBe(
        editable && focused ? selection : null,
      );
      expect(headerFooterSelectionForPaint(range, view)).toBe(range);
    }
  expect(headerFooterSelectionForPaint(selection, null)).toBeNull();
});
