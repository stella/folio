import { expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../../test/harnessDom";
import { findHeaderFooterOnPage } from "./findHfPmSpans";

test("repeated parts resolve by page, kind and relationship together", () => {
  const release = acquireHarnessDom();
  try {
    const pages = document.createElement("div");
    for (const pageNumber of [1, 2, 3]) {
      const page = document.createElement("div");
      page.dataset["pageNumber"] = String(pageNumber);
      pages.append(page);
      for (const kind of ["header", "footer"] as const) {
        const element = document.createElement("div");
        element.className = "layout-page-" + kind;
        const rId = kind + (pageNumber === 1 ? "First" : "Default");
        element.dataset["rid"] = rId;
        page.append(element);
        expect(findHeaderFooterOnPage(pages, kind, pageNumber)).toEqual({
          kind,
          rId,
          element,
        });
      }
    }
    for (const missing of [0, -1, 1.5, 4, Number.NaN]) {
      expect(findHeaderFooterOnPage(pages, "header", missing)).toBeNull();
    }
  } finally {
    release();
  }
});
