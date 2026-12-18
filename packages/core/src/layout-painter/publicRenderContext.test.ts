import { expect, test } from "bun:test";

import {
  layoutPageFieldContext,
  type RenderContext,
  renderPage,
} from "@stll/folio-core/layout-painter";

import { fakeDocument } from "./__tests__/fakeDom";

test("a consumer of the public entry builds a render context and paints a page", () => {
  const page = {
    number: 2,
    logicalNumber: 2,
    sectionIndex: 0,
    fragments: [],
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
    size: { w: 816, h: 1056 },
  };
  const context = {
    ...layoutPageFieldContext({
      page,
      totalPages: 3,
      sectionPageCounts: new Map([[0, 3]]),
      runningStyleReferences: undefined,
    }),
    section: "body",
  } as const satisfies RenderContext;

  expect(context).toMatchObject({
    pageNumber: 2,
    totalPages: 3,
    sectionPages: 3,
  });
  const element = renderPage(page, context, { document: fakeDocument });
  expect(element.dataset["pageNumber"]).toBe("2");
});
