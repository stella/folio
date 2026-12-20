import { expect, test } from "bun:test";

import { autocompleteCaretPosition } from "./autocompleteCaretPosition";

const caret = { x: 24, y: 48, height: 18, pageIndex: 0 };

test("ghost text starts at a caret in the page's own text", () => {
  expect(
    autocompleteCaretPosition({ type: "shown", container: "page", caret }),
  ).toEqual(caret);
});

test("ghost text stays out of a table cell, whose caret is shown", () => {
  expect(
    autocompleteCaretPosition({ type: "shown", container: "tableCell", caret }),
  ).toBeNull();
});

test("ghost text needs a caret the page shows", () => {
  expect(
    autocompleteCaretPosition({ type: "hidden", pageIndex: 0, y: 48 }),
  ).toBeNull();
  expect(autocompleteCaretPosition({ type: "notFound" })).toBeNull();
});
