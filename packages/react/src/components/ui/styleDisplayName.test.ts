import { expect, test } from "bun:test";

import { styleDisplayName, styleLabel } from "./styleDisplayName";

test("built-in names read as the names they are known by, all others as the file has them", () => {
  const shown = {
    "heading 1": "Heading 1",
    "toc 9": "TOC 9",
    "annotation text": "Comment Text",
    "footnote text": "Footnote Text",
    "Body Text": "Body Text",
    "heading 10": "heading 10",
    "nadpis smlouvy": "nadpis smlouvy",
    constructor: "constructor",
  };
  for (const [name, expected] of Object.entries(shown)) {
    expect(styleDisplayName(name)).toBe(expected);
  }
});

test("a style without a name is known by its id or called unnamed, never by its id", () => {
  const label = (styleId: string, name?: string) =>
    styleLabel({ styleId, name }, "Unnamed style");
  expect(label("Heading2")).toBe("Heading 2");
  expect(label("Normal", "")).toBe("Normal");
  expect(label("a7Xq")).toBe("Unnamed style");
  expect(label("constructor")).toBe("Unnamed style");
  expect(label("a7Xq", "heading 1")).toBe("Heading 1");
});
