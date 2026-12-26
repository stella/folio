import { expect, test } from "bun:test";

import { styleDisplayName } from "./styleDisplayName";

test("built-in names read as Word shows them, all others as the file has them", () => {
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
