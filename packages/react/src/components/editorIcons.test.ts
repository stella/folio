import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";

import { expect, test } from "bun:test";

import * as icons from "./editorIcons";

test("editor glyphs are decorative, scalable and self-contained", () => {
  for (const Icon of Object.values(icons)) {
    const svg = renderToStaticMarkup(
      createElement(Icon, { size: 17, className: "toolbar", strokeWidth: 1.5 }),
    );
    expect(svg).toContain('width="17" height="17"');
    expect(svg).toContain('stroke-width="1.5"');
    expect(svg).toContain('aria-hidden="true"');
    expect(svg).toContain(' toolbar"');
    expect(svg).toMatch(/<(?:path|line|circle|rect) /u);
    expect(svg).not.toContain("href=");
  }
});
