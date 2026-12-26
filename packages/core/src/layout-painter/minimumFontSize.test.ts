import { afterAll, beforeAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { paintedTextScale } from "../utils/paintedScale";
import { keepDocumentTextSize } from "./minimumFontSize";

let releaseDom: (() => void) | undefined;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom?.());

const PAGE = `
  <div class="layout-paragraph">
    <div class="layout-line" style="height: 20px; margin-left: 5px; text-indent: 10px">
      <span id="small" style="font-size: 8px; letter-spacing: 1px">small</span>
      <span id="hidden" style="font-size: 0px">hidden</span>
      <span id="large" style="font-size: 40px">large</span>
    </div>
  </div>
  <div class="layout-paragraph">
    <div class="layout-line" id="untouched" style="height: 50px"><span style="font-size: 40px">large</span></div>
  </div>`;

const paintedPage = (): HTMLElement => {
  const page = document.createElement("div");
  page.style.fontSize = "30px";
  page.innerHTML = PAGE;
  return page;
};

const styleOf = (page: HTMLElement, selector: string): CSSStyleDeclaration => {
  const element = page.querySelector<HTMLElement>(selector);
  if (!element) {
    throw new TypeError(`Expected ${selector}`);
  }
  return element.style;
};

test("a page keeps its markup where no minimum applies", () => {
  const page = paintedPage();
  keepDocumentTextSize(page, 0);
  expect(page.innerHTML).toBe(PAGE);
});

test("a line below the minimum is magnified whole and scaled back", () => {
  const page = paintedPage();
  keepDocumentTextSize(page, 16);

  expect(styleOf(page, "#small").fontSize).toBe("16px");
  expect(styleOf(page, "#small").letterSpacing).toBe("2px");
  expect(styleOf(page, "#large").fontSize).toBe("80px");
  expect(Number.parseFloat(styleOf(page, "#hidden").fontSize)).toBe(0);

  const line = styleOf(page, ".layout-line");
  expect(line.transform).toBe("scale(0.5)");
  expect(line.fontSize).toBe("60px");
  expect(line.textIndent).toBe("20px");
  // Its place among the other lines is the page's own.
  expect(line.marginLeft).toBe("5px");
  expect(
    Number.parseFloat(line.height) + Number.parseFloat(line.marginBottom),
  ).toBe(20);

  const [small, large] = ["#small", "#untouched"].map((selector) =>
    page.querySelector(selector),
  );
  expect(small && paintedTextScale(small)).toBe(2);
  expect(large && paintedTextScale(large)).toBe(1);
  expect(styleOf(page, "#untouched").cssText).toBe("height: 50px;");
});

test("a line's own font size counts before the one it inherits", () => {
  const page = paintedPage();
  page.innerHTML = `
    <div class="layout-line" id="below" style="height: 20px; font-size: 4px"><span style="font-size: 8px">small</span></div>
    <div class="layout-line" id="above" style="height: 20px; font-size: 20px"><span>text</span></div>`;
  page.style.fontSize = "10px";
  keepDocumentTextSize(page, 16);

  expect(styleOf(page, "#below").fontSize).toBe("16px");
  expect(styleOf(page, "#below").transform).toBe("scale(0.25)");
  expect(styleOf(page, "#above").fontSize).toBe("20px");
  expect(styleOf(page, "#above").transform).toBe("");
});
