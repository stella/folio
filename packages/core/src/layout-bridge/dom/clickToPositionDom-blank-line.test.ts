import { describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../../test/harnessDom";
import { clickToPositionDom } from "./clickToPositionDom";

const LINE_START = 15;

/** Clicks a blank line, painted as the display list does, inside `story`. */
const clickBlankLine = (story: string, attributes = "") => {
  const release = acquireHarnessDom();
  const { elementsFromPoint } = document;
  try {
    document.body.innerHTML = `<div class="layout-page"><div class="${story}">
      <div ${attributes}><div class="layout-paragraph">
        <div class="layout-empty-run" data-pm-start="${LINE_START}"></div>
      </div></div></div></div>`;
    const hits: Element[] = [];
    let hit = document.querySelector(".layout-empty-run");
    for (; hit; hit = hit.parentElement) hits.push(hit);
    document.elementsFromPoint = () => hits;
    return clickToPositionDom(document.body, 0, 0);
  } finally {
    document.elementsFromPoint = elementsFromPoint;
    document.body.innerHTML = "";
    release();
  }
};

describe("a click on a blank line", () => {
  test("of the body lands on the line", () => {
    expect(clickBlankLine("layout-page-content")).toBe(LINE_START);
  });

  test.each([
    ["header", "layout-page-header", ""],
    ["footer", "layout-page-footer", ""],
    [
      "footnote",
      "layout-page-content",
      'data-note-kind="footnote" data-note-id="1"',
    ],
  ])(
    "of a %s does not give the body its position",
    (_name, story, attributes) => {
      expect(clickBlankLine(story, attributes)).not.toBe(LINE_START);
    },
  );
});
