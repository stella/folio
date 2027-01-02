import { afterAll, beforeAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { DEFAULT_TEXTBOX_MARGINS } from "../layout-engine/types";
import type {
  Page,
  ParagraphBlock,
  ParagraphMeasure,
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../layout-engine/types";
import { testPageFields } from "./__tests__/testPageFields";
import type { BlockLookup } from "./index";
import { renderPages } from "./renderPage";
import { renderTextBoxFragment } from "./renderTextBox";
import { REVIEW_BAR_CLASS } from "./reviewBar";

let releaseDom = () => {};
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const changed: ParagraphBlock = {
  kind: "paragraph",
  id: "changed",
  runs: [{ kind: "text", text: "added", isInsertion: true }],
};
const changedMeasure: ParagraphMeasure = {
  kind: "paragraph",
  lines: [],
  totalHeight: 20,
};
const box: TextBoxBlock = {
  kind: "textBox",
  id: "box",
  width: 200,
  height: 40,
  textWrap: "none",
  content: [changed],
};
const boxMeasure: TextBoxMeasure = {
  kind: "textBox",
  width: 200,
  height: 40,
  cornerRadius: 0,
  contentInsets: DEFAULT_TEXTBOX_MARGINS,
  innerMeasures: [changedMeasure],
};
const boxFragment: TextBoxFragment = {
  kind: "textBox",
  blockId: "box",
  x: 72,
  y: 120,
  width: 200,
  height: 40,
};

const barsIn = (element: HTMLElement) => [
  ...element.querySelectorAll<HTMLElement>(`.${REVIEW_BAR_CLASS}`),
];

test("a view without changes takes the lines off a page it shares with another view", () => {
  const blockLookup: BlockLookup = new Map();
  blockLookup.set("changed", { block: changed, measure: changedMeasure });
  blockLookup.set("box", { block: box, measure: boxMeasure });
  // As many pages as it takes for a repaint to keep the pages it can.
  const pages = Array.from({ length: 9 }, (_, index): Page => ({
    number: index + 1,
    logicalNumber: index + 1,
    fragments: [
      {
        kind: "paragraph",
        blockId: "changed",
        x: 72,
        y: 72,
        width: 600,
        height: 20,
        fromLine: 0,
        toLine: 0,
      },
      boxFragment,
    ],
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    size: { w: 744, h: 1056 },
  }));
  const container = document.createElement("div");
  for (const hideReviewBars of [false, true, false]) {
    renderPages(pages, container, { blockLookup, hideReviewBars });
    const changes = container.querySelectorAll('[data-tracked-changes="true"]');
    expect(changes.length).toBeGreaterThanOrEqual(2);
    expect(barsIn(container)).toHaveLength(hideReviewBars ? 0 : changes.length);
  }
});

test.each([false, true])(
  "a text box has its line beside its own text, in a table cell: %p",
  (insideTableCell) => {
    const element = renderTextBoxFragment(
      boxFragment,
      box,
      boxMeasure,
      { ...testPageFields(), section: "body", reviewBarX: 48, insideTableCell },
      { document },
    );
    expect(barsIn(element).map(({ style }) => style.left)).toEqual(["-24px"]);
  },
);
