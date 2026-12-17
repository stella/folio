import { expect, type Locator, test } from "@playwright/test";

import { mintListInstance } from "../../packages/core/src/docx/listNumberingInstances";
import { NO_NUMBERING_IDS_IN_USE } from "../../packages/core/src/docx/numberingIds";
import { ptToPx } from "../../packages/core/src/layout-engine/measure/measureHelpers";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const TEXT = "List item";
const NEXT = "Next line";
const TEXT_HALF_POINTS = 24;

/** A two-line list item whose number is set in its own size. */
const listItem = (numberHalfPoints: number) => {
  const source = createEmptyDocument({ initialText: TEXT });
  const first = source.package.document.content.at(0);
  if (first?.type !== "paragraph") throw new TypeError("Expected a paragraph");
  const numbering = mintListInstance(
    undefined,
    { kind: "numbered" },
    NO_NUMBERING_IDS_IN_USE,
  );
  source.package.numbering = numbering.definitions;
  const fontFamily = { ascii: "Arial", hAnsi: "Arial" };
  first.formatting = {
    numPr: { kind: "reference", numId: numbering.numId, ilvl: 0 },
    runProperties: { fontFamily, fontSize: numberHalfPoints },
  };
  first.content = [
    {
      type: "run",
      formatting: { fontFamily, fontSize: TEXT_HALF_POINTS },
      content: [
        { type: "text", text: TEXT },
        { type: "break" },
        { type: "text", text: NEXT },
      ],
    },
  ];
  return source;
};

/** Where the item's lines and the glyphs of its number are on the page. */
const measureItem = (item: Locator) =>
  item.evaluate((element) => {
    const lines = [...element.querySelectorAll(".layout-line")].map((line) =>
      line.getBoundingClientRect(),
    );
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    const number = walker.nextNode();
    if (number?.textContent !== "1.") throw new TypeError("Missing number");
    const range = document.createRange();
    range.selectNodeContents(number);
    const glyphs = range.getBoundingClientRect();
    return {
      heights: lines.map(({ height }) => height),
      tops: lines.map(({ top }) => top),
      number: { top: glyphs.top, bottom: glyphs.bottom },
    };
  });

for (const renderer of ["legacy", "display-list"]) {
  test(`${renderer}: a number larger than its text raises only its own line`, async ({
    page,
  }) => {
    await page.goto(
      `/?session=canonical&file=sample.docx&pageRenderer=${renderer}`,
    );
    await page.waitForSelector(".layout-page");
    const item = page.locator(".layout-page .layout-paragraph", {
      hasText: TEXT,
    });
    const measure = async (numberHalfPoints: number) => {
      await page.evaluate(
        (document) =>
          globalThis.__folioPlayground?.getEditorRef()?.loadDocument(document),
        listItem(numberHalfPoints),
      );
      await expect(item.getByText("1.", { exact: true })).toHaveCSS(
        "font-size",
        `${ptToPx(numberHalfPoints / 2)}px`,
      );
      await page.evaluate(async () => {
        await document.fonts.ready;
      });
      return await measureItem(item);
    };

    const plain = await measure(TEXT_HALF_POINTS);
    const raised = await measure(2 * TEXT_HALF_POINTS);

    const [textHeight = Number.NaN] = plain.heights;
    expect(plain.heights).toHaveLength(2);
    expect(plain.heights[1]).toBeCloseTo(textHeight, 1);
    expect(raised.heights).toHaveLength(2);
    expect(raised.heights[0]).toBeCloseTo(2 * textHeight, 1);
    expect(raised.heights[1]).toBeCloseTo(textHeight, 1);

    const [firstTop = Number.NaN, secondTop = Number.NaN] = raised.tops;
    expect(secondTop - firstTop).toBeCloseTo(2 * textHeight, 1);
    expect(raised.number.top).toBeGreaterThanOrEqual(firstTop);
    expect(raised.number.bottom).toBeLessThanOrEqual(secondTop);
  });
}
