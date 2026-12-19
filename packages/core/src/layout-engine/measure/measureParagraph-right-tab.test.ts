import { describe, expect, test } from "bun:test";

import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import { calculateTabWidth } from "./tabCalculator";
import type { TabContext } from "./tabCalculator";

// Regression: the legacy `computeTabWidth` in measureParagraph ignored the
// tab stop's `val` field, so a right (`end`) or center stop was measured as
// `stopPx + followingTextWidth`. The painter already right-/center-anchors
// such content via `calculateTabWidth`, so the wrap fired in the measurer
// but not in the painter. See eigenpal #576.
describe("measureParagraph — right/center tab stops (eigenpal #576)", () => {
  test("leading left tab does not shrink to make following text fit the line", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "leading-left-tab-wrap",
          runs: [
            { kind: "tab" },
            { kind: "text", text: "abcdefghijklmno", fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "start", pos: 1500 }],
          },
        },
        150,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
      expect(measure.lines[0]?.toRun).toBe(0);
      expect(measure.lines[1]?.fromRun).toBe(1);
    });
  });

  test("non-leading left tab may shrink to keep tabbed label text on the line", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "label-left-tab",
          runs: [
            { kind: "text", text: "(a)", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "abcdefghijklmno", fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "start", pos: 1500 }],
          },
        },
        150,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
    });
  });

  test("keeps a hanging-indent tab anchored at the paragraph body edge", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "hanging-body-left-tab",
          runs: [
            { kind: "text", text: "abc", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "a".repeat(25), fontSize: 11 },
          ],
          attrs: {
            indent: { left: 30, hanging: 30 },
          },
        },
        150,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
      expect(measure.lines[0]?.toRun).toBe(1);
      expect(measure.lines[1]?.fromRun).toBe(2);
    });
  });

  test("uses conservative justification after a hanging-indent body tab", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-hanging-body-tab",
            runs: [
              { kind: "text", text: "abc", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: `${"a".repeat(24)}z`, fontSize: 11 },
            ],
            attrs: {
              alignment: "justify",
              indent: { left: 30, hanging: 30 },
            },
          },
          150,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: (char) => (char === "z" ? 2.7 : 5),
      },
    );
  });

  test("non-leading left tab keeps its stop before multi-line prose", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "multi-line-label-left-tab",
          runs: [
            { kind: "text", text: "(i)", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "word ".repeat(12), fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "start", pos: 1500 }],
          },
        },
        150,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines.length).toBeGreaterThan(1);
      expect(measure.lines[0]?.toRun).toBe(2);
      expect(measure.lines[0]?.width).toBeGreaterThan(100);
    });
  });

  test("right tab followed by short text does not wrap", () => {
    withFakeTextMeasure(() => {
      // Right tab stop at 5000 twips ≈ 333.33px. With the bug, the measurer
      // advances to the stop unconditionally (tab ≈ 308.33px on top of the
      // 25px title), then the trailing "page" run (20px) overflows the
      // 340px line and starts a new one. After the fix, end-alignment
      // subtracts the trailing width: the tab pulls "page" right of the
      // stop and the whole line fits.
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "right-tab",
          runs: [
            { kind: "text", text: "Title", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "page", fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "end", pos: 5000 }],
          },
        },
        340,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
    });
  });

  test("center tab followed by text does not wrap", () => {
    withFakeTextMeasure(() => {
      // Center stop at 5000 twips ≈ 333.33px. "center" is 30px, so a
      // center-aligned anchor needs only `tabWidth = (333.33 - 20) - 15`,
      // putting the line at 333.33 + 15 = 348.33px — fits in 350. The
      // legacy measurer would report 20 + 313.33 + 30 = 363.33px and wrap.
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "center-tab",
          runs: [
            { kind: "text", text: "left", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "center", fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "center", pos: 5000 }],
          },
        },
        350,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
    });
  });

  test("measurer agrees with calculateTabWidth on the right-tab line width", () => {
    withFakeTextMeasure(() => {
      const block = {
        kind: "paragraph" as const,
        id: "right-tab-width",
        runs: [
          { kind: "text" as const, text: "Title", fontSize: 11 },
          { kind: "tab" as const },
          { kind: "text" as const, text: "7", fontSize: 11 },
        ],
        attrs: {
          tabs: [{ val: "end" as const, pos: 5000 }],
        },
      };

      const measure = measureParagraph(block, 400, {
        fieldValues: NO_FIELD_VALUES,
      });
      const line = measure.lines.at(0);
      expect(line).toBeDefined();

      // What the painter computes end-to-end:
      //   title (5 chars × 5px = 25px) +
      //   tab width that anchors "7" right of the 5000-twip stop +
      //   "7" (10px)
      const titleWidth = 25;
      const followingWidth = 10;
      const tabContext: TabContext = {
        explicitStops: [{ val: "end", pos: 5000 }],
      };
      const tabResult = calculateTabWidth(titleWidth, tabContext, {
        followingWidth,
      });
      const painterLineWidth = titleWidth + tabResult.width + followingWidth;

      expect(
        Math.abs((line?.width ?? 0) - painterLineWidth),
      ).toBeLessThanOrEqual(0.5);
    });
  });

  test("preserves an authored end tab past the right indent inside the content box", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "indented-authored-end-tab",
          runs: [
            { kind: "text", text: "Title", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "7", fontSize: 11 },
          ],
          attrs: {
            indent: { right: 50 },
            tabs: [{ val: "end", pos: 5700 }],
          },
        },
        400,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.width).toBe(380);
    });
  });

  test("bounds an authored LTR end tab outside the content box", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "bounded-ltr-end-tab",
          runs: [
            { kind: "text", text: "Title", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "7", fontSize: 11 },
          ],
          attrs: {
            indent: { right: 50 },
            tabs: [{ val: "end", pos: 7500 }],
          },
        },
        400,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.width).toBe(350);
    });
  });

  test.each([
    {
      label: "after text",
      runs: ["Title"],
      stops: [{ val: "start" as const, pos: 5700 }],
    },
    {
      label: "after an earlier tab",
      runs: ["1.1", "Title"],
      stops: [
        { val: "start" as const, pos: 1500 },
        { val: "start" as const, pos: 5700 },
      ],
    },
  ])(
    "honours an explicit start tab past the right indent $label",
    ({ runs, stops }) => {
      withFakeTextMeasure(() => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "indented-explicit-start-tab",
            runs: [
              ...runs.flatMap((text) => [
                { kind: "text" as const, text, fontSize: 11 },
                { kind: "tab" as const },
              ]),
              { kind: "text", text: "7", fontSize: 11 },
            ],
            attrs: {
              indent: { right: 50 },
              tabs: stops,
            },
          },
          400,
          { fieldValues: NO_FIELD_VALUES },
        );

        // The stop sits at 380 px, past the 350 px right-indent edge but inside
        // the 400 px content box, so "7" starts there instead of being pulled
        // back to end at the indent.
        expect(measure.lines).toHaveLength(1);
        expect(measure.lines.at(0)?.width).toBe(385);
      });
    },
  );

  test("bounds an explicit start tab whose content would leave the content box", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "bounded-explicit-start-tab",
          runs: [
            { kind: "text", text: "Title", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "7777777777", fontSize: 11 },
          ],
          attrs: {
            indent: { right: 50 },
            tabs: [{ val: "start", pos: 5700 }],
          },
        },
        400,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.width).toBe(350);
    });
  });

  test("preserves a header/footer end tab authored beyond the body width", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "header-end-tab-in-page-margin",
          runs: [
            { kind: "text", text: "Title", fontSize: 11 },
            { kind: "tab" },
            { kind: "text", text: "7", fontSize: 11 },
          ],
          attrs: {
            tabs: [{ val: "end", pos: 7500 }],
          },
        },
        400,
        { fieldValues: NO_FIELD_VALUES, allowEndTabOverflow: true },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.width).toBe(500);
    });
  });

  test("preserves the logical endpoint of an RTL TOC end tab", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "rtl-toc-end-tab",
            runs: [
              { kind: "text", text: "عنوان عربي", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "1", fontSize: 11 },
            ],
            attrs: {
              bidi: true,
              alignment: "justify",
              indent: { left: 48, right: 48, hanging: 48 },
              tabs: [{ val: "end", pos: 9000, leader: "dot" }],
            },
          },
          624,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]?.width).toBe(600);
      },
      { charWidth: () => 5 },
    );
  });

  test("uses the same inferred RTL direction for measurement and painting", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "inferred-rtl-end-tab",
            runs: [
              { kind: "text", text: "عنوان عربي", fontSize: 11, rtl: true },
              { kind: "tab" },
              { kind: "text", text: "1", fontSize: 11, rtl: true },
            ],
            attrs: {
              indent: { left: 48, right: 48, hanging: 48 },
              tabs: [{ val: "end", pos: 9000, leader: "dot" }],
            },
          },
          624,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]?.width).toBe(600);
      },
      { charWidth: () => 5 },
    );
  });

  test("does not expand an RTL line to a tab stop beyond the content box", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "bounded-rtl-end-tab",
            runs: [
              { kind: "text", text: "عنوان عربي", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "1", fontSize: 11 },
            ],
            attrs: {
              bidi: true,
              indent: { left: 48, right: 48, hanging: 48 },
              tabs: [{ val: "end", pos: 100_000_000, leader: "dot" }],
            },
          },
          624,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines.every(({ width }) => width <= 624)).toBe(true);
      },
      { charWidth: () => 5 },
    );
  });

  test("does not expand an RTL end tab through a right-side float", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "rtl-end-tab-right-float",
            runs: [
              { kind: "text", text: "عنوان عربي", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "1", fontSize: 11 },
            ],
            attrs: {
              bidi: true,
              indent: { left: 48, right: 48, hanging: 48 },
              tabs: [{ val: "end", pos: 9000, leader: "dot" }],
            },
          },
          624,
          {
            fieldValues: NO_FIELD_VALUES,
            floatingZones: [
              { leftMargin: 0, rightMargin: 300, topY: 0, bottomY: 100 },
            ],
          },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]).toMatchObject({
          width: 276,
          rightOffset: 300,
        });
      },
      { charWidth: () => 5 },
    );
  });

  test("includes a left-side float in the RTL tab coordinate", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "rtl-end-tab-left-float",
            runs: [
              { kind: "text", text: "عنوان عربي", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "1", fontSize: 11 },
            ],
            attrs: {
              bidi: true,
              indent: { left: 48, right: 48, hanging: 48 },
              tabs: [{ val: "end", pos: 9000, leader: "dot" }],
            },
          },
          624,
          {
            fieldValues: NO_FIELD_VALUES,
            floatingZones: [
              { leftMargin: 300, rightMargin: 0, topY: 0, bottomY: 100 },
            ],
          },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]).toMatchObject({ width: 300, leftOffset: 300 });
      },
      { charWidth: () => 5 },
    );
  });

  test("right tab reserves rotated inline image bbox width in following width", () => {
    withFakeTextMeasure(() => {
      const block = {
        kind: "paragraph" as const,
        id: "tab-rotated-inline",
        runs: [
          { kind: "text" as const, text: "Title", fontSize: 11 },
          { kind: "tab" as const },
          {
            kind: "image" as const,
            src: "img.png",
            width: 40,
            height: 20,
            rotation: 90,
          },
        ],
        attrs: {
          tabs: [{ val: "end" as const, pos: 5000 }],
        },
      };

      const measure = measureParagraph(block, 400, {
        fieldValues: NO_FIELD_VALUES,
      });
      const line = measure.lines.at(0);
      expect(line).toBeDefined();

      const titleWidth = 25;
      const followingWidth = 20;
      const tabResult = calculateTabWidth(
        titleWidth,
        {
          explicitStops: [{ val: "end", pos: 5000 }],
        },
        {
          followingWidth,
        },
      );
      const painterLineWidth = titleWidth + tabResult.width + followingWidth;
      expect(
        Math.abs((line?.width ?? 0) - painterLineWidth),
      ).toBeLessThanOrEqual(0.5);
    });
  });
});

describe("measureParagraph — tab to a default stop past the line end", () => {
  test("moves the tab to the next line and advances it from there", () => {
    withFakeTextMeasure(
      () => {
        // 195 px of text leaves the next 48 px default stop (240 px) past
        // the 200 px line; the tab restarts at 48 px on the next line.
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "default-tab-past-line-end",
            runs: [
              { kind: "text", text: "a".repeat(39) },
              { kind: "tab" },
              { kind: "text", text: "bb" },
            ],
            attrs: { defaultTabStopTwips: 720 },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.toRun).toBe(0);
        expect(measure.lines[1]?.fromRun).toBe(1);
        expect(measure.lines[1]?.width).toBe(58);
      },
      { charWidth: () => 5 },
    );
  });

  test("moves a closing tab with nothing after it to its own line", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "closing-default-tab-past-line-end",
            runs: [{ kind: "text", text: "a".repeat(39) }, { kind: "tab" }],
            attrs: { defaultTabStopTwips: 720 },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.width).toBe(195);
        expect(measure.lines[1]?.fromRun).toBe(1);
        expect(measure.lines[1]?.width).toBe(48);
      },
      { charWidth: () => 5 },
    );
  });

  test("moves a tab past the right indent to the next line", () => {
    withFakeTextMeasure(
      () => {
        // The right indent ends the line at 180 px; the 192 px stop lies
        // inside the content box but past the line.
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "default-tab-past-right-indent",
            runs: [
              { kind: "text", text: "a".repeat(34) },
              { kind: "tab" },
              { kind: "text", text: "bb" },
            ],
            attrs: { defaultTabStopTwips: 720, indent: { right: 20 } },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[1]?.fromRun).toBe(1);
        expect(measure.lines[1]?.width).toBe(58);
      },
      { charWidth: () => 5 },
    );
  });

  test("lands a wrapped trailing tab on the first authored stop", () => {
    withFakeTextMeasure(
      () => {
        // Center and end stops fill the line; past the end stop only the
        // default grid remains, beyond the line, so the third tab wraps and
        // centers "22" on the 100 px stop of the next line.
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "wrapped-tab-to-center-stop",
            runs: [
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "text", text: "22" },
            ],
            attrs: {
              defaultTabStopTwips: 720,
              tabs: [
                { val: "center", pos: 1500 },
                { val: "end", pos: 3000 },
              ],
            },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[1]?.fromRun).toBe(2);
        expect(measure.lines[1]?.width).toBe(105);
      },
      { charWidth: () => 5 },
    );
  });

  test("closes the line on an overflowing default tab before preserved leading spaces without extra continuation advance", () => {
    withFakeTextMeasure(
      () => {
        // Left indent 20 px leaves 280 px on the 300 px line. Six 48 px grid
        // tabs reach 288 px; the seventh default stop (336 px) lies past the
        // 300 px edge. Starting line 2 at the indent (no extra 28 px tab
        // advance) fits 40 spaces (200 px) plus "alpha beta gam" (70 px) =
        // 270 px on one continuation line instead of wrapping to a third line.
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "overflowing-default-tab-before-leading-spaces",
            runs: [
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "text", text: `${" ".repeat(40)}alpha beta gam` },
            ],
            attrs: {
              defaultTabStopTwips: 720,
              indent: { left: 20 },
            },
          },
          300,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.toRun).toBe(6);
        expect(measure.lines[0]?.width).toBe(268);
        expect(measure.lines[1]?.fromRun).toBe(7);
        expect(measure.lines[1]?.fromChar).toBe(0);
        expect(measure.lines[1]?.width).toBe(270);
      },
      { charWidth: () => 5 },
    );
  });

  test("only consumes the tab when the padding spans its stop and repeating it would wrap", () => {
    withFakeTextMeasure(
      () => {
        for (const [remainingSpaces, letters, firstRun] of [
          [9, 2, 1],
          [0, 35, 1],
          [9, 26, 2],
        ] as const) {
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "split-padding",
              runs: [
                { kind: "text", text: "a".repeat(39) },
                { kind: "tab" },
                { kind: "text", text: " " },
                {
                  kind: "text",
                  text: " ".repeat(remainingSpaces) + "b".repeat(letters),
                },
              ],
              attrs: { defaultTabStopTwips: 720 },
            },
            200,
            { fieldValues: NO_FIELD_VALUES },
          );
          expect(measure.lines[1]?.fromRun).toBe(firstRun);
        }
      },
      { charWidth: () => 5 },
    );
  });

  test("keeps an authored explicit stop before leading spaces", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "explicit-start-tab-before-leading-spaces",
            runs: [
              { kind: "text", text: "Title", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "  7", fontSize: 11 },
            ],
            attrs: {
              indent: { right: 50 },
              tabs: [{ val: "start", pos: 5700 }],
            },
          },
          400,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]?.width).toBe(395);
      },
      { charWidth: () => 5 },
    );
  });
});
