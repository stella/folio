import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { MeasuredLine, ParagraphBlock } from "../layout-engine/types";
import { fakeDocument } from "./__tests__/fakeDom";
import type { FakeElement } from "./__tests__/fakeDom";
import { renderLine } from "./renderParagraph";

setDefaultTimeout(propertyTestTimeout(10_000));

const LINE_WIDTH_PX = 600;
const TWIPS_PER_PX = 15;
const PX_PER_PT = 96 / 72;

/** Each leader's character and its width as a share of the font size. */
const LEADERS = {
  dot: [".", 0.25],
  hyphen: ["-", 0.33],
  underscore: ["_", 0.5],
  middleDot: ["·", 0.28],
  heavy: ["_", 0.5],
} as const;
const WIDTH_SHARES = new Map<string, number>(Object.values(LEADERS));

const fontPx = (font: string): number =>
  Number.parseFloat(font.slice(font.search(/\d+(?:\.\d+)?px/u)));

/** The painter's document, with a canvas that measures by face and size. */
const paintDocument = {
  createElement: (tagName: string) =>
    tagName === "canvas"
      ? {
          getContext: () => ({
            font: "",
            measureText(this: { font: string }, text: string) {
              const em = fontPx(this.font);
              const shares = [...text].map(
                (char) => WIDTH_SHARES.get(char) ?? 0.5,
              );
              return { width: em * shares.reduce((sum, w) => sum + w, 0) };
            },
          }),
        }
      : fakeDocument.createElement(tagName),
  // SAFETY: the line painter creates elements and measures on a canvas only.
} as unknown as Document;

const tabCase = fc.record({
  leader: fc.constantFrom("dot", "hyphen", "underscore", "middleDot", "heavy"),
  fontSize: fc.integer({ min: 6, max: 36 }),
  letterSpacing: fc.constantFrom(undefined, -0.5, 1.5),
  horizontalScale: fc.constantFrom(undefined, 50, 200),
  superscript: fc.boolean(),
  firstLineIndentPx: fc.constantFrom(-24, 0, 24),
  isRtl: fc.boolean(),
  // An end stop on the right edge gives the tab what the line leaves; a start
  // stop inside the line gives it a width of its own.
  stop: fc.oneof(
    fc.constant({ val: "end" as const, px: LINE_WIDTH_PX }),
    fc.record({
      val: fc.constant("start" as const),
      px: fc.integer({ min: 100, max: 500 }),
    }),
  ),
});

test("a tab leader starts where its tab starts and reaches at most one character past its end", async () => {
  await assertProperty(
    fc.property(
      tabCase,
      ({
        leader,
        fontSize,
        firstLineIndentPx,
        isRtl,
        stop,
        superscript,
        ...run
      }) => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "leader",
          runs: [
            // Past the left indent, which is a stop of its own on a hanging line.
            { kind: "text", text: "abcd", fontSize: 10 },
            {
              kind: "tab",
              fontSize,
              superscript,
              ...(run.letterSpacing === undefined
                ? {}
                : { letterSpacing: run.letterSpacing }),
              ...(run.horizontalScale === undefined
                ? {}
                : { horizontalScale: run.horizontalScale }),
            },
            { kind: "text", text: "7", fontSize: 10 },
          ],
        };
        const line: MeasuredLine = {
          fromRun: 0,
          fromChar: 0,
          toRun: 2,
          toChar: 1,
          width: LINE_WIDTH_PX,
          ascent: 12,
          descent: 3,
          lineHeight: 15,
        };
        const lineEl = renderLine(block, line, undefined, paintDocument, {
          availableWidth: LINE_WIDTH_PX,
          isLastLine: true,
          isFirstLine: true,
          finalLineStretches: false,
          tabStops: [{ val: stop.val, pos: stop.px * TWIPS_PER_PX, leader }],
          leftIndentPx: 24,
          firstLineIndentPx,
          isRtl,
          lineRightEdgePx: LINE_WIDTH_PX,
          // SAFETY: the fake document creates `FakeElement`s only.
        }) as unknown as FakeElement;

        const [character, share] = LEADERS[leader];
        const tabEl =
          lineEl.children.find((child) =>
            child.className.includes("layout-run-tab"),
          ) ?? panic("Expected a tab");
        const leaderEl = itemAt(tabEl.children, 0);
        const painted = leaderEl.textContent;
        const advancePx =
          fontPx(tabEl.style["fontSize"] ?? "") * share +
          (run.letterSpacing ?? 0);
        // A tab that fills the line may grow to the line's end, whatever the
        // text after it measures. A tab with a width of its own ends there.
        const spanPx =
          tabEl.style["width"] === "auto"
            ? LINE_WIDTH_PX - 24 - firstLineIndentPx - 4 * 10 * PX_PER_PT * 0.5
            : fontPx(tabEl.style["width"] ?? "");

        // The line's own indent is inherited unless the leader states one.
        expect(leaderEl.style["left"]).toBe("0");
        expect(leaderEl.style["textIndent"]).toBe("0");
        expect(new Set(painted)).toEqual(new Set(character));
        const pastEndPx = painted.length * advancePx - spanPx;
        expect(pastEndPx).toBeGreaterThan(advancePx - 0.01);
        expect(pastEndPx).toBeLessThan(2 * advancePx + 0.01);
      },
    ),
    {
      id: "a tab leader starts where its tab starts and reaches at most one character past its end",
    },
  );
});
