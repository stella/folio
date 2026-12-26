import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { ParagraphBlock } from "../types";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

const CHAR_PX = 5;
const FOLLOWING = "bb";
const FOLLOWING_PX = FOLLOWING.length * CHAR_PX;

/**
 * A line `stops * interval + rest` px wide, with `rest` leaving room for the
 * text after the tab beside every default stop that fits on the line.
 */
const tabLineCase = fc
  .record({
    intervalPx: fc.integer({ min: 20, max: 96 }),
    stops: fc.integer({ min: 1, max: 8 }),
    restFraction: fc.double({ min: 0, max: 1, noNaN: true }),
    leadFraction: fc.double({ min: 0, max: 1, noNaN: true }),
  })
  .map(({ intervalPx, stops, restFraction, leadFraction }) => {
    const rest =
      FOLLOWING_PX + Math.floor(restFraction * (intervalPx - FOLLOWING_PX - 1));
    const lineWidth = stops * intervalPx + rest;
    const leadChars = Math.floor((leadFraction * lineWidth) / CHAR_PX);
    return { intervalPx, lineWidth, leadChars };
  });

test(
  "a tab to a default stop lands on the stop grid, wrapping when the stop is past the line",
  async () => {
    await assertProperty(
      fc.property(tabLineCase, ({ intervalPx, lineWidth, leadChars }) => {
        withFakeTextMeasure(
          () => {
            const block: ParagraphBlock = {
              kind: "paragraph",
              id: "00000001",
              runs: [
                { kind: "text", text: "a".repeat(leadChars) },
                { kind: "tab" },
                { kind: "text", text: FOLLOWING },
              ],
              attrs: { defaultTabStopTwips: intervalPx * 15 },
            };
            const { lines } = measureParagraph(block, lineWidth, {
              fieldValues: NO_FIELD_VALUES,
            });
            const tabLine = lines.findLast(
              (line) => line.fromRun <= 1 && line.toRun >= 1,
            );
            const followingLine = lines.at(-1);

            expect(tabLine).toBe(followingLine);
            for (const line of lines) {
              expect(line.width).toBeLessThanOrEqual(lineWidth + 0.5);
            }
            const tabEnd = (followingLine?.width ?? 0) - FOLLOWING_PX;
            const lead = followingLine?.fromRun === 0 ? leadChars * CHAR_PX : 0;
            expect(tabEnd).toBeGreaterThan(lead);
            const stopIndex = tabEnd / intervalPx;
            expect(stopIndex).toBeCloseTo(Math.round(stopIndex), 6);
          },
          { charWidth: () => CHAR_PX },
        );
      }),
      {
        numRuns: 200,
        id: "default tab stops past the line end wrap instead of shrinking",
      },
    );
  },
  propertyTestTimeout(15_000),
);

const words = fc.array(fc.integer({ min: 1, max: 12 }), {
  minLength: 3,
  maxLength: 40,
});

/**
 * A literal tab into a hanging indent is a hand-made label: its first line
 * breaks where a numbered item with the same indent (tab suffix) breaks.
 */
test(
  "a literal hanging-indent tab first line breaks like a numbered item",
  async () => {
    await assertProperty(
      fc.property(
        words,
        fc.integer({ min: 150, max: 420 }),
        fc.constantFrom(24, 36, 48),
        fc.integer({ min: 1, max: 4 }),
        (wordLengths, maxWidth, indent, spacePx) => {
          const text = wordLengths
            .map((length) => "a".repeat(length))
            .join(" ");
          withFakeTextMeasure(
            () => {
              const attrs = {
                alignment: "justify" as const,
                indent: { left: indent, hanging: indent },
              };
              const literal = measureParagraph(
                {
                  kind: "paragraph",
                  id: "00000001",
                  runs: [{ kind: "tab" }, { kind: "text", text }],
                  attrs,
                },
                maxWidth,
                { fieldValues: NO_FIELD_VALUES },
              );
              const numbered = measureParagraph(
                {
                  kind: "paragraph",
                  id: "00000002",
                  runs: [{ kind: "text", text }],
                  attrs: { ...attrs, listMarker: "1." },
                },
                maxWidth,
                { fieldValues: NO_FIELD_VALUES },
              );

              const literalFirst = literal.lines[0];
              const numberedFirst = numbered.lines[0];
              const literalEnd =
                literalFirst?.toRun === 1 ? literalFirst.toChar : 0;
              const numberedEnd =
                numberedFirst?.toRun === 0 ? numberedFirst.toChar : 0;
              expect(literalEnd).toBe(numberedEnd);
            },
            {
              charWidth: (char) => {
                if (char === " ") return spacePx;
                if (char === "a") return 7;
                return 3;
              },
            },
          );
        },
      ),
      {
        numRuns: 200,
        id: "literal hanging tab first lines break like numbered items",
      },
    );
  },
  propertyTestTimeout(15_000),
);
