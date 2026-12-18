import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { measuredLineBaseline } from "../lineFlow";
import type { ParagraphBlock, ParagraphSpacing } from "../types";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

const PT_TO_PX = 96 / 72;

const spacingCase: fc.Arbitrary<ParagraphSpacing | undefined> = fc.oneof(
  fc.constant(undefined),
  fc.constantFrom(1, 1.5, 2).map((line): ParagraphSpacing => ({
    line,
    lineUnit: "multiplier",
    lineRule: "auto",
  })),
  fc.integer({ min: 1, max: 40 }).map((line): ParagraphSpacing => ({
    line,
    lineUnit: "px",
    lineRule: "atLeast",
  })),
  fc.integer({ min: 4, max: 40 }).map((line): ParagraphSpacing => ({
    line,
    lineUnit: "px",
    lineRule: "exact",
  })),
);

const runCase = fc.record({
  markerSize: fc.constantFrom(6, 8, 10, 11, 12),
  bodySize: fc.constantFrom(6, 8, 10, 11, 12, 16),
  shiftPt: fc
    .integer({ min: -12, max: 12 })
    .filter((shift) => shift !== 0)
    .map((shift) => shift / 2),
  spacing: spacingCase,
});

const block = (
  markerSize: number,
  bodySize: number,
  positionPx: number | undefined,
  spacing: ParagraphSpacing | undefined,
): ParagraphBlock => ({
  kind: "paragraph",
  id: "00000001",
  runs: [
    {
      kind: "text",
      text: "1",
      fontFamily: "Arial",
      fontSize: markerSize,
      ...(positionPx === undefined ? {} : { positionPx }),
    },
    { kind: "text", text: " Lorem", fontFamily: "Arial", fontSize: bodySize },
  ],
  attrs: spacing ? { spacing } : {},
});

/**
 * A run `w:position` moves off the baseline needs room on the line: the line
 * grows by at most the shift, by exactly the shift when the run is as tall as
 * the line's text in a single-spaced line, and never under an exact height.
 */
test(
  "a raised or lowered run grows its line by the overhang of the shift",
  async () => {
    await assertProperty(
      fc.property(runCase, ({ markerSize, bodySize, shiftPt, spacing }) => {
        withFakeTextMeasure(() => {
          const shift = shiftPt * PT_TO_PX;
          const plain = measureParagraph(
            block(markerSize, bodySize, undefined, spacing),
            600,
            { fieldValues: NO_FIELD_VALUES },
          ).lines[0]!;
          const shifted = measureParagraph(
            block(markerSize, bodySize, shift, spacing),
            600,
            { fieldValues: NO_FIELD_VALUES },
          ).lines[0]!;
          const growth = shifted.lineHeight - plain.lineHeight;
          const baselineMove =
            measuredLineBaseline(shifted) - measuredLineBaseline(plain);

          if (spacing?.lineRule === "exact") {
            expect(growth).toBe(0);
            expect(baselineMove).toBe(0);
            return;
          }
          expect(growth).toBeGreaterThanOrEqual(-1e-6);
          expect(growth).toBeLessThanOrEqual(Math.abs(shift) + 1e-6);
          expect(baselineMove).toBeGreaterThanOrEqual(-1e-6);
          expect(baselineMove).toBeLessThanOrEqual(Math.max(0, shift) + 1e-6);
          const singleSpaced =
            spacing === undefined ||
            (spacing.lineRule === "auto" && spacing.line === 1);
          if (singleSpaced && markerSize === bodySize) {
            expect(growth).toBeCloseTo(Math.abs(shift), 6);
            expect(baselineMove).toBeCloseTo(Math.max(0, shift), 6);
          }
        });
      }),
      {
        numRuns: 200,
        id: "a positioned run grows its line by the overhang of the shift",
      },
    );
  },
  propertyTestTimeout(15_000),
);
