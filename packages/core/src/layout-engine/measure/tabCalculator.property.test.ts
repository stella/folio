import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import {
  calculateTabWidth,
  computeTabStops,
  pixelsToTwips,
  type TabStop,
  twipsToPixels,
} from "./tabCalculator";

setDefaultTimeout(propertyTestTimeout(30_000));

/** Ten inches of stops at the smallest accepted interval of 20 twips. */
const MAX_DEFAULT_TAB_STOP_COUNT = 720;

describe("computeTabStops (properties)", () => {
  test("returns a bounded set of stops for every numeric default interval", async () => {
    await fc.assert(
      fc.property(fc.double(), (defaultTabInterval) => {
        const stops = computeTabStops({ defaultTabInterval });

        expect(stops.length).toBeLessThanOrEqual(MAX_DEFAULT_TAB_STOP_COUNT);
      }),
      propertyConfig({ numRuns: 1000 }),
    );
  });

  test("tabs of a hanging first line stop at each own stop, then the indent", async () => {
    const stopArbitrary = fc.record({
      val: fc.constantFrom("start", "clear", "bar"),
      // Steps of 60 keep a stop clear of the matching tolerance of another.
      pos: fc.integer({ min: 1, max: 60 }).map((step) => step * 60),
    });
    await assertProperty(
      fc.property(
        fc.uniqueArray(stopArbitrary, {
          maxLength: 6,
          selector: ({ pos }) => pos,
        }),
        fc.integer({ min: 1, max: 60 }).map((step) => step * 60),
        fc.constantFrom(undefined, "clear", "bar"),
        (ownStops, leftIndent, atIndent) => {
          const explicitStops: TabStop[] =
            atIndent === undefined
              ? ownStops
              : [
                  ...ownStops.filter(({ pos }) => pos !== leftIndent),
                  { val: atIndent, pos: leftIndent },
                ];
          const visited: number[] = [];
          let cursor = 0;
          while (cursor < leftIndent) {
            const { width } = calculateTabWidth(twipsToPixels(cursor), {
              explicitStops,
              leftIndent,
            });
            expect(width).toBeGreaterThan(0);
            cursor = Math.round(cursor + pixelsToTwips(width));
            visited.push(cursor);
          }
          expect(visited).toEqual([
            ...explicitStops
              .flatMap(({ val, pos }) =>
                val === "start" && pos < leftIndent ? [pos] : [],
              )
              .toSorted((left, right) => left - right),
            leftIndent,
          ]);
        },
      ),
      { id: "the left indent stops a hanging first line" },
    );
  });
});
