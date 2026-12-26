import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  fitToolbar,
  type RankedToolbarEntry,
  TOOLBAR_GAP_PX,
  TOOLBAR_SEPARATOR_PX,
} from "./toolbarFit";

setDefaultTimeout(propertyTestTimeout(30_000));

const width = fc.integer({ min: 1, max: 160 });
const entry: fc.Arbitrary<RankedToolbarEntry> = fc.oneof(
  fc.record({
    type: fc.constant("tool" as const),
    width,
    section: fc.constantFrom("history", "text", "paragraph", "insert"),
  }),
  fc.record({ type: fc.constant("label" as const), width }),
);
const toolbar = fc.record({
  pinned: fc.integer({ min: 0, max: 80 }),
  more: fc.integer({ min: 20, max: 48 }),
  isMorePinned: fc.boolean(),
  ranked: fc.array(entry, { maxLength: 18 }),
});

/** What the kept entries take in the bar, counted from what is drawn. */
const drawnWidth = (
  { pinned, more, isMorePinned, ranked }: Parameters<typeof fitToolbar>[0],
  count: number,
): number => {
  const kept = ranked.slice(0, count);
  const tools = kept.filter((item) => item.type === "tool");
  const separators = Math.max(
    0,
    new Set(tools.map(({ section }) => section)).size - 1,
  );
  const needsMore = isMorePinned || count < ranked.length;
  const neighbours = tools.length + separators + (needsMore ? 1 : 0);
  return (
    pinned +
    kept.reduce((sum, item) => sum + item.width, 0) +
    separators * TOOLBAR_SEPARATOR_PX +
    (needsMore ? more : 0) +
    neighbours * TOOLBAR_GAP_PX
  );
};

test("at every width the bar holds as much as fits, and more room never hides a tool", async () => {
  await assertProperty(
    fc.property(toolbar, (input) => {
      let previous = 0;
      const widest = drawnWidth(
        { ...input, available: 0 },
        input.ranked.length,
      );
      for (let available = 0; available <= widest + 40; available += 1) {
        const options = { ...input, available };
        const count = fitToolbar(options);
        if (count > 0) {
          expect(drawnWidth(options, count)).toBeLessThanOrEqual(available);
        }
        for (let more = count + 1; more <= input.ranked.length; more += 1) {
          expect(drawnWidth(options, more)).toBeGreaterThan(available);
        }
        expect(count).toBeGreaterThanOrEqual(previous);
        previous = count;
      }
      expect(previous).toBe(input.ranked.length);
    }),
    { id: "toolbar-fit", numRuns: 100 },
  );
});
