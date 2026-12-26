import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { withFakeTextMeasure } from "../../../packages/core/src/layout-engine/measure/__tests__/fakeTextMeasure";
import { assertProperty } from "../../property-testing";

const law = fc.property(fc.nat(), (value) => value >= 0);

test("an awaited run", async () => {
  await fc.assert(law);
});

test("a returned run", () => assertProperty(law, { id: "returned" }));

test("a run whose rejection is expected", async () => {
  await expect(fc.assert(law)).rejects.toThrow();
});

test("a loop that awaits", async () => {
  for (const seed of [1, 2]) await fc.assert(law, { seed });
});

test("a synchronous body needs no await", () => {
  withFakeTextMeasure(() => {
    expect(true).toBe(true);
  });
});
