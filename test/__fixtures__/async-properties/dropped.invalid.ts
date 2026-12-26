import { describe, test } from "bun:test";
import * as fc from "fast-check";

import { withFakeTextMeasure } from "../../../packages/core/src/layout-engine/measure/__tests__/fakeTextMeasure";
import { assertProperty } from "../../property-testing";

const law = fc.property(fc.nat(), (value) => value >= 0);

test("a bare run", () => {
  fc.assert(law);
});

test("a bare run through the driver", async () => {
  assertProperty(law, { id: "bare" });
});

test("a discarded run", () => {
  void assertProperty(law, { id: "discarded" });
});

test("a helper that would restore too early", () => {
  withFakeTextMeasure(async () => {
    await assertProperty(law, { id: "measured" });
  });
});

test("a loop that ignores its callback's promise", () => {
  [1, 2].forEach(async (seed) => {
    await fc.assert(law, { seed });
  });
});

describe("a suite body", async () => {
  await fc.assert(law);
});
