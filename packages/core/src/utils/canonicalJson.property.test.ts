import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { canonicalJson, sameCanonicalJson } from "./canonicalJson";

// Few keys and leaves, so that independent values are often equal.
const { value: arbitraryValue } = fc.letrec<{ value: unknown }>((tie) => ({
  value: fc.oneof(
    { maxDepth: 3, withCrossShrink: true },
    fc.constantFrom(undefined, null, 0, -0, Number.NaN, 1, "", "0", true),
    fc.array(tie("value"), { maxLength: 2 }),
    fc.dictionary(fc.constantFrom("a", "b", "c"), tie("value"), {
      maxKeys: 3,
      noNullPrototype: true,
    }),
  ),
}));

/** The same value with every record's keys in reverse and absent ones spelled out. */
const respelled = (value: unknown): unknown => {
  if (Array.isArray(value)) return value.map(respelled);
  if (typeof value !== "object" || value === null) return value;
  return Object.fromEntries([
    ["absent", undefined],
    ...Object.entries(value)
      .toReversed()
      .map(([key, entry]) => [key, respelled(entry)]),
  ]);
};

test(
  "comparing values agrees with comparing their canonical JSON",
  async () => {
    await fc.assert(
      fc.property(arbitraryValue, arbitraryValue, (left, right) => {
        expect(sameCanonicalJson(left, right)).toBe(
          canonicalJson(left) === canonicalJson(right),
        );
        expect(sameCanonicalJson(left, respelled(left))).toBe(true);
      }),
      propertyConfig({ numRuns: 200 }),
    );
  },
  propertyTestTimeout(5000),
);
