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

/** The same text, spelled a level at a time. */
const byLevel = (value: unknown): string => {
  if (value === null || value === undefined) return "null";
  if (Array.isArray(value)) return `[${value.map(byLevel).join(",")}]`;
  if (typeof value !== "object") return JSON.stringify(value) ?? "null";
  const members = Object.entries(value)
    .filter(([, entry]) => entry !== undefined)
    .toSorted(([left], [right]) => left.localeCompare(right))
    .map(([key, entry]) => `${JSON.stringify(key)}:${byLevel(entry)}`);
  return `{${members.join(",")}}`;
};

const text = fc.string({ unit: "binary" });
const key = fc.oneof(text, fc.constantFrom("", "a", "A", "\u00E9", "e\u0301"));
const sparse = Object.assign([], { length: 2 });
const shared = { b: [1, { a: undefined }], a: "\uD800" };
const { value: anyValue } = fc.letrec<{ value: unknown }>((tie) => ({
  value: fc.oneof(
    { maxDepth: 4, withCrossShrink: true },
    fc.oneof(
      text,
      fc.double(),
      fc.boolean(),
      fc.constantFrom(null, undefined, shared, sparse),
    ),
    fc.array(tie("value"), { maxLength: 4 }),
    fc.dictionary(key, tie("value"), { maxKeys: 5 }),
  ),
}));

test(
  "the text is the one its parts spell, however long it is",
  async () => {
    await fc.assert(
      fc.property(anyValue, (value) => {
        expect(canonicalJson(value)).toBe(byLevel(value));
      }),
      propertyConfig({ numRuns: 500 }),
    );
    const long = Array.from({ length: 5000 }, (_, index) => ({ index }));
    expect(canonicalJson(long)).toBe(byLevel(long));
  },
  propertyTestTimeout(5000),
);

test("the members named as blank are written as null", () => {
  const value = { a: 1, b: { a: undefined, c: [{ a: 2 }] } };
  expect(
    canonicalJson(value, (item) => ("c" in item ? /^a$/u : undefined)),
  ).toBe('{"a":1,"b":{"a":null,"c":[{"a":2}]}}');
});
