import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { uppercaseLetterRatio } from "./justification";

/** Reads every letter's case from its mappings. */
const ratioFromCaseMappings = (text: string): number => {
  const cased = [...text].filter(
    (char) => char.toLocaleLowerCase() !== char.toLocaleUpperCase(),
  );
  const uppercase = cased.filter((char) => char === char.toLocaleUpperCase());
  return cased.length === 0 ? 0 : uppercase.length / cased.length;
};

const letters = fc.constantFrom("A", "z", "Ž", "ß", "ı", "İ", "ǅ", "Я", "я");

test(
  "the uppercase share follows each letter's case mappings",
  async () => {
    await assertProperty(
      fc.property(
        fc.string({ unit: fc.oneof(fc.string({ unit: "binary" }), letters) }),
        (text) => {
          expect(uppercaseLetterRatio(text)).toBe(ratioFromCaseMappings(text));
        },
      ),
      { numRuns: 200, id: "uppercase share follows case mappings" },
    );
  },
  propertyTestTimeout(10_000),
);

test("ASCII letters have a counterpart in every casing locale", () => {
  for (let code = 0; code < 0x80; code++) {
    const char = String.fromCodePoint(code);
    for (const locale of ["en", "tr", "az", "lt"]) {
      const lower = char.toLocaleLowerCase(locale);
      const upper = char.toLocaleUpperCase(locale);
      expect(lower !== upper).toBe(/[A-Za-z]/u.test(char));
      expect(char === upper).toBe(!/[a-z]/u.test(char));
    }
  }
});
