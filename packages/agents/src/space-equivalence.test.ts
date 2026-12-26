import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../test/property-testing";
import { spaceTolerantReplacement } from "./space-equivalence";

setDefaultTimeout(propertyTestTimeout(5_000));

const SPACES = [" ", " ", " ", " "] as const;
const word = fc.stringMatching(/^[a-zčřž.]{1,6}$/u);
/** Words, each followed by one of the spaces. */
const spacedText = fc
  .array(fc.tuple(word, fc.constantFrom(...SPACES)), {
    minLength: 1,
    maxLength: 8,
  })
  .map((parts) => parts.map(([text, gap]) => text + gap).join(""));

describe("spaceTolerantReplacement", () => {
  test("leaves an exact match to the exact search", () => {
    expect(
      spaceTolerantReplacement({ text: "a b", find: "a b", replace: "c" }),
    ).toBeUndefined();
  });

  test("refuses a span that occurs more than once", () => {
    expect(
      spaceTolerantReplacement({
        text: "s x and s x",
        find: "s x",
        replace: "s y",
      }),
    ).toBeUndefined();
  });

  test("spells find as the block does and keeps its spaces around the change", async () => {
    await fc.assert(
      fc.property(spacedText, word, (text, added) => {
        const find = text.replace(/[\u00a0\u2007\u202f]/gu, " ");
        if (find === text) {
          expect(
            spaceTolerantReplacement({ text, find, replace: added }),
          ).toBeUndefined();
          return;
        }
        // "#" is no word character, so the replacement shares exactly
        // `find` with it, at its start or at its end.
        expect(
          spaceTolerantReplacement({ text, find, replace: `${find}#${added}` }),
        ).toEqual({ find: text, replace: `${text}#${added}` });
        expect(
          spaceTolerantReplacement({ text, find, replace: `${added}#${find}` }),
        ).toEqual({ find: text, replace: `${added}#${text}` });
      }),
      propertyConfig(),
    );
  });
});
