import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Run } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { findWordBreaks } from "./lineBreaks";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

setDefaultTimeout(propertyTestTimeout(30_000));

const CHARACTER_WIDTH = 5;

const PIECES = [
  ..."ab1 .,)(%-\u2013\u2014",
  ..."世界かナ、。「」（）！…\u3000",
  "word",
  "\u00A0",
  "\u2060",
  "\u200B",
] as const;

/** Offsets in the paragraph's text at which its lines start. */
const lineStarts = (
  texts: readonly string[],
  locale: string | undefined,
  width: number,
) => {
  const runs = texts.map((text): Run => ({
    kind: "text",
    text,
    ...(locale === undefined
      ? {}
      : { language: { val: locale, eastAsia: locale } }),
  }));
  const { lines } = measureParagraph(
    { kind: "paragraph", id: "cut", runs },
    width,
    { fieldValues: NO_FIELD_VALUES },
  );
  return lines.map(
    ({ fromRun, fromChar }) =>
      texts.slice(0, fromRun).join("").length + fromChar,
  );
};

test("lines end at the same places however the text is cut into runs", async () => {
  await withFakeTextMeasure(
    async () => {
      await assertProperty(
        fc.property(
          fc
            .array(fc.constantFrom(...PIECES), { minLength: 2, maxLength: 24 })
            .map((pieces) => pieces.join("")),
          fc.array(fc.nat(60), { minLength: 1, maxLength: 6 }),
          fc.constantFrom(undefined, "en-US", "zh-CN", "ja-JP", "ko-KR"),
          fc.nat(8),
          (text, cuts, locale, spare) => {
            const edges = [
              ...new Set([
                0,
                ...cuts.map((cut) => cut % text.length),
                text.length,
              ]),
            ].toSorted((left, right) => left - right);
            const pieces = edges
              .slice(1)
              .map((end, index) => text.slice(edges[index], end));
            // No line is narrower than the longest text without a break.
            const breaks = findWordBreaks(
              text,
              locale === undefined ? {} : { locale },
            );
            const longest = Math.max(
              ...[...breaks, text.length].map(
                (end, index) => end - (breaks[index - 1] ?? 0),
              ),
            );
            const width = (longest + spare) * CHARACTER_WIDTH;
            expect({
              pieces,
              starts: lineStarts(pieces, locale, width),
            }).toEqual({
              pieces,
              starts: lineStarts([text], locale, width),
            });
          },
        ),
        { id: "lines end at the same places however the text is cut" },
      );
    },
    { charWidth: fixedCharWidth(CHARACTER_WIDTH) },
  );
});
