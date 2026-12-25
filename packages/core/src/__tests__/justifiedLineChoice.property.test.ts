/**
 * Whether a justified line takes one more word that does not fit at its
 * natural width, read from a package and laid out (`compatibilityMode` 15).
 */
import { beforeEach, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocxHeadless } from "../headless-layout";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import { buildRawPackage } from "./documentShapes";

setDefaultTimeout(propertyTestTimeout(60_000));

beforeEach(() => {
  installFixedWidthProvider();
});

const MARGIN = 1440;
const TEXT_WIDTH = 9360;
/** Half an em of 11 pt, the advance of every character here. */
const ADVANCE = 110;

type Entry = {
  /** Letters of each word that fits. */
  words: number[];
  /** Letters of the word in question. */
  last: number;
  /** How far that word stands over the line's edge, as a share of its spaces. */
  shrink: number;
};

/** The room of the line, in twips, that leaves the last word over the edge. */
const roomOf = ({ words, last, shrink }: Entry): number => {
  const spaces = words.length;
  const natural = words.reduce((sum, word) => sum + word, 0) + spaces + last;
  return Math.round(ADVANCE * (natural - shrink * spaces));
};

/** Whether the word belongs on the line, or undefined next to a limit. */
const takesWord = (entry: Entry): boolean | undefined => {
  const { words, last } = entry;
  const spaces = words.length;
  const room = roomOf(entry) / ADVANCE;
  const fitting = words.reduce((sum, word) => sum + word, 0) + spaces - 1;
  const shrink = (fitting + 1 + last - room) / spaces;
  const stretch = (room - fitting) / (spaces - 1);
  if (stretch < 0) return undefined;
  const slack = Math.min(0.25 - shrink, stretch / 2 - shrink);
  return Math.abs(slack) < 0.003 ? undefined : slack > 0;
};

const entry: fc.Arbitrary<Entry> = fc.record({
  words: fc.array(fc.integer({ min: 1, max: 6 }), {
    minLength: 4,
    maxLength: 10,
  }),
  last: fc.integer({ min: 1, max: 5 }),
  shrink: fc.integer({ min: 20, max: 300 }).map((value) => value / 1000),
});

test("a justified line takes a word when its spaces narrow by half of what they would widen", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.array(entry, { minLength: 20, maxLength: 40 }),
      async (entries) => {
        const body = entries
          .map((item) => {
            const text = [...item.words, item.last]
              .map((length) => "a".repeat(length))
              .join(" ");
            return (
              `<w:p><w:pPr><w:ind w:right="${TEXT_WIDTH - roomOf(item)}"/><w:jc w:val="both"/></w:pPr>` +
              `<w:r><w:t>${text} ${"b".repeat(6)}</w:t></w:r></w:p>`
            );
          })
          .join("");
        const bytes = await buildRawPackage({
          body: `${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="${MARGIN}" w:bottom="720" w:left="${MARGIN}"/></w:sectPr>`,
          styles:
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>',
          parts: [
            {
              path: "word/settings.xml",
              contentType:
                "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
              relationshipType: "settings",
              relationshipId: "rIdSettings",
              body: '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
            },
          ],
        });
        const { blockLookup } = (
          await layoutDocxHeadless(new Uint8Array(bytes).buffer)
        ).unwrap();
        const firstLines = [...blockLookup.values()].flatMap(({ measure }) =>
          measure.kind === "paragraph" ? [measure.lines.at(0)] : [],
        );
        expect(firstLines).toHaveLength(entries.length);
        entries.forEach((item, index) => {
          const expected = takesWord(item);
          if (expected === undefined) return;
          const first = firstLines[index];
          const before =
            item.words.reduce((sum, word) => sum + word, 0) + item.words.length;
          expect({ item, takes: (first?.toChar ?? 0) > before }).toEqual({
            item,
            takes: expected,
          });
        });
      },
    ),
    {
      id: "a justified line takes a word when its spaces narrow by half of what they would widen",
    },
  );
});
