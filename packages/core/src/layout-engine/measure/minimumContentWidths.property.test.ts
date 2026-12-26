import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { ParagraphBlock } from "../types";
import { installFixedWidthProvider } from "./__tests__/fixedWidthProvider";
import {
  measureMinimumContentLineWidths,
  measureParagraph,
  NO_FIELD_VALUES,
} from "./measureParagraph";
import { getMeasureProvider, setMeasureProvider } from "./measureProvider";

const UNWRAPPED_WIDTH = 1_000_000;

const paragraph = (
  texts: string[],
  attrs: ParagraphBlock["attrs"] = {},
): ParagraphBlock => ({
  kind: "paragraph",
  id: "00000001",
  attrs,
  runs: texts.map((text) => ({ kind: "text", text })),
});

const word = fc.stringMatching(/^[A-Za-z]{1,12}$/u);

test(
  "a paragraph's minimum content is its widest word, wherever runs split it",
  async () => {
    installFixedWidthProvider();
    await assertProperty(
      fc.property(
        fc.array(word, { minLength: 1, maxLength: 12 }),
        fc.array(fc.nat(), { maxLength: 6 }),
        (words, cuts) => {
          const text = words.join(" ");
          const offsets = [
            0,
            ...cuts.map((cut) => cut % text.length),
            text.length,
          ].toSorted((a, b) => a - b);
          const runs = offsets
            .slice(1)
            .map((end, index) => text.slice(offsets[index], end))
            .filter((part) => part.length > 0);
          const alone = words.map(
            (each) =>
              measureParagraph(paragraph([each]), UNWRAPPED_WIDTH, {
                fieldValues: NO_FIELD_VALUES,
              }).lines[0]?.width ?? 0,
          );

          const widths = measureMinimumContentLineWidths(
            paragraph(runs),
            NO_FIELD_VALUES,
          );
          expect(Math.max(...widths)).toBe(Math.max(...alone));
        },
      ),
      { numRuns: 100, id: "minimum content is the widest word across runs" },
    );
  },
  propertyTestTimeout(10_000),
);

const run = fc.oneof(
  fc.record({
    kind: fc.constant("text" as const),
    text: fc.string({
      unit: fc.constantFrom(
        "a",
        "W",
        " ",
        "-",
        ".",
        "\u00a0",
        "\u00ad",
        "漢",
        "。",
      ),
      maxLength: 14,
    }),
    fontSize: fc.constantFrom(8, 11, 30),
    letterSpacing: fc.constantFrom(0, 1.5),
  }),
  fc.constant({ kind: "tab" as const }),
  fc.constant({ kind: "lineBreak" as const }),
);

test(
  "leaving out heights changes no line width",
  async () => {
    installFixedWidthProvider();
    await assertProperty(
      fc.property(
        fc.array(run, { maxLength: 8 }),
        fc.record({
          alignment: fc.constantFrom("left" as const, "justify" as const),
          indent: fc.record({
            left: fc.constantFrom(0, 24),
            hanging: fc.constantFrom(0, 12),
          }),
        }),
        (runs, attrs) => {
          const block = { ...paragraph([], attrs), runs };
          expect(
            measureMinimumContentLineWidths(block, NO_FIELD_VALUES),
          ).toEqual(
            measureParagraph(block, 1, {
              widthMode: "minimum-content",
              fieldValues: NO_FIELD_VALUES,
            }).lines.map((line) => line.width),
          );
        },
      ),
      { numRuns: 200, id: "minimum content widths do not depend on heights" },
    );
  },
  propertyTestTimeout(10_000),
);

test("sizing a column reads no font metrics", () => {
  installFixedWidthProvider();
  const provider = getMeasureProvider();
  let reads = 0;
  setMeasureProvider({
    ...provider,
    getFontMetrics: (style) => {
      reads += 1;
      return provider.getFontMetrics(style);
    },
  });
  const block = paragraph(["Several words, ", "each on a line"], {
    alignment: "justify",
  });

  expect(
    measureMinimumContentLineWidths(block, NO_FIELD_VALUES).length,
  ).toBeGreaterThan(1);
  expect(reads).toBe(0);
  measureParagraph(block, 1, { fieldValues: NO_FIELD_VALUES });
  expect(reads).toBeGreaterThan(0);
});
