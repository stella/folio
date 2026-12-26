/** Generated `roundRect` text boxes of every sizing kind, for property tests. */

import * as fc from "fast-check";

import type { ParagraphBlock, TextBoxBlock } from "../../types";

/** Px per character of {@link monospaceText}. */
const CHARACTER_WIDTH = 7;

export const monospaceText = {
  measureTextWidth: (text: string): number => text.length * CHARACTER_WIDTH,
};

export const wordsParagraph = (id: string, words: number): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [
    {
      kind: "text",
      text: Array.from({ length: words }, () => "lorem").join(" "),
      fontSize: 11,
      fontFamily: "Arial",
    },
  ],
});

const margin = fc.integer({ min: 0, max: 20 });

export type RoundedBoxCase = {
  block: TextBoxBlock;
  /** The authored `adj` guide, `undefined` when the box states none. */
  adjustment: number | undefined;
};

export const roundedBoxCase: fc.Arbitrary<RoundedBoxCase> = fc
  .record(
    {
      width: fc.integer({ min: 60, max: 900 }),
      height: fc.integer({ min: 1, max: 600 }),
      autoFit: fc.constantFrom("none", "normal", "shape"),
      textWrap: fc.constantFrom("none", "square"),
      margins: fc.record({
        top: margin,
        right: margin,
        bottom: margin,
        left: margin,
      }),
      adjustment: fc.integer({ min: -10_000, max: 80_000 }),
      words: fc.array(fc.integer({ min: 0, max: 80 }), {
        minLength: 1,
        maxLength: 4,
      }),
    },
    { requiredKeys: ["width", "words"] },
  )
  .map(({ words, adjustment, ...box }) => ({
    adjustment,
    block: {
      kind: "textBox",
      id: "box",
      ...box,
      shapeType: "roundRect",
      ...(adjustment === undefined
        ? {}
        : {
            geometryAdjustments: [
              { name: "adj", formula: `val ${adjustment}` },
            ],
          }),
      content: words.map((count, index) => wordsParagraph(`p${index}`, count)),
    },
  }));
