import { panic } from "better-result";
import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { TextBoxBlock } from "../types";
import {
  monospaceText,
  roundedBoxCase,
  wordsParagraph,
} from "./__tests__/roundedTextBoxes";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import { getMeasureProvider, setMeasureProvider } from "./measureProvider";
import { MAX_TEXT_BOX_MEASURE_PASSES, measureTextBox } from "./measureTextBox";

const installed = getMeasureProvider();

beforeEach(() => {
  setMeasureProvider({ ...installed, ...monospaceText });
});

afterEach(() => {
  setMeasureProvider(installed);
});

const noTable = () => panic("the generated boxes hold no table");

/** The width each pass offered the first paragraph. */
const passWidths = (block: TextBoxBlock): number[] => {
  const widths: number[] = [];
  measureTextBox(block, {
    paragraph: (content, width) => {
      if (content.id === "p0") {
        widths.push(width);
      }
      return measureParagraph(content, width, { fieldValues: NO_FIELD_VALUES });
    },
    table: noTable,
  });
  return widths;
};

describe("rounded text box measure", () => {
  test(
    "a box settles below the pass limit, and only ever narrows its text",
    async () => {
      await assertProperty(
        fc.property(roundedBoxCase, ({ block }) => {
          const widths = passWidths(block);
          expect(widths.length).toBeLessThan(MAX_TEXT_BOX_MEASURE_PASSES);
          expect(widths).toEqual(widths.toSorted((a, b) => b - a));
          expect(passWidths({ ...block, shapeType: "rect" })).toHaveLength(1);
        }),
        { numRuns: 300, id: "rounded text boxes settle below the pass limit" },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("content that never settles is measured a bounded number of times and still fits", () => {
    let height = 0;
    const measure = measureTextBox(
      {
        kind: "textBox",
        id: "box",
        width: 10_000,
        shapeType: "roundRect",
        content: [wordsParagraph("p0", 1)],
      },
      {
        paragraph: () => {
          height += 100;
          return {
            kind: "paragraph",
            lines: [
              {
                fromRun: 0,
                fromChar: 0,
                toRun: 0,
                toChar: 5,
                width: 30,
                ascent: height,
                descent: 0,
                lineHeight: height,
              },
            ],
            totalHeight: height,
          };
        },
        table: noTable,
      },
    );
    expect(height).toBe(MAX_TEXT_BOX_MEASURE_PASSES * 100);
    expect(measure.height).toBeCloseTo(
      height + measure.contentInsets.top + measure.contentInsets.bottom,
      6,
    );
  });
});
