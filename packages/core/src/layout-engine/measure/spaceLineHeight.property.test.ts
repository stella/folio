import { beforeEach, describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { ParagraphBlock } from "../types";
import { installFixedWidthProvider } from "./__tests__/fixedWidthProvider";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

beforeEach(() => {
  installFixedWidthProvider();
});

const MARK_SIZE = 10;

const heightOf = (runs: { text: string; fontSize: number }[]): number => {
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: "spaces",
    attrs: { defaultFontSize: MARK_SIZE },
    runs: runs.map(({ text, fontSize }) => ({
      kind: "text",
      text,
      fontSize,
      fontFamily: "Arial",
    })),
  };
  const { lines, totalHeight } = measureParagraph(block, 100_000, {
    fieldValues: NO_FIELD_VALUES,
  });
  expect(lines).toHaveLength(1);
  return totalHeight;
};

const runsOf = (...characters: string[]) =>
  fc.record({
    text: fc
      .array(fc.constantFrom(...characters), { minLength: 1, maxLength: 4 })
      .map((parts) => parts.join("")),
    fontSize: fc.integer({ min: 6, max: 40 }),
  });
const spaces = runsOf(" ", "\u2002", "\u2003");
const letters = runsOf("a", "g", "\u00A0");

describe("line height beside spaces", () => {
  test(
    "a line is as tall as it would be without its breaking spaces",
    () => {
      assertProperty(
        fc.property(
          fc.array(
            fc.oneof(
              fc.record({ run: spaces, blank: fc.constant(true) }),
              fc.record({ run: letters, blank: fc.constant(false) }),
            ),
            { minLength: 1, maxLength: 8 },
          ),
          (parts) => {
            expect(heightOf(parts.map(({ run }) => run))).toBe(
              heightOf(parts.flatMap(({ run, blank }) => (blank ? [] : [run]))),
            );
          },
        ),
        { id: "breaking spaces leave the line height alone" },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("a larger no-break space raises its line", () => {
    const text = { text: "alpha", fontSize: MARK_SIZE };
    expect(heightOf([text, { text: "\u00A0", fontSize: 16 }, text])).toBe(
      heightOf([{ text: "alpha", fontSize: 16 }]),
    );
  });
});
