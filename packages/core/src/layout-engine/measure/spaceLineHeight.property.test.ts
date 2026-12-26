import {
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { MeasuredLine, ParagraphBlock, Run } from "../types";
import { installFixedWidthProvider } from "./__tests__/fixedWidthProvider";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

setDefaultTimeout(propertyTestTimeout(30_000));

beforeEach(() => {
  installFixedWidthProvider();
});

const MARK_SIZE = 10;

const blockOf = (runs: Run[]): ParagraphBlock => ({
  kind: "paragraph",
  id: "blanks",
  attrs: { defaultFontSize: MARK_SIZE, defaultFontFamily: "Arial" },
  runs,
});

const firstLineOf = (block: ParagraphBlock): MeasuredLine => {
  const line = measureParagraph(block, 100_000, {
    fieldValues: NO_FIELD_VALUES,
  }).lines.at(0);
  if (line === undefined) throw new TypeError("Missing the first line");
  return line;
};
const heightOf = (runs: Run[]): number => firstLineOf(blockOf(runs)).lineHeight;

const textOf = (text: string, fontSize: number): Run => ({
  kind: "text",
  text,
  fontSize,
  fontFamily: "Arial",
});
const fontSize = fc.integer({ min: 6, max: 40 });
const textRun = (...characters: string[]) =>
  fc
    .tuple(
      fc.array(fc.constantFrom(...characters), { minLength: 1, maxLength: 4 }),
      fontSize,
    )
    .map(([parts, size]) => textOf(parts.join(""), size));
const blankRun = fc.oneof(
  textRun(" ", "\u2002", "\u2003"),
  fontSize.map((size): Run => ({
    kind: "tab",
    fontSize: size,
    fontFamily: "Arial",
  })),
);
const letterRun = textRun("a", "g", "a\u00A0");
const lineRuns = fc.array(
  fc.oneof(
    fc.record({ run: blankRun, blank: fc.constant(true) }),
    fc.record({ run: letterRun, blank: fc.constant(false) }),
  ),
  { minLength: 1, maxLength: 8 },
);
const lineEnd = fc.option(
  fontSize.map((size): Run => ({
    kind: "lineBreak",
    fontSize: size,
    fontFamily: "Arial",
  })),
  { nil: undefined },
);

/** The size that must size and seat the line: its content, its break, its mark. */
const lineSize = (content: Run[], end: Run | undefined): number => {
  const sizes = (content.length > 0 ? content : [end]).map((run) =>
    run !== undefined && "fontSize" in run
      ? (run.fontSize ?? MARK_SIZE)
      : MARK_SIZE,
  );
  return Math.max(...sizes);
};

describe("line height beside spaces", () => {
  test("only content sizes a line, then its break, then its mark", async () => {
    await assertProperty(
      fc.property(lineRuns, lineEnd, (parts, end) => {
        const content = parts.flatMap(({ run, blank }) => (blank ? [] : [run]));
        expect(
          heightOf([
            ...parts.map(({ run }) => run),
            ...(end === undefined ? [] : [end]),
          ]),
        ).toBe(heightOf([textOf("a", lineSize(content, end))]));
      }),
      { id: "tabs, breaking spaces and breaks leave the line height alone" },
    );
  });

  test("a line of spaces before a wrapped word takes the spaces' size", async () => {
    await assertProperty(
      fc.property(
        fc.array(fontSize, { minLength: 1, maxLength: 3 }),
        fontSize,
        fc.boolean(),
        (sizes, wordSize, sameRun) => {
          const largest = Math.max(...sizes);
          const spaces = sizes.map((size) => textOf(" ".repeat(400), size));
          const lines = measureParagraph(
            blockOf([
              ...spaces,
              ...(sameRun ? [textOf(`${" ".repeat(400)}word`, wordSize)] : []),
              ...(sameRun ? [] : [textOf("word", wordSize)]),
            ]),
            400,
            { fieldValues: NO_FIELD_VALUES },
          ).lines;
          expect(lines.map(({ lineHeight }) => lineHeight)).toEqual([
            heightOf([
              textOf("a", sameRun ? Math.max(largest, wordSize) : largest),
            ]),
            heightOf([textOf("a", wordSize)]),
          ]);
        },
      ),
      { id: "a wrapped line of spaces takes its height from the spaces" },
    );
  });

  test("a larger no-break space raises its line", () => {
    const text = textOf("alpha", MARK_SIZE);
    expect(heightOf([text, textOf("\u00A0", 16), text])).toBe(
      heightOf([textOf("alpha", 16)]),
    );
  });
});
