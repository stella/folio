import {
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import type { MeasuredLine, ParagraphBlock, Run } from "../layout-engine/types";
import { renderLine } from "./renderParagraph";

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
const letterRun = textRun("a", "g", "\u00A0");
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

/** What an inline box of the face reaches above the middle of its line. */
const FACE_RISE_RATIO = 0.35;
const riseOf = ({ style }: HTMLElement): number => {
  const size = Number.parseFloat(style.fontSize);
  const shift = Number.parseFloat(style.verticalAlign || "0");
  return (
    size * FACE_RISE_RATIO +
    (style.verticalAlign.endsWith("em") ? shift * size : shift)
  );
};

describe("baseline beside tabs and spaces", () => {
  test("only content seats a painted line", async () => {
    const releaseDom = acquireHarnessDom();
    try {
      await assertProperty(
        fc.property(lineRuns, lineEnd, (parts, end) => {
          const block = blockOf([
            ...parts.map(({ run }) => run),
            ...(end === undefined ? [] : [end]),
          ]);
          const painted = renderLine(
            block,
            firstLineOf(block),
            undefined,
            document,
          );
          const seat =
            (lineSize(
              parts.flatMap(({ run, blank }) => (blank ? [] : [run])),
              end,
            ) *
              FACE_RISE_RATIO *
              96) /
            72;
          const spans = [
            ...painted.querySelectorAll<HTMLElement>(
              ".layout-run-text, .layout-run-tab",
            ),
          ].filter(({ style }) => Number.parseFloat(style.fontSize) > 0);
          for (const span of spans) {
            expect(riseOf(span)).toBeLessThanOrEqual(seat + 1e-6);
          }
        }),
        { id: "tabs and breaking spaces leave the painted baseline alone" },
      );
    } finally {
      releaseDom();
    }
  });
});
