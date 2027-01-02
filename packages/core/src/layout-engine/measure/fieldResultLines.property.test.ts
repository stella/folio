/**
 * A field whose text is settled when it is measured breaks across lines where
 * the same text in a plain run breaks: the lines hold the same text, at the
 * same widths and heights.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  FieldRun,
  MeasuredLine,
  ParagraphAttrs,
  ParagraphBlock,
  Run,
  TextRun,
} from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

setDefaultTimeout(propertyTestTimeout(30_000));

const CHARACTER_WIDTH = 5;

const PIECES = [
  ..."ab1 .,)(%-\u2013\u2014",
  ..."世界かナ、。「」（）",
  "word ",
  "generated ",
  "unbrokenidentifier",
  "\u00A0",
  "שלום ",
] as const;

const text = (minLength: number, maxLength: number) =>
  fc
    .array(fc.constantFrom(...PIECES), { minLength, maxLength })
    .map((pieces) => pieces.join(""));

type ParagraphCase = {
  readonly before: string;
  readonly result: string;
  readonly after: string;
  readonly tab: boolean;
  readonly format: Omit<TextRun, "kind" | "text">;
  readonly attrs: ParagraphAttrs;
};

const paragraphCase: fc.Arbitrary<ParagraphCase> = fc.record({
  before: text(0, 6),
  result: text(1, 20),
  after: text(0, 6),
  tab: fc.boolean(),
  format: fc.record({
    fontSize: fc.constantFrom(8, 11, 20),
    letterSpacing: fc.constantFrom(0, 2),
  }),
  attrs: fc.record(
    {
      alignment: fc.constantFrom("left", "center", "right", "justify"),
      indent: fc.constantFrom({ left: 20 }, { left: 20, hanging: 20 }),
      lineBreakRules: fc.constantFrom(
        { noBreakSpaceJoins: "spaces" as const },
        { noBreakSpaceJoins: "spacesAndDashes" as const },
      ),
    },
    { requiredKeys: [] },
  ),
});

const BEFORE_START = 1;

const paragraph = (
  { before, result, after, tab, format, attrs }: ParagraphCase,
  kind: "field" | "text",
): ParagraphBlock => {
  const runs: Run[] = [];
  let position = BEFORE_START;
  const pushText = (value: string): void => {
    if (value === "") return;
    runs.push({
      kind: "text",
      text: value,
      pmStart: position,
      pmEnd: position + value.length,
    });
    position += value.length;
  };
  pushText(before);
  if (tab) {
    runs.push({ kind: "tab", pmStart: position, pmEnd: position + 1 });
    position += 1;
  }
  const place = { ...format, pmStart: position, pmEnd: position + 1 };
  runs.push(
    kind === "text"
      ? { ...place, kind, text: result }
      : ({
          ...place,
          kind,
          fieldType: "OTHER",
          instruction: "DOCPROPERTY Subject",
          fallback: result,
        } satisfies FieldRun),
  );
  position += 1;
  pushText(after);
  return { kind: "paragraph", id: "lines", runs, attrs };
};

/** The text a measured line shows. */
const shownText = (block: ParagraphBlock, line: MeasuredLine): string => {
  let shown = "";
  for (let index = line.fromRun; index <= line.toRun; index += 1) {
    const run = block.runs[index];
    if (run?.kind === "text") {
      shown += run.text.slice(
        index === line.fromRun ? line.fromChar : 0,
        index === line.toRun ? line.toChar : run.text.length,
      );
    } else if (run?.kind === "field") {
      const measured = line.fieldText?.get(index);
      shown += measured?.type === "fixed" ? measured.text : "";
    } else if (run?.kind === "tab") {
      shown += "\t";
    }
  }
  return shown;
};

const shownLines = (block: ParagraphBlock, width: number) =>
  measureParagraph(block, width, {
    fieldValues: NO_FIELD_VALUES,
  }).lines.map((line) => ({
    text: shownText(block, line),
    width: line.width,
    lineHeight: line.lineHeight,
  }));

describe("a field result on several lines", () => {
  test("breaks where the same text in a plain run breaks", async () => {
    await withFakeTextMeasure(
      async () => {
        await assertProperty(
          fc.property(
            paragraphCase,
            fc.integer({ min: 30, max: 400 }),
            (generated, width) => {
              // A blank result alone in its paragraph keeps its own box.
              const { before, result, after, tab } = generated;
              fc.pre(tab || (before + result + after).trim() !== "");
              expect(shownLines(paragraph(generated, "field"), width)).toEqual(
                shownLines(paragraph(generated, "text"), width),
              );
            },
          ),
          { id: "a field result breaks where the same text in a run breaks" },
        );
      },
      { charWidth: fixedCharWidth(CHARACTER_WIDTH) },
    );
  });
});
