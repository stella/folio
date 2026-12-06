import { describe, expect, test } from "bun:test";

import type { ParagraphBlock } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureParagraph } from "./measureParagraph";

const GLUE_CHARACTERS = ["\u00A0", "\u2007", "\u202F", "\u2060", "\uFEFF"];

/** A run's text; `field` marks one shown as a field result. */
type RunSpec = string | { readonly field: string };

const specText = (spec: RunSpec): string =>
  typeof spec === "string" ? spec : spec.field;

/** Lay out runs with 6 px glyphs and return each line's text. */
function lineTexts(specs: RunSpec[], width: number): string[] {
  let lines: string[] = [];
  withFakeTextMeasure(
    () => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "glue",
        runs: specs.map((spec) =>
          typeof spec === "string"
            ? { kind: "text", text: spec, fontFamily: "Arial", fontSize: 11 }
            : {
                kind: "field",
                fieldType: "OTHER",
                instruction: "REF _Ref1 \\h",
                fallback: spec.field,
                fontFamily: "Arial",
                fontSize: 11,
              },
        ),
      };
      lines = measureParagraph(block, width).lines.map((line) => {
        let text = "";
        for (let runIndex = line.fromRun; runIndex <= line.toRun; runIndex++) {
          const spec = specs[runIndex] ?? "";
          if (typeof spec !== "string") {
            text += spec.field;
            continue;
          }
          const start = runIndex === line.fromRun ? line.fromChar : 0;
          const end = runIndex === line.toRun ? line.toChar : spec.length;
          text += spec.slice(start, end);
        }
        return text;
      });
    },
    { charWidth: fixedCharWidth(6) },
  );
  return lines;
}

describe("measureParagraph — non-breaking glue across runs", () => {
  test.each(
    GLUE_CHARACTERS.map((glue) => [glue.codePointAt(0)?.toString(16), glue]),
  )("keeps U+%s glued to the next run's word", (_label, glue) => {
    const expected = ["aaaa ", `bbbb${glue}cc`];
    expect(lineTexts([`aaaa bbbb${glue}cc`], 60)).toEqual(expected);
    expect(lineTexts([`aaaa bbbb${glue}`, "cc"], 60)).toEqual(expected);
    expect(lineTexts(["aaaa bbbb", `${glue}cc`], 60)).toEqual(expected);
    expect(lineTexts(["aaaa bbbb", glue, "cc"], 60)).toEqual(expected);
  });

  test.each(
    GLUE_CHARACTERS.map((glue) => [glue.codePointAt(0)?.toString(16), glue]),
  )("does not break an ideograph from U+%s in the next run", (_label, glue) => {
    const joined = lineTexts([`漢字漢字${glue}漢字漢字漢字`], 24);
    expect(joined).toEqual(["漢字漢", `字${glue}漢字`, "漢字漢字"]);
    expect(lineTexts(["漢字漢字", `${glue}漢字漢字漢字`], 24)).toEqual(joined);
    expect(lineTexts(["漢字漢字", glue, "漢字漢字漢字"], 24)).toEqual(joined);
  });

  test("still breaks after a space that precedes a no-break space run", () => {
    expect(lineTexts(["aaaa bbbb ", "\u00A0cc"], 60)).toEqual([
      "aaaa bbbb ",
      "\u00A0cc",
    ]);
  });

  // A field result is an unbreakable box, so it must wrap exactly as the
  // same text in a run of its own: glued to a no-break space before it and
  // to punctuation after it.
  test.each(
    GLUE_CHARACTERS.map((glue) => [glue.codePointAt(0)?.toString(16), glue]),
  )("wraps a field result after U+%s as the same text", (_label, glue) => {
    const runs: RunSpec[][] = [
      [`aaaa bbbb${glue}`, { field: "1.2" }, ") dd"],
      ["aaaa ", { field: "1.2" }, `${glue}cc dd`],
      [`aaaa bb${glue}`, { field: "12" }, ", cc"],
    ];
    for (const specs of runs) {
      const asText = specs.map(specText);
      for (let width = 30; width <= 90; width += 6) {
        expect(lineTexts(specs, width)).toEqual(lineTexts(asText, width));
      }
    }
  });
});
