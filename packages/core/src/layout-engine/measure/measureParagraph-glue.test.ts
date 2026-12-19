import { describe, expect, test } from "bun:test";

import type { ParagraphBlock } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

const GLUE_CHARACTERS = ["\u00A0", "\u2007", "\u202F", "\u2060", "\uFEFF"];

/**
 * A run's text; `field` marks one shown as a field result (a `REF` unless
 * `instruction` says otherwise), `note` a footnote reference mark.
 */
type RunSpec =
  | string
  | { readonly field: string; readonly instruction?: string }
  | { readonly note: string };

const specText = (spec: RunSpec): string => {
  if (typeof spec === "string") return spec;
  return "field" in spec ? spec.field : spec.note;
};

const toRun = (spec: RunSpec): ParagraphBlock["runs"][number] => {
  if (typeof spec === "string") {
    return { kind: "text", text: spec, fontFamily: "Arial", fontSize: 11 };
  }
  if ("note" in spec) {
    return {
      kind: "text",
      text: spec.note,
      footnoteRefId: 1,
      fontFamily: "Arial",
      fontSize: 11,
    };
  }
  return {
    kind: "field",
    fieldType: "OTHER",
    instruction: spec.instruction ?? "REF _Ref1 \\h",
    fallback: spec.field,
    fontFamily: "Arial",
    fontSize: 11,
  };
};

/** Lay out runs with 6 px glyphs and return each line's text. */
function lineTexts(
  specs: RunSpec[],
  width: number,
  alignment?: "justify",
): string[] {
  let lines: string[] = [];
  withFakeTextMeasure(
    () => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "glue",
        runs: specs.map(toRun),
        ...(alignment === undefined ? {} : { attrs: { alignment } }),
      };
      lines = measureParagraph(block, width, {
        fieldValues: NO_FIELD_VALUES,
      }).lines.map((line) => {
        let text = "";
        for (let runIndex = line.fromRun; runIndex <= line.toRun; runIndex++) {
          const spec = specs[runIndex] ?? "";
          if (typeof spec !== "string") {
            text += specText(spec);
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

  // Justified lines may shrink their spaces to keep a word. Whether a field
  // result and the punctuation glued after it stay on the line is decided
  // for the pair, and the run boundary between them is never a wrap point.
  test.each([
    ["REF", "REF _Ref1 \\w \\h"],
    ["NOTEREF", "NOTEREF _Ref2 \\h"],
    ["PAGEREF", "PAGEREF _Ref3 \\h"],
  ])(
    "keeps a %s result with the text glued after it in a justified line",
    (_label, instruction) => {
      const field = { field: "4.1.5", instruction };
      const tail = "). Third, gg hh ii jj kk ll mm nn";
      const layouts: RunSpec[][] = [
        ["aa bb cc dd ee ff (see chapter ", field, tail],
        ["aa bb cc dd ee ff (see chapter ", field, "", tail],
        ["aa bb cc dd ee ff (see chapter ", field, ")", ".", tail.slice(2)],
        ["aa bb cc dd ee ff (see chapter\u00A0", field, tail],
        [
          "aa bb cc dd ee see pages ",
          { field: "12", instruction },
          field,
          tail,
        ],
      ];
      for (const specs of layouts) {
        const asOneRun = [specs.map(specText).join("")];
        for (let width = 150; width <= 300; width += 1) {
          expect(lineTexts(specs, width, "justify")).toEqual(
            lineTexts(asOneRun, width, "justify"),
          );
        }
      }
    },
  );

  test("keeps a word split across runs whole in a justified line", () => {
    const layouts: RunSpec[][] = [
      ["aa bb cc dd ee ff (see chapter ", "4.1.5", "). Third, gg hh ii jj"],
      ["aa bb cc dd ee ff see BCA", ".", { note: "3" }, " For gg hh ii jj kk"],
      ["aa bb cc dd ee ff see BCA", { note: "3" }, ". For gg hh ii jj kk"],
      ["aa bb cc dd ee ff see page ", "12", "3", ", gg hh ii jj kk ll"],
    ];
    for (const specs of layouts) {
      const asOneRun = [specs.map(specText).join("")];
      for (let width = 150; width <= 300; width += 1) {
        expect(lineTexts(specs, width, "justify")).toEqual(
          lineTexts(asOneRun, width, "justify"),
        );
      }
    }
  });
});
