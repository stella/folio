import { describe, expect, test } from "bun:test";

import type { ParagraphBlock } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import type { NoBreakSpaceJoinKind } from "./noBreakSpaceJoins";

type RunSpec = string | { readonly field: string };

const toRun = (spec: RunSpec): ParagraphBlock["runs"][number] =>
  typeof spec === "string"
    ? { kind: "text", text: spec, fontFamily: "Arial", fontSize: 11 }
    : {
        kind: "field",
        fieldType: "OTHER",
        instruction: "REF _Ref1 \\h",
        fallback: spec.field,
        fontFamily: "Arial",
        fontSize: 11,
      };

/** Lay out runs with 6 px glyphs and return each line's text. */
function lineTexts(
  specs: RunSpec[],
  width: number,
  joins: NoBreakSpaceJoinKind | "none" = "spaces",
): string[] {
  let lines: string[] = [];
  withFakeTextMeasure(
    () => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "joins",
        runs: specs.map(toRun),
        ...(joins === "none"
          ? {}
          : { attrs: { lineBreakRules: { noBreakSpaceJoins: joins } } }),
      };
      lines = measureParagraph(block, width, {
        fieldValues: NO_FIELD_VALUES,
      }).lines.map((line) => {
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

const NBSP = " ";

describe("measureParagraph: a space touching a no-break space", () => {
  test("a space before a no-break space offers no break", () => {
    const text = `v souladu s ${NBSP}§ 5`;
    expect(lineTexts([text], 78)).toEqual(["v souladu ", `s ${NBSP}§ 5`]);
    // Without the rule the line still breaks between the two spaces.
    expect(lineTexts([text], 78, "none")).toEqual([
      "v souladu s ",
      `${NBSP}§ 5`,
    ]);
  });

  test("the group wraps as one word across run boundaries", () => {
    const expected = ["v souladu ", `s ${NBSP}§ 5`];
    expect(lineTexts(["v souladu s ", `${NBSP}§ 5`], 78)).toEqual(expected);
    expect(lineTexts(["v souladu s", ` ${NBSP}§ 5`], 78)).toEqual(expected);
    expect(lineTexts(["v souladu s", " ", `${NBSP}§ 5`], 78)).toEqual(expected);
    expect(
      lineTexts(["v souladu s ", { field: `${NBSP}§` }, " 5"], 78),
    ).toEqual(expected);
  });

  test("spaces after a no-break space join the next word", () => {
    expect(lineTexts([`aaaa bb${NBSP}  cc dd`], 66)).toEqual([
      "aaaa ",
      `bb${NBSP}  cc dd`,
    ]);
    expect(lineTexts([`aaaa bb${NBSP}`, "  cc dd"], 66)).toEqual([
      "aaaa ",
      `bb${NBSP}  cc dd`,
    ]);
    expect(lineTexts([`aaaa bb${NBSP}  cc dd`], 66, "none")).toEqual([
      `aaaa bb${NBSP}  `,
      "cc dd",
    ]);
  });

  test("only U+00A0 joins; spaces ending the paragraph still hang", () => {
    expect(lineTexts(["v souladu s  § 5"], 78)).toEqual([
      "v souladu s ",
      " § 5",
    ]);
    expect(lineTexts([`aaaa bb${NBSP}   `], 54)).toEqual([`aaaa bb${NBSP}   `]);
  });

  test("a dash before a no-break space joins it only where dashes join", () => {
    for (const dash of ["-", "\u2010", "\u2012", "\u2013", "\u2014"]) {
      const joined = ["aaaa bb ", `dddd${dash}${NBSP}eeee ffff`];
      const parted = [`aaaa bb dddd${dash}`, `${NBSP}eeee ffff`];
      for (const specs of [
        [`aaaa bb dddd${dash}${NBSP}eeee ffff`],
        [`aaaa bb dddd${dash}`, `${NBSP}eeee ffff`],
        ["aaaa bb dddd", dash, NBSP, "eeee ffff"],
      ]) {
        expect(lineTexts(specs, 92, "spacesAndDashes")).toEqual(joined);
        expect(lineTexts(specs, 92, "spaces")).toEqual(parted);
      }
      // A narrow no-break space does not join.
      expect(
        lineTexts([`aaaa bb dddd${dash}\u202Feeee`], 92, "spacesAndDashes"),
      ).toEqual([`aaaa bb dddd${dash}`, "\u202Feeee"]);
    }
  });

  test("a group wider than the line is cut by character", () => {
    const lines = lineTexts([`aaa${NBSP} bbbbbb cc`], 48);
    expect(lines.join("")).toBe(`aaa${NBSP} bbbbbb cc`);
    expect(lines[0]).toBe(`aaa${NBSP} bbb`);
  });
});
