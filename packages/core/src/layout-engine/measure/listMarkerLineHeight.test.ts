import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { CJK_FALLBACK_FONT_FAMILY } from "../../utils/fontResolver";
import type { ParagraphAttrs, ParagraphBlock } from "../types";
import { installFixedWidthProvider } from "./__tests__/fixedWidthProvider";
import { ptToPx } from "./measureHelpers";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import { getMeasureProvider, setMeasureProvider } from "./measureProvider";

const RATIOS = { Low: 1, Text: 1.15, Tall: 1.225, Tallest: 1.7 } as const;
const FAMILIES = ["Low", "Text", "Tall", "Tallest"] as const;
type Family = (typeof FAMILIES)[number];
const ratioOf = (name: string | undefined): number => {
  if (name === CJK_FALLBACK_FONT_FAMILY) return 1.303;
  return RATIOS[FAMILIES.find((family) => family === name) ?? "Text"];
};

let installedProvider = getMeasureProvider();
beforeAll(() => {
  installedProvider = getMeasureProvider();
  installFixedWidthProvider();
  const fixed = getMeasureProvider();
  setMeasureProvider({
    ...fixed,
    getFontMetrics: (style) => ({
      ...fixed.getFontMetrics(style),
      singleLineRatio: ratioOf(style.fontFamily),
    }),
  });
});
afterAll(() => {
  setMeasureProvider(installedProvider);
});

const face = fc.record({
  fontFamily: fc.constantFrom(...FAMILIES),
  fontSize: fc.constantFrom(8, 11, 12, 20),
});

type Face = { fontFamily: Family; fontSize: number };

const boxOf = ({ fontFamily, fontSize }: Face): number =>
  ptToPx(fontSize) * RATIOS[fontFamily];

const itemOf = (
  text: Face,
  content: string,
  attrs: ParagraphAttrs,
): ParagraphBlock => ({
  kind: "paragraph",
  id: "item",
  runs: content === "" ? [] : [{ kind: "text", text: content, ...text }],
  attrs: {
    defaultFontFamily: text.fontFamily,
    defaultFontSize: text.fontSize,
    indent: { left: 48, hanging: 24 },
    ...attrs,
  },
});

const lineHeightsOf = (block: ParagraphBlock): number[] =>
  measureParagraph(block, 300, { fieldValues: NO_FIELD_VALUES }).lines.map(
    ({ lineHeight }) => lineHeight,
  );

const TEXT = "several words that take up more than one line ".repeat(6).trim();

describe("the height a number or bullet gives its line", () => {
  test(
    "the first line holds the taller of the marker and the text, and no other line changes",
    () => {
      assertProperty(
        fc.property(
          face,
          face,
          fc.constantFrom(1, 1.2, 2),
          (text, marker, line) => {
            const attrs: ParagraphAttrs = {
              spacing: { line, lineUnit: "multiplier", lineRule: "auto" },
            };
            const plain = lineHeightsOf(itemOf(text, TEXT, attrs));
            const marked = lineHeightsOf(
              itemOf(text, TEXT, {
                ...attrs,
                listMarker: "\u2022",
                listMarkerFormatting: marker,
              }),
            );
            expect(plain.length).toBeGreaterThan(1);
            expect(marked).toHaveLength(plain.length);
            expect(marked[0]).toBeCloseTo(
              Math.max(boxOf(text), boxOf(marker)) * line,
              4,
            );
            expect(marked.slice(1)).toEqual(plain.slice(1));
          },
        ),
        { id: "a list marker raises only the first line, to its own height" },
      );
    },
    propertyTestTimeout(60_000),
  );

  test("an empty item is as tall as its marker", () => {
    const marker: Face = { fontFamily: "Tallest", fontSize: 12 };
    const [height] = lineHeightsOf(
      itemOf(text, "", {
        listMarker: "\u2022",
        listMarkerFormatting: marker,
      }),
    );
    expect(height).toBeCloseTo(boxOf(marker), 4);
  });

  test(
    "a marker is as tall as the tallest face it is drawn in",
    () => {
      const markers = fc.constantFrom(
        { listMarker: "\u2022", drawnIn: ["hAnsi"] } as const,
        { listMarker: "1.", drawnIn: ["ascii"] } as const,
        { listMarker: "\u00a71.", drawnIn: ["hAnsi", "ascii"] } as const,
      );
      assertProperty(
        fc.property(
          markers,
          fc.constantFrom(...FAMILIES),
          fc.constantFrom(...FAMILIES),
          ({ listMarker, drawnIn }, ascii, hAnsi) => {
            const faces = { ascii, hAnsi };
            const [height] = lineHeightsOf(
              itemOf({ fontFamily: "Low", fontSize: 12 }, TEXT, {
                listMarker,
                listMarkerFormatting: {
                  fontFamily: ascii,
                  hAnsiFontFamily: hAnsi,
                  fontSize: 12,
                },
              }),
            );
            expect(height).toBeCloseTo(
              Math.max(
                ...drawnIn.map((slot) =>
                  boxOf({ fontFamily: faces[slot], fontSize: 12 }),
                ),
              ),
              4,
            );
          },
        ),
        { id: "a list marker is as tall as the tallest face it is drawn in" },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("an East Asian face beside another slot keeps its own height", () => {
    const attrs: ParagraphAttrs = {
      listMarker: "\u4e00\u00a7",
      listMarkerFormatting: {
        fontFamily: "Text",
        eastAsiaFontFamily: "SimSun",
        hAnsiFontFamily: "Text",
        fontSize: 12,
      },
    };
    const text: Face = { fontFamily: "Text", fontSize: 12 };
    expect(lineHeightsOf(itemOf(text, TEXT, attrs))).toEqual(
      lineHeightsOf(itemOf(text, TEXT, {})),
    );
  });

  test("an East Asian number is as tall as an East Asian run", () => {
    const latin: Face = { fontFamily: "Text", fontSize: 12 };
    const number: ParagraphAttrs = {
      listMarker: "\u4e00.",
      listMarkerFormatting: latin,
    };
    const [marked] = lineHeightsOf(itemOf(latin, "text", number));
    const [run] = lineHeightsOf(itemOf(latin, "\u4e00", {}));
    const [plain] = lineHeightsOf(itemOf(latin, "text", {}));
    expect(marked).toBe(run);
    expect(marked).toBeGreaterThan(plain ?? Number.NaN);
  });

  const text: Face = { fontFamily: "Text", fontSize: 12 };
  const tallMarker: ParagraphAttrs = {
    listMarker: "\u2022",
    listMarkerFormatting: { fontFamily: "Tallest", fontSize: 20 },
  };

  test("an exact line height keeps the line as it is", () => {
    const exact: ParagraphAttrs = {
      spacing: { line: 16, lineUnit: "px", lineRule: "exact" },
    };
    expect(
      lineHeightsOf(itemOf(text, TEXT, { ...exact, ...tallMarker })),
    ).toEqual(lineHeightsOf(itemOf(text, TEXT, exact)));
  });

  test("a hidden marker keeps the line as it is", () => {
    expect(
      lineHeightsOf(
        itemOf(text, TEXT, { ...tallMarker, listMarkerHidden: true }),
      ),
    ).toEqual(lineHeightsOf(itemOf(text, TEXT, {})));
  });
});
