/**
 * A comparison carries a header or footer paragraph between formatting
 * contexts by stating the source's default paragraph formatting as a style in
 * the destination. A default the destination has and the source lacks is
 * undone by the value that means "absent"; only a default with no such value
 * (fonts, languages) keeps the comparison refused.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  ParagraphFormatting,
  StyleDefinitions,
  TextFormatting,
} from "../types/document";
import { importReferencedStyleDefinitions } from "./style-resources";

const NORMAL = { styleId: "Normal", type: "paragraph", default: true } as const;

const stylesWith = (
  pPr: ParagraphFormatting,
  rPr: TextFormatting = {},
): StyleDefinitions => ({
  docDefaults: { pPr, rPr: { fontSize: 22, ...rPr } },
  styles: [NORMAL],
});

const PLAIN = stylesWith({});

const SET_DEFAULTS = {
  pPr: {
    indentLeft: 720,
    indentRight: 360,
    indentFirstLine: 360,
    suppressAutoHyphens: true,
    keepLines: true,
  },
  rPr: { kerning: 28 },
} as const satisfies { pPr: ParagraphFormatting; rPr: TextFormatting };

const importInto = (destinationStyles: StyleDefinitions) =>
  importReferencedStyleDefinitions({
    sourceStyles: PLAIN,
    destinationStyles,
    sourceTheme: undefined,
    destinationTheme: undefined,
    referencedStyleIds: [],
    materializeDefaultParagraphStyle: true,
  });

describe("default formatting the source lacks", () => {
  test("is undone by the values that mean absent", () => {
    const result = importInto(stylesWith(SET_DEFAULTS.pPr, SET_DEFAULTS.rPr));
    expect(result).toMatchObject({ status: "imported" });
    if (result.status !== "imported") return;
    const materialized = result.styles?.styles.at(-1);
    expect(materialized?.styleId).toBe(result.defaultParagraphStyleId);
    expect(materialized?.pPr).toEqual({
      indentLeft: 0,
      indentRight: 0,
      indentFirstLine: 0,
      hangingIndent: false,
      suppressAutoHyphens: false,
      keepLines: false,
    });
    expect(materialized?.rPr).toEqual({ fontSize: 22, kerning: 0 });
  });

  test("is undone in a referenced paragraph style the source resolves without it", () => {
    const result = importReferencedStyleDefinitions({
      sourceStyles: {
        ...PLAIN,
        styles: [
          NORMAL,
          {
            styleId: "Body",
            type: "paragraph",
            basedOn: "Normal",
            pPr: { spaceAfter: 120 },
          },
        ],
      },
      destinationStyles: stylesWith(SET_DEFAULTS.pPr, SET_DEFAULTS.rPr),
      sourceTheme: undefined,
      destinationTheme: undefined,
      referencedStyleIds: ["Body"],
    });
    expect(result).toMatchObject({ status: "imported" });
    if (result.status !== "imported") return;
    expect(result.styles?.styles.at(-1)).toMatchObject({
      pPr: {
        spaceAfter: 120,
        indentLeft: 0,
        indentFirstLine: 0,
        hangingIndent: false,
        suppressAutoHyphens: false,
      },
      rPr: { fontSize: 22, kerning: 0 },
    });
  });

  test("stays refused where OOXML states no absent value, naming it", () => {
    for (const rPr of [
      { fontFamily: { ascii: "Cambria", hAnsi: "Cambria" } },
      { language: { val: "de-DE" } },
    ] satisfies TextFormatting[])
      expect(importInto(stylesWith({}, rPr))).toEqual({
        status: "unalignable",
        detail: `default paragraph formatting cannot be isolated from the base formatting context: run property ${Object.keys(rPr).join()} resolves differently in the base`,
      });
  });

  test(
    "of any resettable kind and value is isolated",
    async () => {
      const twips = fc.integer({ min: 1, max: 2880 });
      await assertProperty(
        fc.property(
          fc.record(
            {
              indentLeft: twips,
              indentRight: twips,
              indentFirstLine: twips,
              hangingIndent: fc.constant(true),
              spaceBefore: twips,
              spaceAfter: twips,
              lineSpacing: fc.integer({ min: 241, max: 720 }),
              suppressAutoHyphens: fc.constant(true),
              keepNext: fc.constant(true),
              keepLines: fc.constant(true),
              pageBreakBefore: fc.constant(true),
              contextualSpacing: fc.constant(true),
              suppressLineNumbers: fc.constant(true),
              bidi: fc.constant(true),
            },
            { requiredKeys: [] },
          ),
          fc.record(
            {
              kerning: fc.integer({ min: 1, max: 96 }),
              spacing: fc.integer({ min: -40, max: 40 }).filter((n) => n !== 0),
              position: fc.integer({ min: 1, max: 24 }),
              scale: fc.integer({ min: 50, max: 200 }).filter((n) => n !== 100),
              vertAlign: fc.constantFrom("superscript", "subscript"),
              highlight: fc.constantFrom("yellow", "green"),
              noProof: fc.constant(true),
            },
            { requiredKeys: [] },
          ),
          (pPr, rPr) => {
            expect(importInto(stylesWith(pPr, rPr)).status).toBe(
              Object.keys(pPr).length + Object.keys(rPr).length === 0
                ? "unchanged"
                : "imported",
            );
          },
        ),
        { id: "default-formatting-resets" },
      );
    },
    propertyTestTimeout(10_000),
  );
});
