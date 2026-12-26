/**
 * A style a comparison carries into another package is stated there so that
 * its text looks the same as in the package it came from: every property
 * resolves to the value it shows in the source context, whether a style of
 * the chain states it, a document default does, or nothing does and the
 * value is the one an absent property means. The oracle below reads each
 * context that way on its own; the importer either reproduces it or refuses.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { paragraphSpacingExplicit } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import type {
  ParagraphFormatting,
  Style,
  StyleDefinitions,
  TextFormatting,
  Theme,
} from "../types/document";
import { importReferencedStyleDefinitions } from "./style-resources";

/** As the package reader leaves it: the spacing sides stated are recorded. */
const parsed = (pPr: ParagraphFormatting): ParagraphFormatting => {
  const spacingExplicit = paragraphSpacingExplicit(pPr);
  return spacingExplicit === undefined ? pPr : { ...pPr, spacingExplicit };
};

const twips = fc.integer({ min: 1, max: 1440 });

const paragraphFormatting = fc
  .record(
    {
      spaceBefore: twips,
      spaceAfter: twips,
      lineSpacing: fc.integer({ min: 241, max: 600 }),
      indentLeft: twips,
      indentFirstLine: twips,
      autoSpaceDE: fc.constant(false),
      keepNext: fc.constant(true),
      contextualSpacing: fc.constant(true),
    },
    { requiredKeys: [] },
  )
  .map(parsed);

const runFormatting = fc.record(
  {
    fontSize: fc.integer({ min: 12, max: 48 }),
    kerning: fc.integer({ min: 1, max: 48 }),
  },
  { requiredKeys: [] },
);

const FONTS = ["Calibri", "Aptos", "Cambria"] as const;

const theme = fc
  .record({
    latin: fc.constantFrom(...FONTS),
    ea: fc.constantFrom("", "SimSun"),
  })
  .map(({ latin, ea }): Theme => ({
    fontScheme: {
      minorFont: { latin, ea, cs: "" },
      majorFont: { latin, ea, cs: "" },
    },
  }));

/** Every run resolves its Latin and East Asian fonts through the theme. */
const THEME_FONTS = {
  asciiTheme: "minorHAnsi",
  hAnsiTheme: "minorHAnsi",
  eastAsiaTheme: "minorEastAsia",
} as const satisfies TextFormatting["fontFamily"];

/** What a paragraph property shows when no layer states it. */
const PARAGRAPH_ABSENT = {
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: 240,
  indentLeft: 0,
  indentFirstLine: 0,
  autoSpaceDE: true,
  keepNext: false,
  contextualSpacing: false,
} as const satisfies ParagraphFormatting;

/** What a run property shows when no layer states it. */
const RUN_ABSENT = { fontSize: 20, kerning: 0 } as const;

const themeFont = (
  context: Theme,
  themeRef: string | undefined,
  slot: "latin" | "ea",
) => {
  if (themeRef === undefined) return undefined;
  const font = context.fontScheme?.minorFont?.[slot];
  return font === "" ? null : font;
};

/** How text in `styleId` looks under `styles` and `context`. */
const appearance = (
  styles: StyleDefinitions,
  context: Theme,
  styleId: string,
) => {
  const resolved = createStyleResolver(styles).resolveParagraphStyle(styleId);
  const pPr = resolved.paragraphFormatting ?? {};
  const rPr = resolved.runFormatting ?? {};
  const fonts = rPr.fontFamily ?? {};
  return {
    paragraph: Object.fromEntries(
      Object.entries(PARAGRAPH_ABSENT).map(([key, absent]) => [
        key,
        pPr[key as keyof typeof PARAGRAPH_ABSENT] ?? absent,
      ]),
    ),
    hanging: pPr.hangingIndent === true,
    fontSize: rPr.fontSize ?? RUN_ABSENT.fontSize,
    kerning: rPr.kerning ?? RUN_ABSENT.kerning,
    ascii: themeFont(context, fonts.asciiTheme, "latin") ?? fonts.ascii,
    eastAsia: themeFont(context, fonts.eastAsiaTheme, "ea") ?? fonts.eastAsia,
  };
};

const NORMAL = { styleId: "Normal", type: "paragraph", default: true } as const;

describe("a style carried into another formatting context", () => {
  test(
    "shows there what it shows in its own, or is refused",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            sourceDefaults: fc.record({
              pPr: paragraphFormatting,
              rPr: runFormatting,
            }),
            normal: fc.record({ pPr: paragraphFormatting, rPr: runFormatting }),
            body: fc.record({ pPr: paragraphFormatting, rPr: runFormatting }),
            destinationDefaults: fc.record({
              pPr: paragraphFormatting,
              rPr: runFormatting,
            }),
            sourceTheme: theme,
            destinationTheme: theme,
          }),
          ({
            sourceDefaults,
            normal,
            body,
            destinationDefaults,
            sourceTheme,
            destinationTheme,
          }) => {
            const sourceStyles: StyleDefinitions = {
              docDefaults: {
                pPr: sourceDefaults.pPr,
                rPr: { ...sourceDefaults.rPr, fontFamily: THEME_FONTS },
              },
              styles: [
                { ...NORMAL, ...normal },
                {
                  styleId: "Body",
                  type: "paragraph",
                  basedOn: "Normal",
                  ...body,
                } satisfies Style,
              ],
            };
            const destinationStyles: StyleDefinitions = {
              docDefaults: {
                pPr: destinationDefaults.pPr,
                rPr: { ...destinationDefaults.rPr, fontFamily: THEME_FONTS },
              },
              styles: [NORMAL],
            };
            const result = importReferencedStyleDefinitions({
              sourceStyles,
              destinationStyles,
              sourceTheme,
              destinationTheme,
              referencedStyleIds: ["Body"],
            });
            const sourceEastAsia = sourceTheme.fontScheme?.minorFont?.ea;
            // An empty typeface names the application's font, which no
            // other theme's font states.
            const expressible =
              sourceEastAsia !== "" ||
              destinationTheme.fontScheme?.minorFont?.ea === "";
            if (!expressible) {
              expect(result.status).toBe("unalignable");
              return;
            }
            if (result.status === "unalignable") throw new Error(result.detail);
            const styleId = result.styleIdMap.get("Body") ?? "Body";
            expect(
              appearance(
                result.styles ?? destinationStyles,
                destinationTheme,
                styleId,
              ),
            ).toEqual(appearance(sourceStyles, sourceTheme, "Body"));
          },
        ),
        { id: "style-materialization-appearance" },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("states a complex script size only where text is 10pt in both readings", () => {
    const importWith = (sourceRun: TextFormatting) =>
      importReferencedStyleDefinitions({
        sourceStyles: {
          styles: [
            NORMAL,
            { styleId: "Body", type: "paragraph", rPr: sourceRun },
          ],
        },
        destinationStyles: {
          docDefaults: { rPr: { fontSize: 22, fontSizeCs: 22 } },
          styles: [NORMAL],
        },
        sourceTheme: undefined,
        destinationTheme: undefined,
        referencedStyleIds: ["Body"],
      });
    const unsized = importWith({ kerning: 2 });
    expect(unsized.status).toBe("imported");
    if (unsized.status !== "imported") return;
    expect(unsized.styles?.styles.at(-1)?.rPr).toMatchObject({
      fontSize: 20,
      fontSizeCs: 20,
    });
    expect(importWith({ fontSize: 28 })).toMatchObject({
      status: "unalignable",
      detail: expect.stringContaining("fontSizeCs"),
    });
  });
});
