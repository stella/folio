import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  paragraphNumberingFromSlots,
  paragraphNumberingReference,
} from "@stll/docx-core/model";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { serializeParagraphFormatting } from "../docx/serializer/paragraphSerializer";
import type { ParagraphFormatting } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { COMPLETE_PARAGRAPH_FORMATTING } from "./__fixtures__/completeParagraphFormatting";
import {
  isStyleSourcedParagraphNumbering,
  type ModeledParagraphFormattingEmission,
  modelParagraphFormattingEmission,
} from "./paragraphFormattingSerialization";

setDefaultTimeout(propertyTestTimeout(30_000));

// `runInWithNext: false` is not here: it emits the explicit off, which is a
// value like any other rather than a no-op.
const NO_OP_FORMATTINGS = [
  { hangingIndent: true },
  { borders: {} },
  { tabs: [] },
  { frame: {} },
  { runProperties: { fontFamily: {} } },
  { runProperties: { styleId: "" } },
  { runProperties: { language: {} } },
  { runProperties: { color: {} } },
  { spacingExplicit: { before: true } },
  { styleId: "" },
] as const satisfies readonly ParagraphFormatting[];

/**
 * A mark property set that states nothing is still a mark property set.
 *
 * `runProperties` is `original-only`: no command writes it, so the exact empty
 * record is the parser's sentinel that the source carried a bare
 * `w:pPr/w:rPr`. Nested empty values never come from the reader; it captures
 * their source elements instead. The bare element still has to come back — it
 * is the slot the mark's own `w:rPrChange` and `w:ins`/`w:del` live in.
 */
const PRESENT_BUT_EMPTY_MARK_PROPERTIES = [
  { runProperties: {} },
] as const satisfies readonly ParagraphFormatting[];

/** The mark's element as the serializer writes it, from the emission's three answers. */
const markPropertiesXml = (
  modeled: ModeledParagraphFormattingEmission,
): string => {
  const inner = modeled.paragraphMarkPropertiesInnerXml;
  if (inner === undefined) {
    return "";
  }
  return inner === "" ? "<w:rPr/>" : `<w:rPr>${inner}</w:rPr>`;
};

describe("paragraph formatting emission model", () => {
  test("models every independent field and resolves dependent numbering provenance", () => {
    const modeled = modelParagraphFormattingEmission(
      COMPLETE_PARAGRAPH_FORMATTING,
    );

    expect(Object.keys(COMPLETE_PARAGRAPH_FORMATTING).length).toBe(41);
    expect(modeled).toEqual({
      propertiesXml:
        '<w:pStyle w:val="BodyText"/><w:keepNext/><w:keepLines w:val="0"/><w:pageBreakBefore w:val="0"/><w:framePr w:dropCap="drop" w:lines="2"/><w:widowControl/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/><w:numberingChange w:id="1" w:author="Author" w:date="2026-01-01T00:00:00Z" w:original="%1."/><w:ins w:id="2" w:author="Author" w:date="2026-01-01T00:00:00Z"/></w:numPr><w:suppressLineNumbers w:val="0"/><w:pBdr><w:bottom w:val="single" w:sz="8"/></w:pBdr><w:shd w:val="clear" w:fill="E0E0E0"/><w:tabs><w:tab w:val="left" w:pos="720" w:leader="dot"/></w:tabs><w:suppressAutoHyphens/><w:kinsoku/><w:overflowPunct w:val="0"/><w:autoSpaceDE w:val="0"/><w:autoSpaceDN/><w:bidi w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto" w:beforeAutospacing="1" w:afterAutospacing="0" w:beforeLines="100"/><w:ind w:left="720" w:right="0" w:hanging="360" w:startChars="200"/><w:contextualSpacing/><w:jc w:val="center"/><w:outlineLvl w:val="2"/><w:cnfStyle w:val="000000000000"/>',
      paragraphMarkPropertiesInnerXml: '<w:b/><w:specVanish w:val="0"/>',
    });
  });

  test.each(NO_OP_FORMATTINGS)(
    "normalizes emission-empty formatting %#",
    (formatting) => {
      expect(Object.keys(formatting).length).toBeGreaterThan(0);
      expect(modelParagraphFormattingEmission(formatting)).toEqual({});
      expect(serializeParagraphFormatting(formatting)).toBe("");
    },
  );

  test.each(PRESENT_BUT_EMPTY_MARK_PROPERTIES)(
    "keeps an empty mark property set %#",
    (formatting) => {
      expect(modelParagraphFormattingEmission(formatting)).toEqual({
        paragraphMarkPropertiesInnerXml: "",
      });
      expect(serializeParagraphFormatting(formatting)).toBe(
        "<w:pPr><w:rPr/></w:pPr>",
      );
    },
  );

  test("normalizes an explicit non-hanging indent to the default first-line instruction", () => {
    const firstLine = { indentFirstLine: 120 } satisfies ParagraphFormatting;
    const explicitNonHanging = {
      indentFirstLine: 120,
      hangingIndent: false,
    } satisfies ParagraphFormatting;

    expect(modelParagraphFormattingEmission(explicitNonHanging)).toEqual(
      modelParagraphFormattingEmission(firstLine),
    );
    expect(serializeParagraphFormatting(explicitNonHanging)).toBe(
      serializeParagraphFormatting(firstLine),
    );
  });

  test.each([
    { fontFamily: {} },
    { styleId: "" },
    { language: {} },
    { color: {} },
  ] as const)(
    "normalizes nested empty run formatting %# alongside emitted formatting",
    (empty) => {
      const formatting = {
        runProperties: { bold: true, ...empty },
      } satisfies ParagraphFormatting;
      const bold = {
        runProperties: { bold: true },
      } satisfies ParagraphFormatting;

      expect(modelParagraphFormattingEmission(formatting)).toEqual(
        modelParagraphFormattingEmission(bold),
      );
      expect(serializeParagraphFormatting(formatting)).toBe(
        serializeParagraphFormatting(bold),
      );
    },
  );

  test("modeled equality agrees with fallback XML across generated equivalent states", async () => {
    const formattingArbitrary = fc.record({
      alignment: fc.constantFrom("left", "center", "both"),
      keepNext: fc.boolean(),
      numPr: fc
        .record({
          numId: fc.integer({ min: 1, max: 100 }),
          ilvl: fc.integer({ min: 0, max: 8 }),
        })
        .map((reference) => paragraphNumberingReference(reference)),
      spaceAfter: fc.integer({ min: 0, max: 2_000 }),
    });

    await fc.assert(
      fc.property(
        formattingArbitrary,
        fc.subarray([...NO_OP_FORMATTINGS], { minLength: 1 }),
        (formatting, noOps) => {
          const equivalentFormatting = Object.assign(
            { ...formatting },
            ...noOps,
          );
          expect(canonicalJson(equivalentFormatting)).not.toBe(
            canonicalJson(formatting),
          );
          expect(
            modelParagraphFormattingEmission(equivalentFormatting),
          ).toEqual(modelParagraphFormattingEmission(formatting));
          expect(serializeParagraphFormatting(equivalentFormatting)).toBe(
            serializeParagraphFormatting(formatting),
          );

          const changedFormatting = {
            ...equivalentFormatting,
            keepNext: !formatting.keepNext,
          };
          expect(
            modelParagraphFormattingEmission(changedFormatting),
          ).not.toEqual(modelParagraphFormattingEmission(formatting));
          expect(serializeParagraphFormatting(changedFormatting)).not.toBe(
            serializeParagraphFormatting(formatting),
          );
        },
      ),
      propertyConfig({ numRuns: 128 }),
    );
  });

  test.each([
    ["absent", undefined, undefined, {}],
    [
      "cancelled",
      { kind: "none" },
      undefined,
      { propertiesXml: '<w:numPr><w:numId w:val="0"/></w:numPr>' },
    ],
    [
      "direct",
      paragraphNumberingReference({ numId: 7, ilvl: 1 }),
      undefined,
      {
        propertiesXml:
          '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr>',
      },
    ],
    [
      "authored reference equal to its style",
      paragraphNumberingReference({ numId: 7, ilvl: 1 }),
      paragraphNumberingReference({ numId: 7, ilvl: 1 }),
      {
        propertiesXml:
          '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr>',
      },
    ],
    [
      "authored id equal to its style",
      paragraphNumberingReference({ numId: 7 }),
      paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      { propertiesXml: '<w:numPr><w:numId w:val="7"/></w:numPr>' },
    ],
    [
      "inherited style reference",
      undefined,
      paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      {},
    ],
    [
      "level stated without an id",
      { kind: "levelOnly", ilvl: 2 },
      undefined,
      { propertiesXml: '<w:numPr><w:ilvl w:val="2"/></w:numPr>' },
    ],
    [
      "changed from style",
      paragraphNumberingReference({ numId: 7, ilvl: 1 }),
      paragraphNumberingReference({ numId: 8, ilvl: 1 }),
      {
        propertiesXml:
          '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr>',
      },
    ],
  ] as const)(
    "resolves %s numbering into emitted numPr",
    (_name, numPr, numPrFromStyle, expected) => {
      expect(
        modelParagraphFormattingEmission({ numPr, numPrFromStyle }),
      ).toEqual(expected);
    },
  );

  test("numbering ownership never depends on equal resolved values", async () => {
    await fc.assert(
      fc.property(
        fc.integer({ min: 1, max: 100 }),
        fc.integer({ min: 0, max: 8 }),
        (numId, ilvl) => {
          const inherited = paragraphNumberingReference({ numId, ilvl });
          expect(isStyleSourcedParagraphNumbering(inherited, inherited)).toBe(
            false,
          );
          expect(
            isStyleSourcedParagraphNumbering(
              { kind: "levelOnly", ilvl },
              inherited,
            ),
          ).toBe(false);
          expect(isStyleSourcedParagraphNumbering(undefined, inherited)).toBe(
            true,
          );
        },
      ),
      propertyConfig({ numRuns: 128 }),
    );
  });

  test("generated models reconstruct the exact fallback XML", async () => {
    await fc.assert(
      fc.property(
        fc.option(fc.integer({ min: 0, max: 100 }), { nil: undefined }),
        fc.option(fc.integer({ min: 0, max: 8 }), { nil: undefined }),
        fc.boolean(),
        (numId, ilvl, styleSourced) => {
          const numPr = paragraphNumberingFromSlots({ numId, ilvl });
          const formatting = {
            alignment: "both",
            numPr,
            ...(styleSourced ? { numPrFromStyle: numPr } : {}),
            spacingExplicit: { before: true },
          } as const satisfies ParagraphFormatting;

          const modeled = modelParagraphFormattingEmission(formatting);
          const innerXml = `${modeled.propertiesXml ?? ""}${markPropertiesXml(modeled)}`;
          expect(serializeParagraphFormatting(formatting)).toBe(
            innerXml ? `<w:pPr>${innerXml}</w:pPr>` : "",
          );
        },
      ),
      propertyConfig({ numRuns: 128 }),
    );
  });
});
