import { describe, expect, test } from "bun:test";

import { measuredLineBaseline } from "../lineFlow";
import type {
  FieldTextValues,
  ImageRun,
  ParagraphBlock,
  ParagraphSpacing,
} from "../types";
import {
  calculateEmptyParagraphMetrics,
  calculateTypographyMetrics,
} from "./lineTypography";
import { ptToPx } from "./measureHelpers";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import {
  getMeasureProvider,
  type MeasureProvider,
  setMeasureProvider,
} from "./measureProvider";
import type { FontMetrics, FontStyle } from "./measureTypes";

const syntheticMetrics = (fontSize: number): FontMetrics => {
  const em = ptToPx(fontSize);
  // Representative serif proportions where the hhea font box is taller than
  // glyph ink bounds ("H"/"g"), with a small positive line gap.
  const ascent = em * 0.66;
  const descent = em * 0.22;
  const fontBoxAscent = em * 0.89;
  const fontBoxDescent = em * 0.22;
  const singleLineRatio = 1.15;
  return {
    fontSize,
    ascent,
    descent,
    fontBoxAscent,
    fontBoxDescent,
    lineHeight: Math.max(em, ascent + descent),
    fontFamily: "Synthetic Serif",
    singleLineRatio,
  };
};

const withSyntheticProvider = (run: () => void): void => {
  const previous = getMeasureProvider();
  const provider: MeasureProvider = {
    getFontMetrics: (style: FontStyle) =>
      syntheticMetrics(style.fontSize ?? 11),
    measureTextWidth: (text: string, style: FontStyle) =>
      [...text].length * ptToPx(style.fontSize ?? 11) * 0.5,
    measureText: (text: string, style: FontStyle) => {
      const metrics = syntheticMetrics(style.fontSize ?? 11);
      return {
        width: [...text].length * ptToPx(style.fontSize ?? 11) * 0.5,
        height: metrics.ascent + metrics.descent,
        ascent: metrics.ascent,
        descent: metrics.descent,
      };
    },
    measureRun: (text: string, style: FontStyle) => {
      const metrics = syntheticMetrics(style.fontSize ?? 11);
      const charWidth = ptToPx(style.fontSize ?? 11) * 0.5;
      const charWidths = [...text].map(() => charWidth);
      return {
        width: charWidths.length * charWidth,
        charWidths,
        metrics,
      };
    },
  };
  setMeasureProvider(provider);
  try {
    run();
  } finally {
    setMeasureProvider(previous);
  }
};

describe("line typography font-box baseline placement", () => {
  // OOXML stores automatic spacing as 240ths of a line.
  const expandedSpacing = [241, 259, 276, 300, 360, 480, 600].map(
    (value) => value / 240,
  );

  test("automatic spacing adds advance below the text baseline", () => {
    withSyntheticProvider(() => {
      for (const fontSize of [10, 12, 24]) {
        const metrics = syntheticMetrics(fontSize);
        const single = calculateTypographyMetrics(fontSize, undefined, metrics);
        for (const multiplier of expandedSpacing) {
          const measured = measureParagraph(
            {
              kind: "paragraph",
              id: "spaced",
              attrs: {
                spacing: {
                  line: multiplier,
                  lineUnit: "multiplier",
                  lineRule: "auto",
                },
              },
              runs: [
                { kind: "text", text: "One", fontSize },
                { kind: "lineBreak" },
                { kind: "text", text: "Two", fontSize },
              ],
            },
            400,
            { fieldValues: NO_FIELD_VALUES },
          );
          expect(measured.lines).toHaveLength(2);
          const advance = single.lineHeight * multiplier;
          expect(measured.totalHeight).toBeCloseTo(2 * advance, 6);
          for (const [index, line] of measured.lines.entries()) {
            expect(line.textHeight).toBeCloseTo(single.lineHeight, 6);
            expect(measuredLineBaseline(line, index * advance)).toBeCloseTo(
              measuredLineBaseline(single) + index * advance,
              6,
            );
            expect(line.descent).toBeCloseTo(metrics.fontBoxDescent, 6);
          }
        }
      }
    });
  });

  test("grid increments and minimum or fixed heights stay in the line box", () => {
    withSyntheticProvider(() => {
      const cases = [
        {
          spacing: { line: 1.15, lineUnit: "multiplier", lineRule: "auto" },
          documentGridLinePitch: 32,
          snapToGrid: true,
        },
        { spacing: { line: 32, lineUnit: "px", lineRule: "exact" } },
        { spacing: { line: 32, lineUnit: "px", lineRule: "atLeast" } },
      ] as const;
      for (const attrs of cases) {
        const { lines } = measureParagraph(
          {
            kind: "paragraph",
            id: "fixed",
            attrs,
            runs: [{ kind: "text", text: "Line", fontSize: 12 }],
          },
          400,
          { fieldValues: NO_FIELD_VALUES },
        );
        expect(lines.at(0)?.lineHeight).toBe(32);
        expect(lines.at(0)?.textHeight).toBeUndefined();
      }
    });
  });

  for (const multiplier of expandedSpacing) {
    test(`field results share the text baseline at ${multiplier} spacing`, () => {
      withSyntheticProvider(() => {
        const field = {
          kind: "field",
          fieldType: "PAGE",
          fallback: "7",
          pmStart: 1,
          fontSize: 12,
        } as const;
        const measure = (
          runs: ParagraphBlock["runs"],
          fieldValues: FieldTextValues = NO_FIELD_VALUES,
        ) =>
          measureParagraph(
            {
              kind: "paragraph",
              id: "field",
              attrs: {
                spacing: {
                  line: multiplier,
                  lineUnit: "multiplier",
                  lineRule: "auto",
                },
              },
              runs,
            },
            400,
            { fieldValues },
          ).lines.at(0)?.textHeight;
        const text = measure([{ kind: "text", text: "7", fontSize: 12 }]);
        expect(text).toBeDefined();
        expect(measure([field])).toBe(text);
        // Without a fallback, only the given value can make the line text.
        const unresolved = { ...field, fallback: "" };
        expect(measure([unresolved])).toBeUndefined();
        expect(
          measure([unresolved], new Map([[1, { type: "fixed", text: "8" }]])),
        ).toBe(text);
        expect(
          measure(
            [unresolved],
            new Map([[1, { type: "perPage", measureText: "88" }]]),
          ),
        ).toBe(text);
        expect(
          measure([field], new Map([[1, { type: "fixed", text: "" }]])),
        ).toBeUndefined();
        expect(
          measure(
            [field],
            new Map([[1, { type: "perPage", measureText: "" }]]),
          ),
        ).toBeUndefined();
        expect(
          measure([{ ...field, resultShape: "checkbox" }]),
        ).toBeUndefined();
      });
    });
  }

  test("calculateTypographyMetrics uses font-box ascent/descent rather than ink bounds", () => {
    for (const fontSize of [10, 12, 24]) {
      const metrics = syntheticMetrics(fontSize);
      const typography = calculateTypographyMetrics(
        fontSize,
        undefined,
        metrics,
      );

      expect(typography.ascent).toBeCloseTo(metrics.fontBoxAscent, 6);
      expect(typography.descent).toBeCloseTo(metrics.fontBoxDescent, 6);
      expect(typography.lineHeight).toBeCloseTo(
        ptToPx(fontSize) * metrics.singleLineRatio,
        6,
      );

      const baseline = measuredLineBaseline(typography, 0);
      const inkBaseline = measuredLineBaseline(
        {
          lineHeight: typography.lineHeight,
          ascent: metrics.ascent,
          descent: metrics.descent,
        },
        0,
      );
      const expectedShift =
        (metrics.fontBoxAscent -
          metrics.ascent -
          (metrics.fontBoxDescent - metrics.descent)) /
        2;
      expect(baseline - inkBaseline).toBeCloseTo(expectedShift, 6);
      // Placing a font-box inline span on `baseline` must stay inside the line
      // box (non-negative top offset) when lineHeight >= fontBoxAscent + fontBoxDescent.
      expect(baseline - metrics.fontBoxAscent).toBeGreaterThanOrEqual(0);
    }
  });

  test("calculateTypographyMetrics keeps default ratios when metrics are absent", () => {
    const fontSize = 12;
    const em = ptToPx(fontSize);
    const typography = calculateTypographyMetrics(fontSize);

    expect(typography.ascent).toBeCloseTo(em * 0.8, 6);
    expect(typography.descent).toBeCloseTo(em * 0.2, 6);
  });

  test("measureParagraph and empty paragraphs propagate font-box metrics without changing line advance", () => {
    withSyntheticProvider(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "font-box-p",
        runs: [{ kind: "text", text: "Hello world", fontSize: 12 }],
      };
      const measured = measureParagraph(block, 400, {
        fieldValues: NO_FIELD_VALUES,
      });
      const line = measured.lines.at(0);
      expect(line).toBeDefined();
      if (!line) {
        return;
      }

      const expected = syntheticMetrics(12);
      expect(line.ascent).toBeCloseTo(expected.fontBoxAscent, 6);
      expect(line.descent).toBeCloseTo(expected.fontBoxDescent, 6);
      expect(line.lineHeight).toBeCloseTo(
        ptToPx(12) * expected.singleLineRatio,
        6,
      );

      const empty = calculateEmptyParagraphMetrics(undefined, {
        paragraphMarkFont: { fontSize: 12, fontFamily: "Synthetic Serif" },
      });
      expect(empty.ascent).toBeCloseTo(expected.fontBoxAscent, 6);
      expect(empty.descent).toBeCloseTo(expected.fontBoxDescent, 6);
    });
  });
});

describe("standalone inline picture spacing", () => {
  const image: ImageRun = {
    kind: "image",
    src: "inline.png",
    displayMode: "inline",
    width: 80,
    height: 120,
  };
  const measure = (spacing: ParagraphSpacing, runs: ParagraphBlock["runs"]) => {
    const line = measureParagraph(
      {
        kind: "paragraph",
        id: "image-spacing",
        attrs: { defaultFontSize: 12, spacing },
        runs,
      },
      400,
      { fieldValues: NO_FIELD_VALUES },
    ).lines.at(0);
    if (!line) throw new TypeError("Expected an image line");
    return line;
  };

  test("keeps the image top fixed and adds the paragraph mark's extra spacing below", () => {
    withSyntheticProvider(() => {
      const single = ptToPx(12) * syntheticMetrics(12).singleLineRatio;
      for (const multiplier of [1, 1.25, 1.5, 2]) {
        for (const height of [single * 1.4, 120]) {
          const line = measure(
            { line: multiplier, lineUnit: "multiplier", lineRule: "auto" },
            [{ ...image, height }],
          );
          expect(measuredLineBaseline(line) - height).toBeCloseTo(0, 6);
          expect(line.lineHeight).toBeCloseTo(
            height + single * (multiplier - 1),
            6,
          );
        }
      }
    });
  });

  test("does not multiply fixed, preview, block or mixed image lines", () => {
    withSyntheticProvider(() => {
      const spacing: ParagraphSpacing = {
        line: 2,
        lineUnit: "multiplier",
        lineRule: "auto",
      };
      for (const lineRule of ["exact", "atLeast"] as const) {
        expect(
          measure({ line: 20, lineUnit: "px", lineRule }, [image]).lineHeight,
        ).toBe(image.height);
      }
      expect(
        measure(spacing, [{ ...image, exactLineHeight: true }]).descent,
      ).toBe(0);
      expect(
        measure(spacing, [
          { ...image, displayMode: "block", distTop: 0, distBottom: 0 },
        ]).descent,
      ).toBe(0);
      const mixed = measure(spacing, [
        image,
        { kind: "text", text: "Caption", fontSize: 12 },
      ]);
      expect(mixed.descent).toBeCloseTo(syntheticMetrics(12).fontBoxDescent, 6);
    });
  });

  test("adds the same trailing space when a baseline offset raises the image", () => {
    withSyntheticProvider(() => {
      const shifted = [{ ...image, baselineOffsetPx: 10 }];
      const delta = ptToPx(12) * syntheticMetrics(12).singleLineRatio * 0.5;
      const single = measure(
        { line: 1, lineUnit: "multiplier", lineRule: "auto" },
        shifted,
      );
      const spaced = measure(
        { line: 1.5, lineUnit: "multiplier", lineRule: "auto" },
        shifted,
      );
      expect(spaced.lineHeight - single.lineHeight).toBeCloseTo(delta, 6);
      expect(measuredLineBaseline(spaced)).toBeCloseTo(
        measuredLineBaseline(single),
        6,
      );
    });
  });
});
