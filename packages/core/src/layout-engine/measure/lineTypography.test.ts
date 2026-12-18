import { describe, expect, test } from "bun:test";

import { measuredLineBaseline } from "../lineFlow";
import type { ParagraphBlock } from "../types";
import {
  calculateEmptyParagraphMetrics,
  calculateTypographyMetrics,
} from "./lineTypography";
import { ptToPx } from "./measureHelpers";
import { measureParagraph } from "./measureParagraph";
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
      const measured = measureParagraph(block, 400);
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

      const empty = calculateEmptyParagraphMetrics(
        12,
        undefined,
        "Synthetic Serif",
      );
      expect(empty.ascent).toBeCloseTo(expected.fontBoxAscent, 6);
      expect(empty.descent).toBeCloseTo(expected.fontBoxDescent, 6);
    });
  });
});
