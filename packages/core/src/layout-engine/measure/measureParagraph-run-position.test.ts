import { describe, expect, test } from "bun:test";

import { measuredLineBaseline } from "../lineFlow";
import type { ParagraphBlock, ParagraphSpacing, TextRun } from "../types";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

const PT_TO_PX = 96 / 72;

/** A one-line paragraph: a marker run, then body text, all in Arial. */
const paragraph = (
  marker: Partial<TextRun>,
  spacing?: ParagraphSpacing,
  bodySize = 8,
): ParagraphBlock => ({
  kind: "paragraph",
  id: "00000001",
  runs: [
    { kind: "text", text: "1", fontFamily: "Arial", fontSize: 8, ...marker },
    { kind: "text", text: " Lorem", fontFamily: "Arial", fontSize: bodySize },
  ],
  attrs: spacing ? { spacing } : {},
});

const firstLine = (block: ParagraphBlock) => {
  const line = measureParagraph(block, 600, { fieldValues: NO_FIELD_VALUES })
    .lines[0];
  if (!line) throw new Error("expected a measured line");
  return { line, baseline: measuredLineBaseline(line) };
};

describe("measureParagraph: w:position text runs", () => {
  test("a raised run grows a single-spaced line above its baseline", () => {
    withFakeTextMeasure(() => {
      const shift = 3 * PT_TO_PX;
      const plain = firstLine(paragraph({}));
      const raised = firstLine(paragraph({ positionPx: shift }));

      expect(raised.line.lineHeight).toBeCloseTo(
        plain.line.lineHeight + shift,
        6,
      );
      expect(raised.baseline).toBeCloseTo(plain.baseline + shift, 6);
    });
  });

  test("a lowered run grows the line below its baseline", () => {
    withFakeTextMeasure(() => {
      const shift = 3 * PT_TO_PX;
      const plain = firstLine(paragraph({}));
      const lowered = firstLine(paragraph({ positionPx: -shift }));

      expect(lowered.line.lineHeight).toBeCloseTo(
        plain.line.lineHeight + shift,
        6,
      );
      expect(lowered.baseline).toBeCloseTo(plain.baseline, 6);
    });
  });

  test("a small raised run inside taller text keeps the line height", () => {
    withFakeTextMeasure(() => {
      const plain = firstLine(paragraph({}, undefined, 16));
      const raised = firstLine(
        paragraph({ positionPx: 1 * PT_TO_PX }, undefined, 16),
      );

      expect(raised.line.lineHeight).toBeCloseTo(plain.line.lineHeight, 6);
      expect(raised.baseline).toBeCloseTo(plain.baseline, 6);
    });
  });

  test("an exact line height stays fixed", () => {
    withFakeTextMeasure(() => {
      const spacing: ParagraphSpacing = {
        line: 12,
        lineUnit: "px",
        lineRule: "exact",
      };
      const plain = firstLine(paragraph({}, spacing));
      const raised = firstLine(paragraph({ positionPx: 8 }, spacing));

      expect(raised.line.lineHeight).toBe(plain.line.lineHeight);
      expect(raised.baseline).toBe(plain.baseline);
    });
  });

  test("an atLeast minimum that holds the raised run keeps its height", () => {
    withFakeTextMeasure(() => {
      const roomy: ParagraphSpacing = {
        line: 40,
        lineUnit: "px",
        lineRule: "atLeast",
      };
      const plain = firstLine(paragraph({}, roomy));
      const raised = firstLine(paragraph({ positionPx: 4 }, roomy));
      expect(raised.line.lineHeight).toBe(plain.line.lineHeight);

      const tight: ParagraphSpacing = {
        line: 1,
        lineUnit: "px",
        lineRule: "atLeast",
      };
      const tightPlain = firstLine(paragraph({}, tight));
      const tightRaised = firstLine(paragraph({ positionPx: 4 }, tight));
      expect(tightRaised.line.lineHeight).toBeCloseTo(
        tightPlain.line.lineHeight + 4,
        6,
      );
    });
  });
});
