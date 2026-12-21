import { describe, expect, test } from "bun:test";

import type {
  ParagraphBlock,
  ParagraphMeasure,
  ParagraphSpacing,
  TableBlock,
  TableMeasure,
} from "../types";
import { collapseStoryParagraphSpacing } from "./storyParagraphSpacing";
import { layoutTextBoxContent } from "./textBoxParagraphLayout";

const paragraph = (
  id: string,
  text: string,
  spacing?: ParagraphSpacing,
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: text === "" ? [] : [{ kind: "text", text }],
  attrs: {
    styleId: "authored-style",
    ...(spacing ? { spacing } : {}),
  },
});

const measure = (lineHeight: number): ParagraphMeasure => ({
  kind: "paragraph",
  lines: [
    {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 0,
      ascent: lineHeight * 0.8,
      descent: lineHeight * 0.2,
      lineHeight,
    },
  ],
  totalHeight: lineHeight,
});

const table = (id: string): TableBlock => ({
  kind: "table",
  id,
  rows: [],
});

const tableMeasure = (height: number): TableMeasure => ({
  kind: "table",
  rows: [],
  columnWidths: [],
  totalWidth: 100,
  totalHeight: height,
});

describe("text box content flow", () => {
  test("rejects mismatched block and measure counts", () => {
    expect(() =>
      layoutTextBoxContent([paragraph("only", "value")], []),
    ).toThrow("block and measure counts must match");
  });

  test("rejects mismatched block and measure kinds", () => {
    expect(() => layoutTextBoxContent([table("table")], [measure(20)])).toThrow(
      "block and measure kinds must match",
    );
  });

  test("preserves authored spacing around empty paragraphs", () => {
    const blocks = [
      paragraph("first", "value"),
      paragraph("empty", "", { after: 30 }),
      paragraph("last", "value"),
    ];
    const layout = layoutTextBoxContent(blocks, [
      measure(20),
      measure(20),
      measure(20),
    ]);

    expect(layout.placements).toEqual([
      { leadingSpacing: 0, contentHeight: 20 },
      { leadingSpacing: 0, contentHeight: 20 },
      { leadingSpacing: 30, contentHeight: 20 },
    ]);
    expect(layout.totalHeight).toBe(90);
  });

  test.each([
    { spacing: { before: 12, after: 7 }, gap: 18 },
    { spacing: { before: 12, after: 7, adjacent: "add" }, gap: 30 },
  ] as const)(
    "places the same $gap px gap as a measured story",
    ({ spacing, gap }) => {
      const blocks = [
        paragraph("first", "value", { after: 18 }),
        paragraph("second", "value", spacing),
      ];
      const measures = [
        { ...measure(20), totalHeight: 20 + 18 },
        { ...measure(20), totalHeight: 12 + 20 + 7 },
      ];
      const layout = layoutTextBoxContent(blocks, measures);
      const story = collapseStoryParagraphSpacing({
        blocks,
        measures,
        flowHeightOf: (_, block) =>
          block.kind === "paragraph" ? block.totalHeight : 0,
      });
      expect(story[0]).toMatchObject({ totalHeight: 20 + gap - 12 });
      expect(story[1]).toEqual(measures[1]);

      expect(layout.placements).toEqual([
        { leadingSpacing: 0, contentHeight: 20 },
        { leadingSpacing: gap, contentHeight: 20 },
      ]);
      expect(layout.totalHeight).toBe(20 + gap + 20 + 7);
    },
  );

  test("places tables in source order between paragraph spacing", () => {
    const blocks = [
      paragraph("first", "value", { after: 12 }),
      table("table"),
      paragraph("last", "value", { before: 8, after: 4 }),
    ];
    const layout = layoutTextBoxContent(blocks, [
      measure(20),
      tableMeasure(40),
      measure(20),
    ]);

    expect(layout.placements).toEqual([
      { leadingSpacing: 0, contentHeight: 20 },
      { leadingSpacing: 12, contentHeight: 40 },
      { leadingSpacing: 8, contentHeight: 20 },
    ]);
    expect(layout.totalHeight).toBe(104);
  });
});
