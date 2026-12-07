import { describe, expect, test } from "bun:test";

import type {
  FlowBlock,
  Measure,
  MeasuredLine,
  ParagraphMeasure,
} from "../../layout-engine/types";
import type { BlockContent, HeaderFooter } from "../../types/document";
import {
  convertHeaderFooterToContent,
  type HeaderFooterMetrics,
} from "./headerFooterLayout";

const LINE_PX = 20;
/** A sheet 800px tall: a story holds at most 400px. */
const metrics = (section: "header" | "footer"): HeaderFooterMetrics => ({
  section,
  pageSize: { w: 600, h: 800 },
  margins: {
    top: 96,
    right: 72,
    bottom: 96,
    left: 72,
    header: 48,
    footer: 48,
  },
});

const line = (): MeasuredLine => ({
  fromRun: 0,
  fromChar: 0,
  toRun: 0,
  toChar: 1,
  width: 10,
  ascent: 16,
  descent: 4,
  lineHeight: LINE_PX,
});

/** Every paragraph has one line per character of its text; a table is 100px. */
const measureBlocks = (blocks: FlowBlock[]): Measure[] =>
  blocks.map((block): Measure => {
    if (block.kind === "table") {
      return {
        kind: "table",
        rows: [],
        columnWidths: [120],
        totalWidth: 120,
        totalHeight: 100,
      };
    }
    const text =
      block.kind === "paragraph"
        ? block.runs
            .map((run) => (run.kind === "text" ? run.text : ""))
            .join("")
        : "";
    return {
      kind: "paragraph",
      lines: Array.from({ length: text.length }, line),
      totalHeight: text.length * LINE_PX,
    };
  });

const paragraph = (lines: number): BlockContent => ({
  type: "paragraph",
  content: [
    { type: "run", content: [{ type: "text", text: "x".repeat(lines) }] },
  ],
});

const table = (): BlockContent => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [paragraph(1)] }],
    },
  ],
});

const story = (section: "header" | "footer", content: BlockContent[]) => {
  const part: HeaderFooter = { type: section, hdrFtrType: "default", content };
  const result = convertHeaderFooterToContent(part, 456, metrics(section), {
    measureBlocks,
  });
  if (result === undefined) throw new Error("no content");
  return result;
};

const paragraphLines = (measure: Measure | undefined): number =>
  measure?.kind === "paragraph"
    ? (measure as ParagraphMeasure).lines.length
    : -1;

describe("a header or footer holds at most half the sheet", () => {
  test("a story within half the sheet keeps every line", () => {
    const content = story("header", [paragraph(20)]);
    expect(content.height).toBe(400);
    expect(paragraphLines(content.measures[0])).toBe(20);
  });

  test.each(["header", "footer"] as const)(
    "a %s stops at the last line that ends within half the sheet",
    (section) => {
      const content = story(section, [paragraph(15), paragraph(15)]);
      // 15 + 5 lines of 20px fill the 400px; the rest takes no height.
      expect(content.height).toBe(400);
      expect(paragraphLines(content.measures[0])).toBe(15);
      expect(paragraphLines(content.measures[1])).toBe(5);
      expect(content.blocks).toHaveLength(2);
    },
  );

  test("a paragraph after the cut keeps its block but no line", () => {
    const content = story("header", [paragraph(25), paragraph(2)]);
    expect(content.height).toBe(400);
    expect(paragraphLines(content.measures[0])).toBe(20);
    expect(paragraphLines(content.measures[1])).toBe(0);
    expect(content.measures[1]).toMatchObject({ totalHeight: 0 });
  });

  test("a table that crosses half the sheet goes whole", () => {
    const content = story("header", [paragraph(16), table(), paragraph(1)]);
    // 320px of text; the 100px table would end at 420px.
    expect(content.height).toBe(320);
    expect(content.blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "paragraph",
    ]);
    expect(paragraphLines(content.measures[1])).toBe(0);
  });
});
