/**
 * `w:jc="distribute"` (§17.18.44) spreads every line of a paragraph to both
 * edges, its final line too, where `w:jc="both"` leaves the final line at the
 * start edge. The display list and the DOM painter read the same rule.
 */

import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { buildRawPackage } from "../../__tests__/documentShapes";
import { DEFAULT_FIELD_CLOCK } from "../../fields/fieldClock";
import { layoutDocxHeadless } from "../../headless-layout";
import { ptToPx } from "../../layout-engine/measure/measureHelpers";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../../layout-engine/measure/measureProvider";
import type {
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
} from "../../layout-engine/types";
import {
  fakeDocument,
  type FakeElement,
} from "../../layout-painter/__tests__/fakeDom";
import { renderParagraphFragment } from "../../layout-painter/renderParagraph";
import type { DisplayGlyphRun, DisplayPrimitive } from "../types";
import { buildDisplayList } from "./buildDisplayList";

/** Every glyph is half an em wide and every line one em tall. */
const installFixedWidthProvider = (): void => {
  const metricsOf = (fontSize: number | undefined) => {
    const px = ptToPx(fontSize ?? 11);
    return {
      fontSize: fontSize ?? 11,
      ascent: px * 0.8,
      descent: px * 0.2,
      fontBoxAscent: px * 0.9,
      fontBoxDescent: px * 0.25,
      lineHeight: px,
      fontFamily: "fixed",
      singleLineRatio: 1.15,
    };
  };
  const advance = (fontSize: number | undefined) => ptToPx(fontSize ?? 11) / 2;
  setMeasureProvider({
    getFontMetrics: (style) => metricsOf(style.fontSize),
    measureTextWidth: (text, style) =>
      [...text].length * advance(style.fontSize),
    measureText: (text, style) => {
      const metrics = metricsOf(style.fontSize);
      return {
        width: [...text].length * advance(style.fontSize),
        height: metrics.ascent + metrics.descent,
        ascent: metrics.ascent,
        descent: metrics.descent,
      };
    },
    measureRun: (text, style) => {
      const charWidths = [...text].map(() => advance(style.fontSize));
      return {
        width: charWidths.reduce((total, width) => total + width, 0),
        charWidths,
        metrics: metricsOf(style.fontSize),
      };
    },
  });
};

let installedProvider = getMeasureProvider();

beforeEach(() => {
  installedProvider = getMeasureProvider();
  installFixedWidthProvider();
});

afterEach(() => {
  setMeasureProvider(installedProvider);
});

const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const paragraph = (jc: string, text: string): string =>
  `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const glyphRuns = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphRuns(primitive.children);
      default:
        return [];
    }
  });

type PaintedLine = { left: number; right: number };

/** The painted extent of each line of the first page, top to bottom. */
const paintedLines = async (
  jc: string,
  text: string,
): Promise<{
  lines: PaintedLine[];
  contentLeft: number;
  contentRight: number;
}> => {
  const bytes = await buildRawPackage({
    body: paragraph(jc, text) + SECTION,
    styles: null,
  });
  const result = await layoutDocxHeadless(bytes.buffer as ArrayBuffer);
  if (result.isErr()) {
    throw result.error;
  }
  const { layout, blockLookup, furniture } = result.value;
  const list = buildDisplayList({ layout, blockLookup, ...furniture });
  const page = layout.pages.at(0);
  if (!page) {
    throw new Error("no page");
  }
  const byBaseline = new Map<number, PaintedLine>();
  for (const run of glyphRuns(list.pages.at(0)?.primitives ?? [])) {
    if (run.text.trim() === "") {
      continue;
    }
    const right =
      run.xPx + run.advancesPx.reduce((total, advance) => total + advance, 0);
    const line = byBaseline.get(run.baselineYPx);
    byBaseline.set(
      run.baselineYPx,
      line === undefined
        ? { left: run.xPx, right }
        : {
            left: Math.min(line.left, run.xPx),
            right: Math.max(line.right, right),
          },
    );
  }
  return {
    lines: [...byBaseline.entries()]
      .toSorted(([a], [b]) => a - b)
      .map(([, line]) => line),
    contentLeft: page.margins.left,
    contentRight: page.size.w - page.margins.right,
  };
};

const SHORT = "alpha beta gamma";
const LONG = Array.from({ length: 24 }, (_, index) => `word${String(index)}`)
  .join(" ")
  .concat(" end of it");

describe("distributed alignment", () => {
  test("a one-line distributed paragraph spans the full measure", async () => {
    const { lines, contentLeft, contentRight } = await paintedLines(
      "distribute",
      SHORT,
    );
    expect(lines).toHaveLength(1);
    expect(lines.at(0)?.left).toBeCloseTo(contentLeft, 1);
    expect(lines.at(0)?.right).toBeCloseTo(contentRight, 1);
  });

  test("the final line of a wrapped distributed paragraph reaches the end edge", async () => {
    const { lines, contentRight } = await paintedLines("distribute", LONG);
    expect(lines.length).toBeGreaterThan(1);
    for (const line of lines) {
      expect(line.right).toBeCloseTo(contentRight, 1);
    }
  });

  test("a justified paragraph keeps its final line at the start edge", async () => {
    const { lines, contentRight } = await paintedLines("both", LONG);
    expect(lines.length).toBeGreaterThan(1);
    expect(lines.at(0)?.right).toBeCloseTo(contentRight, 1);
    expect(lines.at(-1)?.right).toBeLessThan(contentRight - 50);
  });

  test("the DOM painter justifies the final line of a distributed paragraph", () => {
    const render = (stretchesFinalLine: boolean): FakeElement => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p1",
        runs: [{ kind: "text", text: SHORT }],
        attrs: {
          alignment: "justify",
          ...(stretchesFinalLine ? { stretchesFinalLine: true } : {}),
        },
      };
      const measure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: SHORT.length,
            width: 80,
            ascent: 10,
            descent: 3,
            lineHeight: 13,
          },
        ],
        totalHeight: 13,
      };
      const fragment: ParagraphFragment = {
        kind: "paragraph",
        blockId: "p1",
        x: 0,
        y: 0,
        width: 200,
        height: 13,
        fromLine: 0,
        toLine: 1,
      };
      const element = renderParagraphFragment(
        fragment,
        block,
        measure,
        {
          fieldClock: DEFAULT_FIELD_CLOCK,
          pageNumber: 1,
          totalPages: 1,
          section: "body",
        },
        { document: fakeDocument },
      ) as unknown as FakeElement;
      const line = element.children.at(0);
      if (!line) {
        throw new Error("no line");
      }
      return line;
    };

    expect(render(true).style["textAlign"]).toBe("justify");
    expect(render(false).style["textAlign"]).not.toBe("justify");
  });
});
