import { describe, expect, test } from "bun:test";

import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type { DisplayLine, DisplayRectPrimitive } from "../display-list/types";
import { DEFAULT_FIELD_CLOCK } from "../fields/fieldClock";
import {
  getMeasureProvider,
  type MeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import type {
  FlowBlock,
  Measure,
  Page,
  ParagraphBlock,
  ParagraphBorders,
  ParagraphFragment,
  ParagraphMeasure,
} from "../layout-engine/types";
import { twipsToPixels } from "../utils/units";
import {
  collectByClass,
  fakeDocument,
  type FakeElement,
} from "./__tests__/fakeDom";
import type { BlockLookup } from "./index";
import {
  paragraphBoxEdgesMatch,
  paragraphsFormBorderGroup,
  resolveBetweenBorderTopOffsetPx,
  resolveParagraphBoxEdges,
  resolveParagraphShadingGapTopPx,
} from "./paragraphGrouping";
import { renderParagraphFragment } from "./renderParagraph";

const BOX_BORDERS: ParagraphBorders = {
  top: { style: "solid", width: 1, color: "#000000", space: 2 },
  bottom: { style: "solid", width: 1, color: "#000000", space: 2 },
  left: { style: "solid", width: 1, color: "#000000", space: 4 },
  right: { style: "solid", width: 1, color: "#000000", space: 4 },
  between: { style: "solid", width: 1, color: "#000000", space: 4 },
};

const FAKE_METRICS = {
  fontSize: 11,
  fontFamily: "Calibri",
  ascent: 10,
  descent: 3,
  lineHeight: 15,
  fontBoxAscent: 11,
  fontBoxDescent: 4,
  baselineRatio: 0.75,
  singleLineRatio: 1.15,
};

const fakeProvider: MeasureProvider = {
  measureTextWidth: (text: string) => text.length * 6,
  getFontMetrics: () => FAKE_METRICS,
  measureText: (text: string) => ({
    width: text.length * 6,
    height: FAKE_METRICS.lineHeight,
    ascent: FAKE_METRICS.ascent,
    descent: FAKE_METRICS.descent,
  }),
  measureRun: (text: string) => ({
    width: text.length * 6,
    charWidths: Array.from(text, () => 6),
    metrics: FAKE_METRICS,
  }),
};

const withFakeMeasure = <T>(fn: () => T): T => {
  const previous = getMeasureProvider();
  setMeasureProvider(fakeProvider);
  try {
    return fn();
  } finally {
    setMeasureProvider(previous);
  }
};

const paragraph = (
  id: string,
  text: string,
  attrs?: ParagraphBlock["attrs"],
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
  ...(attrs === undefined ? {} : { attrs }),
});

const singleLineMeasure = (text: string): ParagraphMeasure => ({
  kind: "paragraph",
  lines: [
    {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: text.length,
      width: text.length * 6,
      ascent: 10,
      descent: 3,
      lineHeight: 15,
    },
  ],
  totalHeight: 15,
});

describe("paragraph box-edge grouping (ECMA-376 §17.3.1.24)", () => {
  test("groups adjacent boxed paragraphs when hanging indent matches outer box edge in whole twips", () => {
    const plain = paragraph("p1", "Plain", {
      borders: BOX_BORDERS,
      indent: { left: 0, right: 0 },
    });
    const hanging = paragraph("p2", "Hanging", {
      borders: BOX_BORDERS,
      indent: {
        left: twipsToPixels(720),
        hanging: twipsToPixels(720),
        right: 0,
      },
    });
    const indented = paragraph("p3", "Indented", {
      borders: BOX_BORDERS,
      indent: { left: twipsToPixels(720), right: 0 },
    });

    expect(resolveParagraphBoxEdges(hanging).leftPx).toBeCloseTo(0, 6);
    expect(paragraphBoxEdgesMatch(plain, hanging)).toBe(true);
    expect(paragraphsFormBorderGroup(plain, hanging)).toBe(true);
    expect(paragraphBoxEdgesMatch(plain, indented)).toBe(false);
    expect(paragraphsFormBorderGroup(plain, indented)).toBe(false);
  });

  test("tolerates sub-twip floating-point drift when comparing horizontal box edges", () => {
    const a = paragraph("a", "A", {
      borders: BOX_BORDERS,
      indent: { left: twipsToPixels(360) },
    });
    const b = paragraph("b", "B", {
      borders: BOX_BORDERS,
      // 0.01px is 0.15 twips, which rounds to the same whole twip (360).
      indent: { left: twipsToPixels(360) + 0.01 },
    });
    expect(paragraphsFormBorderGroup(a, b)).toBe(true);
  });

  test("places w:between below upper paragraph spaceAfter with w:space separation", () => {
    // Upper spaceAfter = 12px, lower spaceBefore = 24px -> gap = 24px.
    // w:between has space = 4px, width = 1px -> top offset = -24 + 12 + 4 = -8px.
    const offset = resolveBetweenBorderTopOffsetPx({
      between: { style: "solid", width: 1, color: "#000000", space: 4 },
      gapPx: 24,
      prevSpaceAfterPx: 12,
    });
    expect(offset).toBe(-8);

    const upper = paragraph("u", "Upper", {
      borders: BOX_BORDERS,
      spacing: { after: 12 },
    });
    const lower = paragraph("l", "Lower", {
      borders: BOX_BORDERS,
      spacing: { before: 24 },
    });
    const renderContext = {
      fieldClock: DEFAULT_FIELD_CLOCK,
      pageNumber: 1,
      totalPages: 1,
      section: "body" as const,
      contentWidth: 400,
    };

    const upperEl = withFakeMeasure(() =>
      renderParagraphFragment(
        {
          kind: "paragraph",
          blockId: "u",
          x: 0,
          y: 0,
          width: 400,
          height: 15,
          fromLine: 0,
          toLine: 1,
        },
        upper,
        singleLineMeasure("Upper"),
        renderContext,
        {
          document: fakeDocument,
          nextParagraph: { block: lower, gapPx: 24 },
        },
      ),
    ) as unknown as FakeElement;

    const lowerEl = withFakeMeasure(() =>
      renderParagraphFragment(
        {
          kind: "paragraph",
          blockId: "l",
          x: 0,
          y: 39,
          width: 400,
          height: 15,
          fromLine: 0,
          toLine: 1,
        },
        lower,
        singleLineMeasure("Lower"),
        renderContext,
        {
          document: fakeDocument,
          prevParagraph: { block: upper, gapPx: 24 },
        },
      ),
    ) as unknown as FakeElement;

    const upperBorder = collectByClass(upperEl, "layout-paragraph-border")[0];
    const lowerBorder = collectByClass(lowerEl, "layout-paragraph-border")[0];

    // Upper side borders extend 16px down (12px spaceAfter + 4px w:space),
    // meeting lower's w:between top edge at -8px above lower (39 - 8 = 31 = 15 + 16).
    expect(upperBorder?.style["bottom"]).toBe("-16px");
    expect(lowerBorder?.style["top"]).toBe("-8px");
    expect(lowerBorder?.style["borderTop"]).toContain("solid");
  });

  test("fills paragraph shading continuously through group spacing in DOM and display list", () => {
    const p1 = paragraph("s1", "First", {
      shading: "#E8F0FE",
      spacing: { after: 12 },
    });
    const p2 = paragraph("s2", "Second", {
      shading: "#E8F0FE",
      spacing: { before: 12 },
    });
    const p3 = paragraph("s3", "Third", {
      shading: "#FFF2CC",
      spacing: { before: 12 },
    });

    expect(
      resolveParagraphShadingGapTopPx({
        block: p2,
        prevParagraph: { block: p1, gapPx: 12 },
      }),
    ).toBe(12);
    expect(
      resolveParagraphShadingGapTopPx({
        block: p3,
        prevParagraph: { block: p2, gapPx: 12 },
      }),
    ).toBe(0);

    const renderContext = {
      fieldClock: DEFAULT_FIELD_CLOCK,
      pageNumber: 1,
      totalPages: 1,
      section: "body" as const,
      contentWidth: 400,
    };

    const p2El = withFakeMeasure(() =>
      renderParagraphFragment(
        {
          kind: "paragraph",
          blockId: "s2",
          x: 0,
          y: 27,
          width: 400,
          height: 15,
          fromLine: 0,
          toLine: 1,
        },
        p2,
        singleLineMeasure("Second"),
        renderContext,
        {
          document: fakeDocument,
          prevParagraph: { block: p1, gapPx: 12 },
        },
      ),
    ) as unknown as FakeElement;

    const gapFill = collectByClass(p2El, "layout-paragraph-shading-gap")[0];
    expect(gapFill?.style["top"]).toBe("-12px");
    expect(gapFill?.style["height"]).toBe("12px");
    expect(gapFill?.style["backgroundColor"]).toBe("#E8F0FE");

    // Verify display-list / PDF shading rect covers the inter-paragraph gap continuously.
    const fragments: ParagraphFragment[] = [
      {
        kind: "paragraph",
        blockId: "s1",
        x: 72,
        y: 72,
        width: 400,
        height: 15,
        fromLine: 0,
        toLine: 1,
      },
      {
        kind: "paragraph",
        blockId: "s2",
        x: 72,
        y: 99,
        width: 400,
        height: 15,
        fromLine: 0,
        toLine: 1,
      },
      {
        kind: "paragraph",
        blockId: "s3",
        x: 72,
        y: 126,
        width: 400,
        height: 15,
        fromLine: 0,
        toLine: 1,
      },
    ];
    const page: Page = {
      number: 1,
      logicalNumber: 1,
      size: { w: 612, h: 792 },
      margins: { top: 72, right: 72, bottom: 72, left: 72 },
      fragments,
    };
    const blockLookup: BlockLookup = new Map<
      string,
      { block: FlowBlock; measure: Measure }
    >([
      ["s1", { block: p1, measure: singleLineMeasure("First") }],
      ["s2", { block: p2, measure: singleLineMeasure("Second") }],
      ["s3", { block: p3, measure: singleLineMeasure("Third") }],
    ]);

    const displayList = withFakeMeasure(() =>
      buildDisplayList({
        layout: { pages: [page], pageSize: page.size },
        blockLookup,
      }),
    );
    const rects = (displayList.pages[0]?.primitives ?? []).filter(
      (p): p is DisplayRectPrimitive =>
        p.kind === "rect" && p.rect.heightPx < page.size.h,
    );
    // p1: [72, 87], p2: [87, 114] (fills 12px gap continuously!), p3: [126, 141] (different shading, gap left unfilled)
    expect(
      rects.map((r) => [r.rect.yPx, r.rect.yPx + r.rect.heightPx]),
    ).toEqual([
      [72, 87],
      [87, 114],
      [126, 141],
    ]);
  });

  test("display list places w:between below spaceAfter and stops trailing-space decorations", () => {
    const p1 = paragraph("b1", "Alpha   ", {
      borders: BOX_BORDERS,
      spacing: { after: 12 },
    });
    p1.runs = [
      {
        kind: "text",
        text: "Alpha   ",
        highlight: "#FFFF00",
        underline: { style: "single" },
        strike: true,
      },
    ];
    const p2 = paragraph("b2", "Beta", {
      borders: BOX_BORDERS,
      spacing: { before: 24 },
      indent: { left: twipsToPixels(720), hanging: twipsToPixels(720) },
    });

    const fragments: ParagraphFragment[] = [
      {
        kind: "paragraph",
        blockId: "b1",
        x: 72,
        y: 72,
        width: 400,
        height: 15,
        fromLine: 0,
        toLine: 1,
      },
      {
        kind: "paragraph",
        blockId: "b2",
        x: 72,
        y: 111,
        width: 400,
        height: 15,
        fromLine: 0,
        toLine: 1,
      },
    ];
    const page: Page = {
      number: 1,
      logicalNumber: 1,
      size: { w: 612, h: 792 },
      margins: { top: 72, right: 72, bottom: 72, left: 72 },
      fragments,
    };
    const blockLookup: BlockLookup = new Map<
      string,
      { block: FlowBlock; measure: Measure }
    >([
      ["b1", { block: p1, measure: singleLineMeasure("Alpha   ") }],
      ["b2", { block: p2, measure: singleLineMeasure("Beta") }],
    ]);

    const displayList = withFakeMeasure(() =>
      buildDisplayList({
        layout: { pages: [page], pageSize: page.size },
        blockLookup,
      }),
    );
    const primitives = displayList.pages[0]?.primitives ?? [];

    // Highlight rect covers only "Alpha" (5 * 6 = 30px), not the 3 trailing ASCII spaces.
    const highlightRects = primitives.filter(
      (p): p is DisplayRectPrimitive =>
        p.kind === "rect" && p.rect.heightPx < page.size.h,
    );
    expect(highlightRects).toHaveLength(1);
    expect(highlightRects[0]?.rect.widthPx).toBe(30);

    // w:between sits at y = (72 + 15) + 12 (spaceAfter) + 4 (w:space) + 0.5 (half stroke) = 103.5.
    const horizontalBorderLines = primitives.filter(
      (p): p is DisplayLine =>
        p.kind === "line" && p.y1Px === p.y2Px && p.x2Px - p.x1Px > 300,
    );
    expect(horizontalBorderLines.map((line) => line.y1Px)).toEqual([
      69.5, // top border of group
      103.5, // w:between below spaceAfter with w:space separation
      128.5, // bottom border of group
    ]);
  });
});
