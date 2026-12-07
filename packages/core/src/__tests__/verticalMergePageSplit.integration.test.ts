/**
 * A vertically merged cell (`w:vMerge`, §17.4.84) is one cell over the rows it
 * covers. When those rows cross a page, the rows break as usual and the merged
 * cell's text continues on the next page in its own column: no line paints
 * past the page bottom, and none is lost or painted twice.
 */

import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type { DisplayPrimitive, DisplayRect } from "../display-list/types";
import { layoutDocxHeadless } from "../headless-layout";
import { getPageTop, hitTestTableCell } from "../layout-bridge/engine/hitTest";
import { selectionToRects } from "../layout-bridge/engine/selectionRects";
import { ptToPx } from "../layout-engine/measure/measureHelpers";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import type { ParagraphBlock, TableFragment } from "../layout-engine/types";
import { buildRawPackage } from "./documentShapes";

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

const FILLER_PARAGRAPHS = 30;
const MERGED_LINES = 70;
const MERGED_ROWS = 6;

const paragraph = (text: string): string =>
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const cell = (vMerge: "restart" | "continue", content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:vMerge${vMerge === "restart" ? ' w:val="restart"' : ""}/></w:tcPr>${content}</w:tc>`;

const plainCell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paragraph(text)}</w:tc>`;

const mergedLine = (index: number): string =>
  `merged${String(index).padStart(2, "0")}`;

const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const mergedTableBody = (): string => {
  const merged = Array.from({ length: MERGED_LINES }, (_, index) =>
    paragraph(mergedLine(index + 1)),
  ).join("");
  const rows = Array.from({ length: MERGED_ROWS }, (_, rowIndex) => {
    const left =
      rowIndex === 0 ? cell("restart", merged) : cell("continue", "<w:p/>");
    return `<w:tr>${left}${plainCell(`side${String(rowIndex)}`)}</w:tr>`;
  }).join("");
  const filler = Array.from({ length: FILLER_PARAGRAPHS }, (_, index) =>
    paragraph(`filler${String(index)}`),
  ).join("");
  return (
    filler +
    '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' +
    rows +
    "</w:tbl>" +
    paragraph("after") +
    SECTION
  );
};

type ShownText = { text: string; baselineYPx: number };

const intersect = (a: DisplayRect, b: DisplayRect): DisplayRect => {
  const left = Math.max(a.xPx, b.xPx);
  const top = Math.max(a.yPx, b.yPx);
  const right = Math.min(a.xPx + a.widthPx, b.xPx + b.widthPx);
  const bottom = Math.min(a.yPx + a.heightPx, b.yPx + b.heightPx);
  return {
    xPx: left,
    yPx: top,
    widthPx: Math.max(0, right - left),
    heightPx: Math.max(0, bottom - top),
  };
};

/** Glyph runs whose baseline survives every enclosing clip group. */
const shownText = (
  primitives: readonly DisplayPrimitive[],
  clip: DisplayRect,
): ShownText[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return primitive.baselineYPx > clip.yPx &&
          primitive.baselineYPx <= clip.yPx + clip.heightPx
          ? [{ text: primitive.text, baselineYPx: primitive.baselineYPx }]
          : [];
      case "clipGroup":
        return shownText(primitive.children, intersect(clip, primitive.rect));
      case "rotateGroup":
      case "opacityGroup":
        return shownText(primitive.children, clip);
      default:
        return [];
    }
  });

const layOut = async () => {
  const bytes = await buildRawPackage({
    body: mergedTableBody(),
    styles: null,
  });
  const result = await layoutDocxHeadless(bytes.buffer as ArrayBuffer);
  if (result.isErr()) {
    throw result.error;
  }
  return result.value;
};

describe("vertically merged cell across a page break", () => {
  test("paints every merged line once, inside the page body, continuing on the next page", async () => {
    const { layout, blockLookup, furniture } = await layOut();
    const list = buildDisplayList({ layout, blockLookup, ...furniture });

    const shownTimes = new Map<string, number>();
    const pagesWithMergedText = new Set<number>();
    for (const [pageIndex, page] of layout.pages.entries()) {
      const bodyBottom = page.size.h - page.margins.bottom;
      const primitives = list.pages.at(pageIndex)?.primitives ?? [];
      const shown = shownText(primitives, {
        xPx: 0,
        yPx: 0,
        widthPx: page.size.w,
        heightPx: page.size.h,
      });
      for (const { text, baselineYPx } of shown) {
        if (!text.startsWith("merged")) {
          continue;
        }
        expect(baselineYPx).toBeLessThanOrEqual(bodyBottom);
        shownTimes.set(text, (shownTimes.get(text) ?? 0) + 1);
        pagesWithMergedText.add(pageIndex);
      }
    }

    const expected = Array.from({ length: MERGED_LINES }, (_, index) =>
      mergedLine(index + 1),
    );
    expect(expected.filter((text) => shownTimes.get(text) !== 1)).toEqual([]);
    expect(pagesWithMergedText.size).toBeGreaterThan(1);
  });

  test("no table fragment outgrows the page body", async () => {
    const { layout } = await layOut();
    const tables = layout.pages.flatMap((page) =>
      page.fragments
        .filter(
          (fragment): fragment is TableFragment => fragment.kind === "table",
        )
        .map((fragment) => ({ page, fragment })),
    );
    expect(tables.length).toBeGreaterThan(1);
    for (const { page, fragment } of tables) {
      expect(fragment.y + fragment.height).toBeLessThanOrEqual(
        page.size.h - page.margins.bottom + 0.01,
      );
    }
  });

  test("the side rows stay on the first page beside the start of the merged text", async () => {
    const { layout } = await layOut();
    const first = layout.pages
      .flatMap((page) => page.fragments)
      .find((fragment): fragment is TableFragment => fragment.kind === "table");
    expect(first?.fromRow).toBe(0);
    expect(first?.toRow).toBe(MERGED_ROWS);
    expect(first?.bottomClip).toBeDefined();
  });

  test("selection marks every merged line once, inside the part each page shows", async () => {
    const { layout, blockLookup } = await layOut();
    const { block, measure, tables } = mergedTable(layout, blockLookup);
    const paragraphs = (block.rows[0]?.cells[0]?.blocks ?? []).filter(
      (cellBlock): cellBlock is ParagraphBlock =>
        cellBlock.kind === "paragraph",
    );
    const from = paragraphs.at(0)?.pmStart ?? 0;
    const to = paragraphs.at(-1)?.pmEnd ?? 0;
    expect(to).toBeGreaterThan(from);

    const rects = selectionToRects(layout, [block], [measure], from, to);

    expect(rects).toHaveLength(MERGED_LINES);
    for (const rect of rects) {
      const shown = tables.find(
        ({ pageIndex }) => pageIndex === rect.pageIndex,
      );
      expect(shown).toBeDefined();
      const top = getPageTop(layout, rect.pageIndex) + (shown?.fragment.y ?? 0);
      expect(rect.y).toBeGreaterThanOrEqual(top - 0.01);
      expect(rect.y + rect.height).toBeLessThanOrEqual(
        top + (shown?.fragment.height ?? 0) + 0.01,
      );
    }
  });

  test("a click in the merged column beside a later row lands in the merged cell", async () => {
    const { layout, blockLookup } = await layOut();
    const { block, measure, tables } = mergedTable(layout, blockLookup);
    const continuation = tables.at(1);
    expect(continuation?.fragment.topClip).toBeGreaterThan(0);
    if (!continuation) {
      return;
    }
    const { fragment, pageIndex } = continuation;
    const page = layout.pages[pageIndex]!; // SAFETY: found on this page above.
    // The left column, well below the five short rows of the band.
    const point = { x: fragment.x + 20, y: fragment.y + fragment.height / 2 };

    const hit = hitTestTableCell(
      { pageIndex, page, pageY: point.y },
      [block],
      [measure],
      point,
    );

    expect(hit?.rowIndex).toBe(0);
    expect(hit?.colIndex).toBe(0);
    expect(hit?.cellLocalY).toBeGreaterThan(fragment.topClip ?? 0);
  });
});

const mergedTable = (
  layout: Awaited<ReturnType<typeof layOut>>["layout"],
  blockLookup: Awaited<ReturnType<typeof layOut>>["blockLookup"],
) => {
  const tables = layout.pages.flatMap((page, pageIndex) =>
    page.fragments
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      )
      .map((fragment) => ({ pageIndex, fragment })),
  );
  const entry = blockLookup.get(String(tables.at(0)?.fragment.blockId));
  const block = entry?.block;
  const measure = entry?.measure;
  if (block?.kind !== "table" || measure?.kind !== "table") {
    throw new Error("the document must hold the merged table");
  }
  return {
    block,
    measure,
    tables,
  };
};
