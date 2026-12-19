import { describe, expect, test } from "bun:test";

import { toFlowBlocks } from "../../layout-bridge/convert/toFlowBlocks";
import { layoutDocument } from "../../layout-engine/index";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import { fakeDocument } from "../../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../../layout-painter/__tests__/testPageFields";
import { renderTableFragment } from "../../layout-painter/renderTable";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import type {
  BorderSpec,
  Document,
  Table,
  TableCell,
  TableRow,
} from "../../types/document";
import type { DisplayLine, DisplayPrimitive, DisplayRect } from "../types";
import { buildDisplayList } from "./buildDisplayList";

const border = (
  sizeEighthsPt: number,
  rgb: string,
  style: BorderSpec["style"] = "single",
): BorderSpec => ({
  style,
  size: sizeEighthsPt,
  color: { rgb },
});

const noBorder = (): BorderSpec => ({ style: "none" });

const textParagraph = (text: string) => ({
  type: "paragraph" as const,
  content: [
    {
      type: "run" as const,
      content: [{ type: "text" as const, text }],
    },
  ],
});

const emptyParagraph = () => ({
  type: "paragraph" as const,
  content: [],
});

const makeCell = (
  text: string | undefined,
  formatting: TableCell["formatting"],
): TableCell => ({
  type: "tableCell",
  ...(formatting === undefined ? {} : { formatting }),
  content: [text === undefined ? emptyParagraph() : textParagraph(text)],
});

const makeRow = (cells: TableCell[]): TableRow => ({
  type: "tableRow",
  formatting: { height: { value: 600, type: "dxa" }, heightRule: "exact" },
  cells,
});

const makeDocWithTable = (table: Table): Document => ({
  package: {
    document: {
      content: [table],
    },
  },
});

const paintDocTable = (table: Table) => {
  let result:
    | {
        lines: DisplayLine[];
        rects: { rect: DisplayRect; fill: unknown }[];
        dom: HTMLElement;
        rowTops: number[];
      }
    | undefined;
  withFakeTextMeasure(() => {
    const proseDoc = toProseDoc(makeDocWithTable(table));
    const block = toFlowBlocks(proseDoc).at(0);
    if (block?.kind !== "table") {
      throw new Error("Expected a table block");
    }
    const pageSize = { w: 480, h: 640 };
    const margins = { top: 48, right: 48, bottom: 48, left: 48 };
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      pageSize.w - margins.left - margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") {
      throw new Error("Expected a table measure");
    }
    const layout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([block]),
      measures,
      { pageSize, margins },
    );
    const fragment = layout.pages.at(0)?.fragments.at(0);
    const page = buildDisplayList({
      layout,
      blockLookup: new Map([[String(block.id), { block, measure }]]),
    }).pages.at(0);
    if (fragment?.kind !== "table" || !page) {
      throw new Error("Expected a painted table fragment");
    }
    const lines = page.primitives.filter(
      (primitive: DisplayPrimitive): primitive is DisplayLine =>
        primitive.kind === "line",
    );
    const rects = page.primitives.flatMap((primitive: DisplayPrimitive) =>
      primitive.kind === "rect" && primitive.fill
        ? [{ rect: primitive.rect, fill: primitive.fill }]
        : [],
    );
    const dom = renderTableFragment(
      fragment,
      block,
      measure,
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
    );
    const rowTops = [fragment.y];
    for (const row of measure.rows) {
      rowTops.push((rowTops.at(-1) ?? fragment.y) + row.height);
    }
    result = { lines, rects, dom, rowTops };
  });
  if (!result) {
    throw new Error("Expected painted table output");
  }
  return result;
};

describe("w:vMerge per-member-row borders and grid alignment", () => {
  const buildThreeRowMergedTable = (cellSpacingTwips?: number): Table => ({
    type: "table",
    columnWidths: [2400, 2400],
    formatting: {
      ...(cellSpacingTwips === undefined
        ? {}
        : { cellSpacing: { type: "dxa", value: cellSpacingTwips } }),
      borders: {
        top: border(8, "111111"),
        bottom: border(8, "111111"),
        left: border(8, "111111"),
        right: border(8, "111111"),
        insideH: border(8, "111111"),
        insideV: border(8, "111111"),
      },
    },
    rows: [
      makeRow([
        makeCell("Merged", {
          vMerge: "restart",
          shading: { pattern: "clear", fill: { rgb: "E0E0E0" } },
          borders: {
            top: border(16, "00AA00"),
            left: border(8, "FF0000"),
            right: border(8, "FF0000"),
            bottom: border(8, "CCCCCC"),
          },
        }),
        makeCell("R0C1", {}),
      ]),
      makeRow([
        makeCell(undefined, {
          vMerge: "continue",
          borders: {
            left: border(24, "0000FF"),
            right: border(24, "0000FF"),
          },
        }),
        makeCell("R1C1", {}),
      ]),
      makeRow([
        makeCell(undefined, {
          vMerge: "continue",
          borders: {
            left: border(16, "008800"),
            right: border(16, "008800"),
            bottom: border(48, "222222"),
          },
        }),
        makeCell("R2C1", {}),
      ]),
    ],
  });

  test("paints top from restart, per-row side borders from each member, and thick bottom from last member", () => {
    const { lines, rects, dom, rowTops } = paintDocTable(
      buildThreeRowMergedTable(),
    );

    const shadingRect = rects.find(
      ({ fill }) =>
        typeof fill === "object" &&
        fill !== null &&
        "r" in fill &&
        "g" in fill &&
        "b" in fill &&
        fill.r === 224 &&
        fill.g === 224 &&
        fill.b === 224,
    )?.rect;
    expect(shadingRect).toBeDefined();
    if (!shadingRect) return;

    // Shading spans the full 3-row grid height of the merged cell.
    expect(shadingRect.yPx).toBeCloseTo(rowTops[0]!, 3);
    expect(shadingRect.yPx + shadingRect.heightPx).toBeCloseTo(rowTops[3]!, 3);

    // Top border comes from the restart cell (2pt = 2.667px, green #00AA00).
    const topLine = lines.find(
      (line) =>
        Math.abs(line.y1Px - line.y2Px) < 0.01 &&
        line.x1Px <= shadingRect.xPx + 0.01 &&
        line.x2Px >= shadingRect.xPx + shadingRect.widthPx - 0.01 &&
        line.stroke.color.g === 170 &&
        line.stroke.color.r === 0,
    );
    expect(topLine).toBeDefined();
    expect(topLine!.y1Px - topLine!.stroke.thicknessPx / 2).toBeCloseTo(
      shadingRect.yPx,
      3,
    );

    // Bottom border comes from the last member cell (6pt = 8px, #222222).
    const bottomLine = lines.find(
      (line) =>
        Math.abs(line.y1Px - line.y2Px) < 0.01 &&
        line.x1Px <= shadingRect.xPx + 0.01 &&
        line.x2Px >= shadingRect.xPx + shadingRect.widthPx - 0.01 &&
        line.stroke.color.r === 34 &&
        line.stroke.thicknessPx >= 7.5,
    );
    expect(bottomLine).toBeDefined();
    expect(bottomLine!.y1Px + bottomLine!.stroke.thicknessPx / 2).toBeCloseTo(
      shadingRect.yPx + shadingRect.heightPx,
      3,
    );

    // Left edge has three distinct vertical segments aligned to the three member rows.
    const leftEdgeLines = lines
      .filter(
        (line) =>
          Math.abs(line.x1Px - line.x2Px) < 0.01 &&
          line.x1Px >= shadingRect.xPx &&
          line.x1Px <= shadingRect.xPx + 10,
      )
      .sort((a, b) => a.y1Px - b.y1Px);
    expect(leftEdgeLines).toHaveLength(3);
    expect(leftEdgeLines[0]!.stroke.color).toMatchObject({
      r: 255,
      g: 0,
      b: 0,
    });
    expect(leftEdgeLines[0]!.y1Px).toBeCloseTo(rowTops[0]!, 3);
    expect(leftEdgeLines[0]!.y2Px).toBeCloseTo(rowTops[1]!, 3);
    expect(leftEdgeLines[1]!.stroke.color).toMatchObject({
      r: 0,
      g: 0,
      b: 255,
    });
    expect(leftEdgeLines[1]!.y1Px).toBeCloseTo(rowTops[1]!, 3);
    expect(leftEdgeLines[1]!.y2Px).toBeCloseTo(rowTops[2]!, 3);
    expect(leftEdgeLines[2]!.stroke.color).toMatchObject({
      r: 0,
      g: 136,
      b: 0,
    });
    expect(leftEdgeLines[2]!.y1Px).toBeCloseTo(rowTops[2]!, 3);
    expect(leftEdgeLines[2]!.y2Px).toBeCloseTo(rowTops[3]!, 3);

    // DOM painter emits three per-member side border segments on the merged cell.
    const segments = dom.querySelectorAll(
      ".layout-table-cell-side-border-segment",
    );
    expect(segments).toHaveLength(3);
  });

  test("aligns per-member-row side borders and shading edges when w:tblCellSpacing is active", () => {
    const { lines, rects, dom } = paintDocTable(buildThreeRowMergedTable(60));

    const shadingRect = rects.find(
      ({ fill }) =>
        typeof fill === "object" &&
        fill !== null &&
        "r" in fill &&
        "g" in fill &&
        "b" in fill &&
        fill.r === 224 &&
        fill.g === 224 &&
        fill.b === 224,
    )?.rect;
    expect(shadingRect).toBeDefined();
    if (!shadingRect) return;

    const leftEdgeLines = lines
      .filter(
        (line) =>
          Math.abs(line.x1Px - line.x2Px) < 0.01 &&
          line.x1Px >= shadingRect.xPx &&
          line.x1Px <= shadingRect.xPx + 10,
      )
      .sort((a, b) => a.y1Px - b.y1Px);
    expect(leftEdgeLines).toHaveLength(3);
    // First segment starts at shading top, last ends at shading bottom, and segments meet seamlessly.
    expect(leftEdgeLines[0]!.y1Px).toBeCloseTo(shadingRect.yPx, 3);
    expect(leftEdgeLines[0]!.y2Px).toBeCloseTo(leftEdgeLines[1]!.y1Px, 3);
    expect(leftEdgeLines[1]!.y2Px).toBeCloseTo(leftEdgeLines[2]!.y1Px, 3);
    expect(leftEdgeLines[2]!.y2Px).toBeCloseTo(
      shadingRect.yPx + shadingRect.heightPx,
      3,
    );

    const segments = dom.querySelectorAll(
      ".layout-table-cell-side-border-segment",
    );
    expect(segments).toHaveLength(3);
  });

  test("adjacent cell draws its own left border on a row whose vMerge continuation clears its right border", () => {
    const table: Table = {
      type: "table",
      columnWidths: [2400, 2400],
      rows: [
        makeRow([
          makeCell("Merged", {
            vMerge: "restart",
            borders: { right: border(8, "111111") },
          }),
          makeCell("R0C1", { borders: { left: border(16, "AA00AA") } }),
        ]),
        makeRow([
          makeCell(undefined, {
            vMerge: "continue",
            borders: { right: noBorder() },
          }),
          makeCell("R1C1", { borders: { left: border(16, "AA00AA") } }),
        ]),
        makeRow([
          makeCell(undefined, {
            vMerge: "continue",
            borders: { right: border(8, "111111") },
          }),
          makeCell("R2C1", { borders: { left: border(16, "AA00AA") } }),
        ]),
      ],
    };

    const { lines, rowTops } = paintDocTable(table);
    const magentaLeftLines = lines.filter(
      (line) =>
        Math.abs(line.x1Px - line.x2Px) < 0.01 &&
        line.stroke.color.r === 170 &&
        line.stroke.color.g === 0 &&
        line.stroke.color.b === 170,
    );
    // Only row 1 draws the adjacent cell's magenta left border; rows 0 and 2 collapse it.
    expect(magentaLeftLines).toHaveLength(1);
    expect(magentaLeftLines[0]!.y1Px).toBeCloseTo(rowTops[1]!, 3);
    expect(magentaLeftLines[0]!.y2Px).toBeCloseTo(rowTops[2]!, 3);
  });
});
