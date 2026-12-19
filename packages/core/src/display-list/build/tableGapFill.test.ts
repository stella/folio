import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";

import { toFlowBlocks } from "../../layout-bridge/convert/toFlowBlocks";
import { layoutDocument } from "../../layout-engine/index";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
} from "../../layout-engine/measure/tableCellGrid";
import { tableRowGapRects } from "../../layout-engine/measure/tableGapFill";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  TableBlock,
  TableCell,
  TableRow,
} from "../../layout-engine/types";
import { fakeDocument } from "../../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../../layout-painter/__tests__/testPageFields";
import { renderTableFragment } from "../../layout-painter/renderTable";
import { schema } from "../../prosemirror/schema";
import type { DisplayPrimitive, DisplayRect } from "../types";
import { buildDisplayList } from "./buildDisplayList";

// `w:tblPr/w:shd` (§17.4.32) is the table's background: it shows in the
// `w:tblCellSpacing` (§17.4.43) gaps around the cells, never inside a cell.
// A cell keeps its own fill, or shows what lies behind the table.

const GREY = { r: 191, g: 191, b: 191, a: 1 };
const YELLOW = { r: 255, g: 255, b: 0, a: 1 };
const BLUE = { r: 0, g: 0, b: 255, a: 1 };

type Shading = { pattern?: "nil" | "clear"; fill?: { rgb: string } };

const cell = (text: string, backgroundColor?: string) =>
  schema.node(
    "tableCell",
    backgroundColor === undefined ? null : { backgroundColor },
    [schema.node("paragraph", null, [schema.text(text)])],
  );

const row = (cells: PMNode[], exception?: Shading) =>
  schema.node(
    "tableRow",
    exception === undefined
      ? null
      : { _tablePropertyExceptions: { shading: exception } },
    cells,
  );

const table = (
  rows: PMNode[],
  options: { spacing?: number; shading?: Shading },
) =>
  schema.node(
    "table",
    {
      columnWidths: [2400, 2400],
      _originalFormatting: {
        ...(options.spacing === undefined
          ? {}
          : { cellSpacing: { type: "dxa", value: options.spacing } }),
        ...(options.shading === undefined ? {} : { shading: options.shading }),
      },
    },
    rows,
  );

const paint = (tableNode: PMNode) => {
  let painted:
    | {
        block: TableBlock;
        rects: { rect: DisplayRect; fill: unknown }[];
        gapElements: number;
      }
    | undefined;
  withFakeTextMeasure(() => {
    const block = toFlowBlocks(schema.node("doc", null, [tableNode])).at(0);
    if (block?.kind !== "table") throw new Error("Expected a layout table");
    const pageSize = { w: 480, h: 640 };
    const margins = { top: 48, right: 48, bottom: 48, left: 48 };
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      pageSize.w - margins.left - margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") throw new Error("Expected a table measure");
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
      throw new Error("Expected a painted table");
    }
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
    painted = {
      block,
      rects,
      gapElements: dom.querySelectorAll(".layout-table-gap").length,
    };
  });
  if (!painted) throw new Error("Expected a painted table");
  return painted;
};

const area = (rects: readonly { rect: DisplayRect }[]) =>
  rects.reduce((total, { rect }) => total + rect.widthPx * rect.heightPx, 0);

const overlaps = (a: DisplayRect, b: DisplayRect) =>
  a.xPx < b.xPx + b.widthPx &&
  b.xPx < a.xPx + a.widthPx &&
  a.yPx < b.yPx + b.heightPx &&
  b.yPx < a.yPx + a.heightPx;

describe("table shading with cell spacing", () => {
  test("fills the gaps around unshaded cells and leaves the cells clear", () => {
    const { block, rects, gapElements } = paint(
      table([row([cell("A"), cell("B")])], {
        spacing: 60,
        shading: { pattern: "clear", fill: { rgb: "BFBFBF" } },
      }),
    );

    expect(block.rows[0]?.gapFill).toBe("#BFBFBF");
    const gaps = rects.filter(({ fill }) => Bun.deepEquals(fill, GREY));
    expect(gaps.length).toBeGreaterThan(0);
    expect(gapElements).toBe(gaps.length);
    // The gaps and the two cell boxes tile the table's band exactly.
    const xs = gaps.flatMap(({ rect }) => [rect.xPx, rect.xPx + rect.widthPx]);
    const ys = gaps.flatMap(({ rect }) => [rect.yPx, rect.yPx + rect.heightPx]);
    const band = {
      xPx: Math.min(...xs),
      yPx: Math.min(...ys),
      widthPx: Math.max(...xs) - Math.min(...xs),
      heightPx: Math.max(...ys) - Math.min(...ys),
    };
    const spacing = 4; // 60 twips
    const cells = [0, 1].map((index) => ({
      xPx: band.xPx + 2 * spacing + index * (band.widthPx / 2 - spacing),
      yPx: band.yPx + 2 * spacing,
      widthPx: band.widthPx / 2 - 3 * spacing,
      heightPx: band.heightPx - 4 * spacing,
    }));
    for (const box of cells) {
      for (const gap of gaps) {
        expect(overlaps(gap.rect, box)).toBe(false);
      }
    }
    expect(area(gaps)).toBeCloseTo(
      band.widthPx * band.heightPx -
        cells.reduce((total, box) => total + box.widthPx * box.heightPx, 0),
    );
  });

  test("lets a cell's own fill cover its box", () => {
    const { rects } = paint(
      table([row([cell("A"), cell("B", "FFFF00")])], {
        spacing: 60,
        shading: { pattern: "clear", fill: { rgb: "BFBFBF" } },
      }),
    );

    const own = rects.filter(({ fill }) => Bun.deepEquals(fill, YELLOW));
    const gaps = rects.filter(({ fill }) => Bun.deepEquals(fill, GREY));
    expect(own).toHaveLength(1);
    for (const gap of gaps) {
      expect(overlaps(gap.rect, own[0]!.rect)).toBe(false);
    }
  });

  test("takes a row's own w:tblPrEx fill around that row", () => {
    const { block, rects } = paint(
      table(
        [
          row([cell("A"), cell("B")], {
            pattern: "clear",
            fill: { rgb: "0000FF" },
          }),
          row([cell("C"), cell("D")], { pattern: "nil" }),
        ],
        { spacing: 60, shading: { pattern: "clear", fill: { rgb: "BFBFBF" } } },
      ),
    );

    expect(block.rows.map(({ gapFill }) => gapFill)).toEqual([
      "#0000FF",
      "#BFBFBF",
    ]);
    const blue = rects.filter(({ fill }) => Bun.deepEquals(fill, BLUE));
    const grey = rects.filter(({ fill }) => Bun.deepEquals(fill, GREY));
    expect(blue.length).toBeGreaterThan(0);
    expect(grey.length).toBeGreaterThan(0);
    const blueBottom = Math.max(
      ...blue.map(({ rect }) => rect.yPx + rect.heightPx),
    );
    const greyTop = Math.min(...grey.map(({ rect }) => rect.yPx));
    expect(blueBottom).toBeLessThanOrEqual(greyTop);
  });

  test("shows nowhere without cell spacing", () => {
    const { block, rects, gapElements } = paint(
      table([row([cell("A"), cell("B")])], {
        shading: { pattern: "clear", fill: { rgb: "BFBFBF" } },
      }),
    );

    expect(block.rows[0]?.gapFill).toBeUndefined();
    expect(rects.filter(({ fill }) => Bun.deepEquals(fill, GREY))).toEqual([]);
    expect(gapElements).toBe(0);
  });
});

describe("the gaps of one row", () => {
  const SPACING = 4;
  const layoutCell = (rowSpan = 1): TableCell => ({
    id: "c",
    blocks: [],
    ...(rowSpan > 1 ? { rowSpan } : {}),
  });
  const gapsOf = (rows: TableRow[], rowIndex: number, rowTops: number[]) => {
    const grid = buildTableCellGrid(rows, 2);
    return tableRowGapRects({
      rowCount: rows.length,
      rowIndex,
      lastRow: rows.length - 1,
      rowTops,
      grid,
      placements: buildTableCellPlacements({
        grid,
        columnWidths: [100, 100],
        bidi: false,
        cellSpacing: SPACING,
      }),
      columnWidths: [100, 100],
      cellSpacing: SPACING,
      bidi: false,
    });
  };

  test("leave the columns a row skips by w:gridBefore unfilled", () => {
    const rows: TableRow[] = [
      { id: "r0", cells: [layoutCell(), layoutCell()] },
      { id: "r1", gridBefore: 1, cells: [layoutCell()] },
    ];

    const gaps = gapsOf(rows, 1, [0, 40, 80]);
    expect(gaps.length).toBeGreaterThan(0);
    expect(Math.min(...gaps.map(({ x }) => x))).toBe(100);
    expect(Math.max(...gaps.map(({ x, width }) => x + width))).toBe(200);
  });

  test("stay inside the cells' slots when the spacing outgrows a slot", () => {
    const rows: TableRow[] = [
      { id: "r0", gridAfter: 1, cells: [layoutCell()] },
    ];
    const grid = buildTableCellGrid(rows, 2);
    const gaps = tableRowGapRects({
      rowCount: 1,
      rowIndex: 0,
      lastRow: 0,
      rowTops: [0, 40],
      grid,
      placements: buildTableCellPlacements({
        grid,
        columnWidths: [5, 100],
        bidi: false,
        cellSpacing: SPACING,
      }),
      columnWidths: [5, 100],
      cellSpacing: SPACING,
      bidi: false,
    });

    expect(Math.min(...gaps.map(({ x }) => x))).toBe(0);
    expect(Math.max(...gaps.map(({ x, width }) => x + width))).toBe(5);
  });

  test("keep a cell merged down from the row above as a hole", () => {
    const merged = layoutCell(2);
    const rows: TableRow[] = [
      { id: "r0", cells: [merged, layoutCell()] },
      { id: "r1", cells: [layoutCell()] },
    ];

    const gaps = gapsOf(rows, 1, [0, 40, 80]);
    // The merged cell runs from 2 units in on the left to 1 unit before the
    // column edge, and on to 2 units above the table's bottom.
    const hole = {
      x: 2 * SPACING,
      width: 100 - 3 * SPACING,
      top: 0,
      bottom: 40 - 2 * SPACING,
    };
    for (const gap of gaps) {
      const crossesX =
        gap.x < hole.x + hole.width && hole.x < gap.x + gap.width;
      const crossesY = gap.y < hole.bottom && hole.top < gap.y + gap.height;
      expect(crossesX && crossesY).toBe(false);
    }
    const gapArea = gaps.reduce(
      (total, { width, height }) => total + width * height,
      0,
    );
    const second = {
      width: 100 - 3 * SPACING,
      height: 40 - SPACING - 2 * SPACING,
    };
    expect(gapArea).toBe(
      200 * 40 -
        hole.width * (hole.bottom - hole.top) -
        second.width * second.height,
    );
  });
});
