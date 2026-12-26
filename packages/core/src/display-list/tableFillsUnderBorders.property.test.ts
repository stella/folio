/**
 * No fill of a table paints after one of its lines. A cell's fill starts on
 * the outer edge of its neighbour's border, and a rasteriser fills every pixel
 * a shape touches, so a fill painted later takes the border's pixels. Each
 * shaded cell still shows its whole box, cut to what the fragment shows.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "../layout-engine/index";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  CellBorderSpec,
  TableBlock,
  TableCell,
  TableFragment,
  TableRow,
} from "../layout-engine/types";
import { buildDisplayList } from "./build/buildDisplayList";
import type {
  DisplayHitRegion,
  DisplayPage,
  DisplayPrimitive,
  DisplayRect,
} from "./types";

const EPSILON = 0.001;
const PAGE = {
  pageSize: { w: 400, h: 300 },
  margins: { top: 40, right: 40, bottom: 40, left: 40 },
};
const COLUMN_WIDTH = 80;
/** Shades no two cells of a small table share, so a fill names its cell. */
const shade = (row: number, column: number): string =>
  `#${(row + 1).toString(16).padStart(2, "0")}${(column + 1).toString(16).padStart(2, "0")}80`;

type Scenario = {
  readonly columns: number;
  readonly borderWidth: number;
  readonly cellSpacing: number;
  readonly hasHeader: boolean;
  /** Lines of each row's first cell, enough to cut a row across two pages. */
  readonly rows: readonly {
    readonly lines: number;
    readonly merged: boolean;
  }[];
};

const scenarioArbitrary: fc.Arbitrary<Scenario> = fc.record({
  columns: fc.integer({ min: 1, max: 3 }),
  borderWidth: fc.constantFrom(0.5, 0.67, 1, 3),
  cellSpacing: fc.constantFrom(0, 0, 4),
  hasHeader: fc.boolean(),
  rows: fc.array(
    fc.record({ lines: fc.integer({ min: 1, max: 25 }), merged: fc.boolean() }),
    { minLength: 1, maxLength: 6 },
  ),
});

const buildTable = ({
  columns,
  borderWidth,
  cellSpacing,
  hasHeader,
  rows,
}: Scenario): TableBlock => {
  const edge: CellBorderSpec = {
    width: borderWidth,
    color: "#000000",
    style: "solid",
  };
  const borders = { top: edge, right: edge, bottom: edge, left: edge };
  const cell = (row: number, column: number, lines: number): TableCell => ({
    id: `c-${String(row)}-${String(column)}`,
    background: shade(row, column),
    borders,
    blocks: Array.from({ length: lines }, (_, line) => ({
      kind: "paragraph",
      id: `p-${String(row)}-${String(column)}-${String(line)}`,
      runs: [{ kind: "text", text: "Text" }],
    })),
  });
  const tableRows: TableRow[] = [];
  let coveredByMerge = false;
  for (const [index, { lines, merged }] of rows.entries()) {
    const isHeader = hasHeader && index === 0;
    const opensMerge: boolean =
      merged && !isHeader && !coveredByMerge && index + 1 < rows.length;
    const cells: TableCell[] = [];
    for (let column = coveredByMerge ? 1 : 0; column < columns; column += 1) {
      cells.push({
        ...cell(index, column, isHeader || column > 0 ? 1 : lines),
        ...(opensMerge && column === 0 ? { rowSpan: 2 } : {}),
      });
    }
    tableRows.push({
      id: `r-${String(index)}`,
      cells,
      ...(isHeader ? { isHeader: true } : {}),
    });
    coveredByMerge = opensMerge;
  }
  return {
    kind: "table",
    id: "t",
    columnWidths: Array.from({ length: columns }, () => COLUMN_WIDTH),
    ...(cellSpacing > 0 ? { cellSpacing } : {}),
    rows: tableRows,
  };
};

type PaintedPage = {
  readonly page: DisplayPage;
  readonly fragments: readonly TableFragment[];
};

const paint = (block: TableBlock): readonly PaintedPage[] => {
  let painted: readonly PaintedPage[] = [];
  withFakeTextMeasure(() => {
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      PAGE.pageSize.w - PAGE.margins.left - PAGE.margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") throw new Error("Expected a table measure");
    const layout = layoutDocument([block], measures, PAGE);
    const { pages } = buildDisplayList({
      layout,
      blockLookup: new Map([["t", { block, measure }]]),
    });
    painted = pages.map((page, index) => ({
      page,
      fragments: (layout.pages[index]?.fragments ?? []).filter(
        (fragment) => fragment.kind === "table",
      ),
    }));
  });
  return painted;
};

/** The primitives in the order a backend draws them, groups opened. */
const inPaintOrder = (
  primitives: readonly DisplayPrimitive[],
): DisplayPrimitive[] =>
  primitives.flatMap((primitive) =>
    primitive.kind === "clipGroup" || primitive.kind === "rotateGroup"
      ? inPaintOrder(primitive.children)
      : [primitive],
  );

type ShownCell = { readonly fillKey: string; readonly rect: DisplayRect };

const channels = (hex: string): string =>
  [1, 3, 5].map((at) => Number.parseInt(hex.slice(at, at + 2), 16)).join(",");

const bottomOf = ({ yPx, heightPx }: DisplayRect): number => yPx + heightPx;

/** Each shaded cell's box on a page, cut to the clip that shows it. */
const shownCells = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  clip?: DisplayRect,
): ShownCell[] => {
  const cells: ShownCell[] = [];
  const visit = (region: DisplayHitRegion): void => {
    const { rowIndex, columnIndex } = region.model ?? {};
    if (
      region.kind === "tableCell" &&
      rowIndex !== undefined &&
      columnIndex !== undefined
    ) {
      const { rect } = region;
      const yPx = clip ? Math.max(rect.yPx, clip.yPx) : rect.yPx;
      const bottom = clip
        ? Math.min(bottomOf(rect), bottomOf(clip))
        : bottomOf(rect);
      if (bottom - yPx > EPSILON) {
        cells.push({
          fillKey: channels(shade(rowIndex, columnIndex)),
          rect: { ...rect, yPx, heightPx: bottom - yPx },
        });
      }
    }
    region.children.forEach(visit);
  };
  regions.forEach(visit);
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      cells.push(
        ...shownCells(primitive.children, primitive.regions, primitive.rect),
      );
    }
  }
  return cells;
};

const isShade = (primitive: DisplayPrimitive): boolean =>
  primitive.kind === "rect" && primitive.fill?.b === 0x80;

const checkPaint = (painted: readonly PaintedPage[]): void => {
  for (const { page, fragments } of painted) {
    if (fragments.length === 0) {
      continue;
    }
    const order = inPaintOrder(page.primitives);
    const firstLine = order.findIndex(({ kind }) => kind === "line");
    const lastFill = order.findLastIndex(isShade);
    expect(firstLine).toBeGreaterThan(-1);
    expect(lastFill).toBeGreaterThan(-1);
    expect(lastFill).toBeLessThan(firstLine);

    const fills = order.flatMap((primitive) =>
      primitive.kind === "rect" && primitive.fill && isShade(primitive)
        ? [{ rect: primitive.rect, fill: primitive.fill }]
        : [],
    );
    for (const { fillKey, rect } of shownCells(page.primitives, page.regions)) {
      const isCovered = fills.some(
        ({ rect: filled, fill: { r, g, b } }) =>
          [r, g, b].join(",") === fillKey &&
          Math.abs(filled.xPx - rect.xPx) < EPSILON &&
          Math.abs(filled.widthPx - rect.widthPx) < EPSILON &&
          Math.abs(filled.yPx - rect.yPx) < EPSILON &&
          Math.abs(bottomOf(filled) - bottomOf(rect)) < EPSILON,
      );
      expect(isCovered).toBe(true);
    }
  }
};

/** Two header-topped pages with a row cut across them. */
const CUT_UNDER_HEADER: Scenario = {
  columns: 2,
  borderWidth: 0.67,
  cellSpacing: 0,
  hasHeader: true,
  rows: [
    { lines: 1, merged: false },
    { lines: 25, merged: false },
    { lines: 1, merged: true },
    { lines: 1, merged: false },
  ],
};

describe("table fills and borders", () => {
  test("a cut row under a repeated header keeps every fill below the borders", () => {
    const painted = paint(buildTable(CUT_UNDER_HEADER));
    const fragments = painted.flatMap((page) => page.fragments);
    expect(fragments.some(({ topClip }) => topClip !== undefined)).toBe(true);
    expect(fragments.some(({ headerRowCount }) => headerRowCount === 1)).toBe(
      true,
    );
    checkPaint(painted);
  });

  test(
    "every fill of a table paints under all of its borders",
    async () => {
      await assertProperty(
        fc.property(scenarioArbitrary, (scenario) => {
          checkPaint(paint(buildTable(scenario)));
        }),
        { id: "table fills paint under the table's borders", numRuns: 150 },
      );
    },
    propertyTestTimeout(10_000),
  );
});
