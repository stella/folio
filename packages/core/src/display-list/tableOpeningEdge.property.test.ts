/**
 * The top edge a table cell paints is the band its content is placed below,
 * on every page a table spans: both painters stroke the band the reservation
 * keeps, wherever a page opens the table (a continuation, a row split across
 * pages, a band that starts with a hidden row) and whatever owns the shared
 * edge.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  CellBorderSpec,
  ParagraphBlock,
  TableBlock,
  TableCell,
  TableFragment,
  TableRow,
} from "../layout-engine/types";
import {
  fakeDocument,
  type FakeElement,
} from "../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import {
  renderTableFragment,
  TABLE_CLASS_NAMES,
} from "../layout-painter/renderTable";
import { buildDisplayList } from "./build/buildDisplayList";
import type { DisplayHitRegion, DisplayPrimitive, DisplayRect } from "./types";

const EPSILON = 0.01;
const PAGE = {
  pageSize: { w: 400, h: 320 },
  margins: { top: 30, right: 30, bottom: 30, left: 30 },
};
const CONTENT_WIDTH = PAGE.pageSize.w - PAGE.margins.left - PAGE.margins.right;
/** Whole pixels, so a stroke and the band it reserves are the same number. */
const EDGE_WIDTHS = [1, 3] as const;
const PM_STRIDE = 10;

type Edge = (typeof EDGE_WIDTHS)[number] | "none";

type CellSpec = {
  readonly lines: number;
  readonly rowSpan: 1 | 2;
  readonly top: Edge;
  readonly bottom: Edge;
};

type RowSpec = {
  readonly hidden: boolean;
  readonly cantSplit: boolean;
  readonly cells: readonly CellSpec[];
};

type TableSpec = {
  readonly columns: 1 | 2;
  readonly header: boolean;
  readonly rows: readonly RowSpec[];
};

const edgeArbitrary: fc.Arbitrary<Edge> = fc.constantFrom(
  "none" as const,
  ...EDGE_WIDTHS,
);

const cellArbitrary: fc.Arbitrary<CellSpec> = fc.record({
  lines: fc.integer({ min: 1, max: 18 }),
  rowSpan: fc.constantFrom(1 as const, 2 as const),
  top: edgeArbitrary,
  bottom: edgeArbitrary,
});

const tableArbitrary: fc.Arbitrary<TableSpec> = fc
  .constantFrom(1 as const, 2 as const)
  .chain((columns) =>
    fc.record({
      columns: fc.constant(columns),
      header: fc.boolean(),
      rows: fc.array(
        fc.record({
          hidden: fc.integer({ min: 0, max: 3 }).map((draw) => draw === 0),
          cantSplit: fc.boolean(),
          cells: fc.array(cellArbitrary, {
            minLength: columns,
            maxLength: columns,
          }),
        }),
        { minLength: 3, maxLength: 7 },
      ),
    }),
  );

const solid = (width: number): CellBorderSpec => ({
  width,
  color: "#000000",
  style: "solid",
});

const edgeSpec = (edge: Edge): CellBorderSpec | undefined =>
  edge === "none" ? undefined : solid(edge);

type PmCursor = { next: number };

const lineBlocks = (
  id: string,
  count: number,
  cursor: PmCursor,
): ParagraphBlock[] =>
  Array.from({ length: count }, (_, index) => {
    const pmStart = cursor.next;
    cursor.next += PM_STRIDE;
    return {
      kind: "paragraph",
      id: `${id}-${String(index)}`,
      pmStart,
      pmEnd: pmStart + 4,
      runs: [
        { kind: "text", text: "Ab", pmStart: pmStart + 1, pmEnd: pmStart + 3 },
      ],
    } satisfies ParagraphBlock;
  });

/** A cell's own id; its first line is `${id}-0`. */
const cellId = (rowIndex: number, columnIndex: number): string =>
  `c${String(rowIndex)}x${String(columnIndex)}`;

/**
 * The table a spec describes. A cell spanning two rows covers its column in
 * the next row, which then holds no cell there.
 */
const buildTable = ({ columns, header, rows }: TableSpec): TableBlock => {
  const coveredUntil = Array.from({ length: columns }, () => 0);
  const cursor: PmCursor = { next: 2 };
  const tableRows = rows.map((spec, rowIndex): TableRow => {
    const cells = spec.cells.flatMap((cell, columnIndex): TableCell[] => {
      if ((coveredUntil[columnIndex] ?? 0) > rowIndex) {
        return [];
      }
      const rowSpan = Math.min(cell.rowSpan, rows.length - rowIndex);
      coveredUntil[columnIndex] = rowIndex + rowSpan;
      const top = edgeSpec(cell.top);
      const bottom = edgeSpec(cell.bottom);
      const id = cellId(rowIndex, columnIndex);
      return [
        {
          id,
          ...(rowSpan > 1 ? { rowSpan } : {}),
          padding: { top: 0, bottom: 0, left: 2, right: 2 },
          borders: {
            ...(top ? { top } : {}),
            ...(bottom ? { bottom } : {}),
          },
          blocks: lineBlocks(id, cell.lines, cursor),
        },
      ];
    });
    return {
      id: `r${String(rowIndex)}`,
      cells,
      ...(spec.hidden ? { hidden: true } : {}),
      ...(spec.cantSplit ? { cantSplit: true } : {}),
      ...(header && rowIndex === 0 ? { isHeader: true } : {}),
    };
  });
  return {
    kind: "table",
    id: "t",
    columnWidths: Array.from(
      { length: columns },
      () => CONTENT_WIDTH / columns,
    ),
    rows: tableRows,
  };
};

const cellKey = (rowIndex: number, columnIndex: number): string =>
  `${String(rowIndex)}:${String(columnIndex)}`;

type DisplayCell = {
  readonly rect: DisplayRect;
  readonly primitives: readonly DisplayPrimitive[];
};

/** Every table cell a display list page paints, by row and column. */
const displayCells = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  cells = new Map<string, DisplayCell>(),
): Map<string, DisplayCell> => {
  for (const region of regions) {
    const { rowIndex, columnIndex } = region.model ?? {};
    if (
      region.kind === "tableCell" &&
      rowIndex !== undefined &&
      columnIndex !== undefined
    ) {
      cells.set(cellKey(rowIndex, columnIndex), {
        rect: region.rect,
        primitives: primitives.slice(region.from, region.to),
      });
    }
    displayCells(primitives, region.children, cells);
  }
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      displayCells(primitive.children, primitive.regions, cells);
    }
  }
  return cells;
};

/** Every block region a page holds, inside clip groups too. */
const blockRegions = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  found = new Map<string, DisplayRect>(),
): Map<string, DisplayRect> => {
  for (const region of regions) {
    const blockId = region.model?.blockId;
    if (blockId !== undefined && !found.has(blockId)) {
      found.set(blockId, region.rect);
    }
    blockRegions(primitives, region.children, found);
  }
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      blockRegions(primitive.children, primitive.regions, found);
    }
  }
  return found;
};

/** The band the display list strokes along a cell's top, `0` for none. */
const displayTopBand = ({ rect, primitives }: DisplayCell): number => {
  for (const primitive of primitives) {
    if (primitive.kind !== "line" || primitive.y1Px !== primitive.y2Px) {
      continue;
    }
    const half = primitive.stroke.thicknessPx / 2;
    if (Math.abs(primitive.y1Px - (rect.yPx + half)) < 1e-6) {
      return primitive.stroke.thicknessPx;
    }
  }
  return 0;
};

const pxOf = (value: string | undefined): number | undefined =>
  value?.endsWith("px") === true ? Number.parseFloat(value) : undefined;

/** Every table cell element a painted fragment holds, by row and column. */
const painterCells = (
  element: FakeElement,
  rowIndex: number | undefined = undefined,
  cells = new Map<string, FakeElement>(),
): Map<string, FakeElement> => {
  const ownRow =
    element.className === TABLE_CLASS_NAMES.row
      ? Number(element.dataset["rowIndex"])
      : rowIndex;
  const column = element.dataset["columnIndex"];
  if (
    element.className === TABLE_CLASS_NAMES.cell &&
    ownRow !== undefined &&
    column !== undefined
  ) {
    cells.set(cellKey(ownRow, Number(column)), element);
  }
  for (const child of element.children) {
    painterCells(child, ownRow, cells);
  }
  return cells;
};

/**
 * The band the page painter paints along a cell's top: its CSS border, or
 * the padding a background-painted edge adds to the cell's own.
 */
const painterTopBand = (cellEl: FakeElement): number => {
  const border = cellEl.style["borderTop"];
  if (border !== undefined && border !== "" && border !== "none") {
    return pxOf(border.split(" ").at(0)) ?? 0;
  }
  const padding = pxOf(cellEl.style["paddingTop"]);
  const shorthand = pxOf(cellEl.style["padding"]?.split(" ").at(0)) ?? 0;
  return padding === undefined ? 0 : padding - shorthand;
};

const checkTable = (spec: TableSpec): void => {
  withFakeTextMeasure(
    () => {
      const table = buildTable(spec);
      const measures = measureBlocks([table], CONTENT_WIDTH, NO_FIELD_VALUES);
      const measure = measures.at(0);
      const blocks = resolveEffectiveParagraphSpacingTree([table]);
      const placedTable = blocks.at(0);
      if (measure?.kind !== "table" || placedTable?.kind !== "table") {
        throw new Error("Expected the table and its measure");
      }
      const layout = layoutDocument(blocks, measures, PAGE);
      const list = buildDisplayList({
        layout,
        blockLookup: new Map([["t", { block: placedTable, measure }]]),
      });
      layout.pages.forEach((layoutPage, pageIndex) => {
        const fragments = layoutPage.fragments.filter(
          (fragment): fragment is TableFragment => fragment.kind === "table",
        );
        const page = list.pages[pageIndex];
        const firstFragment = fragments.at(0);
        if (!page || !firstFragment) {
          return;
        }
        const painted = new Map<string, FakeElement>();
        for (const fragment of fragments) {
          const tableEl = renderTableFragment(
            fragment,
            placedTable,
            measure,
            { ...testPageFields(), section: "body" },
            { document: fakeDocument },
            // SAFETY: the painter built this element through `fakeDocument`.
          ) as unknown as FakeElement;
          for (const [key, cellEl] of painterCells(tableEl)) {
            painted.set(key, cellEl);
          }
        }
        const lines = blockRegions(page.primitives, page.regions);
        for (const [key, cell] of displayCells(page.primitives, page.regions)) {
          // A cell whose top an earlier page shows continues here.
          if (cell.rect.yPx < firstFragment.y - EPSILON) {
            continue;
          }
          const [rowIndex, columnIndex] = key.split(":").map(Number);
          const firstLine = lines.get(
            `${cellId(rowIndex ?? -1, columnIndex ?? -1)}-0`,
          );
          const cellEl = painted.get(key);
          if (!firstLine || !cellEl) {
            throw new Error(
              `page ${String(pageIndex)} cell ${key} is not painted by both painters`,
            );
          }
          const reserved = firstLine.yPx - cell.rect.yPx;
          const displayBand = displayTopBand(cell);
          const painterBand = painterTopBand(cellEl);
          if (
            Math.abs(displayBand - reserved) > EPSILON ||
            Math.abs(painterBand - reserved) > EPSILON
          ) {
            throw new Error(
              `page ${String(pageIndex)} cell ${key}: reserves ${reserved.toFixed(3)}, the display list paints ${displayBand.toFixed(3)}, the page painter ${painterBand.toFixed(3)}`,
            );
          }
        }
      });
    },
    { charWidth: fixedCharWidth(5) },
  );
};

const plain = (lines: number, edges: Partial<CellSpec> = {}): CellSpec => ({
  lines,
  rowSpan: 1,
  top: 1,
  bottom: 1,
  ...edges,
});

describe("table opening edge", () => {
  test(
    "every cell paints the top band its content is placed below",
    async () => {
      await assertProperty(fc.property(tableArbitrary, checkTable), {
        numRuns: 150,
        id: "table cell top band painted as reserved on every page",
      });
    },
    propertyTestTimeout(90_000),
  );

  test("a band that starts with a hidden row opens at the row it shows", () => {
    expect(() => {
      checkTable({
        columns: 2,
        header: false,
        rows: [
          { hidden: false, cantSplit: true, cells: [plain(4), plain(4)] },
          {
            hidden: true,
            cantSplit: false,
            cells: [plain(1, { rowSpan: 2 }), plain(1, { bottom: 3 })],
          },
          {
            hidden: false,
            cantSplit: false,
            cells: [plain(30, { top: 3 }), plain(30, { top: 3 })],
          },
        ],
      });
    }).not.toThrow();
  });
});
