/**
 * The top edge a table cell paints is the band its content is placed below,
 * on every page a table spans: both painters stroke the band the reservation
 * keeps, wherever a page opens the table (a continuation, a row split across
 * pages, a band that starts with a hidden row) and whatever owns the shared
 * edge.
 */

import { panic } from "better-result";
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
import type { TableCellOpening } from "../layout-engine/measure/measureTypes";
import {
  tableFragmentMeasure,
  tableRowsHeight,
} from "../layout-engine/measure/tableFragmentRows";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  CellBorderSpec,
  ParagraphBlock,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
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

const ALIGNS = ["top", "center", "bottom"] as const;

type CellSpec = {
  /** `0` for an empty cell. */
  readonly lines: number;
  readonly rowSpan: 1 | 2;
  readonly top: Edge;
  readonly bottom: Edge;
  /** `top` when absent. */
  readonly align?: (typeof ALIGNS)[number];
  /** The line whose paragraph carries a rendered page break before it. */
  readonly hintLine?: number | undefined;
};

type RowSpec = {
  readonly hidden: boolean;
  readonly cantSplit: boolean;
  readonly cells: readonly CellSpec[];
  /** A `w:hRule="exact"` height in pixels; content-sized when absent. */
  readonly exact?: number | undefined;
};

type TableSpec = {
  readonly columns: 1 | 2;
  readonly header: boolean;
  readonly rows: readonly RowSpec[];
  /** Footnote space each page keeps below its body, by page index. */
  readonly reserves?: readonly number[] | undefined;
};

const edgeArbitrary: fc.Arbitrary<Edge> = fc.constantFrom(
  "none" as const,
  ...EDGE_WIDTHS,
);

const cellArbitrary: fc.Arbitrary<CellSpec> = fc.record({
  lines: fc
    .integer({ min: 0, max: 18 })
    .map((lines) => (lines === 18 ? 0 : lines + 1)),
  rowSpan: fc.constantFrom(1 as const, 2 as const),
  top: edgeArbitrary,
  bottom: edgeArbitrary,
  align: fc.constantFrom(...ALIGNS),
  hintLine: fc.option(fc.integer({ min: 1, max: 17 }), {
    nil: undefined,
    freq: 5,
  }),
});

const rowArbitrary = (columns: TableSpec["columns"]): fc.Arbitrary<RowSpec> =>
  fc.record({
    hidden: fc.integer({ min: 0, max: 3 }).map((draw) => draw === 0),
    cantSplit: fc.boolean(),
    cells: fc.array(cellArbitrary, {
      minLength: columns,
      maxLength: columns,
    }),
    exact: fc.option(fc.integer({ min: 4, max: 120 }), {
      nil: undefined,
      freq: 6,
    }),
  });

const tableArbitrary: fc.Arbitrary<TableSpec> = fc
  .constantFrom(1 as const, 2 as const)
  .chain((columns) =>
    fc.record({
      columns: fc.constant(columns),
      header: fc.boolean(),
      rows: fc.array(rowArbitrary(columns), { minLength: 3, maxLength: 7 }),
      reserves: fc.option(
        fc.array(fc.integer({ min: 0, max: 90 }), { maxLength: 4 }),
        { nil: undefined, freq: 3 },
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

/** A cell's paragraphs, one line each; an empty cell holds one empty paragraph. */
const lineBlocks = (
  id: string,
  { lines, hintLine }: CellSpec,
  cursor: PmCursor,
): ParagraphBlock[] =>
  Array.from({ length: Math.max(lines, 1) }, (_, index) => {
    const pmStart = cursor.next;
    cursor.next += PM_STRIDE;
    return {
      kind: "paragraph",
      id: `${id}-${String(index)}`,
      pmStart,
      pmEnd: pmStart + 4,
      runs:
        lines === 0
          ? []
          : [
              {
                kind: "text",
                text: "Ab",
                pmStart: pmStart + 1,
                pmEnd: pmStart + 3,
              },
            ],
      ...(index === hintLine
        ? { attrs: { renderedPageBreakBefore: true } }
        : {}),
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
          ...(cell.align ? { verticalAlign: cell.align } : {}),
          borders: {
            ...(top ? { top } : {}),
            ...(bottom ? { bottom } : {}),
          },
          blocks: lineBlocks(id, cell, cursor),
        },
      ];
    });
    return {
      id: `r${String(rowIndex)}`,
      cells,
      ...(spec.hidden ? { hidden: true } : {}),
      ...(spec.cantSplit ? { cantSplit: true } : {}),
      ...(spec.exact === undefined
        ? {}
        : { heightRule: "exact" as const, height: spec.exact }),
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

/** The bottom band the display list strokes along a cell, `0` for none. */
/**
 * Whether a display list cell's strokes say which edge they lie on. A cell
 * no taller than an edge band (an exact-height row that gave up its band)
 * puts its top and bottom strokes in the same place.
 */
const bandsReadable = ({ rect }: DisplayCell): boolean =>
  rect.heightPx > Math.max(...EDGE_WIDTHS) + EPSILON;

const displayBottomBand = ({ rect, primitives }: DisplayCell): number => {
  for (const primitive of primitives) {
    if (primitive.kind !== "line" || primitive.y1Px !== primitive.y2Px) {
      continue;
    }
    const half = primitive.stroke.thicknessPx / 2;
    if (Math.abs(primitive.y1Px - (rect.yPx + rect.heightPx - half)) < 1e-6) {
      return primitive.stroke.thicknessPx;
    }
  }
  return 0;
};

const paintsCss = (border: string | undefined): boolean =>
  border !== undefined && border !== "" && border !== "none";

type PaintedPage = {
  readonly spec: TableSpec;
  readonly pageIndex: number;
  readonly firstFragment: TableFragment;
  readonly fragments: readonly TableFragment[];
  readonly placedTable: TableBlock;
  readonly measure: TableMeasure;
  /** The bottom of the page's last table fragment; content below it is clipped. */
  readonly bodyBottom: number;
  readonly displayed: Map<string, DisplayCell>;
  readonly painted: Map<string, FakeElement>;
  readonly lines: Map<string, DisplayRect>;
};

/** The table a spec describes, measured and laid out on pages. */
const layOutTable = (spec: TableSpec) => {
  const table = buildTable(spec);
  const measures = measureBlocks([table], CONTENT_WIDTH, NO_FIELD_VALUES);
  const measure = measures.at(0);
  const blocks = resolveEffectiveParagraphSpacingTree([table]);
  const placedTable = blocks.at(0);
  if (measure?.kind !== "table" || placedTable?.kind !== "table") {
    throw new Error("Expected the table and its measure");
  }
  return {
    placedTable,
    measure,
    layout: layoutDocument(blocks, measures, {
      ...PAGE,
      footnoteReservedHeights: new Map(
        (spec.reserves ?? []).map((height, pageIndex) => [
          pageIndex + 1,
          height,
        ]),
      ),
    }),
  };
};

/**
 * Whether a hidden row starts a merged cell that covers a shown row. Such a
 * cell paints nothing, yet the shown row it covers stands between the rows
 * around it, so the row below still paints its top under the bottom of the
 * row shown above. Excluded from the edge law until the row
 * above is found per column; the fixed case below marks the gap with
 * `test.failing`.
 */
const hiddenRowStartsMerge = ({ columns, rows }: TableSpec): boolean => {
  const coveredUntil = Array.from({ length: columns }, () => 0);
  return rows.some((spec, rowIndex) =>
    spec.cells.some((cell, columnIndex) => {
      if ((coveredUntil[columnIndex] ?? 0) > rowIndex) {
        return false;
      }
      const rowSpan = Math.min(cell.rowSpan, rows.length - rowIndex);
      coveredUntil[columnIndex] = rowIndex + rowSpan;
      return (
        spec.hidden &&
        rows
          .slice(rowIndex + 1, rowIndex + rowSpan)
          .some((covered) => !covered.hidden)
      );
    }),
  );
};

/**
 * Whether a header row's merged cell covers a body row. A repeated header
 * paints that cell at its whole height over the body under it, where it
 * shares no edge with the rows the page shows. Excluded from the edge law
 * until a repeated header stops at the header rows; the fixed case below
 * marks the gap with `test.failing`.
 */
const headerMergesIntoBody = ({ header, rows }: TableSpec): boolean =>
  header &&
  !(rows[0]?.hidden ?? true) &&
  (rows[0]?.cells.some(({ rowSpan }) => rowSpan > 1) ?? false);

/** Lays the table out and paints every page it spans in both painters. */
const paintedPages = (spec: TableSpec, check: (page: PaintedPage) => void) => {
  withFakeTextMeasure(
    () => {
      const { placedTable, measure, layout } = layOutTable(spec);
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
        check({
          spec,
          pageIndex,
          firstFragment,
          fragments,
          placedTable,
          measure,
          bodyBottom: Math.max(...fragments.map(({ y, height }) => y + height)),
          displayed: displayCells(page.primitives, page.regions),
          painted,
          lines: blockRegions(page.primitives, page.regions),
        });
      });
    },
    { charWidth: fixedCharWidth(5) },
  );
};

/** Every cell whose top a page shows paints the band its content is placed below. */
/**
 * Which edges of its cells a page shows. Repeated header rows stand above the
 * body it shows of the table. A body cell starting above the body's top
 * continues from an earlier page or lies in the part a slice cuts away: its
 * top is not shown, and its bottom only below the body's top.
 */
const pageBody = ({ firstFragment, displayed }: PaintedPage) => {
  const headerRowCount = firstFragment.headerRowCount ?? 0;
  const isHeader = (key: string): boolean =>
    Number(key.split(":")[0]) < headerRowCount;
  const bodyTop = Math.max(
    firstFragment.y,
    ...[...displayed]
      .filter(([key]) => isHeader(key))
      .map(([, cell]) => cell.rect.yPx + cell.rect.heightPx),
  );
  const showsTop = (key: string, { rect }: DisplayCell): boolean =>
    isHeader(key) || rect.yPx >= bodyTop - EPSILON;
  const showsBottom = (key: string, cell: DisplayCell): boolean =>
    showsTop(key, cell) ||
    cell.rect.yPx + cell.rect.heightPx > bodyTop + EPSILON;
  return { bodyTop, showsTop, showsBottom };
};

const checkReservedTops = (page: PaintedPage): void => {
  const { pageIndex, displayed, painted, lines } = page;
  const { showsTop } = pageBody(page);
  for (const [key, cell] of displayed) {
    if (!showsTop(key, cell)) {
      continue;
    }
    const [rowIndex, columnIndex] = key.split(":").map(Number);
    const firstLine = lines.get(
      `${cellId(rowIndex ?? -1, columnIndex ?? -1)}-0`,
    );
    const cellEl = painted.get(key);
    const spec = specCell(page.spec, key);
    // Alignment places a cell's first line below the band it reserves.
    if ((spec?.lines ?? 0) === 0 || (spec?.align ?? "top") !== "top") {
      continue;
    }
    if (!firstLine || !cellEl) {
      throw new Error(
        `page ${String(pageIndex)} cell ${key} is not painted by both painters`,
      );
    }
    const reserved = firstLine.yPx - cell.rect.yPx;
    const displayBand = bandsReadable(cell) ? displayTopBand(cell) : reserved;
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
};

const checkTable = (spec: TableSpec): void => {
  paintedPages(spec, checkReservedTops);
};

/** The width a spec edge declares, `0` for none. */
const edgeWidth = (edge: Edge | undefined): number =>
  edge === undefined || edge === "none" ? 0 : edge;

/** The spec of the cell a page paints under `key`. */
const specCell = (spec: TableSpec, key: string): CellSpec | undefined => {
  const [rowIndex, columnIndex] = key.split(":").map(Number);
  return spec.rows[rowIndex ?? -1]?.cells[columnIndex ?? -1];
};

/** The bottom band the page painter paints along a cell, `0` for none. */
const painterBottomBand = (cellEl: FakeElement): number => {
  const border = cellEl.style["borderBottom"];
  return paintsCss(border) ? (pxOf(border?.split(" ").at(0)) ?? 0) : 0;
};

/**
 * Every edge a page shows is painted exactly once, at the width the cells
 * meeting there declare. A shared edge belongs to the cell above: its bottom
 * when it declares one, else the lower cell's top (`tableCellPaintsTopEdge`).
 * At an opening, with nothing of the table above, the cell's own top.
 */
const checkEdgesOnce = (spec: TableSpec, page: PaintedPage): void => {
  const { pageIndex, displayed, painted } = page;
  const { showsTop, showsBottom } = pageBody(page);
  const paintedEl = (key: string): FakeElement =>
    painted.get(key) ??
    panic(
      `page ${String(pageIndex)}: cell ${key} is not painted by the page painter`,
    );
  for (const [lowerKey, lower] of displayed) {
    if (lower.rect.heightPx <= EPSILON || !showsTop(lowerKey, lower)) {
      continue;
    }
    const upperEntry = [...displayed].find(
      ([upperKey, upper]) =>
        upperKey !== lowerKey &&
        upper.rect.heightPx > EPSILON &&
        showsBottom(upperKey, upper) &&
        Math.min(
          upper.rect.xPx + upper.rect.widthPx,
          lower.rect.xPx + lower.rect.widthPx,
        ) -
          Math.max(upper.rect.xPx, lower.rect.xPx) >
          EPSILON &&
        Math.abs(upper.rect.yPx + upper.rect.heightPx - lower.rect.yPx) <=
          EPSILON,
    );
    const lowerEl = paintedEl(lowerKey);
    const lowerTop = edgeWidth(specCell(spec, lowerKey)?.top);
    if (upperEntry === undefined) {
      const at = `page ${String(pageIndex)}: cell ${lowerKey} opens the page and declares a ${String(lowerTop)} px top`;
      if (
        bandsReadable(lower) &&
        Math.abs(displayTopBand(lower) - lowerTop) > EPSILON
      ) {
        throw new Error(
          `${at}; the display list paints ${String(displayTopBand(lower))}`,
        );
      }
      if (Math.abs(painterTopBand(lowerEl) - lowerTop) > EPSILON) {
        throw new Error(
          `${at}; the page painter paints ${String(painterTopBand(lowerEl))}`,
        );
      }
      continue;
    }
    const [upperKey, upper] = upperEntry;
    const upperEl = paintedEl(upperKey);
    const upperBottom = edgeWidth(specCell(spec, upperKey)?.bottom);
    const expected = upperBottom > 0 ? upperBottom : lowerTop;
    const once = ({
      painter,
      bottom,
      top,
    }: {
      readonly painter: string;
      readonly bottom: number;
      readonly top: number;
    }) => {
      const strokes = [bottom, top].filter((band) => band > EPSILON);
      if (
        expected === 0
          ? strokes.length > 0
          : strokes.length !== 1 ||
            Math.abs((strokes[0] ?? 0) - expected) > EPSILON
      ) {
        throw new Error(
          `page ${String(pageIndex)}: the edge between cells ${upperKey} and ${lowerKey} declares ${String(expected)} px; ${painter} paints ${String(bottom)} below the upper and ${String(top)} above the lower`,
        );
      }
    };
    if (bandsReadable(upper) && bandsReadable(lower)) {
      once({
        painter: "the display list",
        bottom: displayBottomBand(upper),
        top: displayTopBand(lower),
      });
    }
    once({
      painter: "the page painter",
      bottom: painterBottomBand(upperEl),
      top: painterTopBand(lowerEl),
    });
  }
};

/**
 * One law over a page: every edge it shows is painted exactly once, with
 * the band the reservation reads.
 */
const checkEdgeLaw = (spec: TableSpec): void => {
  paintedPages(spec, (page) => {
    checkReservedTops(page);
    checkEdgesOnce(spec, page);
  });
};

/**
 * A body line's own box on a page. The display list's line region also
 * spans the space a placement inserted before the line, so the box is the
 * measured line height above the region's bottom.
 */
const lineBox = (
  page: PaintedPage,
  { key, line, rect }: { key: string; line: number; rect: DisplayRect },
): { top: number; bottom: number } => {
  const [rowIndex = -1, column = -1] = key.split(":").map(Number);
  const cellIndex = rowCellColumns(page.spec, rowIndex).indexOf(column);
  const measured = page.measure.rows[rowIndex]?.cells[cellIndex]?.blocks[line];
  const height =
    measured?.kind === "paragraph"
      ? (measured.lines[0]?.lineHeight ?? rect.heightPx)
      : rect.heightPx;
  const bottom = rect.yPx + rect.heightPx;
  return { top: bottom - height, bottom };
};

/** Whether a page shows a body line's box: inside the body it shows. */
const showsLine = (
  page: PaintedPage,
  box: { top: number; bottom: number },
): boolean =>
  box.top >= pageBody(page).bodyTop - EPSILON &&
  box.bottom <= page.bodyBottom + EPSILON;

/** Whether a cell spans a row whose exact height may clip its lines. */
const spansExactRow = (spec: TableSpec, key: string): boolean => {
  const [rowIndex = -1] = key.split(":").map(Number);
  const rowSpan = specCell(spec, key)?.rowSpan ?? 1;
  return spec.rows
    .slice(rowIndex, rowIndex + rowSpan)
    .some(({ exact }) => exact !== undefined);
};

/**
 * Every line of a body cell the table shows is painted on exactly one page,
 * inside its cell: no slice shows a line an earlier one showed, or loses
 * one. An exact-height row's box may clip its lines.
 */
const checkLinesOnce = (spec: TableSpec): void => {
  const painted = new Map<string, number>();
  /** Each shown line's place in its cell, where a page first shows it. */
  const shownAt = new Map<string, number>();
  paintedPages(spec, (page) => {
    const { pageIndex, displayed, lines } = page;
    for (const [key, cell] of displayed) {
      const [rowIndex = -1, columnIndex = -1] = key.split(":").map(Number);
      if (spec.header && rowIndex === 0) {
        continue;
      }
      for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
        const id = `${cellId(rowIndex, columnIndex)}-${String(line)}`;
        const rect = lines.get(id);
        if (!rect) {
          continue;
        }
        const box = lineBox(page, { key, line, rect });
        // A later fragment's geometry keeps every shown line where it was.
        const offset = box.top - cell.rect.yPx;
        const shownOffset = shownAt.get(id);
        if (
          shownOffset !== undefined &&
          Math.abs(offset - shownOffset) > EPSILON
        ) {
          throw new Error(
            `page ${String(pageIndex)}: line ${id}, shown ${shownOffset.toFixed(3)} into its cell, lies ${offset.toFixed(3)} into it`,
          );
        }
        if (!showsLine(page, box)) {
          continue;
        }
        shownAt.set(id, shownOffset ?? offset);
        painted.set(id, (painted.get(id) ?? 0) + 1);
        if (
          !spansExactRow(spec, key) &&
          (box.top < cell.rect.yPx - EPSILON ||
            box.bottom > cell.rect.yPx + cell.rect.heightPx + EPSILON)
        ) {
          throw new Error(
            `page ${String(pageIndex)}: line ${id} lies outside cell ${key}`,
          );
        }
      }
    }
  });
  for (const [rowIndex, row] of buildTable(spec).rows.entries()) {
    if (row.hidden || (spec.header && rowIndex === 0)) {
      continue;
    }
    for (const cell of row.cells) {
      const column = spec.rows[rowIndex]?.cells.findIndex(
        (_, columnIndex) => cellId(rowIndex, columnIndex) === cell.id,
      );
      const key = cellKey(rowIndex, column ?? -1);
      if (spansExactRow(spec, key)) {
        continue;
      }
      const shown = specCell(spec, key)?.lines ?? 0;
      for (const { id } of cell.blocks.slice(0, shown)) {
        const count = painted.get(String(id)) ?? 0;
        if (count !== 1) {
          throw new Error(`line ${id} is painted on ${String(count)} pages`);
        }
      }
    }
  }
};

/**
 * Every fragment that shows a row of the table is taller than nothing, and
 * a fragment that continues on the next page is followed by one.
 */
const checkProgress = (spec: TableSpec): void => {
  withFakeTextMeasure(
    () => {
      const { layout } = layOutTable(spec);
      const fragments = layout.pages.flatMap(({ fragments: onPage }) =>
        onPage.filter(
          (fragment): fragment is TableFragment => fragment.kind === "table",
        ),
      );
      fragments.forEach((fragment, index) => {
        const showsRow = spec.rows
          .slice(fragment.fromRow, fragment.toRow)
          .some(({ hidden }) => !hidden);
        if (showsRow && fragment.height <= EPSILON) {
          throw new Error(
            `fragment ${String(index)} (rows ${String(fragment.fromRow)}-${String(fragment.toRow)}) is empty`,
          );
        }
        if (fragment.continuesOnNext && index === fragments.length - 1) {
          throw new Error(`the last fragment continues on the next page`);
        }
      });
    },
    { charWidth: fixedCharWidth(5) },
  );
};

/** Each page's display list, serialized. */
const displayPages = (spec: TableSpec): string[] => {
  let pages: string[] = [];
  withFakeTextMeasure(
    () => {
      const { placedTable, measure, layout } = layOutTable(spec);
      pages = buildDisplayList({
        layout,
        blockLookup: new Map([["t", { block: placedTable, measure }]]),
      }).pages.map((page) => JSON.stringify(page));
    },
    { charWidth: fixedCharWidth(5) },
  );
  return pages;
};

/**
 * Changing only page k+1's body height leaves every page up to k as it was:
 * a slice depends on its own page and those before it.
 */
const checkPrefixInvariance = ({
  spec,
  page,
  reserve,
}: {
  readonly spec: TableSpec;
  readonly page: number;
  readonly reserve: number;
}): void => {
  const reserves = Array.from(
    { length: page + 2 },
    (_, pageIndex) => spec.reserves?.[pageIndex] ?? 0,
  );
  const before = displayPages({ ...spec, reserves });
  const after = displayPages({
    ...spec,
    reserves: reserves.map((height, pageIndex) =>
      pageIndex === page + 1 ? reserve : height,
    ),
  });
  for (let pageIndex = 0; pageIndex <= page; pageIndex++) {
    if (before[pageIndex] !== after[pageIndex]) {
      throw new Error(
        `page ${String(pageIndex)} changes with page ${String(page + 1)}'s height`,
      );
    }
  }
};

/** The cells a spec row holds, by column: a merge from above covers one. */
const rowCellColumns = (spec: TableSpec, rowIndex: number): number[] => {
  const cells = buildTable(spec).rows[rowIndex]?.cells ?? [];
  return (spec.rows[rowIndex]?.cells ?? []).flatMap((_, column) =>
    cells.some(({ id }) => id === cellId(rowIndex, column)) ? [column] : [],
  );
};

type Slice = {
  readonly fragment: TableFragment;
  /** The band's height in the slice's own geometry. */
  readonly height: number;
  /** Each row's placed height in the slice's geometry, by row index. */
  readonly rowHeights: ReadonlyMap<number, number>;
  /**
   * Every body line of a cell that no exact-height row clips, as a band
   * offset range in the slice's geometry, shown or not.
   */
  readonly lines: readonly { readonly top: number; readonly bottom: number }[];
};

/** The cells an opening lists, comparable as a set. */
const openingKeys = (
  cells: readonly { rowIndex: number; column: number; rowAbove: unknown }[],
): string =>
  JSON.stringify(
    cells
      .map(({ rowIndex, column, rowAbove }) =>
        JSON.stringify([rowIndex, column, rowAbove]),
      )
      .toSorted(),
  );

/**
 * Openings and conservation over every slice a band is split into.
 *
 * No stale or missing openings: a later slice opens exactly the cells whose
 * top lies at the slice's top and that no earlier page showed a line of.
 *
 * Opening history: a slice's `cellsAbove` are exactly the cells its band's
 * earlier slices opened.
 *
 * Conservation: each slice resumes exactly at the previous one's end, past
 * whitespace the resume skips (no line lies there), or above that end
 * where the previous cut ran per cell; the last slice runs to the band's
 * end, past such whitespace. Only rows a cell opening at a slice spans
 * change height there, each by at most an edge band, or give one up if
 * exact-height. So the slices' shown heights sum to the band's base height
 * plus the growth, less the drops and the skips, plus the per-cell overlaps.
 */
const checkSlices = (spec: TableSpec): void => {
  const shownCells = new Set<string>();
  const slices: Slice[] = [];
  let base: TableMeasure | undefined;
  paintedPages(spec, (page) => {
    const { pageIndex, displayed, lines, placedTable, measure } = page;
    base = measure;
    for (const fragment of page.fragments) {
      const placed = tableFragmentMeasure({
        fragment,
        block: placedTable,
        measure,
      });
      // The band's top on the page: the body's top less what earlier
      // slices showed.
      const origin = pageBody(page).bodyTop - (fragment.topClip ?? 0);
      const bandLines: { top: number; bottom: number }[] = [];
      for (const [key] of displayed) {
        const [rowIndex = -1, columnIndex = -1] = key.split(":").map(Number);
        if (
          rowIndex < fragment.fromRow ||
          rowIndex >= fragment.toRow ||
          spansExactRow(spec, key)
        ) {
          continue;
        }
        for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
          const rect = lines.get(
            `${cellId(rowIndex, columnIndex)}-${String(line)}`,
          );
          if (rect) {
            const box = lineBox(page, { key, line, rect });
            bandLines.push({
              top: box.top - origin,
              bottom: box.bottom - origin,
            });
          }
        }
      }
      slices.push({
        fragment,
        height: tableRowsHeight(placed, fragment.fromRow, fragment.toRow),
        rowHeights: new Map(
          placed.rows.map(({ height }, rowIndex) => [rowIndex, height]),
        ),
        lines: bandLines,
      });
      const topClip = fragment.topClip ?? 0;
      if (topClip <= EPSILON) {
        continue;
      }
      const expected: string[] = [];
      for (let r = fragment.fromRow; r < fragment.toRow; r++) {
        const top = tableRowsHeight(placed, fragment.fromRow, r);
        if (spec.rows[r]?.hidden || Math.abs(top - topClip) > EPSILON) {
          continue;
        }
        for (const column of rowCellColumns(spec, r)) {
          if (!shownCells.has(cellKey(r, column))) {
            expected.push(cellKey(r, column));
          }
        }
      }
      const actual = (fragment.opening?.cells ?? []).map(
        ({ rowIndex, column }) => cellKey(rowIndex, column),
      );
      if (
        JSON.stringify(actual.toSorted()) !==
        JSON.stringify(expected.toSorted())
      ) {
        throw new Error(
          `page ${String(pageIndex)}: the slice from ${topClip.toFixed(3)} opens [${actual.join(", ")}], expected [${expected.join(", ")}]`,
        );
      }
    }
    for (const [key, cell] of displayed) {
      const [rowIndex = -1, columnIndex = -1] = key.split(":").map(Number);
      for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
        const rect = lines.get(
          `${cellId(rowIndex, columnIndex)}-${String(line)}`,
        );
        const box = rect && lineBox(page, { key, line, rect });
        if (box && showsLine(page, box) && box.top >= cell.rect.yPx - EPSILON) {
          shownCells.add(key);
        }
      }
    }
  });
  const baseMeasure = base;
  if (baseMeasure === undefined) {
    return;
  }
  const bands: Slice[][] = [];
  for (const slice of slices) {
    const band = bands.at(-1);
    const previous = band?.at(-1)?.fragment;
    if (
      band &&
      previous &&
      (slice.fragment.topClip ?? 0) > EPSILON &&
      previous.fromRow === slice.fragment.fromRow &&
      previous.toRow === slice.fragment.toRow
    ) {
      band.push(slice);
    } else {
      bands.push([slice]);
    }
  }
  const maxEdge = Math.max(...EDGE_WIDTHS);
  /** Whether the slice paints no line across `(from, to)` of the band. */
  const holdsNoLine = ({ lines }: Slice, from: number, to: number) =>
    lines.every(
      ({ top, bottom }) => bottom <= from + EPSILON || top >= to - EPSILON,
    );
  for (const band of bands) {
    // SAFETY: every band holds the slice that started it.
    const first = band[0]!.fragment;
    if (band.length < 2) {
      continue;
    }
    const rowsOf = `rows ${String(first.fromRow)}-${String(first.toRow)}`;
    let previous: Slice | undefined;
    const openedBefore: TableCellOpening[] = [];
    for (const [index, slice] of band.entries()) {
      const { fragment } = slice;
      const at = `${rowsOf}, slice ${String(index)}`;
      const opening = fragment.opening;
      if (
        openingKeys(opening?.cellsAbove ?? []) !== openingKeys(openedBefore)
      ) {
        throw new Error(
          `${at}: lists cells opened above it other than its earlier slices opened`,
        );
      }
      openedBefore.push(...(opening?.cells ?? []));
      // Growth: only rows a cell opening here spans change height, each by
      // at most an edge band, or give one up if exact-height.
      const spanned = new Set(
        (opening?.cells ?? []).flatMap(({ rowIndex, column }) => {
          const span = specCell(spec, cellKey(rowIndex, column))?.rowSpan ?? 1;
          return Array.from({ length: span }, (_, offset) => rowIndex + offset);
        }),
      );
      const before =
        previous?.rowHeights ??
        new Map(
          baseMeasure.rows.map(({ height }, rowIndex) => [rowIndex, height]),
        );
      for (let r = first.fromRow; r < first.toRow; r++) {
        const growth = (slice.rowHeights.get(r) ?? 0) - (before.get(r) ?? 0);
        if (Math.abs(growth) <= EPSILON) {
          continue;
        }
        if (
          !spanned.has(r) ||
          growth > maxEdge + EPSILON ||
          (growth < 0 &&
            (spec.rows[r]?.exact === undefined || -growth > maxEdge + EPSILON))
        ) {
          throw new Error(
            `${at}: row ${String(r)} changes by ${growth.toFixed(3)}, opening [${[...spanned].join(", ")}]`,
          );
        }
      }
      // Tiling: a slice resumes exactly where the previous one ended, past
      // whitespace the resume skips, or above that end where the cut ran
      // per cell and some cell showed less.
      if (previous) {
        const end = previous.fragment.bottomClip ?? previous.height;
        const top = fragment.topClip ?? 0;
        if (top > end + EPSILON && !holdsNoLine(slice, end, top)) {
          throw new Error(
            `${at}: skips ${end.toFixed(3)} to ${top.toFixed(3)}, where a line lies`,
          );
        }
        if (
          top < end - EPSILON &&
          Math.abs((fragment.cellLineBand?.shownThrough ?? -1) - end) > EPSILON
        ) {
          throw new Error(
            `${at}: resumes at ${top.toFixed(3)}, above the previous end ${end.toFixed(3)}, without a per-cell cut there`,
          );
        }
      }
      previous = slice;
    }
    if (previous) {
      const end = previous.fragment.bottomClip ?? previous.height;
      if (
        end > previous.height + EPSILON ||
        !holdsNoLine(previous, end, previous.height)
      ) {
        throw new Error(
          `${rowsOf}: the last slice ends at ${end.toFixed(3)} of ${previous.height.toFixed(3)}, leaving a line unshown`,
        );
      }
    }
  }
};

/** The table features each sampled spec reaches once laid out. */
const reachedFeatures = (spec: TableSpec): Set<string> => {
  const reached = new Set<string>();
  withFakeTextMeasure(
    () => {
      const { layout } = layOutTable(spec);
      const pages = layout.pages.map(({ fragments }) =>
        fragments.filter(
          (fragment): fragment is TableFragment => fragment.kind === "table",
        ),
      );
      const fragments = pages.flat();
      if (fragments.some(({ cellLineBand }) => cellLineBand !== undefined)) {
        reached.add("per-cell cut");
      }
      const continued = fragments.filter(({ fromRow }) => fromRow > 0);
      if (
        spec.header &&
        continued.some(({ headerRowCount }) => (headerRowCount ?? 0) > 0) &&
        continued.some(({ headerRowCount }) => (headerRowCount ?? 0) === 0)
      ) {
        reached.add("headers on some pages only");
      }
      if (
        pages.some(
          (onPage, pageIndex) =>
            onPage.length > 0 && (spec.reserves?.[pageIndex] ?? 0) > 0,
        )
      ) {
        reached.add("footnote reserve");
      }
      if (
        pages.filter((onPage) => onPage.length > 0).length > 1 &&
        spec.rows.some(({ cells }) =>
          cells.some(
            ({ lines, hintLine }) => hintLine !== undefined && hintLine < lines,
          ),
        )
      ) {
        reached.add("rendered break hint");
      }
      if (spec.rows.some(({ exact }) => exact !== undefined)) {
        reached.add("exact row");
      }
      if (
        spec.rows.some(({ cells }) => cells.some(({ lines }) => lines === 0))
      ) {
        reached.add("empty cell");
      }
      if (
        spec.rows.some(({ cells }) =>
          cells.some(({ align }) => (align ?? "top") !== "top"),
        )
      ) {
        reached.add("aligned cell");
      }
    },
    { charWidth: fixedCharWidth(5) },
  );
  return reached;
};

const plain = (lines: number, edges: Partial<CellSpec> = {}): CellSpec => ({
  lines,
  rowSpan: 1,
  top: 1,
  bottom: 1,
  ...edges,
});

const HEADER_ABOVE_INNER_BAND_SLICE: TableSpec = {
  columns: 2,
  header: true,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [
        plain(1, { top: "none", bottom: "none" }),
        plain(1, { top: "none", bottom: 3 }),
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        plain(1, { rowSpan: 2, top: "none", bottom: "none" }),
        plain(1, { top: "none", bottom: "none" }),
      ],
    },
    {
      hidden: false,
      cantSplit: true,
      cells: [
        plain(1, { top: "none", bottom: "none" }),
        plain(14, { bottom: "none" }),
      ],
    },
  ],
};

/**
 * A merged band whose inner row starts the next page with no header rows
 * above it: in the band the row above owns their edge, on the page nothing
 * does, so the row paints its own top.
 */
const INNER_BAND_SLICE_AT_PAGE_TOP: TableSpec = {
  ...HEADER_ABOVE_INNER_BAND_SLICE,
  header: false,
  rows: HEADER_ABOVE_INNER_BAND_SLICE.rows.map((row, rowIndex) =>
    rowIndex === 1
      ? {
          ...row,
          cells: row.cells.map((cell, columnIndex) =>
            columnIndex === 1 ? { ...cell, bottom: 3 } : cell,
          ),
        }
      : row,
  ),
};

const HIDDEN_ROW_STARTS_MERGE: TableSpec = {
  columns: 1,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [plain(1, { top: "none", bottom: 1 })],
    },
    {
      hidden: true,
      cantSplit: false,
      cells: [plain(1, { rowSpan: 2, top: "none", bottom: "none" })],
    },
    { hidden: false, cantSplit: false, cells: [plain(1)] },
    {
      hidden: false,
      cantSplit: false,
      cells: [plain(1, { bottom: "none" })],
    },
  ],
};

const HEADER_MERGED_INTO_BODY: TableSpec = {
  columns: 1,
  header: true,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [{ lines: 8, rowSpan: 2, top: 1, bottom: "none" }],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [{ lines: 1, rowSpan: 1, top: "none", bottom: "none" }],
    },
    {
      hidden: false,
      cantSplit: true,
      cells: [{ lines: 8, rowSpan: 1, top: "none", bottom: 1 }],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [{ lines: 1, rowSpan: 1, top: 1, bottom: "none" }],
    },
  ],
};

const HIDDEN_ROW_BETWEEN: TableSpec = {
  columns: 1,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [plain(1, { top: "none", bottom: 3 })],
    },
    {
      hidden: true,
      cantSplit: false,
      cells: [plain(1, { top: "none", bottom: "none" })],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [plain(1, { bottom: "none" })],
    },
  ],
};

/**
 * A band merged cells tie across three rows, split at a page bottom: the
 * next slice starts at an inner row's top, below the cut-away row that owns
 * their edge, so the inner row paints its own top.
 */
const MERGED_BAND_INNER_ROW_AT_PAGE_TOP: TableSpec = {
  columns: 2,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 13, rowSpan: 1, top: "none", bottom: 3 },
        { lines: 1, rowSpan: 2, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 3, rowSpan: 2, top: 1, bottom: "none" },
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
        { lines: 2, rowSpan: 1, top: 1, bottom: "none" },
      ],
    },
  ],
};

/**
 * A band cut per cell: one column's cut lands on an inner row's top while a
 * cell merged across it in the other column showed lines below the cut.
 */
const PER_CELL_CUT_AT_INNER_ROW: TableSpec = {
  columns: 2,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 2, top: "none", bottom: 3 },
        { lines: 2, rowSpan: 1, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
        { lines: 14, rowSpan: 2, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: true,
      cells: [
        { lines: 1, rowSpan: 1, top: 1, bottom: "none" },
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
      ],
    },
  ],
};

/**
 * A slice starting at a row with no height, which holds only a cell merged
 * across the next row: both rows start the page, and the next row's top in
 * the other column lies below a cut-away merged cell.
 */
const NO_HEIGHT_ROW_AT_SLICE_TOP: TableSpec = {
  columns: 2,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 2, top: "none", bottom: 1 },
        { lines: 1, rowSpan: 1, top: 3, bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
        { lines: 1, rowSpan: 2, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: true,
      cells: [
        { lines: 15, rowSpan: 1, top: 1, bottom: "none" },
        { lines: 1, rowSpan: 1, top: "none", bottom: "none" },
      ],
    },
  ],
};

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

  test(
    "every edge a page shows is painted exactly once, as reserved",
    async () => {
      await assertProperty(
        fc.property(
          tableArbitrary.filter(
            (spec) =>
              !hiddenRowStartsMerge(spec) && !headerMergesIntoBody(spec),
          ),
          checkEdgeLaw,
        ),
        {
          numRuns: 150,
          id: "table row edge painted exactly once per page",
        },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "every body line is painted once, inside its cell",
    async () => {
      await assertProperty(
        fc.property(
          tableArbitrary.filter((spec) => !headerMergesIntoBody(spec)),
          checkLinesOnce,
        ),
        {
          numRuns: 150,
          id: "table body line painted once inside its cell",
        },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "every fragment showing a row has height, and continues into one",
    async () => {
      // A merge a hidden row starts covers the row below it, which then
      // shows nothing of its own.
      await assertProperty(
        fc.property(
          tableArbitrary.filter((spec) => !hiddenRowStartsMerge(spec)),
          checkProgress,
        ),
        { numRuns: 150, id: "table fragment progress" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "changing only the next page's height leaves earlier pages unchanged",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            spec: tableArbitrary,
            page: fc.integer({ min: 0, max: 3 }),
            reserve: fc.integer({ min: 0, max: 120 }),
          }),
          checkPrefixInvariance,
        ),
        { numRuns: 150, id: "table prefix invariance over page height" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "a band's slices open exactly the cells at their top and conserve its height",
    async () => {
      await assertProperty(
        fc.property(
          tableArbitrary.filter(
            (spec) =>
              !hiddenRowStartsMerge(spec) && !headerMergesIntoBody(spec),
          ),
          checkSlices,
        ),
        { numRuns: 150, id: "table slice openings and conservation" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test("the generator reaches every table feature the properties cover", () => {
    const reached = new Set<string>();
    for (const spec of fc.sample(tableArbitrary, { numRuns: 300, seed: 7 })) {
      for (const feature of reachedFeatures(spec)) {
        reached.add(feature);
      }
    }
    expect([...reached].toSorted()).toEqual([
      "aligned cell",
      "empty cell",
      "exact row",
      "footnote reserve",
      "headers on some pages only",
      "per-cell cut",
      "rendered break hint",
    ]);
  });

  test("a line a merged cell showed stays put when a later slice grows the cell", () => {
    checkLinesOnce({
      columns: 2,
      header: false,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          exact: 103,
          cells: [
            { ...plain(1, { top: "none", bottom: 3 }), rowSpan: 2 },
            plain(7, { top: "none", bottom: "none" }),
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          exact: 56,
          cells: [
            plain(1, { top: "none", bottom: "none" }),
            { ...plain(1, { top: "none", bottom: "none" }), rowSpan: 2 },
          ],
        },
        {
          hidden: false,
          cantSplit: true,
          cells: [
            plain(6, { top: 1, bottom: "none" }),
            plain(1, { top: "none", bottom: "none" }),
          ],
        },
      ],
    });
  });

  test("an exact row that gave up its band is checked by the page painter alone", () => {
    const spec: TableSpec = {
      columns: 2,
      header: true,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          cells: [
            plain(16, { top: "none", bottom: "none" }),
            plain(1, { top: "none", bottom: 3 }),
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          exact: 4,
          cells: [
            plain(1, { top: "none", bottom: 1 }),
            plain(1, { top: "none", bottom: "none" }),
          ],
        },
        {
          hidden: true,
          cantSplit: false,
          cells: [
            plain(1, { top: "none", bottom: "none" }),
            plain(1, { top: "none", bottom: "none" }),
          ],
        },
      ],
    };
    checkEdgeLaw(spec);
    let checked = false;
    paintedPages(spec, ({ pageIndex, displayed, painted }) => {
      const cell = displayed.get("1:0");
      const cellEl = painted.get("1:0");
      if (pageIndex !== 1 || !cell || !cellEl) {
        return;
      }
      expect(bandsReadable(cell)).toBe(false);
      expect(painterTopBand(cellEl)).toBe(0);
      checked = true;
    });
    expect(checked).toBe(true);
  });

  test("a row split below earlier rows on its page shares their edge", () => {
    expect(() => {
      checkEdgeLaw({
        columns: 2,
        header: false,
        rows: [
          { hidden: false, cantSplit: true, cells: [plain(4), plain(4)] },
          {
            hidden: false,
            cantSplit: true,
            cells: [plain(4, { bottom: 3 }), plain(4, { bottom: 3 })],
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

  test("a row below a hidden row shares its edge with the row shown above", () => {
    checkEdgeLaw(HIDDEN_ROW_BETWEEN);
  });

  test("a band below a page's hidden rows opens the page", () => {
    checkEdgeLaw({
      columns: 2,
      header: true,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          cells: [
            plain(16, { top: "none", bottom: "none" }),
            plain(1, { top: "none" }),
          ],
        },
        {
          hidden: true,
          cantSplit: false,
          cells: [
            plain(1, { top: "none", bottom: "none" }),
            plain(1, { top: "none", bottom: "none" }),
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [
            plain(1, { top: "none", bottom: "none" }),
            plain(16, { bottom: "none" }),
          ],
        },
      ],
    });
  });

  test("a band below hidden rows under repeated header rows opens under them", () => {
    checkEdgeLaw({
      columns: 1,
      header: true,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          cells: [plain(6, { top: "none", bottom: "none" })],
        },
        { hidden: false, cantSplit: true, cells: [plain(10, { top: "none" })] },
        {
          hidden: true,
          cantSplit: false,
          cells: [plain(1, { top: "none", bottom: "none" })],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [plain(10, { top: 3, bottom: "none" })],
        },
        {
          hidden: true,
          cantSplit: false,
          cells: [plain(1, { top: "none", bottom: "none" })],
        },
        {
          hidden: true,
          cantSplit: false,
          cells: [plain(1, { top: "none", bottom: "none" })],
        },
      ],
    });
  });

  test("the edge law excludes the merge the failing case starts", () => {
    expect(hiddenRowStartsMerge(HIDDEN_ROW_STARTS_MERGE)).toBe(true);
  });

  // Fails until the row above is found per column; see
  // `hiddenRowStartsMerge`.
  test.failing("a merged cell a hidden row starts leaves one edge", () => {
    checkEdgeLaw(HIDDEN_ROW_STARTS_MERGE);
  });

  test("the edge law excludes the header merge the failing case holds", () => {
    expect(headerMergesIntoBody(HEADER_MERGED_INTO_BODY)).toBe(true);
  });

  // Fails until a repeated header stops at the header rows; see
  // `headerMergesIntoBody`.
  test.failing(
    "a repeated header's merged cell leaves the body's edges",
    () => {
      checkEdgeLaw(HEADER_MERGED_INTO_BODY);
    },
  );

  const SLICES_AT_INNER_ROW = {
    "a merged band's slice under repeated header rows shares their edge":
      HEADER_ABOVE_INNER_BAND_SLICE,
    "a merged band's slice at a page top paints its own top edge":
      INNER_BAND_SLICE_AT_PAGE_TOP,
    "a merged band's inner row at a page top paints its own top edge":
      MERGED_BAND_INNER_ROW_AT_PAGE_TOP,
    "a per-cell cut at an inner row's top paints the row's top edge":
      PER_CELL_CUT_AT_INNER_ROW,
    "a slice starting at a row with no height paints the next row's top edge":
      NO_HEIGHT_ROW_AT_SLICE_TOP,
  } satisfies Record<string, TableSpec>;

  for (const [name, spec] of Object.entries(SLICES_AT_INNER_ROW)) {
    test(name, () => {
      checkEdgeLaw(spec);
    });
  }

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
