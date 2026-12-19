/**
 * A table nested in a cell opens where a page cuts through it as a page's
 * table does: a nested cell whose top a continuation shows first paints its
 * own top edge, below which its content is placed, and nothing an earlier
 * page showed moves. Both painters read the opening from the holding
 * table's fragment.
 */

import { panic } from "better-result";
import { describe, test } from "bun:test";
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
import { HIT_REGION_KINDS } from "./primitives";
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
const OUTER_ID = "t";
const NESTED_CLASS = "layout-nested-table";

type Edge = (typeof EDGE_WIDTHS)[number] | "none";

type NestedCellSpec = {
  readonly lines: number;
  readonly top: Edge;
  readonly bottom: Edge;
};

type NestedTableSpec = {
  readonly rows: readonly (readonly NestedCellSpec[])[];
};

type OuterCellSpec = {
  /** One-line paragraphs above the nested table. */
  readonly before: number;
  readonly nested: NestedTableSpec;
  /** One-line paragraphs below it. */
  readonly after: number;
};

type OuterSpec = {
  /** An exact-height row above, which moves where pages cut the nested rows. */
  readonly lead: number | undefined;
  /** Cells holding nested tables side by side. */
  readonly cells: readonly OuterCellSpec[];
};

const edgeArbitrary: fc.Arbitrary<Edge> = fc.constantFrom(
  "none" as const,
  ...EDGE_WIDTHS,
);

const nestedTableArbitrary: fc.Arbitrary<NestedTableSpec> = fc
  .constantFrom(1, 2)
  .chain((columns) =>
    fc.record({
      rows: fc.array(
        fc.array(
          fc.record({
            // Several lines, so a page can cut inside a nested row.
            lines: fc.integer({ min: 1, max: 6 }),
            top: edgeArbitrary,
            bottom: edgeArbitrary,
          }),
          { minLength: columns, maxLength: columns },
        ),
        { minLength: 2, maxLength: 10 },
      ),
    }),
  );

const outerArbitrary: fc.Arbitrary<OuterSpec> = fc.record({
  lead: fc.option(fc.integer({ min: 1, max: 200 }), {
    nil: undefined,
    freq: 2,
  }),
  cells: fc.array(
    fc.record({
      before: fc.integer({ min: 0, max: 3 }),
      nested: nestedTableArbitrary,
      after: fc.integer({ min: 0, max: 2 }),
    }),
    { minLength: 1, maxLength: 2 },
  ),
});

const solid = (width: number): CellBorderSpec => ({
  width,
  color: "#000000",
  style: "solid",
});

const edgeSpec = (edge: Edge): CellBorderSpec | undefined =>
  edge === "none" ? undefined : solid(edge);

type PmCursor = { next: number };

/** One line of text, named by the model position its text starts at. */
const lineParagraph = (id: string, cursor: PmCursor): ParagraphBlock => {
  const start = cursor.next;
  cursor.next += PM_STRIDE;
  return {
    kind: "paragraph",
    id,
    pmStart: start,
    pmEnd: start + 4,
    runs: [{ kind: "text", text: "Ab", pmStart: start + 1, pmEnd: start + 3 }],
  };
};

const linesOf = (id: string, count: number, cursor: PmCursor) =>
  Array.from({ length: count }, (_, line) =>
    lineParagraph(`${id}-${String(line)}`, cursor),
  );

const nestedId = (column: number): string => `n${String(column)}`;

const buildNested = (
  id: string,
  { rows }: NestedTableSpec,
  width: number,
  cursor: PmCursor,
): TableBlock => {
  const columns = rows[0]?.length ?? 1;
  return {
    kind: "table",
    id,
    columnWidths: Array.from({ length: columns }, () => width / columns),
    rows: rows.map((cells, rowIndex): TableRow => ({
      id: `${id}r${String(rowIndex)}`,
      cells: cells.map((cell, column): TableCell => {
        const top = edgeSpec(cell.top);
        const bottom = edgeSpec(cell.bottom);
        const cellPath = `${id}:${String(rowIndex)}:${String(column)}`;
        return {
          id: cellPath,
          padding: { top: 0, bottom: 0, left: 1, right: 1 },
          borders: {
            ...(top ? { top } : {}),
            ...(bottom ? { bottom } : {}),
          },
          blocks: linesOf(cellPath, cell.lines, cursor),
        };
      }),
    })),
  };
};

const buildOuter = ({ lead, cells }: OuterSpec): TableBlock => {
  const cursor: PmCursor = { next: 2 };
  const width = CONTENT_WIDTH / cells.length;
  const padding = { top: 0, bottom: 0, left: 2, right: 2 };
  const leadRow: TableRow[] =
    lead === undefined
      ? []
      : [
          {
            id: "lead",
            heightRule: "exact",
            height: lead,
            cells: cells.map((_, column) => ({
              id: `lead${String(column)}`,
              padding,
              blocks: linesOf(`lead${String(column)}`, 1, cursor),
            })),
          },
        ];
  return {
    kind: "table",
    id: OUTER_ID,
    columnWidths: cells.map(() => width),
    rows: [
      ...leadRow,
      {
        id: "holder",
        cells: cells.map((cell, column): TableCell => ({
          id: `o${String(column)}`,
          padding,
          blocks: [
            ...linesOf(`o${String(column)}b`, cell.before, cursor),
            buildNested(nestedId(column), cell.nested, width - 4, cursor),
            ...linesOf(`o${String(column)}a`, cell.after, cursor),
          ],
        })),
      },
    ],
  };
};

/** Each line's id by the model position its text starts at. */
const lineIdsOf = (blocks: readonly TableCell["blocks"][number][]) => {
  const ids = new Map<number, string>();
  const visit = (block: TableCell["blocks"][number]): void => {
    if (block.kind === "paragraph") {
      const start = block.runs.at(0)?.pmStart;
      if (start !== undefined) {
        ids.set(start, String(block.id));
      }
    } else if (block.kind === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          cell.blocks.forEach(visit);
        }
      }
    }
  };
  blocks.forEach(visit);
  return ids;
};

/** A nested cell's key: its table, row and column. */
const nestedKey = (table: string, row: number, column: number): string =>
  `${table}:${String(row)}:${String(column)}`;

type DisplayCell = {
  readonly rect: DisplayRect;
  readonly primitives: readonly DisplayPrimitive[];
};

type DisplayFound = {
  readonly cells: Map<string, DisplayCell>;
  readonly lines: Map<string, DisplayRect>;
};

/**
 * The nested cells and lines a display list page paints. A clip group's
 * regions belong to the innermost region whose primitives hold it.
 */
const walkDisplay = ({
  primitives,
  regions,
  table,
  lineIds,
  found,
}: {
  readonly primitives: readonly DisplayPrimitive[];
  readonly regions: readonly DisplayHitRegion[];
  readonly table: string | undefined;
  readonly lineIds: ReadonlyMap<number, string>;
  readonly found: DisplayFound;
}): void => {
  const clipGroupsIn = (
    from: number,
    to: number,
    inner: string | undefined,
  ) => {
    for (let index = from; index < to; index++) {
      const primitive = primitives[index];
      if (primitive?.kind === "clipGroup") {
        walkDisplay({
          primitives: primitive.children,
          regions: primitive.regions,
          table: inner,
          lineIds,
          found,
        });
      }
    }
  };
  const ownedRanges = regions.map(({ from, to }) => [from, to] as const);
  for (let index = 0; index < primitives.length; index++) {
    if (!ownedRanges.some(([from, to]) => from <= index && index < to)) {
      clipGroupsIn(index, index + 1, table);
    }
  }
  for (const region of regions) {
    const inner =
      region.kind === HIT_REGION_KINDS.table
        ? (region.model?.blockId ?? table)
        : table;
    const { rowIndex, columnIndex, pmRange } = region.model ?? {};
    if (
      region.kind === HIT_REGION_KINDS.tableCell &&
      table !== undefined &&
      table !== OUTER_ID &&
      rowIndex !== undefined &&
      columnIndex !== undefined
    ) {
      found.cells.set(nestedKey(table, rowIndex, columnIndex), {
        rect: region.rect,
        primitives: primitives.slice(region.from, region.to),
      });
    }
    const id = pmRange === undefined ? undefined : lineIds.get(pmRange.start);
    if (region.kind === HIT_REGION_KINDS.line && id !== undefined) {
      found.lines.set(id, region.rect);
    }
    walkDisplay({
      primitives,
      regions: region.children,
      table: inner,
      lineIds,
      found,
    });
    const childRanges = region.children.map(({ from, to }) => [from, to]);
    for (let index = region.from; index < region.to; index++) {
      if (
        !childRanges.some(([from = 0, to = 0]) => from <= index && index < to)
      ) {
        clipGroupsIn(index, index + 1, inner);
      }
    }
  }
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

const pxOf = (value: string | undefined): number | undefined =>
  value?.endsWith("px") === true ? Number.parseFloat(value) : undefined;

const paintsCss = (border: string | undefined): boolean =>
  border !== undefined && border !== "" && border !== "none";

/** Every nested cell element a painted fragment holds, by key. */
const painterCells = (
  element: FakeElement,
  table: string | undefined = undefined,
  rowIndex: number | undefined = undefined,
  cells = new Map<string, FakeElement>(),
): Map<string, FakeElement> => {
  const ownTable = element.className.split(" ").includes(NESTED_CLASS)
    ? element.dataset["blockId"]
    : table;
  const ownRow =
    element.className === TABLE_CLASS_NAMES.row
      ? Number(element.dataset["rowIndex"])
      : rowIndex;
  const column = element.dataset["columnIndex"];
  if (
    element.className === TABLE_CLASS_NAMES.cell &&
    ownTable !== undefined &&
    ownRow !== undefined &&
    column !== undefined
  ) {
    cells.set(nestedKey(ownTable, ownRow, Number(column)), element);
  }
  for (const child of element.children) {
    painterCells(child, ownTable, ownRow, cells);
  }
  return cells;
};

const painterTopBand = (cellEl: FakeElement): number => {
  const border = cellEl.style["borderTop"];
  if (paintsCss(border)) {
    return pxOf(border?.split(" ").at(0)) ?? 0;
  }
  const padding = pxOf(cellEl.style["paddingTop"]);
  const shorthand = pxOf(cellEl.style["padding"]?.split(" ").at(0)) ?? 0;
  return padding === undefined ? 0 : padding - shorthand;
};

const painterBottomBand = (cellEl: FakeElement): number => {
  const border = cellEl.style["borderBottom"];
  return paintsCss(border) ? (pxOf(border?.split(" ").at(0)) ?? 0) : 0;
};

const edgeWidth = (edge: Edge | undefined): number =>
  edge === undefined || edge === "none" ? 0 : edge;

const specOf = (spec: OuterSpec, key: string): NestedCellSpec | undefined => {
  const [table = "", row = -1, column = -1] = key.split(":");
  const outer = spec.cells[Number(table.slice(1))];
  return outer?.nested.rows[Number(row)]?.[Number(column)];
};

type Band = { readonly top: number; readonly bottom: number };

/** What a page shows of a holding cell, below the top of its fragment. */
type HolderBand = Band & { readonly fragmentTop: number };

const NO_BAND: HolderBand = { top: 0, bottom: 0, fragmentTop: 0 };

type PaintedPage = {
  readonly pageIndex: number;
  /** What the page shows of each holding cell, by column, on the page. */
  readonly visible: readonly HolderBand[];
  /**
   * Whether the fragment above the page's cut showed each cell only its
   * whole lines (a cell line band). Nested tables do not open below one:
   * see `NESTED_ROW_AFTER_LINE_BAND`.
   */
  readonly afterLineBand: boolean;
  readonly displayed: Map<string, DisplayCell>;
  readonly painted: Map<string, FakeElement>;
  readonly lines: Map<string, DisplayRect>;
};

/**
 * What a page shows of each cell of the holding row, by column, on the page:
 * a fragment shows `[topClip, bottomClip)` of the row, and a cut through a
 * cell's line narrows each cell to the band of the lines it shows.
 */
const holderBands = (
  spec: OuterSpec,
  fragments: readonly TableFragment[],
): HolderBand[] => {
  const holder = spec.lead === undefined ? 0 : 1;
  return spec.cells.map((_, column) => {
    for (const fragment of fragments) {
      if (holder < fragment.fromRow || holder >= fragment.toRow) {
        continue;
      }
      const clipTop = fragment.topClip ?? 0;
      const rowTop =
        fragment.y -
        clipTop +
        (holder === fragment.fromRow ? 0 : (spec.lead ?? 0));
      const cellBand =
        fragment.cellLineBand?.rows[holder - fragment.fromRow]?.[column];
      const fragmentBottom = fragment.y + fragment.height;
      return cellBand === undefined
        ? { top: fragment.y, bottom: fragmentBottom, fragmentTop: fragment.y }
        : {
            top: Math.max(fragment.y, rowTop + cellBand.top),
            bottom: Math.min(fragmentBottom, rowTop + cellBand.bottom),
            fragmentTop: fragment.y,
          };
    }
    return NO_BAND;
  });
};

/** Which holding cell a line or nested cell id sits in. */
const columnOf = (id: string): number =>
  Number(id.slice(1).split(/[:a-z-]/)[0]);

const within = (band: Band, top: number, bottom: number): boolean =>
  top >= band.top - EPSILON && bottom <= band.bottom + EPSILON;

/** Lays the table out and paints every page it spans in both painters. */
const paintedPages = (
  spec: OuterSpec,
  check: (page: PaintedPage) => void,
): void => {
  withFakeTextMeasure(
    () => {
      const table = buildOuter(spec);
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table]),
        CONTENT_WIDTH,
        NO_FIELD_VALUES,
      );
      const blocks = resolveEffectiveParagraphSpacingTree([table]);
      const measure = measures.at(0);
      const placed = blocks.at(0);
      if (measure?.kind !== "table" || placed?.kind !== "table") {
        throw new Error("Expected the table and its measure");
      }
      const layout = layoutDocument(blocks, measures, PAGE);
      const list = buildDisplayList({
        layout,
        blockLookup: new Map([[OUTER_ID, { block: placed, measure }]]),
      });
      const lineIds = lineIdsOf([placed]);
      let afterLineBand = false;
      layout.pages.forEach((layoutPage, pageIndex) => {
        const fragments = layoutPage.fragments.filter(
          (fragment): fragment is TableFragment => fragment.kind === "table",
        );
        const page = list.pages[pageIndex];
        if (!page || fragments.length === 0) {
          return;
        }
        const painted = new Map<string, FakeElement>();
        for (const fragment of fragments) {
          const tableEl = renderTableFragment(
            fragment,
            placed,
            measure,
            { ...testPageFields(), section: "body" },
            { document: fakeDocument },
            // SAFETY: the painter built this element through `fakeDocument`.
          ) as unknown as FakeElement;
          for (const [key, cellEl] of painterCells(tableEl)) {
            painted.set(key, cellEl);
          }
        }
        const found: DisplayFound = { cells: new Map(), lines: new Map() };
        walkDisplay({
          primitives: page.primitives,
          regions: page.regions,
          table: undefined,
          lineIds,
          found,
        });
        check({
          pageIndex,
          visible: holderBands(spec, fragments),
          afterLineBand,
          displayed: found.cells,
          painted,
          lines: found.lines,
        });
        afterLineBand = fragments.at(-1)?.cellLineBand !== undefined;
      });
    },
    { charWidth: fixedCharWidth(5) },
  );
};

/**
 * Every nested edge a page shows is painted exactly once, at the width the
 * cells meeting there declare, and a nested cell whose top the page shows
 * places its first line below the band it paints there. With nothing of its
 * table above it on the page, a cell paints its own top.
 */
const checkNestedEdges = (spec: OuterSpec, page: PaintedPage): void => {
  const { pageIndex, visible, displayed, painted, lines } = page;
  const at = `page ${String(pageIndex)}`;
  for (const [key, lower] of displayed) {
    const band = visible[columnOf(key)] ?? NO_BAND;
    if (
      lower.rect.yPx < band.top - EPSILON ||
      lower.rect.yPx >= band.bottom - EPSILON
    ) {
      continue;
    }
    const [table = "", row = -1, column = -1] = key.split(":");
    const lowerEl =
      painted.get(key) ??
      panic(`${at}: nested cell ${key} is not painted by the page painter`);
    const lowerTop = edgeWidth(specOf(spec, key)?.top);
    const upperKey = nestedKey(table, Number(row) - 1, Number(column));
    const upper = displayed.get(upperKey);
    const upperEnd =
      upper === undefined ? undefined : upper.rect.yPx + upper.rect.heightPx;
    const abuts =
      upperEnd !== undefined && Math.abs(upperEnd - lower.rect.yPx) <= EPSILON;
    const sharesEdge = abuts && upperEnd > band.top + EPSILON;
    if (!sharesEdge && Number(row) > 0) {
      if (page.afterLineBand) {
        continue;
      }
      // The page's own cell line band clips the holding cell to its whole
      // lines, cutting away the edge of the row above where it lies between
      // the fragment's top and the cell's first shown line.
      if (
        abuts &&
        band.top > band.fragmentTop + EPSILON &&
        upperEnd > band.fragmentTop + EPSILON
      ) {
        continue;
      }
    }
    const upperBottom = sharesEdge
      ? edgeWidth(specOf(spec, upperKey)?.bottom)
      : 0;
    // A shared edge belongs to the upper cell's bottom when it declares one.
    const ownTop = sharesEdge && upperBottom > 0 ? 0 : lowerTop;
    const strokes = (bottom: number, top: number) =>
      [bottom, top].filter((width) => width > EPSILON);
    for (const [painter, bottom, top] of [
      [
        "the display list",
        sharesEdge && upper ? displayBottomBand(upper) : 0,
        displayTopBand(lower),
      ],
      [
        "the page painter",
        sharesEdge ? painterBottomBand(painted.get(upperKey) ?? lowerEl) : 0,
        painterTopBand(lowerEl),
      ],
    ] as const) {
      const expected = sharesEdge && upperBottom > 0 ? upperBottom : lowerTop;
      const marks = strokes(bottom, top);
      if (
        expected === 0
          ? marks.length > 0
          : marks.length !== 1 || Math.abs((marks[0] ?? 0) - expected) > EPSILON
      ) {
        throw new Error(
          `${at}: the top edge of nested cell ${key} declares ${String(expected)} px; ${painter} paints ${String(bottom)} below the cell above and ${String(top)} above it`,
        );
      }
    }
    const firstLine = lines.get(`${key}-0`);
    if (firstLine === undefined) {
      throw new Error(`${at}: nested cell ${key} paints no first line`);
    }
    // A cut between the cell's top and its first line shows the line later.
    if (!within(band, firstLine.yPx, firstLine.yPx + firstLine.heightPx)) {
      continue;
    }
    const reserved = firstLine.yPx - lower.rect.yPx;
    if (Math.abs(reserved - ownTop) > EPSILON) {
      throw new Error(
        `${at}: nested cell ${key} paints a ${String(ownTop)} px top, its first line sits ${reserved.toFixed(3)} below its top`,
      );
    }
  }
};

/**
 * Every line, nested or not, is painted whole on exactly one page, and a
 * later page keeps every line an earlier one showed where it was in its
 * nested cell.
 */
const checkLinesOnce = (spec: OuterSpec): void => {
  const shownCount = new Map<string, number>();
  const shownAt = new Map<string, number>();
  paintedPages(spec, (page) => {
    const { pageIndex, visible, displayed, lines } = page;
    for (const [id, rect] of lines) {
      if (id.startsWith("lead")) {
        continue;
      }
      const whole = within(
        visible[columnOf(id)] ?? NO_BAND,
        rect.yPx,
        rect.yPx + rect.heightPx,
      );
      const key = id.slice(0, id.lastIndexOf("-"));
      const cell = displayed.get(key);
      if (cell !== undefined) {
        const offset = rect.yPx - cell.rect.yPx;
        const shown = shownAt.get(id);
        if (shown !== undefined && Math.abs(offset - shown) > EPSILON) {
          throw new Error(
            `page ${String(pageIndex)}: line ${id}, shown ${shown.toFixed(3)} into its nested cell, lies ${offset.toFixed(3)} into it`,
          );
        }
        if (whole && shown === undefined) {
          shownAt.set(id, offset);
        }
      }
      if (whole) {
        shownCount.set(id, (shownCount.get(id) ?? 0) + 1);
      }
    }
  });
  for (const id of lineIdsOf([buildOuter(spec)]).values()) {
    if (id.startsWith("lead")) {
      continue;
    }
    const count = shownCount.get(id) ?? 0;
    if (count !== 1) {
      throw new Error(`line ${id} is painted whole on ${String(count)} pages`);
    }
  }
};

/**
 * In each holding cell, every line of the nested table lies below the lines
 * before it and above the lines after it, whatever the opening grew it by.
 */
const checkFlowOrder = (spec: OuterSpec, { pageIndex, lines }: PaintedPage) => {
  spec.cells.forEach((_, column) => {
    const spans = (prefix: string) =>
      [...lines]
        .filter(([id]) => id.startsWith(prefix))
        .map(([, rect]) => ({
          top: rect.yPx,
          bottom: rect.yPx + rect.heightPx,
        }));
    const order = [
      `o${String(column)}b-`,
      `${nestedId(column)}:`,
      `o${String(column)}a-`,
    ];
    for (let index = 1; index < order.length; index++) {
      const above = spans(order[index - 1] ?? "");
      const below = spans(order[index] ?? "");
      const lowest = Math.max(...above.map(({ bottom }) => bottom));
      const highest = Math.min(...below.map(({ top }) => top));
      if (lowest > highest + EPSILON) {
        throw new Error(
          `page ${String(pageIndex)}: in holding cell ${String(column)}, a line of ${order[index - 1] ?? ""} ends at ${lowest.toFixed(3)}, below a line of ${order[index] ?? ""} starting at ${highest.toFixed(3)}`,
        );
      }
    }
  });
};

const checkNestedLaw = (spec: OuterSpec): void => {
  paintedPages(spec, (page) => {
    checkNestedEdges(spec, page);
    checkFlowOrder(spec, page);
  });
  checkLinesOnce(spec);
};

/**
 * A nested row whose cells declare a thin top under a thick bottom: the
 * thick bottom owns the edge where the rows meet, and a continuation that
 * opens at the lower row paints, and keeps room for, its own thin top.
 */
const OPENS_UNDER_THICK_BOTTOM: OuterSpec = {
  lead: undefined,
  cells: [
    {
      before: 0,
      after: 0,
      nested: {
        rows: Array.from({ length: 24 }, () => [
          { lines: 1, top: 1 as const, bottom: 3 as const },
        ]),
      },
    },
  ],
};

/**
 * Side by side nested cells whose lines no common boundary separates, so a
 * page cuts through one of them and shows each cell only its whole lines.
 * The nested row the next page resumes at opens no fragment there: its own
 * top is not painted. Opening it moves its cells apart and regroups the
 * line ranges a cell line band reads, losing lines; excluded from the law
 * until each cell keeps its own shown threshold.
 */
const NESTED_ROW_AFTER_LINE_BAND: OuterSpec = {
  lead: undefined,
  cells: [
    {
      before: 0,
      after: 2,
      nested: {
        rows: [
          [{ lines: 1, top: "none", bottom: 3 }],
          [{ lines: 4, top: "none", bottom: "none" }],
          [{ lines: 4, top: "none", bottom: "none" }],
        ],
      },
    },
    {
      before: 1,
      after: 0,
      nested: {
        rows: [
          [
            { lines: 1, top: "none", bottom: "none" },
            { lines: 6, top: "none", bottom: "none" },
          ],
          [
            { lines: 1, top: "none", bottom: 3 },
            { lines: 4, top: "none", bottom: "none" },
          ],
          [
            { lines: 6, top: 1, bottom: "none" },
            { lines: 5, top: 1, bottom: "none" },
          ],
          [
            { lines: 1, top: "none", bottom: "none" },
            { lines: 1, top: "none", bottom: "none" },
          ],
          [
            { lines: 1, top: "none", bottom: "none" },
            { lines: 1, top: "none", bottom: "none" },
          ],
        ],
      },
    },
  ],
};

/** The law with nothing excluded after a cell line band. */
const checkNestedLawAfterLineBand = (spec: OuterSpec): void => {
  paintedPages(spec, (page) => {
    checkNestedEdges(spec, { ...page, afterLineBand: false });
  });
};

describe("nested table opening", () => {
  test("the edge law excludes the nested row the failing case resumes at", () => {
    checkNestedLaw(NESTED_ROW_AFTER_LINE_BAND);
  });

  test.failing(
    "a nested row a page resumes at after a cell line band paints its own top",
    () => {
      checkNestedLawAfterLineBand(NESTED_ROW_AFTER_LINE_BAND);
    },
  );

  test(
    "a nested cell a continuation opens paints its own top and is placed below it",
    () => {
      checkNestedLaw(OPENS_UNDER_THICK_BOTTOM);
    },
    propertyTestTimeout(10_000),
  );

  test(
    "every nested edge a page shows is painted once and keeps its band, and every line is shown once where it stays",
    () => {
      assertProperty(
        fc.property(outerArbitrary, (spec) => {
          checkNestedLaw(spec);
        }),
        { numRuns: 200, id: "nested table opening edge law" },
      );
    },
    propertyTestTimeout(60_000),
  );
});
