/**
 * The top edge a table cell paints is the band its content is placed below,
 * on every page a table spans: both painters stroke the band the reservation
 * keeps, wherever a page opens the table (a continuation, a row split across
 * pages, a band that starts with a hidden row) and whatever owns the shared
 * edge.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { clickToPosition } from "../layout-bridge/engine/clickToPosition";
import { getPageTop, hitTestTableCell } from "../layout-bridge/engine/hitTest";
import {
  type SelectionRect,
  selectionToRects,
} from "../layout-bridge/engine/selectionRects";
import { layoutDocument } from "../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import type {
  TableCellOpening,
  TableGapAnchor,
} from "../layout-engine/measure/measureTypes";
import { tableRowsShowingHiddenMergeStarts } from "../layout-engine/measure/tableCellGrid";
import {
  NO_NESTED_OPENINGS,
  tableFragmentMeasure,
  tableRowsHeight,
} from "../layout-engine/measure/tableFragmentRows";
import {
  intersectBands,
  type VisibleBand,
} from "../layout-engine/measure/tableVisibleBand";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  CellBorderSpec,
  MeasuredLine,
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
const BODY_HEIGHT = PAGE.pageSize.h - PAGE.margins.top - PAGE.margins.bottom;
/** About a line's height in the fake text measure, to aim a cut. */
const APPROX_LINE_HEIGHT = 17;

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
  /**
   * A picture floating as wide as the cell, anchored at a line, that the
   * lines after it wrap below.
   */
  readonly float?:
    | {
        readonly line: number;
        readonly height: number;
        /** How far below its paragraph's top the picture sits. */
        readonly offset: number;
      }
    | undefined;
  /** The first line that continues the paragraph before, after a break. */
  readonly joinedFrom?: number | undefined;
};

type RowSpec = {
  readonly hidden: boolean;
  readonly cantSplit: boolean;
  readonly cells: readonly CellSpec[];
  /** A `w:hRule="exact"` height in pixels; content-sized when absent. */
  readonly exact?: number | undefined;
};

type TableSpec = {
  readonly nested?: "cell" | "row";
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
  float: fc.option(
    fc.record({
      line: fc.integer({ min: 0, max: 8 }),
      height: fc.integer({ min: 8, max: 60 }),
      offset: fc.integer({ min: 0, max: 40 }),
    }),
    { nil: undefined, freq: 6 },
  ),
  joinedFrom: fc.option(fc.integer({ min: 1, max: 6 }), {
    nil: undefined,
    freq: 3,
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
    // From heights an edge band fills, which an opening may drop to nothing.
    exact: fc.option(fc.integer({ min: 1, max: 120 }), {
      nil: undefined,
      freq: 6,
    }),
  });

const anyTableArbitrary: fc.Arbitrary<TableSpec> = fc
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

const plain = (lines: number, edges: Partial<CellSpec> = {}): CellSpec => ({
  lines,
  rowSpan: 1,
  top: 1,
  bottom: 1,
  ...edges,
});

/**
 * A band a page cuts: a cell merged over two rows, beside a cell whose
 * bottom edge the row between them keeps and one that opens the second row,
 * below an exact row that moves the cut through the band. Where a later
 * slice starts at the second row, that cell reserves its own top edge, and
 * the merged cell crossing the cut grows.
 */
const splitBandArbitrary: fc.Arbitrary<TableSpec> = fc
  .record({
    cutInto: fc.integer({ min: -4, max: 28 }),
    hinted: fc.boolean(),
    // One paragraph, so its unshown lines take line gaps, or short enough
    // that a page shows all of it.
    merged: fc.oneof(
      cellArbitrary.map((cell) => ({ ...cell, joinedFrom: 1 })),
      cellArbitrary.map((cell) => ({
        ...cell,
        lines: Math.min(cell.lines, 2),
      })),
      cellArbitrary,
    ),
    beside: cellArbitrary.map((cell) => ({
      ...cell,
      lines: Math.min(cell.lines, 10),
    })),
    below: cellArbitrary,
    besideBottom: fc.constantFrom(...EDGE_WIDTHS),
    belowTop: edgeArbitrary,
    after: fc.array(rowArbitrary(2), { maxLength: 2 }),
    reserves: fc.option(
      fc.array(fc.integer({ min: 0, max: 90 }), { maxLength: 4 }),
      { nil: undefined, freq: 3 },
    ),
  })
  .map(
    ({
      cutInto,
      hinted,
      merged,
      beside,
      besideBottom,
      below,
      belowTop,
      after,
      reserves,
    }) => ({
      columns: 2 as const,
      header: false,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          // About `cutInto` below the second row's top, as the page ends.
          exact: Math.max(
            1,
            Math.round(
              BODY_HEIGHT -
                (reserves?.[0] ?? 0) -
                Math.max(beside.lines, 1) * APPROX_LINE_HEIGHT -
                cutInto,
            ),
          ),
          cells: [plain(1), plain(1)],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [
            { ...merged, rowSpan: 2 as const },
            { ...beside, rowSpan: 1 as const, bottom: besideBottom },
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          // The merged cell covers the first column.
          cells: [
            plain(1),
            {
              ...below,
              rowSpan: 1 as const,
              top: belowTop,
              ...(hinted ? { hintLine: 0 } : {}),
            },
          ],
        },
        ...after,
      ],
      reserves,
    }),
  );

const tableArbitrary: fc.Arbitrary<TableSpec> = fc.oneof(
  { arbitrary: anyTableArbitrary, weight: 2 },
  { arbitrary: splitBandArbitrary, weight: 1 },
);

/** The height `fixedCharWidth` text measures each line of a cell at. */
const LINE_HEIGHT = 16.865234375;

/**
 * An exact row whose lines run past it by under half a pixel, right above a
 * row with a line of its own: measurement rounding to a painter, yet the
 * overrun lies over the row below.
 */
const slightOverrunArbitrary: fc.Arbitrary<TableSpec> = fc
  .record({
    lines: fc.constantFrom(
      ...Array.from({ length: 12 }, (_, index) => index + 1).filter((lines) => {
        const overrun = (lines * LINE_HEIGHT) % 1;
        return overrun > 10 * EPSILON && overrun < 0.5;
      }),
    ),
    belowExact: fc.option(fc.integer({ min: 1, max: 40 }), { nil: undefined }),
    belowLines: fc.integer({ min: 1, max: 4 }),
    after: fc.array(rowArbitrary(1), { maxLength: 2 }),
  })
  .map(({ lines, belowExact, belowLines, after }) => ({
    columns: 1 as const,
    header: false,
    rows: [
      {
        hidden: false,
        cantSplit: false,
        exact: Math.floor(lines * LINE_HEIGHT),
        cells: [plain(lines, { top: "none", bottom: "none" })],
      },
      {
        hidden: false,
        cantSplit: false,
        exact: belowExact,
        cells: [plain(belowLines, { top: "none", bottom: "none" })],
      },
      ...after,
    ],
  }));

const solid = (width: number): CellBorderSpec => ({
  width,
  color: "#000000",
  style: "solid",
});

const edgeSpec = (edge: Edge): CellBorderSpec | undefined =>
  edge === "none" ? undefined : solid(edge);

type PmCursor = { next: number };

/** Where a cell's line sits: its paragraph's index and its line in it. */
const lineSlot = (
  { joinedFrom }: CellSpec,
  line: number,
): { readonly block: number; readonly line: number } =>
  joinedFrom !== undefined && line >= joinedFrom
    ? { block: joinedFrom - 1, line: line - joinedFrom + 1 }
    : { block: line, line: 0 };

/** EMUs in a CSS pixel, the unit an anchor's offset is in. */
const EMU_PER_PX = 9525;

const floatingPicture = ({
  width,
  height,
  offset,
  pmStart,
}: {
  readonly width: number;
  readonly height: number;
  readonly offset: number;
  readonly pmStart: number;
}) =>
  ({
    kind: "image",
    src: "picture.png",
    width,
    height,
    wrapType: "square",
    displayMode: "float",
    distTop: 0,
    distBottom: 0,
    distLeft: 0,
    distRight: 0,
    position: {
      horizontal: { relativeTo: "column", posOffset: 0 },
      vertical: { relativeTo: "paragraph", posOffset: offset * EMU_PER_PX },
    },
    pmStart,
    pmEnd: pmStart + 1,
  }) as const satisfies ParagraphBlock["runs"][number];

/**
 * A cell's paragraphs, one line each, except that the lines from
 * `joinedFrom` on continue the paragraph before after line breaks; an empty
 * cell holds one empty paragraph. Each line's text starts at its own model
 * position, which names it.
 */
const lineBlocks = ({
  id,
  cell,
  cursor,
  width,
}: {
  readonly id: string;
  readonly cell: CellSpec;
  readonly cursor: PmCursor;
  /** The cell's content width, which a floating picture fills. */
  readonly width: number;
}): ParagraphBlock[] => {
  const { lines, hintLine, float } = cell;
  const base = cursor.next;
  cursor.next += PM_STRIDE * Math.max(lines, 1);
  if (lines === 0) {
    return [
      {
        kind: "paragraph",
        id: `${id}-0`,
        pmStart: base,
        pmEnd: base + 2,
        runs: [],
      },
    ];
  }
  const paragraphs: { first: number; last: number }[] = [];
  for (let line = 0; line < lines; line++) {
    const slot = lineSlot(cell, line);
    const paragraph = paragraphs[slot.block];
    if (paragraph === undefined) {
      paragraphs.push({ first: line, last: line });
    } else {
      paragraph.last = line;
    }
  }
  return paragraphs.map(({ first, last }) => {
    const pmStart = base + first * PM_STRIDE;
    const runs: ParagraphBlock["runs"] = [];
    for (let line = first; line <= last; line++) {
      const start = base + line * PM_STRIDE;
      if (line > first) {
        runs.push({ kind: "lineBreak", pmStart: start, pmEnd: start + 1 });
      }
      runs.push({
        kind: "text",
        text: "Ab",
        pmStart: start + 1,
        pmEnd: start + 3,
      });
      if (float?.line === line) {
        runs.push(
          floatingPicture({
            width,
            height: float.height,
            offset: float.offset,
            pmStart: start + 3,
          }),
        );
      }
    }
    const paragraph: ParagraphBlock = {
      kind: "paragraph",
      id: `${id}-${String(first)}`,
      pmStart,
      pmEnd: base + last * PM_STRIDE + 4,
      runs,
    };
    if (first === hintLine) {
      paragraph.attrs = { renderedPageBreakBefore: true };
    }
    return paragraph;
  });
};

/** Each line's id by the model position its text starts at. */
const lineIdsOf = (table: TableBlock): Map<number, string> => {
  const ids = new Map<number, string>();
  for (const row of table.rows) {
    for (const cell of row.cells) {
      let line = 0;
      for (const block of cell.blocks) {
        if (block.kind === "table") {
          for (const [start, id] of lineIdsOf(block)) ids.set(start, id);
        }
        if (block.kind !== "paragraph") {
          continue;
        }
        const texts = block.runs.filter((run) => run.kind === "text");
        const starts =
          texts.length === 0
            ? [(block.pmStart ?? 0) + 1]
            : texts.map((run) => run.pmStart ?? 0);
        for (const start of starts) {
          ids.set(start, `${String(cell.id)}-${String(line)}`);
          line += 1;
        }
      }
    }
  }
  return ids;
};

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
          blocks: lineBlocks({
            id,
            cell,
            cursor,
            width: CONTENT_WIDTH / columns - 4,
          }),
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
    rows: tableRowsShowingHiddenMergeStarts(tableRows, columns),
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

/** Every block region a page holds, cut to the clip groups around it. */
const shownBlockBands = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  clip: VisibleBand | undefined = undefined,
  found = new Map<string, VisibleBand>(),
): Map<string, VisibleBand> => {
  for (const region of regions) {
    const blockId = region.model?.blockId;
    if (blockId !== undefined && !found.has(blockId)) {
      const band = {
        top: region.rect.yPx,
        bottom: region.rect.yPx + region.rect.heightPx,
      };
      found.set(blockId, clip ? intersectBands(band, clip) : band);
    }
    shownBlockBands([], region.children, clip, found);
  }
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      const own = {
        top: primitive.rect.yPx,
        bottom: primitive.rect.yPx + primitive.rect.heightPx,
      };
      shownBlockBands(
        primitive.children,
        primitive.regions,
        clip ? intersectBands(own, clip) : own,
        found,
      );
    }
  }
  return found;
};

/** Every line region a page paints, by the id of the line it holds. */
const lineRegions = ({
  primitives,
  regions,
  lineIds,
  found = new Map<string, DisplayRect>(),
}: {
  readonly primitives: readonly DisplayPrimitive[];
  readonly regions: readonly DisplayHitRegion[];
  readonly lineIds: ReadonlyMap<number, string>;
  readonly found?: Map<string, DisplayRect>;
}): Map<string, DisplayRect> => {
  for (const region of regions) {
    const start = region.model?.pmRange?.start;
    const id = start === undefined ? undefined : lineIds.get(start);
    if (
      (region.kind === HIT_REGION_KINDS.line ||
        region.kind === HIT_REGION_KINDS.emptyRun) &&
      id !== undefined &&
      !found.has(id)
    ) {
      found.set(id, region.rect);
    }
    lineRegions({ primitives, regions: region.children, lineIds, found });
  }
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      lineRegions({
        primitives: primitive.children,
        regions: primitive.regions,
        lineIds,
        found,
      });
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
  /** Each block's part the page shows, inside its clip groups. */
  readonly shownLines: Map<string, VisibleBand>;
  /** The page's selection box of the line whose text starts at `pmStart`. */
  /** What selecting a line paints on this page, in page coordinates. */
  readonly selectLine: (
    pmStart: number,
  ) => readonly Pick<SelectionRect, "y" | "height">[];
  /** The display list's regions, primitives and clip groups. */
  readonly regions: readonly DisplayHitRegion[];
  readonly primitives: readonly DisplayPrimitive[];
  /** The page painter's table element for each fragment. */
  readonly painterTables: readonly {
    readonly fragment: TableFragment;
    readonly element: FakeElement;
  }[];
  /** The model position the geometry hit test maps a page point to. */
  readonly click: (point: { x: number; y: number }) => number | null;
};

/** The table a spec describes, measured and laid out on pages. */
const layOutTable = (spec: TableSpec) => {
  const inner = buildTable(spec);
  const table: TableBlock =
    spec.nested === "row"
      ? {
          kind: "table",
          id: "t",
          columnWidths: [CONTENT_WIDTH],
          rows: [
            {
              id: "wrapper",
              cells: [
                {
                  id: "holder",
                  padding: { top: 0, bottom: 0, left: 0, right: 0 },
                  blocks: [{ ...inner, id: "inner" }],
                },
              ],
            },
          ],
        }
      : inner;
  if (spec.nested === "cell") {
    const cell = table.rows[0]?.cells[0] ?? panic("missing holder");
    cell.blocks = [
      {
        kind: "table",
        id: "inner",
        columnWidths: [CONTENT_WIDTH / 2 - 4],
        rows: [
          {
            id: "inside",
            cells: [
              {
                id: "nested",
                blocks: cell.blocks,
                padding: { top: 0, bottom: 0, left: 0, right: 0 },
              },
            ],
          },
        ],
      },
    ];
  }
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree([table]),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  const measure = measures.at(0);
  const blocks = resolveEffectiveParagraphSpacingTree([table]);
  const placedTable = blocks.at(0);
  if (measure?.kind !== "table" || placedTable?.kind !== "table") {
    throw new Error("Expected the table and its measure");
  }
  return {
    placedTable,
    measure,
    blocks,
    measures,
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
 * Each merge a hidden row starts, by the key of the first shown row it
 * covers: the table shows it from there, over the rest of its span.
 */
const shownMergeStarts = ({
  columns,
  rows,
}: TableSpec): Map<
  string,
  { readonly id: string; readonly cell: CellSpec }
> => {
  const coveredUntil = Array.from({ length: columns }, () => 0);
  const moved = new Map<string, { id: string; cell: CellSpec }>();
  for (const [rowIndex, spec] of rows.entries()) {
    for (const [columnIndex, cell] of spec.cells.entries()) {
      if ((coveredUntil[columnIndex] ?? 0) > rowIndex) {
        continue;
      }
      const rowSpan = Math.min(cell.rowSpan, rows.length - rowIndex);
      coveredUntil[columnIndex] = rowIndex + rowSpan;
      const shownRow = spec.hidden
        ? rows.findIndex(
            (covered, index) =>
              index > rowIndex && index < rowIndex + rowSpan && !covered.hidden,
          )
        : -1;
      if (shownRow !== -1) {
        moved.set(cellKey(shownRow, columnIndex), {
          id: cellId(rowIndex, columnIndex),
          // A spec merges two rows at most, so the shown part is one row.
          cell: { ...cell, rowSpan: 1 },
        });
      }
    }
  }
  return moved;
};

/** Lays the table out and paints every page it spans in both painters. */
const paintedPages = (spec: TableSpec, check: (page: PaintedPage) => void) => {
  withFakeTextMeasure(
    () => {
      const { placedTable, measure, blocks, measures, layout } =
        layOutTable(spec);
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
        const painterTables: {
          fragment: TableFragment;
          element: FakeElement;
        }[] = [];
        for (const fragment of fragments) {
          const tableEl = renderTableFragment(
            fragment,
            placedTable,
            measure,
            { ...testPageFields(), section: "body" },
            { document: fakeDocument },
            // SAFETY: the painter built this element through `fakeDocument`.
          ) as unknown as FakeElement;
          painterTables.push({ fragment, element: tableEl });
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
          shownLines: shownBlockBands(page.primitives, page.regions),
          lines: lineRegions({
            primitives: page.primitives,
            regions: page.regions,
            lineIds: lineIdsOf(placedTable),
          }),
          selectLine: (pmStart) =>
            selectionToRects(layout, blocks, measures, pmStart, pmStart + 2, [
              pageIndex,
            ]).map(({ y, height }) => ({
              y: y - getPageTop(layout, pageIndex),
              height,
            })),
          regions: page.regions,
          primitives: page.primitives,
          painterTables,
          click: (point) =>
            clickToPosition(
              null,
              hitTestTableCell(
                { pageIndex, page: layoutPage, pageY: point.y },
                blocks,
                measures,
                point,
              ),
            ),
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
    const firstLine = lines.get(`${keyCellId(page.spec, key)}-0`);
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
    // Below the band, a picture floating over the cell's top pushes the
    // line down by a skip of its own.
    const reserved =
      firstLine.yPx -
      (measuredLine(page, { key, line: 0 })?.floatSkipBefore ?? 0) -
      cell.rect.yPx;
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
  return (
    shownMergeStarts(spec).get(key)?.cell ??
    spec.rows[rowIndex ?? -1]?.cells[columnIndex ?? -1]
  );
};

/** The id of the cell a table shows at `key`. */
const keyCellId = (spec: TableSpec, key: string): string => {
  const [rowIndex = -1, columnIndex = -1] = key.split(":").map(Number);
  return shownMergeStarts(spec).get(key)?.id ?? cellId(rowIndex, columnIndex);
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
 * At an opening, with nothing of the table above, the cell's own top. A
 * repeated header stops at its own rows, so a header cell that spans on into
 * a shown body row shows no bottom.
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
    const upperSpec = specCell(spec, upperKey);
    const upperRow = Number(upperKey.split(":")[0]);
    const headerRowCount = page.firstFragment.headerRowCount ?? 0;
    const cutByHeader =
      upperRow < headerRowCount &&
      spec.rows
        .slice(headerRowCount, upperRow + (upperSpec?.rowSpan ?? 1))
        .some(({ hidden }) => !hidden);
    const upperBottom = cutByHeader ? 0 : edgeWidth(upperSpec?.bottom);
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

/** A cell's line as the table measured it. */
const measuredLine = (
  page: PaintedPage,
  { key, line }: { key: string; line: number },
): MeasuredLine | undefined => {
  const [rowIndex = -1, column = -1] = key.split(":").map(Number);
  const cellIndex = rowCellColumns(page.spec, rowIndex).indexOf(column);
  const cell = specCell(page.spec, key);
  const slot =
    cell === undefined ? { block: line, line: 0 } : lineSlot(cell, line);
  const measured =
    page.measure.rows[rowIndex]?.cells[cellIndex]?.blocks[slot.block];
  return measured?.kind === "paragraph" ? measured.lines[slot.line] : undefined;
};

/**
 * A line region starts below any float skip. When an exact row clips its
 * bottom, subtracting the full measured height would move its top as well.
 */
const lineBox = ({ yPx, heightPx }: DisplayRect): VisibleBand => ({
  top: yPx,
  bottom: yPx + heightPx,
});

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
  const lineStarts = new Map(
    [...lineIdsOf(buildTable(spec))].map(([start, id]) => [id, start]),
  );
  /** Each shown line's place in its cell, where a page first shows it. */
  const shownAt = new Map<string, number>();
  paintedPages(spec, (page) => {
    const { pageIndex, displayed, lines } = page;
    for (const [key, cell] of displayed) {
      const [rowIndex = -1] = key.split(":").map(Number);
      if (spec.header && rowIndex === 0) {
        continue;
      }
      for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
        const id = `${keyCellId(spec, key)}-${String(line)}`;
        const rect = lines.get(id);
        if (!rect) {
          continue;
        }
        const box = lineBox(rect);
        // An exact-height row's box may clip the line, selection with it.
        if (showsLine(page, box) && !spansExactRow(spec, key)) {
          const selected = page.selectLine(lineStarts.get(id) ?? -1).at(0);
          if (
            selected === undefined ||
            Math.abs(selected.y - box.top) > EPSILON ||
            Math.abs(selected.y + selected.height - box.bottom) > EPSILON
          ) {
            throw new Error(
              `page ${String(pageIndex)}: line ${id} spans ${box.top.toFixed(3)} to ${box.bottom.toFixed(3)}, selection highlights ${selected === undefined ? "none" : `${selected.y.toFixed(3)} to ${(selected.y + selected.height).toFixed(3)}`}`,
            );
          }
        }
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
        (_, columnIndex) =>
          keyCellId(spec, cellKey(rowIndex, columnIndex)) === cell.id,
      );
      const key = cellKey(rowIndex, column ?? -1);
      if (spansExactRow(spec, key)) {
        continue;
      }
      const shown = specCell(spec, key)?.lines ?? 0;
      for (let line = 0; line < shown; line++) {
        const id = `${String(cell.id)}-${String(line)}`;
        const count = painted.get(id) ?? 0;
        if (count !== 1) {
          throw new Error(`line ${id} is painted on ${String(count)} pages`);
        }
      }
    }
  }
};

type GapPick = {
  /** Which cell of the page's first fragment, modulo how many it shows. */
  readonly cell: number;
  /** Which of its lines the gap sits before, modulo how many it holds. */
  readonly line: number;
  /** Or after all of them. */
  readonly atEnd: boolean;
  readonly by: number;
};

const gapPickArbitrary: fc.Arbitrary<GapPick> = fc.record({
  cell: fc.nat(),
  line: fc.nat(),
  atEnd: fc.boolean(),
  by: fc.integer({ min: 1, max: 30 }),
});

/**
 * Readers agree on a cell's lines under any gap an opening inserts, however
 * rarely a layout makes it: the display list stacks the placed measure, and
 * selection measures each paragraph again around the cell's floats, so the
 * gap has to reach both. The gap goes into each page's first fragment;
 * every line the page shows ends where selection ends it.
 */
const checkGappedReaders = ([spec, pick]: readonly [TableSpec, GapPick]) => {
  withFakeTextMeasure(
    () => {
      const { placedTable, measure, blocks, measures, layout } =
        layOutTable(spec);
      const lineIds = lineIdsOf(placedTable);
      const gappedFragments = new Map<number, TableFragment>();
      const pages = layout.pages.map((page, pageIndex) => {
        // A fragment of whole rows: no clip that the rows' new heights
        // would have to move.
        const index = page.fragments.findIndex(
          (fragment) =>
            fragment.kind === "table" &&
            fragment.topClip === undefined &&
            fragment.bottomClip === undefined &&
            fragment.cellBands === undefined,
        );
        const fragment = page.fragments[index];
        if (fragment?.kind !== "table") {
          return page;
        }
        const cells = [];
        for (let r = fragment.fromRow; r < fragment.toRow; r++) {
          if (!spec.rows[r]?.hidden && !(spec.header && r === 0)) {
            for (const column of rowCellColumns(spec, r)) {
              cells.push({ rowIndex: r, column });
            }
          }
        }
        const target = cells.at(pick.cell % Math.max(cells.length, 1));
        const cell =
          target && specCell(spec, cellKey(target.rowIndex, target.column));
        if (!target || !cell) {
          return page;
        }
        const line = pick.line % Math.max(cell.lines, 1);
        const slot = lineSlot(cell, line);
        const anchorOf = (): TableGapAnchor => {
          if (pick.atEnd) {
            return { kind: "end" };
          }
          return slot.line === 0
            ? { kind: "block", block: slot.block }
            : { kind: "line", block: slot.block, line: slot.line };
        };
        const anchor = anchorOf();
        // As an opening does, the rows the cell spans grow by the gap.
        const lastRow =
          Math.min(fragment.toRow, target.rowIndex + cell.rowSpan) - 1;
        const placedRows = fragment.opening?.rows ?? [];
        const grown = placedRows.some(({ rowIndex }) => rowIndex === lastRow)
          ? placedRows.map((row) =>
              row.rowIndex === lastRow
                ? { rowIndex: lastRow, height: row.height + pick.by }
                : row,
            )
          : [
              ...placedRows,
              {
                rowIndex: lastRow,
                height: (measure.rows[lastRow]?.height ?? 0) + pick.by,
              },
            ];
        const gapped: TableFragment = {
          ...fragment,
          height: fragment.height + pick.by,
          opening: {
            cells: fragment.opening?.cells ?? [],
            cellsAbove: fragment.opening?.cellsAbove ?? [],
            nested: fragment.opening?.nested ?? NO_NESTED_OPENINGS,
            gaps: [
              ...(fragment.opening?.gaps ?? []),
              {
                rowIndex: target.rowIndex,
                cellIndex: rowCellColumns(spec, target.rowIndex).indexOf(
                  target.column,
                ),
                anchor,
                by: pick.by,
              },
            ],
            rows: grown,
          },
        };
        gappedFragments.set(pageIndex, gapped);
        return {
          ...page,
          fragments: page.fragments.with(index, gapped),
        };
      });
      const gappedLayout = { ...layout, pages };
      const list = buildDisplayList({
        layout: gappedLayout,
        blockLookup: new Map([["t", { block: placedTable, measure }]]),
      });
      for (const [pageIndex, page] of list.pages.entries()) {
        const fragment = gappedFragments.get(pageIndex);
        if (fragment === undefined) {
          continue;
        }
        for (const { id, rect, start } of visibleLines(page, lineIds)) {
          const [cell = "", line = "0"] = id.split("-");
          const [rowIndex = -1, column = -1] = cell
            .slice(1)
            .split("x")
            .map(Number);
          const key = cellKey(rowIndex, column);
          const bottom = rect.yPx + rect.heightPx;
          if (
            spansExactRow(spec, key) ||
            (spec.header && rowIndex === 0) ||
            rect.yPx < fragment.y - EPSILON ||
            bottom > fragment.y + fragment.height + EPSILON
          ) {
            continue;
          }
          const selected = selectionToRects(
            gappedLayout,
            blocks,
            measures,
            start,
            start + 2,
            [pageIndex],
          ).at(0);
          const selectedBottom =
            selected &&
            selected.y + selected.height - getPageTop(gappedLayout, pageIndex);
          if (
            selectedBottom === undefined ||
            Math.abs(selectedBottom - bottom) > EPSILON
          ) {
            throw new Error(
              `page ${String(pageIndex)}: line ${id} (line ${line}) ends at ${bottom.toFixed(3)}, selection ends it at ${selectedBottom?.toFixed(3) ?? "none"}`,
            );
          }
        }
      }
    },
    { charWidth: fixedCharWidth(5) },
  );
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
    cells.some(({ id }) => id === keyCellId(spec, cellKey(rowIndex, column)))
      ? [column]
      : [],
  );
};

type Slice = {
  readonly fragment: TableFragment;
  /** The band's height in the slice's own geometry. */
  readonly height: number;
  /** Each row's placed height in the slice's geometry, by row index. */
  readonly rowHeights: ReadonlyMap<number, number>;
  /**
   * Every body line of a cell that no exact-height row clips, by id, as a
   * band offset range in the slice's geometry, shown or not.
   */
  readonly lines: ReadonlyMap<
    string,
    {
      readonly key: string;
      readonly top: number;
      readonly bottom: number;
      /**
       * The skip a float made the line take when the table was measured,
       * before any slice's gaps: at most what a float can still absorb.
       */
      readonly floatSkip: number;
    }
  >;
  /** The lines pages before this slice's showed. */
  readonly shownBefore: ReadonlySet<string>;
};

/** The top of `row` in a slice of a band that starts at `fromRow`. */
const rowTopIn = (
  { rowHeights }: Slice,
  fromRow: number,
  row: number,
): number => {
  let top = 0;
  for (let r = fromRow; r < row; r++) {
    top += rowHeights.get(r) ?? 0;
  }
  return top;
};

/** What a slice shows of one cell of `row`, from the row's top. */
const cellBandOf = (
  slice: Slice,
  { row, cellIndex }: { readonly row: number; readonly cellIndex: number },
): { readonly top: number; readonly bottom: number } => {
  const { fragment, height } = slice;
  const rowTop = rowTopIn(slice, fragment.fromRow, row);
  const { top, bottom } = fragment.cellBands?.[row - fragment.fromRow]?.[
    cellIndex
  ] ?? {
    top: fragment.topClip ?? 0,
    bottom: fragment.bottomClip ?? height,
  };
  return { top: top - rowTop, bottom: bottom - rowTop };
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
type RowsGrowthOptions = {
  readonly before: Slice;
  readonly after: Slice;
  /** First row, inclusive. */
  readonly from: number;
  /** Last row, exclusive. */
  readonly to: number;
};

/** What the rows `from` to `to` grew between two slices. */
const rowsGrowth = ({ before, after, from, to }: RowsGrowthOptions): number => {
  let grew = 0;
  for (let r = from; r < to; r++) {
    grew += (after.rowHeights.get(r) ?? 0) - (before.rowHeights.get(r) ?? 0);
  }
  return grew;
};

/** How far a cell's content moves as its height grows by `grew`. */
const alignedShare = (align: CellSpec["align"], grew: number): number => {
  switch (align) {
    case undefined:
    case "top":
      return 0;
    case "center":
      return grew / 2;
    case "bottom":
      return grew;
    default:
      align satisfies never;
      return panic("table spec: unknown cell alignment");
  }
};

const checkSlices = (spec: TableSpec): void => {
  const shownCells = new Set<string>();
  const shownLines = new Set<string>();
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
      // The band's top on the page: the fragment's top, below its repeated
      // header rows, less what earlier slices showed.
      const headers =
        fragment.continuesFromPrev === true
          ? (fragment.headerRowCount ?? 0)
          : 0;
      const origin =
        fragment.y +
        tableRowsHeight(placed, 0, headers) -
        (fragment.topClip ?? 0);
      const bandLines = new Map<
        string,
        { key: string; top: number; bottom: number; floatSkip: number }
      >();
      for (const [key] of displayed) {
        const [rowIndex = -1] = key.split(":").map(Number);
        if (
          rowIndex < fragment.fromRow ||
          rowIndex >= fragment.toRow ||
          spansExactRow(spec, key)
        ) {
          continue;
        }
        for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
          const id = `${keyCellId(spec, key)}-${String(line)}`;
          const rect = lines.get(id);
          if (rect) {
            const box = lineBox(rect);
            bandLines.set(id, {
              key,
              top: box.top - origin,
              bottom: box.bottom - origin,
              floatSkip:
                measuredLine(page, { key, line })?.floatSkipBefore ?? 0,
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
        shownBefore: new Set(shownLines),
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
      for (let line = 0; line < (specCell(spec, key)?.lines ?? 0); line++) {
        const rect = lines.get(`${keyCellId(spec, key)}-${String(line)}`);
        const box = rect && lineBox(rect);
        if (box && showsLine(page, box) && box.top >= cell.rect.yPx - EPSILON) {
          shownCells.add(key);
          shownLines.add(`${keyCellId(spec, key)}-${String(line)}`);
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
    [...lines.values()].every(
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
      // Every line not yet shown of a cell crossing the cut moves down by
      // exactly what the rows down to its cell's bottom grew. A cell opening
      // here places its lines under its own top band instead. A float the
      // cut leaves in place may hold a line below it already, absorbing some
      // of the growth, but no line moves past it, and only at or below an
      // unshown line a float held before. A cell wholly below the cut,
      // floats included, moves with the rows above it, and its alignment's
      // share of its own.
      if (previous) {
        const opens = new Set(
          (opening?.cells ?? []).map(({ rowIndex, column }) =>
            cellKey(rowIndex, column),
          ),
        );
        for (const [id, { key, top }] of slice.lines) {
          const was = previous.lines.get(id);
          if (
            was === undefined ||
            slice.shownBefore.has(id) ||
            opens.has(key)
          ) {
            continue;
          }
          const [cellRow = -1, cellColumn = -1] = key.split(":").map(Number);
          const cellEnd = Math.min(
            first.toRow,
            cellRow + (specCell(spec, key)?.rowSpan ?? 1),
          );
          let cellTop = 0;
          for (let r = first.fromRow; r < cellRow; r++) {
            cellTop += previous.rowHeights.get(r) ?? 0;
          }
          const grewAbove = rowsGrowth({
            before: previous,
            after: slice,
            from: first.fromRow,
            to: cellRow,
          });
          const grewOwn = rowsGrowth({
            before: previous,
            after: slice,
            from: cellRow,
            to: cellEnd,
          });
          const crossing =
            cellTop < (slice.fragment.topClip ?? 0) - EPSILON ||
            [...slice.shownBefore].some(
              (shown) => slice.lines.get(shown)?.key === key,
            );
          const growth = crossing
            ? grewAbove + grewOwn
            : grewAbove + alignedShare(specCell(spec, key)?.align, grewOwn);
          const moved = top - was.top;
          // A float in the cell moves with the rows above it, and absorbs
          // at most the skips it made the unshown lines down to this one take.
          let absorbable = 0;
          for (const [heldId, held] of previous.lines) {
            if (
              held.key === key &&
              held.top <= was.top + EPSILON &&
              !slice.shownBefore.has(heldId)
            ) {
              absorbable += held.floatSkip;
            }
          }
          const floatHeld =
            crossing &&
            absorbable > EPSILON &&
            moved >= grewAbove + Math.max(0, grewOwn - absorbable) - EPSILON &&
            moved <= growth + EPSILON;
          // Where a float may absorb all of it, the opening still adds the
          // gap: a slice that drops it fails here, not silently. An opening
          // holds its earlier slices' gaps too.
          const gapsOf = (of: Slice) =>
            (of.fragment.opening?.gaps ?? [])
              .filter(
                ({ rowIndex, cellIndex }) =>
                  rowIndex === cellRow &&
                  rowCellColumns(spec, cellRow)[cellIndex] === cellColumn,
              )
              .reduce((total, { by }) => total + by, 0);
          const gapped = gapsOf(slice) - gapsOf(previous);
          if (floatHeld && Math.abs(gapped - grewOwn) > EPSILON) {
            throw new Error(
              `${at}: cell ${key} grew ${grewOwn.toFixed(3)}, its opening's gaps hold ${gapped.toFixed(3)}`,
            );
          }
          if (Math.abs(moved - growth) > EPSILON && !floatHeld) {
            throw new Error(
              `${at}: unshown line ${id} moves ${moved.toFixed(3)}, its rows grew ${growth.toFixed(3)}`,
            );
          }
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
        if (top < end - EPSILON && !previous.fragment.cellBands) {
          throw new Error(
            `${at}: resumes at ${top.toFixed(3)}, above the previous end ${end.toFixed(3)}, without a per-cell cut there`,
          );
        }
        // Per cell: each one resumes where its own band ended, from its own
        // top, since an opening can move a later row of the band.
        for (let r = first.fromRow; r < first.toRow; r++) {
          if (spec.rows[r]?.hidden) {
            continue;
          }
          const resumesAt = top - rowTopIn(slice, first.fromRow, r);
          for (const cellIndex of rowCellColumns(spec, r).keys()) {
            const ended = cellBandOf(previous, { row: r, cellIndex }).bottom;
            const resumed = cellBandOf(slice, { row: r, cellIndex });
            // A per-cell cut shows each cell down to where the next starts.
            if (top < end - EPSILON && ended < resumesAt - EPSILON) {
              throw new Error(
                `${at}: cell ${String(cellIndex)} of row ${String(r)} skips ${ended.toFixed(3)} to ${resumesAt.toFixed(3)} below its top`,
              );
            }
            const expected = Math.max(ended, resumesAt, 0);
            if (
              resumed.bottom > Math.max(resumed.top, 0) + EPSILON &&
              Math.abs(Math.max(resumed.top, 0) - expected) > EPSILON
            ) {
              throw new Error(
                `${at}: cell ${String(cellIndex)} of row ${String(r)} resumes ${resumed.top.toFixed(3)} below its top, its band ended ${ended.toFixed(3)} below it`,
              );
            }
          }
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

type TableRegion = {
  readonly region: DisplayHitRegion;
  /** The part a click can reach, inside every clip group around it. */
  readonly visible: DisplayRect | undefined;
};

const intersectRects = (
  rect: DisplayRect,
  clip: DisplayRect | undefined,
): DisplayRect | undefined => {
  if (clip === undefined) {
    // An adopted region may already have been clipped to nothing.
    return rect.widthPx > 0 && rect.heightPx > 0 ? rect : undefined;
  }
  const left = Math.max(rect.xPx, clip.xPx);
  const top = Math.max(rect.yPx, clip.yPx);
  const right = Math.min(rect.xPx + rect.widthPx, clip.xPx + clip.widthPx);
  const bottom = Math.min(rect.yPx + rect.heightPx, clip.yPx + clip.heightPx);
  return right > left && bottom > top
    ? { xPx: left, yPx: top, widthPx: right - left, heightPx: bottom - top }
    : undefined;
};

const containsPoint = (
  rect: DisplayRect | undefined,
  { x, y }: { x: number; y: number },
): boolean =>
  rect !== undefined &&
  x >= rect.xPx &&
  x < rect.xPx + rect.widthPx &&
  y >= rect.yPx &&
  y < rect.yPx + rect.heightPx;

/** Every region of `kinds` a page holds, with what its clip groups leave of it. */
const clippedRegions = ({
  primitives,
  regions,
  kinds,
  clip,
}: {
  readonly primitives: readonly DisplayPrimitive[];
  readonly regions: readonly DisplayHitRegion[];
  readonly kinds: ReadonlySet<string>;
  readonly clip: DisplayRect | undefined;
}): TableRegion[] => {
  const found: TableRegion[] = [];
  const visit = (region: DisplayHitRegion) => {
    if (kinds.has(region.kind)) {
      found.push({ region, visible: intersectRects(region.rect, clip) });
    }
    region.children.forEach(visit);
  };
  regions.forEach(visit);
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      const inner = intersectRects(primitive.rect, clip);
      found.push(
        ...clippedRegions({
          primitives: primitive.children,
          regions: primitive.regions,
          kinds,
          clip: inner ?? { ...primitive.rect, heightPx: 0 },
        }),
      );
    }
  }
  return found;
};

type PainterBoxVisit = {
  readonly current: FakeElement;
  readonly origin: { readonly x: number; readonly y: number };
  readonly clip: DisplayRect | undefined;
  readonly rowIndex: number | undefined;
  /** What a `100%` width resolves against. */
  readonly parentWidth: number | undefined;
};

/** A painter length: px, or a share of the parent's width. */
const painterWidth = (
  value: string | undefined,
  parentWidth: number | undefined,
): number | undefined => (value === "100%" ? parentWidth : pxOf(value));

/** Each painter cell's box on the page, inside the boxes that clip it. */
const painterCellBoxes = (
  page: PaintedPage,
): { key: string; visible: DisplayRect | undefined }[] =>
  page.painterTables.flatMap(({ fragment, element }) => {
    const boxes: { key: string; visible: DisplayRect | undefined }[] = [];
    const visit = ({
      current,
      origin,
      clip,
      rowIndex,
      parentWidth,
    }: PainterBoxVisit) => {
      const placed = current.style["position"] === "absolute";
      const x = origin.x + (placed ? (pxOf(current.style["left"]) ?? 0) : 0);
      const y = origin.y + (placed ? (pxOf(current.style["top"]) ?? 0) : 0);
      const width = painterWidth(current.style["width"], parentWidth);
      const height = pxOf(current.style["height"]);
      const rect =
        width === undefined || height === undefined
          ? undefined
          : { xPx: x, yPx: y, widthPx: width, heightPx: height };
      const ownRow =
        current.className === TABLE_CLASS_NAMES.row
          ? Number(current.dataset["rowIndex"])
          : rowIndex;
      const column = current.dataset["columnIndex"];
      if (
        current.className === TABLE_CLASS_NAMES.cell &&
        ownRow !== undefined &&
        column !== undefined &&
        rect !== undefined
      ) {
        boxes.push({
          key: cellKey(ownRow, Number(column)),
          visible: intersectRects(rect, clip),
        });
      }
      if (current.style["overflow"] === "hidden" && rect === undefined) {
        throw new Error(
          `the page painter clips at ${current.className || current.tagName} without a stated box`,
        );
      }
      const innerClip =
        current.style["overflow"] === "hidden" && rect !== undefined
          ? (intersectRects(rect, clip) ?? { ...rect, heightPx: 0 })
          : clip;
      for (const child of current.children) {
        visit({
          current: child,
          origin: { x, y },
          clip: innerClip,
          rowIndex: ownRow,
          parentWidth: width ?? parentWidth,
        });
      }
    };
    visit({
      current: element,
      origin: { x: fragment.x, y: fragment.y },
      clip: undefined,
      rowIndex: undefined,
      parentWidth: fragment.width,
    });
    return boxes;
  });

const ROW_REGION_KINDS: ReadonlySet<string> = new Set([
  HIT_REGION_KINDS.tableRow,
  HIT_REGION_KINDS.tableCell,
]);
const LINE_REGION_KINDS: ReadonlySet<string> = new Set([
  HIT_REGION_KINDS.line,
  HIT_REGION_KINDS.emptyRun,
]);

// A page can hold several fragments of the same table. A raw line box may
// overlap a different fragment even when its own clip hides it entirely.
// Keep the original box for text metrics and the clipped one for visibility.
function* visibleLines(
  page: Pick<PaintedPage, "primitives" | "regions">,
  ids: ReadonlyMap<number, string>,
) {
  for (const { region, visible } of clippedRegions({
    primitives: page.primitives,
    regions: page.regions,
    kinds: LINE_REGION_KINDS,
    clip: undefined,
  })) {
    const start = region.model?.pmRange?.start;
    if (!visible || start === undefined) continue;
    const id = ids.get(start) ?? panic("a painted line has no model range");
    yield { id, start, rect: region.rect, visible };
  }
}

/** Where a click can land in a slice: fractions down each cell's slice. */
const CLICK_DEPTHS = [0.05, 0.3, 0.55, 0.8, 0.97];

/**
 * A row a page cuts is shown only in the page's slice of it: its table row
 * and cell regions lie inside that slice, and every point of the slice
 * reaches a cell in both painters and maps to a line the page shows, or to
 * the cell's nearest shown line when the page shows none of its lines there.
 */
const checkSplitRowRegions = (spec: TableSpec): void => {
  paintedPages(spec, (page) => {
    const { pageIndex, firstFragment, placedTable } = page;
    const { bodyTop } = pageBody(page);
    const headerRowCount = firstFragment.headerRowCount ?? 0;
    const sliceOf = (rowIndex: number) =>
      rowIndex < headerRowCount
        ? { top: firstFragment.y, bottom: bodyTop }
        : { top: bodyTop, bottom: page.bodyBottom };
    const regions = clippedRegions({
      primitives: page.primitives,
      regions: page.regions,
      kinds: ROW_REGION_KINDS,
      clip: undefined,
    });
    // A clip group clips the regions in it as it clips their paint.
    for (const { region, visible } of regions) {
      if (visible === undefined) {
        continue;
      }
      const rowIndex = region.model?.rowIndex ?? -1;
      const slice = sliceOf(rowIndex);
      const { yPx, heightPx } = visible;
      if (
        yPx < slice.top - EPSILON ||
        yPx + heightPx > slice.bottom + EPSILON
      ) {
        throw new Error(
          `page ${String(pageIndex)}: the ${region.kind} region of row ${String(rowIndex)} spans ${yPx.toFixed(3)} to ${(yPx + heightPx).toFixed(3)}, outside its slice ${slice.top.toFixed(3)} to ${slice.bottom.toFixed(3)}`,
        );
      }
    }
    const lineIds = lineIdsOf(placedTable);
    const lineRegionsHere = [...visibleLines(page, lineIds)];
    // A merge a hidden row starts keeps its id where the table shows it.
    const shownKeys = new Map(
      [...shownMergeStarts(spec)].map(([key, { id }]) => [id, key]),
    );
    const shownLines = new Map<string, number[]>();
    for (const { id, rect, start, visible } of lineRegionsHere) {
      const match = /^(c(\d+)x(\d+))-(\d+)$/u.exec(id);
      if (!match) {
        continue;
      }
      const cellKeyOf =
        shownKeys.get(match[1] ?? "") ??
        cellKey(Number(match[2]), Number(match[3]));
      const box = lineBox(rect);
      // A page shows a line it shows any of: an exact-height row may clip
      // it, and a cut never splits one.
      const [shownRow = -1] = cellKeyOf.split(":").map(Number);
      const sliceTop = sliceOf(shownRow).top;
      if (
        Math.min(box.bottom, visible.yPx + visible.heightPx, page.bodyBottom) >
        Math.max(box.top, visible.yPx, sliceTop) + EPSILON
      ) {
        const known = shownLines.get(cellKeyOf) ?? [];
        known.push(start);
        shownLines.set(cellKeyOf, known);
      }
    }
    const painterBoxes = painterCellBoxes(page);
    for (const { region, visible } of regions) {
      const { rowIndex, columnIndex } = region.model ?? {};
      if (
        region.kind !== HIT_REGION_KINDS.tableCell ||
        rowIndex === undefined ||
        columnIndex === undefined ||
        rowIndex < headerRowCount
      ) {
        continue;
      }
      const key = cellKey(rowIndex, columnIndex);
      const slice = sliceOf(rowIndex);
      const top = Math.max(region.rect.yPx, slice.top);
      const bottom = Math.min(
        region.rect.yPx + region.rect.heightPx,
        slice.bottom,
      );
      if (bottom - top <= EPSILON) {
        continue;
      }
      const x = region.rect.xPx + region.rect.widthPx / 2;
      const shown = shownLines.get(key) ?? [];
      // An empty slice still owns its clicks. With no visible line to hit,
      // the result must still lie in this cell, including a moved merge.
      const cellPrefix = `${keyCellId(spec, key)}-`;
      const reachable =
        shown.length > 0
          ? shown
          : [...lineIds]
              .filter(([, id]) => id.startsWith(cellPrefix))
              .map(([start]) => start);
      for (const depth of CLICK_DEPTHS) {
        const point = { x, y: top + (bottom - top) * depth };
        const where = `page ${String(pageIndex)} cell ${key} at ${point.y.toFixed(3)}`;
        if (!containsPoint(visible, point)) {
          throw new Error(
            `${where}: the display list's cell region does not reach it`,
          );
        }
        if (
          !painterBoxes.some(
            (box) => box.key === key && containsPoint(box.visible, point),
          )
        ) {
          throw new Error(
            `${where}: the page painter's cell does not reach it`,
          );
        }
        const lineHit = lineRegionsHere.find(
          (line) =>
            containsPoint(line.visible, point) &&
            line.rect.xPx >= region.rect.xPx - EPSILON &&
            line.rect.xPx < region.rect.xPx + region.rect.widthPx,
        );
        const lineStart = lineHit?.start;
        if (lineStart !== undefined && !shown.includes(lineStart)) {
          throw new Error(
            `${where}: the display list's line ${String(lineStart)} is not shown here`,
          );
        }
        const position = page.click(point);
        const inCell = reachable.some(
          (start) =>
            position !== null && position >= start && position <= start + 2,
        );
        if (!inCell && shown.length === 0) {
          throw new Error(
            `${where}: a click outside the text maps outside its own cell`,
          );
        }
        if (!inCell) {
          throw new Error(
            `${where}: a click maps to ${String(position)}, outside the lines the page shows [${shown.join(", ")}]`,
          );
        }
      }
    }
  });
};

/**
 * Selecting a body line highlights exactly what the page shows of it: nothing
 * of a line its exact-height row or the page's slice hides, the shown part of
 * one it cuts, and the whole of every other line.
 */
const checkSelectionInCells = (spec: TableSpec): void => {
  paintedPages(spec, (page) => {
    const lineIds = lineIdsOf(page.placedTable);
    const visible = [...visibleLines(page, lineIds)];
    for (const [start, id] of lineIds) {
      // Selection draws no highlight in a repeated header row.
      if (spec.header && id.startsWith("c0x")) {
        continue;
      }
      const bands = (
        rects: readonly { readonly top: number; readonly bottom: number }[],
      ): string =>
        rects
          .filter(({ top, bottom }) => bottom - top > 2 * EPSILON)
          .toSorted((a, b) => a.top - b.top)
          .map(({ top, bottom }) => `${top.toFixed(2)}-${bottom.toFixed(2)}`)
          .join(", ");
      const shown = bands(
        visible
          .filter((line) => line.start === start)
          .map(({ visible: { yPx, heightPx } }) => ({
            top: yPx,
            bottom: yPx + heightPx,
          })),
      );
      const selected = bands(
        page
          .selectLine(start)
          .map(({ y, height }) => ({ top: y, bottom: y + height })),
      );
      if (selected !== shown) {
        throw new Error(
          `page ${String(page.pageIndex)}: line ${id} shows [${shown}], selection highlights [${selected}]`,
        );
      }
    }
  });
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
      if (fragments.some(({ cellBands }) => cellBands !== undefined)) {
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
      const openings = fragments.flatMap(({ opening }) =>
        opening === undefined ? [] : [opening],
      );
      if (
        openings.some(({ cells }) =>
          cells.some(
            ({ rowIndex }) => spec.rows[rowIndex]?.exact !== undefined,
          ),
        )
      ) {
        reached.add("opened exact row");
      }
      if (openings.some(({ cellsAbove }) => cellsAbove.length > 0)) {
        reached.add("cells opened above");
      }
      for (const { rowIndex, cellIndex, anchor } of openings.flatMap(
        ({ gaps }) => gaps,
      )) {
        reached.add(`${anchor.kind} gap`);
        const column = rowCellColumns(spec, rowIndex)[cellIndex] ?? -1;
        const cell = specCell(spec, cellKey(rowIndex, column));
        if ((cell?.align ?? "top") !== "top") {
          reached.add("aligned cell crossing a cut");
        }
        if (cell?.float !== undefined) {
          reached.add("floating picture crossing a cut");
        }
      }
      if (
        spec.rows.some(
          ({ hidden, cells }) =>
            !hidden && cells.some(({ lines }) => lines === 0),
        )
      ) {
        reached.add("empty cell");
      }
    },
    { charWidth: fixedCharWidth(5) },
  );
  return reached;
};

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

/**
 * A header row whose merged cell holds the content of the body row it also
 * covers: the repeated header is as tall as its own row, and the cell's
 * content stays out of the body below it.
 */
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

/**
 * A header row shorter than its merged cell: the repeated header shows the
 * cell's first lines, and none below the header.
 */
const HEADER_SHORTER_THAN_MERGE: TableSpec = {
  columns: 2,
  header: true,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [{ lines: 8, rowSpan: 2, top: 1, bottom: 1 }, plain(2)],
    },
    { hidden: false, cantSplit: false, cells: [plain(1)] },
    {
      hidden: false,
      cantSplit: true,
      cells: [plain(8), plain(8)],
    },
    { hidden: false, cantSplit: false, cells: [plain(1), plain(1)] },
  ],
};

/**
 * The header's merged cell declares a bottom, which belongs to the end of
 * its merge: the body row under the repeated header paints its own top.
 */
const HEADER_MERGE_WITH_BOTTOM: TableSpec = {
  columns: 2,
  header: true,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      cells: [
        { lines: 1, rowSpan: 2, top: "none", bottom: 1 },
        { lines: 1, rowSpan: 2, top: "none", bottom: "none" },
      ],
    },
    {
      hidden: false,
      cantSplit: false,
      cells: [
        plain(1, { top: "none", bottom: "none" }),
        plain(1, { top: "none", bottom: "none" }),
      ],
    },
    {
      hidden: false,
      cantSplit: true,
      cells: [plain(30, { top: 3 }), plain(30, { top: 3 })],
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

/** Six lines run 0.19 px past their exact row, over the 1 px row below it. */
const SLIGHT_OVERRUN_ABOVE_HAIRLINE_ROW: TableSpec = {
  columns: 1,
  header: false,
  rows: [
    {
      hidden: false,
      cantSplit: false,
      exact: 101,
      cells: [plain(6, { top: "none", bottom: "none" })],
    },
    {
      hidden: false,
      cantSplit: false,
      exact: 1,
      cells: [plain(1, { top: "none", bottom: "none" })],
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
      await assertProperty(fc.property(tableArbitrary, checkEdgeLaw), {
        numRuns: 150,
        id: "table row edge painted exactly once per page",
      });
    },
    propertyTestTimeout(90_000),
  );

  test(
    "every body line is painted once, inside its cell",
    async () => {
      await assertProperty(fc.property(tableArbitrary, checkLinesOnce), {
        numRuns: 150,
        id: "table body line painted once inside its cell",
      });
    },
    propertyTestTimeout(90_000),
  );

  test(
    "every fragment showing a row has height, and continues into one",
    async () => {
      await assertProperty(fc.property(tableArbitrary, checkProgress), {
        numRuns: 150,
        id: "table fragment progress",
      });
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
    "a row a page cuts is reached and resolved only inside its slice",
    async () => {
      await assertProperty(fc.property(tableArbitrary, checkSplitRowRegions), {
        numRuns: 150,
        id: "table split row hit regions",
      });
    },
    propertyTestTimeout(90_000),
  );

  test(
    "an exact row whose lines barely overrun it keeps them off the row below",
    async () => {
      await assertProperty(
        fc.property(slightOverrunArbitrary, checkSplitRowRegions),
        { numRuns: 60, id: "table slight exact row overrun" },
      );
    },
    propertyTestTimeout(60_000),
  );

  test("a 1 px row below an exact row's slight overrun takes its own clicks", () => {
    checkSplitRowRegions(SLIGHT_OVERRUN_ABOVE_HAIRLINE_ROW);
  });

  test(
    "selection stays inside what the page shows of its cell",
    async () => {
      await assertProperty(
        fc.property(
          fc.oneof(tableArbitrary, slightOverrunArbitrary),
          checkSelectionInCells,
        ),
        { numRuns: 150, id: "table selection stays inside its cell" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "a band's slices open exactly the cells at their top and conserve its height",
    async () => {
      await assertProperty(fc.property(tableArbitrary, checkSlices), {
        numRuns: 150,
        id: "table slice openings and conservation",
      });
    },
    propertyTestTimeout(90_000),
  );

  test(
    "every reader places a cell's lines alike under any gap an opening inserts",
    async () => {
      await assertProperty(
        fc.property(
          fc.tuple(tableArbitrary, gapPickArbitrary),
          checkGappedReaders,
        ),
        { numRuns: 150, id: "table gapped cell readers agree" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "the generator reaches every table feature the properties cover",
    async () => {
      const reached = new Set<string>();
      for (const spec of await fc.sample(tableArbitrary, {
        numRuns: 600,
        seed: 7,
      })) {
        for (const feature of reachedFeatures(spec)) {
          reached.add(feature);
        }
      }
      expect([...reached].toSorted()).toEqual([
        "aligned cell crossing a cut",
        "block gap",
        "cells opened above",
        "empty cell",
        "end gap",
        "floating picture crossing a cut",
        "footnote reserve",
        "headers on some pages only",
        "line gap",
        "opened exact row",
        "per-cell cut",
        "rendered break hint",
      ]);
    },
    propertyTestTimeout(30_000),
  );

  test(
    "each cell line is clickable exactly once across random cuts and nested tables",
    async () => {
      await assertProperty(
        fc.property(
          fc.integer({ min: 33, max: 42 }),
          fc.array(fc.integer({ min: 0, max: 90 }), {
            minLength: 3,
            maxLength: 5,
          }),
          fc.constantFrom(...ALIGNS),
          (count, reserves, align) => {
            for (const nested of [undefined, "cell", "row"] as const) {
              const spec: TableSpec = {
                ...(nested ? { nested } : {}),
                reserves,
                columns: 2,
                header: false,
                rows: [
                  {
                    hidden: false,
                    cantSplit: false,
                    cells: [plain(count), plain(count - 1, { align, top: 3 })],
                  },
                ],
              };
              const expected = [...lineIdsOf(buildTable(spec)).keys()];
              const seen: number[] = [];
              const pages = new Set<number>();
              paintedPages(spec, (page) => {
                const ids = lineIdsOf(page.placedTable);
                for (const { start, visible } of visibleLines(page, ids)) {
                  const position = page.click({
                    x: visible.xPx + 1,
                    y: visible.yPx + visible.heightPx / 2,
                  });
                  expect(position).toBe(start);
                  seen.push(start);
                  pages.add(page.pageIndex);
                }
              });
              // A nested row flattens both siblings into one set of breaks.
              // Staggered lines can leave no shared cut, so that row can
              // overflow one page. Still check every line and click there.
              if (nested !== "row")
                expect(pages.size).toBeGreaterThanOrEqual(3);
              expect(seen.toSorted((a, b) => a - b)).toEqual(expected);
            }
          },
        ),
        { id: "table multi-page line clicks", numRuns: 60 },
      );
    },
    propertyTestTimeout(60_000),
  );

  test("a fractional overlap leaves a merged cell line clickable on just one page", () => {
    const row = { hidden: false, cantSplit: false };
    const spec: TableSpec = {
      columns: 2,
      header: false,
      rows: [
        { ...row, exact: 90, cells: [plain(1), plain(1)] },
        {
          ...row,
          cells: [
            plain(10, { rowSpan: 2, top: "none", align: "bottom" }),
            plain(10, {
              top: "none",
              bottom: 3,
              float: { line: 0, height: 35, offset: 19 },
            }),
          ],
        },
        { ...row, cells: [plain(1), plain(0, { top: 3 })] },
      ],
      reserves: [0, 52],
    };
    const hits: number[] = [];
    paintedPages(spec, (page) => {
      const ids = lineIdsOf(page.placedTable);
      for (const { id, rect, start } of visibleLines(page, ids)) {
        if (id !== "c1x0-8") continue;
        hits.push(page.pageIndex);
        const position = page.click({
          x: rect.xPx + 1,
          y: rect.yPx + rect.heightPx / 2,
        });
        expect(position).toBe(start);
      }
    });
    expect(hits).toEqual([1]);
  });

  test("a centred cell that showed all it holds keeps its line in place as a later slice grows it", () => {
    const bare = { top: "none", bottom: "none" } as const;
    checkLinesOnce({
      columns: 2,
      header: false,
      rows: [
        {
          hidden: false,
          cantSplit: false,
          cells: [plain(1, bare), plain(1, bare)],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [
            plain(1, bare),
            plain(5, { ...bare, float: { line: 0, height: 15, offset: 0 } }),
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [
            plain(18, {
              top: "none",
              bottom: 3,
              float: { line: 0, height: 13, offset: 0 },
            }),
            { ...plain(1, { ...bare, align: "center" }), rowSpan: 2 },
          ],
        },
        {
          hidden: false,
          cantSplit: false,
          cells: [plain(1, { top: 3, bottom: "none" }), plain(1, bare)],
        },
      ],
      reserves: [64],
    });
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

  test("a merged cell a hidden row starts leaves one edge", () => {
    checkEdgeLaw(HIDDEN_ROW_STARTS_MERGE);
  });

  test("a repeated header's merged cell leaves the body's edges", () => {
    checkEdgeLaw(HEADER_MERGED_INTO_BODY);
  });

  test("a repeated header's merged cell shows none of its content below the header", () => {
    for (const spec of [HEADER_MERGED_INTO_BODY, HEADER_SHORTER_THAN_MERGE]) {
      let headerHeight = 0;
      withFakeTextMeasure(
        () => {
          headerHeight = layOutTable(spec).measure.rows[0]?.height ?? 0;
        },
        { charWidth: fixedCharWidth(5) },
      );
      const repeats: number[] = [];
      paintedPages(
        spec,
        ({ pageIndex, firstFragment, painted, shownLines }) => {
          if ((firstFragment.headerRowCount ?? 0) === 0) {
            return;
          }
          repeats.push(pageIndex);
          const headerBottom = firstFragment.y + headerHeight;
          for (const [blockId, band] of shownLines) {
            if (
              blockId.startsWith(`${cellId(0, 0)}-`) &&
              band.bottom - band.top > EPSILON
            ) {
              expect(band.bottom).toBeLessThanOrEqual(headerBottom + EPSILON);
            }
          }
          // The page painter clips a cell's content to its box.
          expect(pxOf(painted.get(cellKey(0, 0))?.style["height"])).toBe(
            headerHeight,
          );
        },
      );
      expect(repeats.length).toBeGreaterThan(0);
    }
  });

  test("a repeated header's merged cell shows no bottom where the header cuts it", () => {
    checkEdgeLaw(HEADER_MERGE_WITH_BOTTOM);
  });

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
