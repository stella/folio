/**
 * Every reader of a table cell places its content at one top: the display list
 * a PDF is written from, selection, row breaking and the editor's page
 * painter. Layout reserves the cell's border bands in the row height, so the
 * content lies inside them; content that fits stays inside the band left
 * between the border bands and the padding, and a `w:vAlign` (§17.4.84)
 * distributes that band's spare height. Each painted line's glyphs sit on the
 * baseline layout measured for it, below the top selection gives the line.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { getPageTop, hitTestTableCell } from "../layout-bridge/engine/hitTest";
import { selectionToRects } from "../layout-bridge/engine/selectionRects";
import { layoutDocument } from "../layout-engine/index";
import { measuredLineBaseline } from "../layout-engine/lineFlow";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { buildTableRowBreakInfo } from "../layout-engine/tableRowBreak";
import type {
  CellBorderSpec,
  FlowBlock,
  Layout,
  Measure,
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
import type {
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayPrimitive,
} from "./types";

const EPSILON = 0.01;
const PAGE = {
  pageSize: { w: 816, h: 1056 },
  margins: { top: 96, right: 96, bottom: 96, left: 96 },
};
const CONTENT_WIDTH = PAGE.pageSize.w - PAGE.margins.left - PAGE.margins.right;
const CONTENT_HEIGHT = PAGE.pageSize.h - PAGE.margins.top - PAGE.margins.bottom;
const BORDER_WIDTHS = [0, 0.5, 1, 4] as const;
/** Exact row heights above what the content needs. */
const ROOMY_EXTRA = 40;

type Scenario = {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly aboveBottom: number;
  readonly padTop: number;
  readonly padBottom: number;
  readonly align: "none" | "top" | "center" | "bottom";
  readonly rowKind: "auto" | "exactRoomy" | "exactTight";
  readonly lineCount: number;
  readonly layout: SubjectLayout;
};

/**
 * Where the subject row lands. `belowOwner`: under a row whose cell owns the
 * shared edge. The `continued` layouts put that row at the foot of page one,
 * so the subject row opens page two: alone, under a repeated header row that
 * owns the edge, or under one with no bottom edge.
 */
const SUBJECT_LAYOUTS = [
  "single",
  "belowOwner",
  "continued",
  "continuedUnderHeader",
  "continuedUnderBareHeader",
] as const;
type SubjectLayout = (typeof SUBJECT_LAYOUTS)[number];

/** The band of the subject's top edge on its page. */
const insetTopOf = ({ layout, top }: Scenario): number => {
  switch (layout) {
    case "single":
    case "continued":
    case "continuedUnderBareHeader":
      return top;
    case "belowOwner":
    case "continuedUnderHeader":
      return 0;
    default:
      layout satisfies never;
      throw new Error(`Unknown layout ${String(layout)}`);
  }
};

const headerOf = (layout: SubjectLayout): "owner" | "bare" | undefined => {
  switch (layout) {
    case "continuedUnderHeader":
      return "owner";
    case "continuedUnderBareHeader":
      return "bare";
    case "single":
    case "belowOwner":
    case "continued":
      return undefined;
    default:
      layout satisfies never;
      throw new Error(`Unknown layout ${String(layout)}`);
  }
};

const continues = (layout: SubjectLayout): boolean =>
  layout !== "single" && layout !== "belowOwner";

const scenarioArbitrary: fc.Arbitrary<Scenario> = fc.record({
  top: fc.constantFrom(...BORDER_WIDTHS),
  bottom: fc.constantFrom(...BORDER_WIDTHS),
  left: fc.constantFrom(...BORDER_WIDTHS),
  aboveBottom: fc.constantFrom(...BORDER_WIDTHS),
  padTop: fc.constantFrom(0, 3),
  padBottom: fc.constantFrom(0, 5),
  align: fc.constantFrom("none", "top", "center", "bottom"),
  rowKind: fc.constantFrom("auto", "exactRoomy", "exactTight"),
  lineCount: fc.integer({ min: 1, max: 3 }),
  layout: fc.constantFrom(...SUBJECT_LAYOUTS),
});

const solid = (width: number): CellBorderSpec => ({
  width,
  color: "#000000",
  style: "solid",
});

const paragraph = (id: string, text: string, pmStart: number) =>
  ({
    kind: "paragraph",
    id,
    pmStart,
    pmEnd: pmStart + text.length + 2,
    runs: [
      {
        kind: "text",
        text,
        pmStart: pmStart + 1,
        pmEnd: pmStart + 1 + text.length,
      },
    ],
  }) satisfies ParagraphBlock;

const SUBJECT_PM_STRIDE = 10;
const subjectLine = (index: number) => ({
  id: `subject-${String(index)}`,
  text: `Sub${String(index)}`,
  pmStart: 2 + index * SUBJECT_PM_STRIDE,
});

type TableHeights = {
  /** The subject row's exact height, if any. */
  readonly exactHeight: number | undefined;
  /** The exact height that leaves the row above at the foot of page one. */
  readonly fillHeight: number;
};

const buildTable = (
  scenario: Scenario,
  { exactHeight, fillHeight }: TableHeights,
): TableBlock => {
  const subject: TableCell = {
    id: "subject",
    ...(scenario.align === "none" ? {} : { verticalAlign: scenario.align }),
    padding: {
      top: scenario.padTop,
      bottom: scenario.padBottom,
      left: 4,
      right: 4,
    },
    borders: {
      top: solid(scenario.top),
      bottom: solid(scenario.bottom),
      left: solid(scenario.left),
      right: solid(1),
    },
    blocks: Array.from({ length: scenario.lineCount }, (_, index) => {
      const line = subjectLine(index);
      return paragraph(line.id, line.text, line.pmStart);
    }),
  };
  const continued = continues(scenario.layout);
  const subjectRow: TableRow = {
    id: "subject-row",
    cells: [subject],
    // A continuation opens with a whole row.
    ...(continued ? { cantSplit: true } : {}),
    ...(exactHeight === undefined
      ? {}
      : { height: exactHeight, heightRule: "exact" }),
  };
  const aboveRow: TableRow = {
    id: "above-row",
    cells: [
      {
        id: "above",
        borders: { top: solid(1), bottom: solid(scenario.aboveBottom) },
        blocks: [paragraph("above-0", "Up", 200)],
      },
    ],
    ...(continued ? { height: fillHeight, heightRule: "exact" } : {}),
  };
  const header = headerOf(scenario.layout);
  const headerRow: TableRow = {
    id: "header-row",
    isHeader: true,
    cells: [
      {
        id: "header",
        borders: {
          top: solid(1),
          ...(header === "owner"
            ? { bottom: solid(scenario.aboveBottom) }
            : {}),
        },
        blocks: [paragraph("header-0", "Head", 300)],
      },
    ],
  };
  return {
    kind: "table",
    id: "t",
    columnWidths: [200],
    rows: [
      ...(header === undefined ? [] : [headerRow]),
      ...(scenario.layout === "single" ? [] : [aboveRow]),
      subjectRow,
    ],
  };
};

const tableMeasureOf = (measures: readonly Measure[]): TableMeasure => {
  const measure = measures.at(0);
  if (measure?.kind !== "table") {
    throw new Error("Expected a table measure");
  }
  return measure;
};

const subjectRowIndex = ({ layout }: Scenario): number =>
  (headerOf(layout) === undefined ? 0 : 1) + (layout === "single" ? 0 : 1);

type LineBox = { readonly top: number; readonly bottom: number };

const allRegions = (regions: readonly DisplayHitRegion[]): DisplayHitRegion[] =>
  regions.flatMap((region) => [region, ...allRegions(region.children)]);

const findRegion = (
  regions: readonly DisplayHitRegion[],
  blockId: string,
): DisplayHitRegion | undefined => {
  for (const region of regions) {
    if (region.model?.blockId === blockId) {
      return region;
    }
    const nested = findRegion(region.children, blockId);
    if (nested) {
      return nested;
    }
  }
  return undefined;
};

/**
 * The region of `blockId` on a page: a clip group carries the regions over
 * its own children, in page space, so a cell that clips its content holds
 * its lines' regions there.
 */
const findPageRegion = (
  page: {
    readonly regions: readonly DisplayHitRegion[];
    readonly primitives: readonly DisplayPrimitive[];
  },
  blockId: string,
): DisplayHitRegion | undefined => {
  const groups = (
    primitives: readonly DisplayPrimitive[],
  ): DisplayHitRegion[] =>
    primitives.flatMap((primitive) =>
      primitive.kind === "clipGroup"
        ? [...primitive.regions, ...groups(primitive.children)]
        : [],
    );
  return (
    findRegion(page.regions, blockId) ??
    findRegion(groups(page.primitives), blockId)
  );
};

/** Every glyph run a page paints, inside clip groups too. */
const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive];
      case "clipGroup":
        return glyphRunsOf(primitive.children);
      default:
        return [];
    }
  });

type MeasuredLineInput = {
  readonly measure: TableMeasure;
  readonly rowIndex: number;
  readonly line: number;
};

/** The one line layout measured for subject line `line`. */
const measuredSubjectLine = ({
  measure,
  rowIndex,
  line,
}: MeasuredLineInput) => {
  const block = measure.rows[rowIndex]?.cells[0]?.blocks[line];
  const measured = block?.kind === "paragraph" ? block.lines : undefined;
  if (measured?.length !== 1 || measured[0] === undefined) {
    throw new Error(`Expected subject line ${String(line)} on one line`);
  }
  return measured[0];
};

const pxOf = (value: string | undefined): number | undefined => {
  if (value === undefined) {
    return undefined;
  }
  const match = /^(-?[\d.]+)px$/u.exec(value);
  return match?.[1] === undefined ? undefined : Number(match[1]);
};

const PLACEMENT_AXES = {
  top: "borderTop",
  left: "borderLeft",
} as const satisfies Record<string, string>;
type PlacementAxis = keyof typeof PLACEMENT_AXES;

/** The CSS border width on `axis`: how far inside that edge an element's padding box starts. */
const cssBorderWidth = (element: FakeElement, axis: PlacementAxis): number => {
  const border = element.style[PLACEMENT_AXES[axis]];
  if (border === undefined || border === "none") {
    return 0;
  }
  const width = /^([\d.]+)px\b/u.exec(border)?.[1];
  if (width === undefined) {
    throw new Error(`Unreadable ${PLACEMENT_AXES[axis]}: ${border}`);
  }
  return Number(width);
};

/**
 * Where the painter put `element` on `axis`, from `root`: each absolutely
 * positioned box sits its stated offset inside its parent's padding box.
 */
const paintedOffset = (
  element: FakeElement,
  root: FakeElement,
  axis: PlacementAxis,
): number => {
  let offset = 0;
  let current: FakeElement | undefined = element;
  while (current && current !== root) {
    const own = pxOf(current.style[axis]);
    if (current.style["position"] !== "absolute" || own === undefined) {
      throw new Error(
        `${current.className || current.tagName} is not placed at a stated ${axis}`,
      );
    }
    offset += own;
    const parent: FakeElement | undefined = current.parent;
    if (parent && parent !== root) {
      offset += cssBorderWidth(parent, axis);
    }
    current = parent;
  }
  return offset;
};

type Painted = {
  readonly rowTop: number;
  /** The row's top as the display list paints it. */
  readonly displayRowTop: number;
  readonly boxHeight: number;
  readonly measuredHeight: number;
  readonly displayList: readonly (LineBox & { readonly left: number })[];
  readonly selection: readonly LineBox[];
  /** Each line's painted glyph baseline, and how far below its top layout measured it. */
  readonly baselines: readonly {
    readonly painted: number;
    readonly belowLineTop: number;
  }[];
  /** Undefined for a row pagination never breaks between its lines. */
  readonly breakOffsets: readonly number[] | undefined;
  readonly painterContentTop: number;
  readonly painterContentLeft: number;
  /** Click mapping's cell-content y for a point just below each line's top, where the row shows that line. */
  readonly clicks: readonly ClickProbe[];
};

type ClickProbe = {
  readonly line: number;
  readonly pageY: number;
  readonly rowIndex: number | undefined;
  readonly cellLocalY: number | undefined;
};

/** How far below a line's top click mapping is probed. */
const CLICK_DEPTH_PX = 0.5;

const paint = (scenario: Scenario): Painted => {
  const rowIndex = subjectRowIndex(scenario);
  const measureTable = (heights: TableHeights) => {
    const table = buildTable(scenario, heights);
    const measures = measureBlocks([table], CONTENT_WIDTH, NO_FIELD_VALUES);
    return { table, measures, measure: tableMeasureOf(measures) };
  };
  const draft = measureTable({ exactHeight: undefined, fillHeight: 100 });
  const measuredHeight = draft.measure.rows[rowIndex]?.cells[0]?.height ?? NaN;
  // An exact row measures its stated height plus a constant, so one step
  // leaves 1 px of page one below the row above the subject.
  const rowsAboveHeight = draft.measure.rows
    .slice(0, rowIndex)
    .reduce((total, row) => total + row.height, 0);
  const fillHeight = 100 + CONTENT_HEIGHT - 1 - rowsAboveHeight;
  const insetSum = insetTopOf(scenario) + scenario.bottom;
  const exactHeights = {
    auto: undefined,
    exactRoomy: measuredHeight + ROOMY_EXTRA,
    // Layout adds the bottom padding below an exact height; this box holds
    // the content and padding but not both border bands.
    exactTight: measuredHeight - scenario.padBottom + insetSum / 2,
  } satisfies Record<Scenario["rowKind"], number | undefined>;
  const { table, measures, measure } = measureTable({
    exactHeight: exactHeights[scenario.rowKind],
    fillHeight,
  });
  const blocks: FlowBlock[] = [table];
  const layout: Layout = layoutDocument(blocks, measures, PAGE);
  const pageIndex = continues(scenario.layout) ? 1 : 0;
  const layoutPage = layout.pages[pageIndex];
  const fragment = layoutPage?.fragments.find(
    (candidate): candidate is TableFragment => candidate.kind === "table",
  );
  if (
    !layoutPage ||
    !fragment ||
    fragment.fromRow > rowIndex ||
    fragment.toRow <= rowIndex ||
    (pageIndex > 0 && fragment.fromRow !== rowIndex)
  ) {
    throw new Error(
      `Expected the subject row ${pageIndex > 0 ? "to open page two" : "on page one"}`,
    );
  }
  // Repeated header rows sit above a continuation's first row; layout gives
  // every row before the subject its measured height.
  let rowTop = fragment.y;
  const headerRows =
    fragment.continuesFromPrev === true ? (fragment.headerRowCount ?? 0) : 0;
  for (let index = 0; index < headerRows; index += 1) {
    rowTop += measure.rows[index]?.height ?? 0;
  }
  for (let index = fragment.fromRow; index < rowIndex; index += 1) {
    rowTop += measure.rows[index]?.height ?? 0;
  }

  const page = buildDisplayList({
    layout,
    blockLookup: new Map([["t", { block: table, measure }]]),
  }).pages.at(pageIndex);
  const rowRegion = allRegions(page?.regions ?? []).find(
    (region) =>
      region.kind === "tableRow" && region.model?.rowIndex === rowIndex,
  );
  if (!rowRegion) {
    throw new Error("The display list has no region for the subject row");
  }
  const lines = Array.from({ length: scenario.lineCount }, (_, index) =>
    subjectLine(index),
  );
  const displayList = lines.map(({ id }) => {
    const region = page && findPageRegion(page, id);
    if (!region) {
      throw new Error(`The display list has no region for ${id}`);
    }
    return {
      left: region.rect.xPx,
      top: region.rect.yPx,
      bottom: region.rect.yPx + region.rect.heightPx,
    };
  });
  const selection = lines.map(({ text, pmStart }) => {
    const rect = selectionToRects(
      layout,
      blocks,
      measures,
      pmStart + 1,
      pmStart + 1 + text.length,
    ).find((candidate) => candidate.pageIndex === pageIndex);
    if (!rect) {
      throw new Error(`Selection paints no rect for ${text}`);
    }
    const top = rect.y - getPageTop(layout, pageIndex);
    return { top, bottom: top + rect.height };
  });
  const glyphRuns = glyphRunsOf(page?.primitives ?? []);
  const baselines = lines.map(({ text }, line) => {
    const runs = glyphRuns.filter((run) => run.text === text);
    const painted = runs.at(0);
    if (runs.length !== 1 || painted === undefined) {
      throw new Error(`The display list paints ${text} in ${runs.length} runs`);
    }
    return {
      painted: painted.baselineYPx,
      belowLineTop: measuredLineBaseline(
        measuredSubjectLine({ measure, rowIndex, line }),
      ),
    };
  });
  // Pagination places a row that opens a continuation whole, so only an
  // unbroken table's rows break at their lines.
  const breakOffsets = continues(scenario.layout)
    ? undefined
    : (buildTableRowBreakInfo(table, measure).breakOffsets[rowIndex] ?? []);
  const boxHeight = rowRegion.rect.heightPx;
  const clicks = displayList.flatMap((line, index) => {
    const pageY = line.top + CLICK_DEPTH_PX;
    if (pageY >= rowTop + boxHeight) return [];
    const hit = hitTestTableCell(
      { pageIndex, page: layoutPage, pageY },
      blocks,
      measures,
      { x: fragment.x + fragment.width / 2, y: pageY },
    );
    return [
      {
        line: index,
        pageY,
        rowIndex: hit?.rowIndex,
        cellLocalY: hit?.cellLocalY,
      },
    ];
  });

  const tableEl = renderTableFragment(
    fragment,
    table,
    measure,
    { ...testPageFields(), section: "body" },
    { document: fakeDocument },
    // SAFETY: the painter built this element through `fakeDocument`.
  ) as unknown as FakeElement;
  const content = [
    ...tableEl.querySelectorAll(`.${TABLE_CLASS_NAMES.cellContent}`),
  ].find((element) => element.textContent.includes("Sub0"));
  if (!content) {
    throw new Error("The page painter painted no subject cell content");
  }
  return {
    rowTop,
    displayRowTop: rowRegion.rect.yPx,
    boxHeight,
    measuredHeight,
    displayList,
    selection,
    baselines,
    breakOffsets,
    painterContentTop: fragment.y + paintedOffset(content, tableEl, "top"),
    painterContentLeft: fragment.x + paintedOffset(content, tableEl, "left"),
    clicks,
  };
};

const expectClose = (actual: number, expected: number, label: string) => {
  if (Math.abs(actual - expected) > EPSILON) {
    throw new Error(
      `${label}: ${actual.toFixed(3)}, expected ${expected.toFixed(3)}`,
    );
  }
};

const checkScenario = (scenario: Scenario): void => {
  withFakeTextMeasure(
    () => {
      const painted = paint(scenario);
      const insetTop = insetTopOf(scenario);
      expectClose(
        painted.displayRowTop,
        painted.rowTop,
        "display list row top",
      );
      const innerTop = painted.rowTop + insetTop + scenario.padTop;
      const innerBottom =
        painted.rowTop +
        painted.boxHeight -
        scenario.bottom -
        scenario.padBottom;
      const first = painted.displayList.at(0);
      const last = painted.displayList.at(-1);
      if (!first || !last) {
        throw new Error("Expected subject lines");
      }

      painted.selection.forEach((line, index) => {
        const painter = painted.displayList[index];
        expectClose(
          line.top,
          painter?.top ?? NaN,
          `selection line ${index} top`,
        );
        expectClose(
          line.bottom,
          painter?.bottom ?? NaN,
          `selection line ${index} bottom`,
        );
        const baseline = painted.baselines[index];
        expectClose(
          baseline?.painted ?? NaN,
          line.top + (baseline?.belowLineTop ?? NaN),
          `painted line ${index} baseline`,
        );
      });
      const { breakOffsets } = painted;
      for (const [index, line] of painted.displayList.entries()) {
        const offset = line.bottom - painted.rowTop;
        if (breakOffsets && offset < painted.boxHeight - EPSILON) {
          const breaks = breakOffsets.some(
            (candidate) => Math.abs(candidate - offset) <= EPSILON,
          );
          if (!breaks) {
            throw new Error(
              `row break offsets ${JSON.stringify(breakOffsets)} miss line ${index} bottom ${offset.toFixed(3)}`,
            );
          }
        }
      }
      expectClose(
        painted.painterContentTop,
        first.top,
        "page painter content top",
      );
      expectClose(
        painted.painterContentLeft,
        first.left,
        "page painter content left",
      );
      for (const click of painted.clicks) {
        if (click.rowIndex !== subjectRowIndex(scenario)) {
          throw new Error(
            `click at line ${click.line} maps to row ${String(click.rowIndex)}`,
          );
        }
        expectClose(
          click.cellLocalY ?? NaN,
          click.pageY - first.top,
          `click mapping line ${click.line} y`,
        );
      }

      const fits =
        painted.measuredHeight + insetTop + scenario.bottom <=
        painted.boxHeight + EPSILON;
      // A row without an exact height is as tall as its content and the bands
      // its page shows: a continuation sizes its opening row for its own page.
      if (!fits && scenario.rowKind === "auto") {
        throw new Error(
          `row height ${painted.boxHeight.toFixed(3)} leaves no room for content ${painted.measuredHeight.toFixed(3)} and bands ${(insetTop + scenario.bottom).toFixed(3)}`,
        );
      }
      if (!fits) {
        expectClose(first.top, innerTop, "overflowing content top");
        return;
      }
      if (first.top < innerTop - EPSILON) {
        throw new Error(
          `first line top ${first.top.toFixed(3)} above inner top ${innerTop.toFixed(3)}`,
        );
      }
      if (last.bottom > innerBottom + EPSILON) {
        throw new Error(
          `last line bottom ${last.bottom.toFixed(3)} below inner bottom ${innerBottom.toFixed(3)}`,
        );
      }
      switch (scenario.align) {
        case "none":
        case "top":
          expectClose(first.top, innerTop, "top-aligned first line top");
          break;
        case "bottom":
          expectClose(
            last.bottom,
            innerBottom,
            "bottom-aligned last line bottom",
          );
          break;
        case "center":
          expectClose(
            first.top - innerTop,
            innerBottom - last.bottom,
            "centred space above",
          );
          break;
        default:
          scenario.align satisfies never;
          throw new Error(`Unknown alignment ${String(scenario.align)}`);
      }
    },
    { charWidth: fixedCharWidth(5) },
  );
};

describe("table cell content top", () => {
  test(
    "every reader places a cell's lines inside its border bands",
    async () => {
      await assertProperty(
        fc.property(scenarioArbitrary, (scenario) => {
          checkScenario(scenario);
        }),
        {
          numRuns: 200,
          id: "table cell content top agrees across readers",
          examples: [
            // A tight exact row clips its one line, whose regions sit in the
            // cell's clip group.
            [
              {
                top: 1,
                bottom: 0.5,
                left: 1,
                aboveBottom: 0,
                padTop: 0,
                padBottom: 0,
                align: "none",
                rowKind: "exactTight",
                lineCount: 1,
                layout: "single",
              },
            ],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test("a bordered bottom-aligned exact cell ends its last line at the inner bottom", () => {
    expect(() => {
      checkScenario({
        top: 4,
        bottom: 4,
        left: 1,
        aboveBottom: 0,
        padTop: 0,
        padBottom: 0,
        align: "bottom",
        rowKind: "exactRoomy",
        lineCount: 2,
        layout: "single",
      });
    }).not.toThrow();
  });
});
