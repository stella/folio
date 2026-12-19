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
import { hitTestTableCell } from "../layout-bridge/engine/hitTest";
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
  /** `belowOwner`: a row above whose cell owns the shared edge. */
  readonly layout: "single" | "belowOwner";
};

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
  layout: fc.constantFrom("single", "belowOwner"),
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

const buildTable = (
  scenario: Scenario,
  exactHeight: number | undefined,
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
  const subjectRow: TableRow = {
    id: "subject-row",
    cells: [subject],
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
  };
  return {
    kind: "table",
    id: "t",
    columnWidths: [200],
    rows:
      scenario.layout === "belowOwner" ? [aboveRow, subjectRow] : [subjectRow],
  };
};

const tableMeasureOf = (measures: readonly Measure[]): TableMeasure => {
  const measure = measures.at(0);
  if (measure?.kind !== "table") {
    throw new Error("Expected a table measure");
  }
  return measure;
};

const subjectRowIndex = (scenario: Scenario): number =>
  scenario.layout === "belowOwner" ? 1 : 0;

type LineBox = { readonly top: number; readonly bottom: number };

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
  readonly boxHeight: number;
  readonly measuredHeight: number;
  readonly displayList: readonly (LineBox & { readonly left: number })[];
  readonly selection: readonly LineBox[];
  /** Each line's painted glyph baseline, and how far below its top layout measured it. */
  readonly baselines: readonly {
    readonly painted: number;
    readonly belowLineTop: number;
  }[];
  readonly breakOffsets: readonly number[];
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
  const autoTable = buildTable(scenario, undefined);
  const autoMeasure = tableMeasureOf(
    measureBlocks([autoTable], CONTENT_WIDTH, NO_FIELD_VALUES),
  );
  const measuredHeight = autoMeasure.rows[rowIndex]?.cells[0]?.height ?? NaN;
  const insetSum =
    (scenario.layout === "belowOwner" ? 0 : scenario.top) + scenario.bottom;
  const exactHeights = {
    auto: undefined,
    exactRoomy: measuredHeight + ROOMY_EXTRA,
    // Layout adds the bottom padding below an exact height; this box holds
    // the content and padding but not both border bands.
    exactTight: measuredHeight - scenario.padBottom + insetSum / 2,
  } satisfies Record<Scenario["rowKind"], number | undefined>;
  const exactHeight = exactHeights[scenario.rowKind];
  const table =
    exactHeight === undefined ? autoTable : buildTable(scenario, exactHeight);
  const blocks: FlowBlock[] = [table];
  const measures =
    exactHeight === undefined
      ? [autoMeasure]
      : measureBlocks(blocks, CONTENT_WIDTH, NO_FIELD_VALUES);
  const measure = tableMeasureOf(measures);
  const layout: Layout = layoutDocument(blocks, measures, PAGE);
  const fragment = layout.pages[0]?.fragments.find(
    (candidate): candidate is TableFragment => candidate.kind === "table",
  );
  if (!fragment || fragment.fromRow !== 0 || fragment.toRow <= rowIndex) {
    throw new Error("Expected the whole table on the first page");
  }
  let rowTop = fragment.y;
  for (let index = 0; index < rowIndex; index += 1) {
    rowTop += measure.rows[index]?.height ?? 0;
  }

  const page = buildDisplayList({
    layout,
    blockLookup: new Map([["t", { block: table, measure }]]),
  }).pages.at(0);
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
    ).at(0);
    if (!rect) {
      throw new Error(`Selection paints no rect for ${text}`);
    }
    return { top: rect.y, bottom: rect.y + rect.height };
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
  const breakOffsets =
    buildTableRowBreakInfo(table, measure).breakOffsets[rowIndex] ?? [];
  const boxHeight = measure.rows[rowIndex]?.height ?? NaN;
  const firstPage = layout.pages[0];
  if (!firstPage) {
    throw new Error("Expected a first page");
  }
  const clicks = displayList.flatMap((line, index) => {
    const pageY = line.top + CLICK_DEPTH_PX;
    if (pageY >= rowTop + boxHeight) return [];
    const hit = hitTestTableCell(
      { pageIndex: 0, page: firstPage, pageY },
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
      const insetTop = scenario.layout === "belowOwner" ? 0 : scenario.top;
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
      for (const [index, line] of painted.displayList.entries()) {
        const offset = line.bottom - painted.rowTop;
        if (offset < painted.boxHeight - EPSILON) {
          const breaks = painted.breakOffsets.some(
            (candidate) => Math.abs(candidate - offset) <= EPSILON,
          );
          if (!breaks) {
            throw new Error(
              `row break offsets ${JSON.stringify(painted.breakOffsets)} miss line ${index} bottom ${offset.toFixed(3)}`,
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
