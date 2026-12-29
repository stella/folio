import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { layoutDocument } from "../index";
import { resolveEffectiveParagraphSpacingTree } from "../paragraphSpacing";
import type {
  ColumnLayout,
  FlowBlock,
  Fragment,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
} from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureBlocks } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { settleBodyFloatingWrap } from "./raisedTableWrap";
import {
  recordFragmentColumn,
  recordTableReaches,
  settleTablePageEnds,
} from "./tablePageEnds";

const PAGE = { w: 800, h: 1000 };
const MARGINS = { top: 50, bottom: 50, left: 100, right: 100 };
const LINE = 20;
const TABLE_WIDTH = 100;
/** Table width and its default distance from text. */
const BESIDE = 112;

const TWO_COLUMNS: ColumnLayout = { count: 2, gap: 40 };

type Side = "left" | "right";

const text = (
  id: string,
  words: number,
  attrs: ParagraphBlock["attrs"] = {},
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text: "word ".repeat(words) }],
  attrs: {
    widowControl: false,
    spacing: {
      before: 0,
      after: 0,
      line: LINE,
      lineRule: "exact",
      lineUnit: "px",
    },
    ...attrs,
  },
});

const table = (
  id: string,
  height: number,
  side: Side = "left",
): TableBlock => ({
  kind: "table",
  id,
  columnWidths: [TABLE_WIDTH],
  rows: [
    {
      id: `${id}-row`,
      height,
      heightRule: "exact",
      cells: [{ id: `${id}-cell`, blocks: [text(`${id}-text`, 1)] }],
    },
  ],
  floating: {
    horzAnchor: "text",
    vertAnchor: "text",
    tblpXSpec: side,
    tblpY: 0,
  },
});

const layOut = (blocks: FlowBlock[], columns?: ColumnLayout) => {
  let measured = 0;
  const width = columns ? (600 - columns.gap) / columns.count : 600;
  const measure = (inputs?: Parameters<typeof measureBlocks>[5]) => {
    measured += 1;
    return measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      width,
      NO_FIELD_VALUES,
      MARGINS.top,
      {
        pageWidth: PAGE.w,
        pageHeight: PAGE.h,
        marginLeft: MARGINS.left,
        marginRight: MARGINS.right,
        marginBottom: MARGINS.bottom,
        ...(columns ? { columnCount: columns.count } : {}),
      },
      inputs,
    );
  };
  const { layout, measures } = settleBodyFloatingWrap({
    blocks,
    measures: measure(),
    layout: (current) =>
      layoutDocument(blocks, current, {
        pageSize: PAGE,
        margins: MARGINS,
        ...(columns ? { columns } : {}),
      }),
    measure,
  });

  const lines = layout.pages.flatMap(({ fragments }, page) => {
    const tables = fragments.flatMap((fragment) =>
      fragment.kind === "table" && fragment.isFloating ? [fragment] : [],
    );
    return fragments.flatMap((fragment) => {
      const measureOf =
        measures[blocks.findIndex(({ id }) => id === fragment.blockId)];
      if (fragment.kind !== "paragraph" || measureOf?.kind !== "paragraph") {
        return [];
      }
      let top = fragment.y;
      return measureOf.lines
        .slice(fragment.fromLine, fragment.toLine)
        .map((line) => {
          top += line.floatSkipBefore ?? 0;
          const y = top;
          top += line.lineHeight;
          const beside = tables.filter(
            (entry) =>
              entry.y < top - 1 &&
              entry.y + entry.height > y + 1 &&
              entry.x < fragment.x + fragment.width &&
              entry.x + entry.width > fragment.x,
          );
          const isLeft = (x: number) => x < fragment.x + fragment.width / 2;
          return {
            blockId: String(fragment.blockId),
            page,
            x: fragment.x,
            y,
            actual: [line.leftOffset ?? 0, line.rightOffset ?? 0],
            // What the tables on this line's own page and column take.
            expected: [
              beside.some(({ x }) => isLeft(x)) ? BESIDE : 0,
              beside.some(({ x }) => !isLeft(x)) ? BESIDE : 0,
            ],
          };
        });
    });
  });
  return { layout, lines, measured };
};

type Laid = ReturnType<typeof layOut>;

const expectOwnPageWraps = ({ lines }: Laid): void => {
  expect(
    lines.filter(({ actual, expected }) => !Bun.deepEquals(actual, expected)),
  ).toEqual([]);
};

const pagesOf = ({ lines }: Laid, id: string): number[] => [
  ...new Set(
    lines.flatMap(({ blockId, page }) => (blockId === id ? [page] : [])),
  ),
];

const inFakeText = (run: () => void): void =>
  withFakeTextMeasure(run, { charWidth: fixedCharWidth(5) });

const HOSTS = [
  { name: "plain", picture: false },
  { name: "with a wrapped picture", picture: true },
];

test.each(HOSTS)(
  "a kept paragraph $name that moves on is as wide as its own page allows",
  ({ picture }) => {
    inFakeText(() => {
      const host = text("host", 350, { keepLines: true });
      if (picture) {
        host.runs.push({
          kind: "image",
          src: "picture.png",
          width: 88,
          height: 60,
          wrapType: "square",
          displayMode: "float",
          distLeft: 12,
          distRight: 12,
          position: {
            horizontal: { relativeTo: "margin", align: "right" },
            vertical: { relativeTo: "paragraph", posOffset: 0 },
          },
        });
      }
      const result = layOut([table("table", 850), text("lead", 700), host]);
      expect(pagesOf(result, "lead")).toEqual([0]);
      expect(pagesOf(result, "host")).toEqual([1]);
      const left = result.lines.flatMap(({ blockId, actual }) =>
        blockId === "host" ? [actual[0]] : [],
      );
      expect(left.every((offset) => offset === 0)).toBe(true);
      const right = result.lines.flatMap(({ blockId, actual }) =>
        blockId === "host" ? [actual[1]] : [],
      );
      expect(right.some((offset) => offset !== 0)).toBe(picture);
    });
  },
);

test("a page-anchored table continues at the same x and releases the following text", () => {
  inFakeText(() => {
    const anchored = table("anchored", 100);
    anchored.floating = {
      vertAnchor: "page",
      tblpY: 630,
      horzAnchor: "page",
      tblpX: 120,
    };
    anchored.rows = Array.from(
      { length: 6 },
      (_, i) => table(String(i), 100).rows,
    ).flat();
    const result = layOut([
      table("first", 80, "right"),
      anchored,
      text("after", 10),
    ]);
    const pieces = result.layout.pages.flatMap((page) =>
      page.fragments.flatMap((fragment) =>
        fragment.kind === "table" && fragment.blockId === anchored.id
          ? [fragment]
          : [],
      ),
    );
    expect(
      pieces.map(({ x, y, fromRow, toRow }) => [x, y, fromRow, toRow]),
    ).toEqual([
      [120, 630, 0, 3],
      [120, 50, 3, 6],
    ]);
    expect(result.lines[0]).toMatchObject({ page: 1, y: 350, actual: [0, 0] });
  });
});

test("a paragraph that continues on the next page is narrowed only beside the table", () => {
  inFakeText(() => {
    const result = layOut([
      table("table", 940),
      text("lead", 700),
      text("split", 600),
    ]);
    expect(pagesOf(result, "split")).toEqual([0, 1]);
    expectOwnPageWraps(result);
  });
});

test("a chain of kept paragraphs moves on together and to its full width", () => {
  inFakeText(() => {
    const result = layOut([
      table("table", 880),
      text("lead", 780),
      text("heading", 3, { keepNext: true }),
      text("subheading", 3, { keepNext: true }),
      text("body", 300, { keepLines: true }),
    ]);
    for (const id of ["heading", "subheading", "body"]) {
      expect(pagesOf(result, id)).toEqual([1]);
    }
    expectOwnPageWraps(result);
  });
});

test("text follows a table that itself moves to the next page", () => {
  inFakeText(() => {
    const result = layOut([
      table("first", 880),
      text("lead", 780),
      text("moved", 200, { keepLines: true }),
      table("second", 700, "right"),
      text("beside", 500),
    ]);
    expect(
      result.layout.pages.map(({ fragments }) =>
        fragments.flatMap(({ kind, blockId }) =>
          kind === "table" ? [blockId] : [],
        ),
      ),
    ).toEqual([["first"], ["second"]]);
    expect(pagesOf(result, "moved")).toEqual([1]);
    expectOwnPageWraps(result);
  });
});

test("text in the next column is not narrowed by a table in the first", () => {
  inFakeText(() => {
    const result = layOut([table("table", 940), text("body", 900)], {
      count: 2,
      gap: 40,
    });
    expect(new Set(result.lines.map(({ x }) => x)).size).toBe(2);
    expectOwnPageWraps(result);
  });
});

test("text that stays on the page of its table is measured once", () => {
  inFakeText(() => {
    const result = layOut([
      table("table", 300),
      text("lead", 700),
      text("next", 900),
    ]);
    expect(result.layout.pages.length).toBeGreaterThan(1);
    expectOwnPageWraps(result);
    expect(result.measured).toBe(1);
  });
});

/** Settle one paragraph beside one table over layouts made up per round. */
const settleRounds = (
  linesBeside: (round: number, besidePx: number | undefined) => number,
) => {
  const total = 60;
  const blocks = [table("table", 940), text("body", 1)];
  /** How much of the text each round measured beside the table. */
  const rounds: (number | undefined)[] = [];
  const result = settleTablePageEnds({
    blocks,
    settle: (ends) => {
      const besidePx = ends?.get("table")?.besidePx;
      const linesOnFirstPage = linesBeside(rounds.length, besidePx);
      rounds.push(besidePx);
      const body: ParagraphMeasure = {
        kind: "paragraph",
        lines: Array.from({ length: total }, () => ({
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 0,
          width: 0,
          ascent: LINE,
          descent: 0,
          lineHeight: LINE,
        })),
        totalHeight: total * LINE,
      };
      recordTableReaches(body, [{ tableId: "table", bottomPx: 940 }]);
      const place = (fragment: Fragment): Fragment => {
        recordFragmentColumn(fragment, 0);
        return fragment;
      };
      const part = (fromLine: number, toLine: number): Fragment[] =>
        fromLine === toLine
          ? []
          : [
              place({
                kind: "paragraph",
                blockId: "body",
                x: MARGINS.left,
                y: MARGINS.top,
                width: 600,
                height: (toLine - fromLine) * LINE,
                fromLine,
                toLine,
              }),
            ];
      const page = (number: number, fragments: Fragment[]) => ({
        number,
        logicalNumber: number,
        fragments,
        margins: MARGINS,
        size: PAGE,
      });
      return {
        measures: [
          {
            kind: "table",
            rows: [],
            columnWidths: [TABLE_WIDTH],
            totalWidth: TABLE_WIDTH,
            totalHeight: 940,
          },
          body,
        ],
        layout: {
          pageSize: PAGE,
          pages: [
            page(1, [
              place({
                kind: "table",
                blockId: "table",
                x: MARGINS.left,
                y: MARGINS.top,
                width: TABLE_WIDTH,
                height: 940,
                fromRow: 0,
                toRow: 1,
                isFloating: true,
              }),
              ...part(0, linesOnFirstPage),
            ]),
            page(2, part(linesOnFirstPage, total)),
          ],
        },
      };
    },
  });
  const bodyPart = result.layout.pages[0]?.fragments.find(
    ({ kind }) => kind === "paragraph",
  );
  return {
    rounds,
    settledLines: bodyPart?.kind === "paragraph" ? bodyPart.toLine : 0,
  };
};

test("placements that alternate end with the text narrowed by the table", () => {
  const { rounds, settledLines } = settleRounds((_round, besidePx) =>
    besidePx === 0 ? 20 : 0,
  );
  expect(rounds).toEqual([undefined, 0, 20 * LINE, 0, undefined]);
  expect(settledLines).toBe(0);
});

test("placements that never settle end at the round limit", () => {
  const { rounds, settledLines } = settleRounds((round) => 40 - round);
  expect(rounds.length).toBe(7);
  // Every round only moved text away from the table, so the last one is clear.
  expect(settledLines).toBe(34);
});

const flowArb = fc.array(
  fc.oneof(
    {
      weight: 3,
      arbitrary: fc.record({
        type: fc.constant("text"),
        words: fc.integer({ min: 1, max: 700 }),
        keepLines: fc.boolean(),
        keepNext: fc.boolean(),
      }),
    },
    {
      weight: 1,
      arbitrary: fc.record({
        type: fc.constant("table"),
        rows: fc.integer({ min: 2, max: 48 }),
        side: fc.constantFrom<Side>("left", "right"),
      }),
    },
  ),
  { minLength: 2, maxLength: 9 },
);

test(
  "every line clears the tables on its own page, and only those",
  async () => {
    await assertProperty(
      fc.property(flowArb, fc.boolean(), (flow, inColumns) => {
        const blocks = flow.map((entry, index): FlowBlock =>
          "rows" in entry
            ? table(`table-${index}`, entry.rows * LINE, entry.side)
            : text(`text-${index}`, entry.words, {
                keepLines: entry.keepLines,
                keepNext: entry.keepNext,
              }),
        );
        inFakeText(() => {
          expectOwnPageWraps(
            layOut(
              [...blocks, text("end", 1)],
              inColumns ? TWO_COLUMNS : undefined,
            ),
          );
        });
      }),
      { id: "folio-core.floating-table-page-ends", numRuns: 150 },
    );
  },
  propertyTestTimeout(20_000),
);

const tallAnchor = (
  floating: NonNullable<TableBlock["floating"]>,
): TableBlock => ({
  ...table("tall", 100),
  floating,
  rows: Array.from({ length: 11 }, (_, i) => table(String(i), 100).rows).flat(),
});

test("a high anchor cannot cover text already placed", () => {
  inFakeText(() => {
    const { layout, lines } = layOut([
      text("lead", 22),
      tallAnchor({ vertAnchor: "page", tblpY: 50 }),
    ]);
    expect(
      layout.pages[0]?.fragments.find((f) => f.kind === "table")?.y,
    ).toBeGreaterThanOrEqual((lines.at(-1)?.y ?? 0) + LINE);
  });
});

test("a bottom margin anchor leaves no empty opening sheet", () => {
  inFakeText(() => {
    const anchored = table("bottom", 100);
    anchored.floating = { vertAnchor: "page", tblpY: 970 };
    const { layout } = layOut([anchored]);
    expect(layout.pages[0]?.fragments[0]?.blockId).toBe("bottom");
  });
});

for (const horzAnchor of ["page", "margin"] as const) {
  test(`a ${horzAnchor} table opens a new sheet across columns`, () => {
    inFakeText(() => {
      const { layout } = layOut(
        [tallAnchor({ vertAnchor: "page", tblpY: 50, horzAnchor, tblpX: 120 })],
        TWO_COLUMNS,
      );
      expect(layout.pages.map((page) => page.fragments.length)).toEqual([1, 1]);
    });
  });
}

test("a raised paginated table leaves preceding line widths intact", () => {
  inFakeText(() => {
    const result = layOut([
      text("lead", 22),
      tallAnchor({ vertAnchor: "text", tblpY: -40, topFromText: 40 }),
    ]);
    expectOwnPageWraps(result);
  });
});

test("an empty carrier keeps the first table on the opening sheet", () => {
  inFakeText(() => {
    const carrier = text("carrier", 0, { suppressEmptyParagraphHeight: true });
    carrier.runs = [];
    const anchored = table("bottom", 100);
    anchored.floating = { vertAnchor: "page", tblpY: 970 };
    const { layout } = layOut([carrier, anchored]);
    expect(layout.pages[0]?.fragments[0]).toMatchObject({
      paginationRole: "empty-carrier",
      height: 0,
    });
    expect(layout.pages[0]?.fragments[1]?.blockId).toBe("bottom");
  });
});

for (const x of [120, 350, 440]) {
  test(`a slice at x=${x} reserves only the columns it reaches`, () => {
    inFakeText(() => {
      const { layout } = layOut(
        [
          tallAnchor({
            vertAnchor: "page",
            tblpY: 50,
            horzAnchor: "page",
            tblpX: x,
          }),
          { kind: "columnBreak", id: "next" },
          text("tail", 1),
        ],
        TWO_COLUMNS,
      );
      const last = layout.pages.at(-1)?.fragments;
      expect(last?.[0]).toMatchObject({ kind: "table", x, y: 50, height: 200 });
      expect(last?.[1]).toMatchObject({
        blockId: "tail",
        x: 420,
        y: x + TABLE_WIDTH > 420 ? 250 : 50,
      });
    });
  });
}

test("a slice in the third column leaves the second column open", () => {
  inFakeText(() => {
    const { layout } = layOut(
      [
        tallAnchor({
          vertAnchor: "page",
          tblpY: 50,
          horzAnchor: "page",
          tblpX: 550,
        }),
        { kind: "columnBreak", id: "middle" },
        text("middle-text", 1),
        { kind: "columnBreak", id: "last" },
        text("last-text", 1),
      ],
      { count: 3, gap: 30 },
    );
    const last = layout.pages.at(-1)?.fragments;
    expect(last?.[1]).toMatchObject({ blockId: "middle-text", y: 50 });
    expect(last?.[2]).toMatchObject({ blockId: "last-text", y: 250 });
  });
});
