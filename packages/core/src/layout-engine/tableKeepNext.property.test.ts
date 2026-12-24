import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import type {
  FlowBlock,
  Layout,
  LayoutOptions,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableFragment,
  TableMeasure,
} from "./types";

const LINE = 16;
const MARGIN = 20;
const BODY = 200;
const SEPARATOR = 10;
const NOTE = 12;

const OPTIONS: LayoutOptions = {
  pageSize: { w: 400, h: BODY + 2 * MARGIN },
  margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
  footnoteSeparator: { height: SEPARATOR, ruleTop: 4 },
  tableHeaderGroupStart: "keep-together",
};
const TWO_COLUMNS: LayoutOptions = {
  ...OPTIONS,
  columns: { count: 2, gap: 20 },
};

type Placed<B extends FlowBlock, M extends Measure> = { block: B; measure: M };

const paragraph = (
  id: string,
  lineCount: number,
  { keepNext = false, note }: { keepNext?: boolean; note?: number } = {},
): Placed<ParagraphBlock, ParagraphMeasure> => ({
  block: {
    kind: "paragraph",
    id,
    runs: Array.from({ length: lineCount }, (_, line) => ({
      kind: "text" as const,
      text: "line",
      ...(line === 0 && note !== undefined ? { footnoteRefId: note } : {}),
    })),
    attrs: { keepNext, widowControl: false },
  },
  measure: {
    kind: "paragraph",
    lines: Array.from({ length: lineCount }, (_, line) => ({
      fromRun: line,
      toRun: line,
      fromChar: 0,
      toChar: 4,
      width: 100,
      height: LINE,
      lineHeight: LINE,
      ascent: 12,
      descent: 4,
      baseline: 12,
    })),
    totalHeight: lineCount * LINE,
  },
});

type RowSpec = {
  lines: number;
  keepNext: boolean;
  cantSplit?: boolean;
  header?: boolean;
  hidden?: boolean;
  note?: number | undefined;
};

const table = (
  id: string,
  specs: readonly RowSpec[],
): Placed<TableBlock, TableMeasure> => {
  const contents = specs.map((spec, row) =>
    paragraph(`${id}-${row}`, spec.lines, {
      keepNext: spec.keepNext,
      ...(spec.note === undefined ? {} : { note: spec.note }),
    }),
  );
  const heights = specs.map((spec) => (spec.hidden ? 0 : spec.lines * LINE));
  return {
    block: {
      kind: "table",
      id,
      columnWidths: [160],
      rows: specs.map((spec, row) => ({
        id: `${id}-r${row}`,
        ...(spec.header ? { isHeader: true } : {}),
        ...(spec.cantSplit ? { cantSplit: true } : {}),
        ...(spec.hidden ? { hidden: true } : {}),
        cells: [
          {
            id: `${id}-r${row}-c0`,
            blocks: [contents[row]!.block],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
          },
        ],
      })),
    },
    measure: {
      kind: "table",
      columnWidths: [160],
      totalWidth: 160,
      totalHeight: heights.reduce((sum, height) => sum + height, 0),
      rows: specs.map((_, row) => ({
        height: heights[row]!,
        cells: [
          {
            width: 160,
            height: heights[row]!,
            blocks: [contents[row]!.measure],
          },
        ],
      })),
    },
  };
};

const layoutOf = (
  placed: readonly Placed<FlowBlock, Measure>[],
  options = OPTIONS,
): Layout =>
  layoutDocument(
    placed.map(({ block }) => block),
    placed.map(({ measure }) => measure),
    options,
  );

const pageIds = (layout: Layout): string[][] =>
  layout.pages.map((page) =>
    page.fragments.map(({ blockId }) => String(blockId)),
  );

const tableFragments = (layout: Layout, id = "t") =>
  layout.pages.flatMap((page) =>
    page.fragments
      .filter(
        (fragment): fragment is TableFragment =>
          fragment.kind === "table" && fragment.blockId === id,
      )
      .map((fragment) => ({ page: page.number, fragment })),
  );

/** `page:fromRow-toRow` of each fragment, `+h` under repeated header rows. */
const rowRanges = (layout: Layout, id = "t"): string[] =>
  tableFragments(layout, id).map(
    ({ page, fragment }) =>
      `${page}:${fragment.fromRow}-${fragment.toRow}${fragment.headerRowCount ? "+h" : ""}`,
  );

const rows = (count: number, lines: number, keepNext = true): RowSpec[] =>
  Array.from({ length: count }, () => ({ lines, keepNext }));

describe("w:keepNext between table rows", () => {
  test("moves rows that fit one page together to the next page", () => {
    const layout = layoutOf([
      paragraph("above", 8),
      table("t", [...rows(3, 2), { lines: 2, keepNext: false }]),
    ]);
    expect(rowRanges(layout)).toEqual(["2:0-4"]);
  });

  test("breaks a table before a chain that starts inside it", () => {
    const layout = layoutOf([
      table("t", [
        ...rows(4, 2, false),
        ...rows(2, 2),
        { lines: 2, keepNext: false },
      ]),
    ]);
    expect(rowRanges(layout)).toEqual(["1:0-4", "2:4-7"]);
  });

  test("needs only the first line of the breakable row a chain ends at", () => {
    const layout = layoutOf([
      paragraph("above", 6),
      table("t", [...rows(2, 2), { lines: 6, keepNext: false }]),
    ]);
    expect(rowRanges(layout)).toEqual(["1:0-2", "1:2-3", "2:2-3"]);
  });

  test("moves a kept table, a kept blank and the next kept table together", () => {
    const layout = layoutOf([
      paragraph("above", 7),
      table("title", rows(1, 1)),
      paragraph("blank", 1, { keepNext: true }),
      table("t", [...rows(4, 1), { lines: 2, keepNext: true }]),
      paragraph("below", 1),
    ]);
    expect(pageIds(layout)).toEqual([
      ["above"],
      ["title", "blank", "t", "below"],
    ]);
  });

  test("leaves no gap above a joined group taller than a page", () => {
    const layout = layoutOf([
      paragraph("above", 4),
      paragraph("heading", 1, { keepNext: true }),
      table("t", rows(15, 2)),
      paragraph("below", 1),
    ]);
    expect(pageIds(layout)[0]?.slice(0, 3)).toEqual(["above", "heading", "t"]);
    expect(rowRanges(layout)[0]).toBe("1:0-3");
  });

  test("leaves a heading above a chain that a page holds without the heading only", () => {
    const layout = layoutOf([
      paragraph("above", 4),
      paragraph("heading", 1, { keepNext: true }),
      table("t", [
        ...rows(5, 2),
        { lines: 2, keepNext: false, cantSplit: true },
      ]),
    ]);
    expect(pageIds(layout)[0]?.slice(0, 3)).toEqual(["above", "heading", "t"]);
  });

  test("does not tie a row by a hidden paragraph mark in its cell", () => {
    const above = paragraph("above", 8);
    const placed = table("t", rows(4, 2));
    for (const row of placed.block.rows) {
      for (const block of row.cells.flatMap((cell) => cell.blocks)) {
        if (block.kind === "paragraph") {
          block.attrs = { ...block.attrs, collapsedHiddenMark: true };
        }
      }
    }
    expect(rowRanges(layoutOf([above, placed]))).toEqual(
      rowRanges(layoutOf([above, table("t", rows(4, 2, false))])),
    );
  });

  test("moves the header rows with the chain below them", () => {
    const layout = layoutOf([
      paragraph("above", 8),
      table("t", [
        { lines: 2, keepNext: false, header: true },
        { lines: 2, keepNext: true },
        { lines: 2, keepNext: false },
      ]),
    ]);
    expect(rowRanges(layout)).toEqual(["2:0-3"]);
  });

  test("leaves no blank column before a chain the next column holds no better", () => {
    // The note in the first column takes both columns' height.
    const layout = layoutOf(
      [
        paragraph("above", 1, { note: 1 }),
        table("t", [
          ...rows(5, 2),
          { lines: 2, keepNext: false, cantSplit: true },
        ]),
      ],
      { ...TWO_COLUMNS, footnoteHeightById: new Map([[1, NOTE]]) },
    );
    expect(rowRanges(layout)).toEqual(["1:0-5", "1:5-6"]);
  });

  test("counts the chain's notes against the next page as against this one", () => {
    // 160px of rows and 60px of notes fit no page.
    const layout = layoutOf(
      [
        paragraph("above", 2),
        table("t", [
          { lines: 5, keepNext: true, note: 1 },
          { lines: 5, keepNext: false, cantSplit: true },
        ]),
      ],
      { ...OPTIONS, footnoteHeightById: new Map([[1, 50]]) },
    );
    expect(rowRanges(layout)[0]).toBe("1:0-1");
  });

  test("reads each row a bounded number of times", () => {
    const rowCount = 3000;
    const readsWith = (keepNext: boolean) => {
      const { block, measure } = table("t", rows(rowCount, 1, keepNext));
      const reads = { keepNext: 0, height: 0 };
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const content of cell.blocks) {
            if (content.kind !== "paragraph") {
              continue;
            }
            content.attrs = {
              widowControl: false,
              get keepNext() {
                reads.keepNext += 1;
                return keepNext;
              },
            };
          }
        }
      }
      for (const row of measure.rows) {
        const { height } = row;
        Object.defineProperty(row, "height", {
          get: () => {
            reads.height += 1;
            return height;
          },
        });
      }
      layoutOf([{ block, measure }]);
      return reads;
    };
    const kept = readsWith(true);
    const plain = readsWith(false);
    expect(kept.keepNext).toBeLessThanOrEqual(8 * rowCount);
    expect(kept.height).toBeLessThanOrEqual(plain.height + 8 * rowCount);
  });
});

type Band = { from: number; to: number };

/** The rule spelled out: runs of rows tied by `keepNext`, headers included. */
const chainsOf = (specs: readonly RowSpec[], headerCount: number): Band[] => {
  const chains: Band[] = [];
  for (let from = 0; from < specs.length; from = chains.at(-1)!.to) {
    let to = from + 1;
    while (to < specs.length && specs[to - 1]!.keepNext) {
      to += 1;
    }
    chains.push({ from, to });
  }
  const body = chains.find(({ to }) => to > headerCount);
  if (body && body.to - body.from > 1) {
    body.from = 0;
  }
  return chains.filter(
    ({ from, to }) =>
      to - from > 1 && (from >= headerCount || to > headerCount),
  );
};

const rowArb = fc.record({
  lines: fc.integer({ min: 1, max: 5 }),
  keepNext: fc.boolean(),
  cantSplit: fc.boolean(),
  hasNote: fc.integer({ min: 0, max: 5 }).map((value) => value === 0),
});

type Heading = "none" | "paragraph" | "table";

const HEADING_LINES = { none: 0, paragraph: 1, table: 2 } as const;

/** What `w:keepNext` ties to the top of the table: one block, or two. */
const headingBlocks = (heading: Heading): Placed<FlowBlock, Measure>[] => {
  switch (heading) {
    case "none":
      return [];
    case "paragraph":
      return [paragraph("heading", 1, { keepNext: true })];
    case "table":
      return [
        table("heading", rows(1, 1)),
        paragraph("blank", 1, { keepNext: true }),
      ];
    default:
      heading satisfies never;
      return [];
  }
};

const documentArb = fc.record({
  aboveLines: fc.integer({ min: 0, max: 12 }),
  heading: fc.constantFrom<Heading>("none", "paragraph", "table"),
  headerCount: fc.integer({ min: 0, max: 2 }),
  body: fc.array(rowArb, { minLength: 1, maxLength: 14 }),
  columns: fc.constantFrom(1, 2),
  keepNextOverflow: fc.constantFrom("move-chain", "split-nearest"),
});

describe("generated tables with w:keepNext rows", () => {
  test(
    "keeps every chain a region holds in one region, and places each row once",
    () => {
      assertProperty(
        fc.property(documentArb, (input) => {
          const single = input.columns === 1;
          const specs: RowSpec[] = [
            ...Array.from({ length: input.headerCount }, () => ({
              lines: 1,
              keepNext: false,
              header: true,
            })),
            ...input.body.map(({ hasNote, ...row }, index) => ({
              ...row,
              // Notes of one column shorten the other, so only one column
              // makes "a fresh region" a single height.
              note: single && hasNote ? index + 1 : undefined,
            })),
          ];
          const placed = [
            ...(input.aboveLines > 0
              ? [paragraph("above", input.aboveLines)]
              : []),
            ...headingBlocks(input.heading),
            table("t", specs),
          ];
          const layout = layoutOf(placed, {
            ...(single ? OPTIONS : TWO_COLUMNS),
            keepNextOverflow: input.keepNextOverflow,
            footnoteHeightById: new Map(
              specs.flatMap(({ note }) =>
                note === undefined ? [] : [[note, NOTE] as const],
              ),
            ),
          });

          const fragments = tableFragments(layout);
          let nextRow = 0;
          for (const { fragment } of fragments) {
            expect(fragment.fromRow).toBe(
              fragment.topClip === undefined ? nextRow : nextRow - 1,
            );
            nextRow = fragment.toRow;
          }
          expect(nextRow).toBe(specs.length);
          for (const page of layout.pages) {
            expect(page.fragments.length).toBeGreaterThan(0);
          }

          const regionOf = (row: number): string[] => [
            ...new Set(
              fragments
                .filter(
                  ({ fragment }) =>
                    fragment.fromRow <= row && row < fragment.toRow,
                )
                .map(({ page, fragment }) => `${page}:${fragment.x}`),
            ),
          ];
          const headerHeight = input.headerCount * LINE;
          for (const { from, to } of chainsOf(specs, input.headerCount)) {
            const chain = specs.slice(from, to);
            const notes = chain.filter(({ note }) => note !== undefined).length;
            const headingHeight =
              from === 0 ? HEADING_LINES[input.heading] * LINE : 0;
            const need =
              chain.reduce((sum, { lines }) => sum + lines * LINE, 0) +
              (from >= input.headerCount && from > 0 ? headerHeight : 0) +
              headingHeight +
              (notes > 0 ? notes * NOTE + SEPARATOR : 0);
            if (need > BODY) {
              continue;
            }
            const [region] = regionOf(from);
            for (let row = from; row < to - 1; row += 1) {
              expect(regionOf(row)).toEqual([region!]);
            }
            expect(regionOf(to - 1)[0]).toBe(region!);
            if (headingHeight > 0) {
              const headingPage = layout.pages.find((page) =>
                page.fragments.some(({ blockId }) => blockId === "heading"),
              );
              expect(region).toStartWith(`${headingPage?.number}:`);
            }
          }
        }),
        { id: "core.layout.table-keep-next-chains", numRuns: 300 },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "lays out a chain no region holds as if its rows were not tied",
    () => {
      assertProperty(
        fc.property(
          fc.record({
            aboveLines: fc.integer({ min: 0, max: 12 }),
            heading: fc.boolean(),
            headerCount: fc.integer({ min: 0, max: 2 }),
            lines: fc.array(fc.integer({ min: 1, max: 5 }), {
              minLength: 14,
              maxLength: 30,
            }),
            cantSplit: fc.boolean(),
            columns: fc.constantFrom(1, 2),
          }),
          (input) => {
            const layoutWith = (keepNext: boolean) =>
              layoutOf(
                [
                  ...(input.aboveLines > 0
                    ? [paragraph("above", input.aboveLines)]
                    : []),
                  ...(input.heading
                    ? [paragraph("heading", 1, { keepNext: true })]
                    : []),
                  table("t", [
                    ...Array.from({ length: input.headerCount }, () => ({
                      lines: 1,
                      keepNext: false,
                      header: true,
                    })),
                    ...input.lines.map((lines) => ({
                      lines,
                      keepNext,
                      cantSplit: input.cantSplit,
                    })),
                  ]),
                  paragraph("below", 1),
                ],
                input.columns === 1 ? OPTIONS : TWO_COLUMNS,
              );
            expect(layoutWith(true).pages).toEqual(layoutWith(false).pages);
          },
        ),
        { id: "core.layout.table-keep-next-oversized-chain", numRuns: 150 },
      );
    },
    propertyTestTimeout(30_000),
  );
});
