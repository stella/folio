import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import type {
  ColumnBreakBlock,
  ColumnBreakMeasure,
  FlowBlock,
  Layout,
  LayoutOptions,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  SectionBreakBlock,
  SectionBreakMeasure,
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

type NoteOnLine = { line: number; id: number };

const paragraph = (
  id: string,
  lineCount: number,
  {
    keepNext = false,
    keepLines = false,
    pageBreakBefore = false,
    note,
    notes = note === undefined ? [] : [{ line: 0, id: note }],
  }: {
    keepNext?: boolean;
    keepLines?: boolean;
    pageBreakBefore?: boolean;
    note?: number;
    notes?: readonly NoteOnLine[];
  } = {},
): Placed<ParagraphBlock, ParagraphMeasure> => ({
  block: {
    kind: "paragraph",
    id,
    runs: Array.from({ length: lineCount }, (_, line) => {
      const cited = notes.find((onLine) => onLine.line === line);
      return {
        kind: "text" as const,
        text: "line",
        ...(cited ? { footnoteRefId: cited.id } : {}),
      };
    }),
    attrs: {
      keepNext,
      widowControl: false,
      ...(keepLines ? { keepLines } : {}),
      ...(pageBreakBefore ? { pageBreakBefore } : {}),
    },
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
  notes?: readonly NoteOnLine[];
  /** Whether a second cell carries `w:keepNext`, which ties nothing. */
  decoys?: boolean;
  /** A stated least height, in lines. */
  statedLines?: number | undefined;
  /** Lines of a second cell merged over this row and the next. */
  mergedLines?: number | undefined;
};

const linesHigh = ({ lines, statedLines = 0 }: RowSpec): number =>
  Math.max(lines, statedLines);

const decoy = (id: string) => paragraph(id, 1, { keepNext: true });

const table = (
  id: string,
  specs: readonly RowSpec[],
): Placed<TableBlock, TableMeasure> => {
  const contents = specs.map((spec, row) =>
    paragraph(`${id}-${row}`, spec.lines, {
      keepNext: spec.keepNext,
      ...(spec.note === undefined ? {} : { note: spec.note }),
      ...(spec.notes ? { notes: spec.notes } : {}),
    }),
  );
  const heights = specs.map((spec) =>
    spec.hidden ? 0 : linesHigh(spec) * LINE,
  );
  const merged = specs.map(({ mergedLines }, row) =>
    mergedLines === undefined
      ? undefined
      : paragraph(`${id}-${row}-m`, mergedLines),
  );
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
        ...(spec.statedLines === undefined
          ? {}
          : { height: heights[row]!, heightRule: "atLeast" as const }),
        cells: [
          {
            id: `${id}-r${row}-c0`,
            blocks: [contents[row]!.block],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
          },
          ...(merged[row]
            ? [
                {
                  id: `${id}-r${row}-m`,
                  rowSpan: 2,
                  blocks: [merged[row].block],
                  padding: { top: 0, right: 0, bottom: 0, left: 0 },
                },
              ]
            : []),
          ...(spec.decoys
            ? [
                {
                  id: `${id}-r${row}-c1`,
                  blocks: [decoy(`${id}-${row}-d`).block],
                  padding: { top: 0, right: 0, bottom: 0, left: 0 },
                },
              ]
            : []),
        ],
      })),
    },
    measure: {
      kind: "table",
      columnWidths: [160],
      totalWidth: 160,
      totalHeight: heights.reduce((sum, height) => sum + height, 0),
      rows: specs.map((spec, row) => ({
        height: heights[row]!,
        ...(spec.statedLines === undefined
          ? {}
          : { heightSource: "minimum" as const }),
        cells: [
          {
            width: 160,
            height: heights[row]!,
            blocks: [contents[row]!.measure],
          },
          ...(merged[row]
            ? [
                {
                  width: 160,
                  height: merged[row].measure.totalHeight,
                  rowSpan: 2,
                  blocks: [merged[row].measure],
                },
              ]
            : []),
          ...(spec.decoys
            ? [
                {
                  width: 160,
                  height: heights[row]!,
                  blocks: [decoy(`${id}-${row}-d`).measure],
                },
              ]
            : []),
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

  test("ends a chain before a paragraph that opens a page by itself", () => {
    const annex = paragraph("annex", 1, { pageBreakBefore: true });
    expect(
      pageIds(layoutOf([paragraph("above", 8), table("t", rows(2, 2)), annex])),
    ).toEqual([["above", "t"], ["annex"]]);
    const heading = paragraph("heading", 1, { keepNext: true });
    expect(pageIds(layoutOf([paragraph("above", 11), heading, annex]))).toEqual(
      [["above", "heading"], ["annex"]],
    );
  });

  test("gives the last line of a kept paragraph to the page of its tied table", () => {
    const layout = layoutOf(
      [
        paragraph("above", 3),
        paragraph("lead", 5, { keepNext: true }),
        table("t", rows(2, 2)),
        paragraph("below", 1),
      ],
      { ...OPTIONS, keepNextOverflow: "split-nearest" },
    );
    expect(pageIds(layout)).toEqual([
      ["above", "lead"],
      ["lead", "t", "below"],
    ]);
  });

  test("starts a row with a note that no page holds beside its title row", () => {
    const layout = layoutOf(
      [
        paragraph("above", 8),
        table("t", [
          { lines: 1, keepNext: true },
          { lines: 14, keepNext: false, note: 1 },
        ]),
      ],
      { ...OPTIONS, footnoteHeightById: new Map([[1, 40]]) },
    );
    expect(rowRanges(layout)[0]).toBe("2:0-1");
    expect(rowRanges(layout)[1]).toBe("2:1-2");
  });

  test("ties a row by the first shown paragraph of its first cell", () => {
    const firstRowAfter = (
      firstCell: readonly FlowBlock[],
      row: { continuedFirstCell?: { keepNext: boolean } } = {},
    ) => {
      const placed = table("t", rows(2, 2, false));
      const first = placed.block.rows[0]!;
      const cell = first.cells[0]!;
      placed.block.rows[0] = {
        ...first,
        ...row,
        cells: [{ ...cell, blocks: [...firstCell] }],
      };
      return rowRanges(layoutOf([paragraph("above", 10), placed]))[0];
    };
    const plain = paragraph("plain", 1).block;
    const kept = paragraph("kept", 1, { keepNext: true }).block;
    const mark: ParagraphBlock = {
      ...kept,
      attrs: { keepNext: true, collapsedHiddenMark: true },
    };
    const nested = (keepNext: boolean) =>
      table("nested", rows(1, 1, keepNext)).block;
    const tied = "2:0-2";
    const untied = "1:0-1";

    expect(firstRowAfter([kept, plain])).toBe(tied);
    expect(firstRowAfter([plain, kept])).toBe(untied);
    expect(firstRowAfter([mark, plain])).toBe(untied);
    expect(firstRowAfter([mark, kept])).toBe(tied);
    expect(firstRowAfter([nested(true), plain])).toBe(tied);
    expect(firstRowAfter([nested(false), kept])).toBe(untied);
    expect(
      firstRowAfter([plain], { continuedFirstCell: { keepNext: true } }),
    ).toBe(tied);
    expect(
      firstRowAfter([kept], { continuedFirstCell: { keepNext: false } }),
    ).toBe(untied);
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

  test("moves a chain that columns starting mid-page are too short for to the next page", () => {
    const layoutBelow = (rowCount: number) =>
      layoutOf(
        [
          paragraph("section above", 6),
          CONTINUOUS_SECTION,
          paragraph("above", 2),
          table("t", rows(rowCount, 1)),
        ],
        TWO_COLUMNS,
      );
    // Each column has room for six lines on this page, and for twelve on the
    // next.
    expect(rowRanges(layoutBelow(6))).toEqual(["1:0-6"]);
    expect(rowRanges(layoutBelow(8))).toEqual(["2:0-8"]);
  });

  test("moves a kept group past a next column that is too short for it", () => {
    // The first column has no line left, and the second nine for the group's
    // ten.
    const layout = layoutOf(
      [
        paragraph("section above", 3),
        CONTINUOUS_SECTION,
        paragraph("above", 9),
        paragraph("lead", 5, { keepNext: true }),
        ...Array.from({ length: 4 }, (_, index) =>
          paragraph(`kept ${String(index)}`, 1, { keepNext: true }),
        ),
        paragraph("below", 1),
      ],
      TWO_COLUMNS,
    );
    expect(pageIds(layout)[0]).toEqual(["section above", "above"]);
    expect(layout.pages).toHaveLength(2);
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

  test("counts the note on the first line of a table below its heading", () => {
    // Heading and line fit in 24px, the 22px of the note do not.
    const layout = layoutOf(
      [
        paragraph("above", 10),
        paragraph("heading", 1, { keepNext: true }),
        table("t", [{ lines: 3, keepNext: false, note: 1 }]),
      ],
      { ...OPTIONS, footnoteHeightById: new Map([[1, NOTE]]) },
    );
    expect(pageIds(layout)).toEqual([["above"], ["heading", "t"]]);
  });

  test("keeps the whole header row a chain ends at beside its rows", () => {
    const layout = layoutOf([
      paragraph("above", 9),
      table("t", [
        { lines: 1, keepNext: true, header: true },
        { lines: 3, keepNext: false, header: true },
      ]),
    ]);
    expect(rowRanges(layout)).toEqual(["2:0-2"]);
  });

  test("keeps a heading with the whole header row below it", () => {
    const layout = layoutOf([
      paragraph("above", 9),
      paragraph("heading", 1, { keepNext: true }),
      table("t", [
        { lines: 1, keepNext: true },
        { lines: 3, keepNext: false, header: true },
      ]),
    ]);
    expect(pageIds(layout)).toEqual([["above"], ["heading", "t"]]);
  });

  test("leaves a header group no page holds with its heading beside that heading", () => {
    // The group and its note fit a page (198px), but not below the heading.
    const layout = layoutOf(
      [
        paragraph("above", 9),
        paragraph("heading", 1, { keepNext: true }),
        table("t", [
          { lines: 1, keepNext: false, header: true },
          { lines: 10, keepNext: false, note: 1 },
        ]),
      ],
      { ...OPTIONS, footnoteHeightById: new Map([[1, NOTE]]) },
    );
    // The header row, then the first lines of the row below it.
    expect(pageIds(layout).slice(0, 2)).toEqual([
      ["above"],
      ["heading", "t", "t"],
    ]);
    expect(rowRanges(layout).slice(0, 2)).toEqual(["2:0-1", "2:1-2"]);
  });

  test("gives a first row the whole column after the one with the picture", () => {
    const placed = table("t", [{ lines: 12, keepNext: false }]);
    placed.measure.bandSkipBefore = 20;
    const layout = layoutOf([paragraph("above", 12), placed], TWO_COLUMNS);
    expect(
      tableFragments(layout).map(({ page, fragment }) => [
        page,
        fragment.y,
        fragment.height,
      ]),
    ).toEqual([[1, MARGIN, 12 * LINE]]);
  });

  test("reads each row a bounded number of times", () => {
    const rowCount = 1000;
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

  test("prices each table's notes a bounded number of times", () => {
    const tableCount = 400;
    const notes = new Map(
      Array.from({ length: tableCount }, (_, note) => [note, 1]),
    );
    let reads = 0;
    const counted = new Map(notes);
    counted.get = (id) => {
      reads += 1;
      return notes.get(id);
    };
    layoutOf(
      Array.from({ length: tableCount }, (_, note) =>
        table(`t${String(note)}`, [{ lines: 1, keepNext: true, note }]),
      ),
      { ...OPTIONS, footnoteHeightById: counted },
    );
    expect(reads).toBeGreaterThan(tableCount);
    expect(reads).toBeLessThanOrEqual(40 * tableCount);
  });
});

/** Ends a one-column section; the next starts below it on the same page. */
const CONTINUOUS_SECTION: Placed<SectionBreakBlock, SectionBreakMeasure> = {
  block: {
    kind: "sectionBreak",
    id: "section",
    type: "continuous",
    columns: { count: 1, gap: 0 },
  },
  measure: { kind: "sectionBreak" },
};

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

const rowFields = {
  decoys: fc.boolean(),
  lines: fc.integer({ min: 1, max: 5 }),
  keepNext: fc.boolean(),
  cantSplit: fc.boolean(),
  hasNote: fc.integer({ min: 0, max: 5 }).map((value) => value === 0),
};
const rowArb = fc.record(rowFields);
const tiedRowArb = fc.record({
  ...rowFields,
  keepNext: fc.constant<boolean>(true),
});

/** Tied rows above a row no page holds. */
const tallRowBodyArb = fc
  .tuple(
    fc.array(tiedRowArb, { minLength: 1, maxLength: 3 }),
    fc.record({
      ...rowFields,
      lines: fc.integer({ min: 13, max: 16 }),
      keepNext: fc.constant<boolean>(false),
      hasNote: fc.boolean(),
    }),
  )
  .map(([titles, tall]) => titles.concat(tall));

type Heading = "none" | "paragraph" | "table" | "lead";

const HEADING_LINES = { none: 0, paragraph: 1, table: 2, lead: 5 } as const;

/** What `w:keepNext` ties to the top of the table: one block, or two. */
const headingBlocks = (heading: Heading): Placed<FlowBlock, Measure>[] => {
  switch (heading) {
    case "none":
      return [];
    case "paragraph":
      return [paragraph("heading", 1, { keepNext: true })];
    case "lead":
      return [paragraph("heading", 5, { keepNext: true })];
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
  heading: fc.constantFrom<Heading>("none", "paragraph", "table", "lead"),
  headerCount: fc.constantFrom(0, 0, 1, 2),
  body: fc.oneof(
    tallRowBodyArb,
    fc.array(rowArb, { minLength: 1, maxLength: 14 }),
    fc.array(tiedRowArb, { minLength: 1, maxLength: 5 }),
  ),
  below: fc.constantFrom("none", "paragraph", "annex"),
  belowLines: fc.integer({ min: 1, max: 6 }),
  columns: fc.constantFrom(1, 2),
  /** Lines of a one-column section above, on the page the columns start on. */
  sectionAboveLines: fc.constantFrom(0, 0, 3, 7, 10),
  keepNextOverflow: fc.constantFrom("move-chain", "split-nearest"),
});

describe("generated tables with w:keepNext rows", () => {
  test(
    "keeps every chain a region holds in one region, and places each row once",
    async () => {
      await assertProperty(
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
            ...(input.sectionAboveLines > 0
              ? [
                  paragraph("section above", input.sectionAboveLines),
                  CONTINUOUS_SECTION,
                ]
              : []),
            ...(input.aboveLines > 0
              ? [paragraph("above", input.aboveLines)]
              : []),
            ...headingBlocks(input.heading),
            table("t", specs),
          ];
          const options: LayoutOptions = {
            ...(single ? OPTIONS : TWO_COLUMNS),
            keepNextOverflow: input.keepNextOverflow,
            footnoteHeightById: new Map(
              specs.flatMap(({ note }) =>
                note === undefined ? [] : [[note, NOTE] as const],
              ),
            ),
          };
          const layout = layoutOf(
            input.below === "none"
              ? placed
              : [
                  ...placed,
                  paragraph("below", input.belowLines, {
                    keepLines: true,
                    pageBreakBefore: input.below === "annex",
                  }),
                ],
            options,
          );
          if (input.below === "annex") {
            // It opens a page by itself, so nothing before it depends on it.
            const alone = layoutOf(placed, options);
            expect(layout.pages.at(-1)?.fragments).toHaveLength(1);
            expect(
              layout.pages.slice(0, -1).map(({ fragments }) => fragments),
            ).toEqual(alone.pages.map(({ fragments }) => fragments));
          }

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
            const belowHeight =
              input.below === "paragraph" &&
              from === 0 &&
              specs.every(({ keepNext }) => keepNext)
                ? input.belowLines * LINE
                : 0;
            const last = chain.at(-1)!;
            const lastOpens =
              !last.cantSplit && last.lines * LINE + headerHeight > BODY;
            const need =
              chain
                .slice(0, -1)
                .reduce((sum, { lines }) => sum + lines * LINE, 0) +
              (lastOpens ? 1 : last.lines) * LINE +
              (from >= input.headerCount && from > 0 ? headerHeight : 0) +
              headingHeight +
              (notes > 0 ? notes * NOTE + SEPARATOR : 0);
            // In columns starting mid-page a heading paragraph may break, and
            // then only its last lines meet the chain.
            const headingBreaks =
              from === 0 &&
              input.sectionAboveLines > 0 &&
              layout.pages
                .flatMap((page) => page.fragments)
                .filter(({ blockId }) => blockId === "heading").length > 1 &&
              input.heading === "lead";
            if (need > BODY || headingBreaks) {
              continue;
            }
            const [region] = regionOf(from);
            for (let row = from; row < to - 1; row += 1) {
              expect(regionOf(row)).toEqual([region!]);
            }
            expect(regionOf(to - 1)[0]).toBe(region!);
            // A group taller than a page breaks along the chains it joins, and
            // a table alone starts none.
            if (
              headingHeight > 0 &&
              (input.heading !== "table" || need + belowHeight <= BODY)
            ) {
              // A paragraph may give only its last line to the chain's page.
              const headingPage = layout.pages.findLast((page) =>
                page.fragments.some(({ blockId }) => blockId === "heading"),
              );
              expect(region).toStartWith(`${headingPage?.number}:`);
            }
            if (belowHeight > 0 && need + belowHeight <= BODY) {
              const belowPage = layout.pages.find((page) =>
                page.fragments.some(({ blockId }) => blockId === "below"),
              );
              expect(region).toStartWith(`${belowPage?.number}:`);
            }
          }
        }),
        { id: "core.layout.table-keep-next-chains", numRuns: 1000 },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "keeps the end of a kept paragraph, its tied table and the block after in one region",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            aboveLines: fc.integer({ min: 0, max: 12 }),
            leadLines: fc.integer({ min: 1, max: 6 }),
            rowLines: fc.array(fc.integer({ min: 1, max: 2 }), {
              minLength: 1,
              maxLength: 3,
            }),
            belowLines: fc.integer({ min: 1, max: 4 }),
            columns: fc.constantFrom(1, 2),
            keepNextOverflow: fc.constantFrom("move-chain", "split-nearest"),
          }),
          ({ aboveLines, leadLines, rowLines, belowLines, ...input }) => {
            const tableLines = rowLines.reduce((sum, lines) => sum + lines, 0);
            fc.pre((leadLines + tableLines + belowLines) * LINE <= BODY);
            const layout = layoutOf(
              [
                ...(aboveLines > 0 ? [paragraph("above", aboveLines)] : []),
                paragraph("lead", leadLines, { keepNext: true }),
                table(
                  "t",
                  rowLines.map((lines) => ({ lines, keepNext: true })),
                ),
                paragraph("below", belowLines, { keepLines: true }),
              ],
              {
                ...(input.columns === 1 ? OPTIONS : TWO_COLUMNS),
                keepNextOverflow: input.keepNextOverflow,
              },
            );
            const placed = layout.pages.flatMap((page) =>
              page.fragments.map(({ blockId, x }) => ({
                blockId: String(blockId),
                region: `${page.number}:${x}`,
              })),
            );
            const end = placed.findLast(({ blockId }) => blockId === "lead");
            expect(
              placed.filter(({ blockId }) => ["t", "below"].includes(blockId)),
            ).toEqual([
              { blockId: "t", region: end!.region },
              { blockId: "below", region: end!.region },
            ]);
          },
        ),
        { id: "core.layout.table-keep-next-joined-group", numRuns: 300 },
      );
    },
    propertyTestTimeout(15_000),
  );

  test(
    "lays out a chain no region holds as if its rows were not tied",
    async () => {
      await assertProperty(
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

const COLUMN_BREAK: Placed<ColumnBreakBlock, ColumnBreakMeasure> = {
  block: { kind: "columnBreak", id: "column break" },
  measure: { kind: "columnBreak" },
};

/** The region a chain meets, and the one after it, each of its own height. */
const REGIONS = {
  /** From the first column to the second, which shares its page's notes. */
  nextColumn: ({ aboveLines }: { aboveLines: number }) => ({
    placedAbove: [paragraph("above", aboveLines, { note: 90 })],
    options: TWO_COLUMNS,
    here: { page: 1, column: 0, height: BODY, used: aboveLines * LINE },
    next: { page: 1, column: 1, height: BODY },
  }),
  /** From a second column that starts mid-page to a whole one on a new page. */
  tallerPage: ({ aboveLines }: { aboveLines: number }) => {
    const sectionLines = 6;
    const height = BODY - sectionLines * LINE;
    const lines = Math.min(aboveLines, Math.floor(height / LINE));
    return {
      placedAbove: [
        paragraph("section above", sectionLines),
        CONTINUOUS_SECTION,
        paragraph("first column", 1),
        COLUMN_BREAK,
        paragraph("above", lines),
      ],
      options: TWO_COLUMNS,
      here: { page: 1, column: 1, height, used: lines * LINE },
      next: { page: 2, column: 0, height: BODY },
    };
  },
  /** From a first page with margins of its own to a shorter page. */
  shorterPage: ({ aboveLines }: { aboveLines: number }) => {
    const height = 136;
    return {
      placedAbove: [paragraph("above", aboveLines, { note: 90 })],
      options: {
        ...OPTIONS,
        firstPageMargins: OPTIONS.margins,
        margins: { ...OPTIONS.margins, bottom: MARGIN + BODY - height },
      },
      here: { page: 1, column: 0, height: BODY, used: aboveLines * LINE },
      next: { page: 2, column: 0, height },
    };
  },
} as const;

const reserveOf = (noteCount: number): number =>
  noteCount === 0 ? 0 : noteCount * NOTE + SEPARATOR;

const columnsShareNotes = ({ columns }: LayoutOptions): boolean =>
  (columns?.count ?? 1) > 1;

type Region = { page: number; column: number; height: number };

type HoldsAllNotesOptions = {
  start: Region;
  here: Region & { used: number };
  height: number;
  noteCount: number;
};

/**
 * Whether the column a group of `height` starts in holds it beside every note
 * its page may show. The columns of a page share its notes, so rows that go on
 * in the next one take room from this one as well.
 *
 * The notes of the settled page cannot stand in for this bound: a group that
 * broke leaves later rows, and their notes, to the next page, which it would
 * have drawn onto its own had it stayed whole. Of the generated groups a
 * region holds, more than nine in ten pass the bound and are checked.
 */
const holdsAllNotes = ({
  start,
  here,
  height,
  noteCount,
}: HoldsAllNotesOptions): boolean => {
  const above = start.page === here.page ? here.used : 0;
  const content = start === here ? above + height : Math.max(above, height);
  return content + reserveOf(noteCount) <= start.height;
};

describe("chains whose last row has notes", () => {
  test(
    "start where their rows, the last one's opening and the notes in both fit",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            regions: fc.constantFrom("nextColumn", "tallerPage", "shorterPage"),
            aboveLines: fc.integer({ min: 1, max: 11 }),
            tied: fc.array(
              fc.record({
                lines: fc.integer({ min: 1, max: 2 }),
                hasNote: fc.boolean(),
              }),
              { minLength: 1, maxLength: 3 },
            ),
            lastLines: fc.integer({ min: 1, max: 9 }),
            lastNoteLines: fc.uniqueArray(fc.nat(8), { maxLength: 4 }),
            cantSplit: fc.boolean(),
          }),
          (input) => {
            const { placedAbove, options, here, next } = REGIONS[input.regions](
              { aboveLines: input.aboveLines },
            );
            const lastNotes = input.lastNoteLines
              .filter((line) => line < input.lastLines)
              .map((line) => ({ line, id: 10 + line }));
            const specs: RowSpec[] = [
              ...input.tied.map(({ lines, hasNote }, row) => ({
                lines,
                keepNext: true,
                notes: hasNote ? [{ line: 0, id: row + 1 }] : [],
              })),
              {
                lines: input.lastLines,
                keepNext: false,
                cantSplit: input.cantSplit,
                notes: lastNotes,
              },
            ];
            const layout = layoutOf([...placedAbove, table("t", specs)], {
              ...options,
              footnoteHeightById: new Map(
                [
                  90,
                  ...specs.flatMap(({ notes = [] }) =>
                    notes.map(({ id }) => id),
                  ),
                ].map((id) => [id, NOTE] as const),
              ),
            });

            const openingLines = input.cantSplit ? input.lastLines : 1;
            const chainHeight =
              (input.tied.reduce((sum, { lines }) => sum + lines, 0) +
                openingLines) *
              LINE;
            const chainNotes =
              input.tied.filter(({ hasNote }) => hasNote).length +
              lastNotes.filter(({ line }) => line < openingLines).length;
            const notesAbove = input.regions === "tallerPage" ? 0 : 1;
            const holds = (
              { page, height }: { page: number; height: number },
              used: number,
              tableNotes: number,
            ) =>
              used +
                chainHeight +
                reserveOf((page === 1 ? notesAbove : 0) + tableNotes) <=
              height;

            const fragments = tableFragments(layout).map(
              ({ page, fragment }) => ({
                page,
                column: fragment.x < 200 ? 0 : 1,
                fragment,
              }),
            );
            /** The lines of the table each page shows, with their notes. */
            const notesShown = (page: number) =>
              fragments
                .filter((placed) => placed.page === page)
                .flatMap(({ fragment }) =>
                  specs.flatMap(({ lines, notes = [] }, row) => {
                    if (row < fragment.fromRow || row >= fragment.toRow) {
                      return [];
                    }
                    const from =
                      row === fragment.fromRow ? (fragment.topClip ?? 0) : 0;
                    const to =
                      row === fragment.toRow - 1
                        ? (fragment.bottomClip ?? lines * LINE)
                        : lines * LINE;
                    return notes
                      .filter(
                        ({ line }) =>
                          line * LINE >= from && (line + 1) * LINE <= to,
                      )
                      .map(({ id }) => id);
                  }),
                );
            for (const { number, footnoteIds = [] } of layout.pages) {
              expect(
                footnoteIds.filter((id) => id !== 90).toSorted((a, b) => a - b),
              ).toEqual(notesShown(number).toSorted((a, b) => a - b));
            }

            const fitsHere = holds(here, here.used, chainNotes);
            // Regions that both refuse the chain take its rows one by one.
            if (!fitsHere && !holds(next, 0, chainNotes)) return;
            // A note cited in the next column takes room from this one as well,
            // so the start is certain only where all of them leave room.
            const start = fitsHere ? here : next;
            if (
              columnsShareNotes(options) &&
              !holdsAllNotes({
                start,
                here,
                height: chainHeight,
                noteCount:
                  (start.page === 1 ? notesAbove : 0) +
                  specs.flatMap(({ notes = [] }) => notes).length,
              })
            ) {
              return;
            }
            const { page, column } = start;
            for (const row of specs.keys()) {
              const first = fragments.find(
                ({ fragment }) =>
                  fragment.fromRow <= row && row < fragment.toRow,
              );
              expect({ row, page: first?.page, column: first?.column }).toEqual(
                {
                  row,
                  page,
                  column,
                },
              );
            }
          },
        ),
        { id: "core.layout.table-keep-next-last-row-notes", numRuns: 1000 },
      );
    },
    propertyTestTimeout(30_000),
  );
});

/** The last band of a table: a row, or two that a merged cell ties. */
const lastBandArb = fc.record({
  lines: fc.integer({ min: 1, max: 9 }),
  noteLines: fc.uniqueArray(fc.nat(8), { maxLength: 4 }),
  cantSplit: fc.boolean(),
  /** Lines the stated height adds below the text. */
  statedExtra: fc.option(fc.nat(2), { nil: undefined, freq: 3 }),
  header: fc.integer({ min: 0, max: 5 }).map((roll) => roll === 0),
  mergedWith: fc.option(
    fc.record({
      lines: fc.integer({ min: 1, max: 3 }),
      noteLines: fc.uniqueArray(fc.nat(2), { maxLength: 1 }),
      mergedLines: fc.integer({ min: 1, max: 10 }),
    }),
    { nil: undefined, freq: 2 },
  ),
});

describe("tables tied to what is above them", () => {
  test(
    "start where the heading, the tied rows, the last band's opening and their notes fit",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            regions: fc.constantFrom("nextColumn", "tallerPage", "shorterPage"),
            aboveLines: fc.integer({ min: 1, max: 11 }),
            heading: fc.boolean(),
            headers: fc.array(fc.record({ hasNote: fc.boolean() }), {
              maxLength: 2,
            }),
            tied: fc.array(
              fc.record({
                lines: fc.integer({ min: 1, max: 2 }),
                hasNote: fc.boolean(),
              }),
              { maxLength: 3 },
            ),
            last: lastBandArb,
          }),
          ({ heading, headers, tied, last, ...input }) => {
            const { placedAbove, options, here, next } = REGIONS[input.regions](
              { aboveLines: input.aboveLines },
            );
            // Rows only a header group ties are not what this reads.
            fc.pre(heading || tied.length > 0);
            // A header row in the table's body repeats nowhere: it stays whole.
            const lastIsHeader = last.header && headers.length === 0;
            const notesOn = (
              row: number,
              lines: number,
              noteLines: readonly number[],
            ) =>
              noteLines
                .filter((line) => line < lines)
                .map((line) => ({ line, id: 100 * (row + 1) + line }));
            const { mergedWith } = last;
            const opened: RowSpec[] = [
              ...headers.map(({ hasNote }, row) => ({
                lines: 1,
                keepNext: false,
                header: true,
                notes: notesOn(row, 1, hasNote ? [0] : []),
              })),
              ...tied.map(({ lines, hasNote }, index) => ({
                lines,
                keepNext: true,
                notes: notesOn(
                  headers.length + index,
                  lines,
                  hasNote ? [0] : [],
                ),
              })),
            ];
            const lastRow: RowSpec = {
              lines: last.lines,
              keepNext: false,
              cantSplit: last.cantSplit,
              ...(last.statedExtra === undefined
                ? {}
                : { statedLines: last.lines + last.statedExtra }),
              ...(lastIsHeader ? { header: true } : {}),
              notes: notesOn(opened.length, last.lines, last.noteLines),
            };
            const band: RowSpec[] =
              mergedWith === undefined
                ? [lastRow]
                : [
                    {
                      ...lastRow,
                      mergedLines: Math.min(
                        mergedWith.mergedLines,
                        linesHigh(lastRow) + mergedWith.lines,
                      ),
                    },
                    {
                      lines: mergedWith.lines,
                      keepNext: false,
                      notes: notesOn(
                        opened.length + 1,
                        mergedWith.lines,
                        mergedWith.noteLines,
                      ),
                    },
                  ];
            const specs = [...opened, ...band];
            const rowTops = [0];
            for (const spec of specs) {
              rowTops.push(rowTops.at(-1)! + linesHigh(spec));
            }
            /** Every note of the table, by its line from the table's top. */
            const tableNotes = specs.flatMap(({ notes = [] }, row) =>
              notes.map(({ id, line }) => ({ id, line: rowTops[row]! + line })),
            );
            const layout = layoutOf(
              [
                ...placedAbove,
                ...(heading
                  ? [paragraph("heading", 1, { keepNext: true })]
                  : []),
                table("t", specs),
              ],
              {
                ...options,
                footnoteHeightById: new Map(
                  [90, ...tableNotes.map(({ id }) => id)].map(
                    (id) => [id, NOTE] as const,
                  ),
                ),
              },
            );

            const bandLines = band.reduce(
              (sum, spec) => sum + linesHigh(spec),
              0,
            );
            const wholeRow =
              mergedWith === undefined
                ? last.cantSplit || last.statedExtra !== undefined
                : last.cantSplit;
            let openingLines = wholeRow ? linesHigh(lastRow) : 1;
            if (lastIsHeader) openingLines = bandLines;
            const linesAbove = rowTops[opened.length]!;
            /** The least the table starts with, where its header group breaks. */
            const leastLines = linesAbove + openingLines;
            // A header group starts with the whole row below it on a page that
            // holds both.
            if (
              headers.length > 0 &&
              tied.length === 0 &&
              (linesAbove + bandLines) * LINE <= BODY
            ) {
              openingLines = bandLines;
            }
            const tableLines = linesAbove + openingLines;
            const heightOf = (lines: number) =>
              (lines + (heading ? 1 : 0)) * LINE;
            const groupHeight = heightOf(tableLines);
            const notesAbove = input.regions === "tallerPage" ? 0 : 1;
            const holds = (
              { page, height }: { page: number; height: number },
              used: number,
              lines = tableLines,
            ) =>
              used +
                heightOf(lines) +
                reserveOf(
                  (page === 1 ? notesAbove : 0) +
                    tableNotes.filter(({ line }) => line < lines).length,
                ) <=
              height;

            const placed = layout.pages.flatMap(({ number, fragments }) =>
              fragments.map((fragment) => ({
                page: number,
                column: fragment.x < 200 ? 0 : 1,
                fragment,
              })),
            );
            const ofTable = placed.flatMap(({ fragment, ...at }) =>
              fragment.kind === "table" ? [{ ...at, fragment }] : [],
            );
            /** The notes of the table's lines a page shows. */
            const notesShown = (page: number) =>
              ofTable
                .filter((part) => part.page === page)
                .flatMap(({ fragment: { fromRow, toRow, ...clip } }) => {
                  const top = rowTops[fromRow]! * LINE;
                  const from = top + (clip.topClip ?? 0);
                  const to =
                    clip.bottomClip === undefined
                      ? rowTops[toRow]! * LINE
                      : top + clip.bottomClip;
                  return tableNotes
                    .filter(
                      ({ line }) =>
                        line * LINE >= from && (line + 1) * LINE <= to,
                    )
                    .map(({ id }) => id);
                });
            for (const { number, footnoteIds = [] } of layout.pages) {
              expect(
                footnoteIds.filter((id) => id !== 90).toSorted((a, b) => a - b),
              ).toEqual(notesShown(number).toSorted((a, b) => a - b));
            }

            const fitsHere = holds(here, here.used);
            // Regions that both refuse the group take its parts one by one, but
            // a heading stays with the least the table starts with.
            if (!fitsHere && !holds(next, 0)) {
              if (heading && tied.length === 0 && holds(next, 0, leastLines)) {
                const regionOf = (id: string) => {
                  const part = placed.find(
                    ({ fragment }) => fragment.blockId === id,
                  );
                  return { page: part?.page, column: part?.column };
                };
                if (
                  !columnsShareNotes(options) ||
                  holdsAllNotes({
                    start: next,
                    here,
                    height: heightOf(leastLines),
                    noteCount:
                      (next.page === 1 ? notesAbove : 0) + tableNotes.length,
                  })
                ) {
                  expect(regionOf("heading")).toEqual(regionOf("t"));
                }
              }
              return;
            }
            // A note cited in the next column takes room from this one as well,
            // so the start is certain only where all of them leave room.
            const start = fitsHere ? here : next;
            if (
              columnsShareNotes(options) &&
              !holdsAllNotes({
                start,
                here,
                height: groupHeight,
                noteCount:
                  (start.page === 1 ? notesAbove : 0) + tableNotes.length,
              })
            ) {
              return;
            }
            const { page, column } = start;
            const region = { page, column };
            const startOf = (part: (typeof placed)[number] | undefined) => ({
              page: part?.page,
              column: part?.column,
            });
            if (heading) {
              expect({
                heading: startOf(
                  placed.find(({ fragment }) => fragment.blockId === "heading"),
                ),
              }).toEqual({ heading: region });
            }
            for (let row = 0; row <= opened.length; row += 1) {
              expect({
                row,
                ...startOf(
                  ofTable.find(
                    ({ fragment }) =>
                      fragment.fromRow <= row && row < fragment.toRow,
                  ),
                ),
              }).toEqual({ row, ...region });
            }
          },
        ),
        { id: "core.layout.table-start-below-heading", numRuns: 1000 },
      );
    },
    propertyTestTimeout(30_000),
  );
});

describe("a table below a page-pinned picture", () => {
  test(
    "starts below the picture whether or not its first row breaks",
    async () => {
      await assertProperty(
        fc.property(
          fc.record({
            aboveLines: fc.integer({ min: 0, max: 8 }),
            skip: fc.integer({ min: 1, max: 60 }),
            headers: fc.integer({ min: 0, max: 1 }),
            lines: fc.array(fc.integer({ min: 1, max: 14 }), {
              minLength: 1,
              maxLength: 3,
            }),
            hasNote: fc.boolean(),
            headerGroupStart: fc.constantFrom("keep-together", "allow-breaks"),
          }),
          ({ aboveLines, skip, headers, lines, hasNote, ...input }) => {
            const placed = table("t", [
              ...Array.from({ length: headers }, () => ({
                lines: 1,
                keepNext: false,
                header: true,
              })),
              ...lines.map((count, row) => ({
                lines: count,
                keepNext: false,
                note: hasNote && row === 0 ? 1 : undefined,
              })),
            ]);
            placed.measure.bandSkipBefore = skip;
            const layout = layoutOf(
              [
                ...(aboveLines > 0 ? [paragraph("above", aboveLines)] : []),
                placed,
              ],
              {
                ...OPTIONS,
                tableHeaderGroupStart: input.headerGroupStart,
                footnoteHeightById: new Map([[1, NOTE]]),
              },
            );
            const pictureBottom = MARGIN + aboveLines * LINE + skip;
            for (const { page, fragment } of tableFragments(layout)) {
              if (page === 1) {
                expect(fragment.y).toBeGreaterThanOrEqual(pictureBottom);
              }
              const notes = layout.pages[page - 1]?.footnoteIds ?? [];
              expect(fragment.y + fragment.height).toBeLessThanOrEqual(
                MARGIN + BODY - reserveOf(notes.length),
              );
            }
            // The picture stays on its page, so a later one starts at its top.
            const [first] = tableFragments(layout);
            expect(first?.fragment.y).toBe(
              first?.page === 1 ? pictureBottom : MARGIN,
            );
          },
        ),
        { id: "core.layout.table-below-pinned-picture", numRuns: 500 },
      );
    },
    propertyTestTimeout(15_000),
  );
});
