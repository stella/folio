import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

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
  TableCell,
  TableFragment,
  TableMeasure,
} from "./types";

const LINE = 16;
const MARGIN = 20;
const BODY = 224;
const SEPARATOR = 10;
const NO_PADDING = { top: 0, right: 0, bottom: 0, left: 0 };

type Cell = {
  /** Paragraphs by their line count. */
  paragraphs: { lines: number; after: number }[];
  /** Notes by the cell line that refers to them, and their height. */
  notes: { line: number; height: number }[];
  align: "top" | "bottom";
  nested: boolean;
};
type Case = { header?: boolean; above: number; columns: 1 | 2; rows: Cell[][] };

const cellArb: fc.Arbitrary<Cell> = fc.record({
  paragraphs: fc.array(
    fc.record({
      lines: fc.integer({ min: 1, max: 12 }),
      after: fc.constantFrom(0, 0, 8, 24),
    }),
    { minLength: 1, maxLength: 4 },
  ),
  notes: fc.array(
    fc.record({
      line: fc.nat(30),
      height: fc.integer({ min: 10, max: 50 }),
    }),
    { maxLength: 3 },
  ),
  align: fc.constantFrom("top", "top", "bottom"),
  nested: fc.boolean(),
});
const caseArb: fc.Arbitrary<Case> = fc.record({
  above: fc.nat(13),
  columns: fc.constantFrom(1, 1, 2),
  rows: fc.array(fc.array(cellArb, { minLength: 2, maxLength: 2 }), {
    minLength: 1,
    maxLength: 3,
  }),
});

const paragraph = (
  id: string,
  lineNotes: readonly (readonly number[])[],
  after = 0,
): { block: ParagraphBlock; measure: ParagraphMeasure } => {
  const runs: ParagraphBlock["runs"] = [];
  const lines = lineNotes.map((notes) => {
    const fromRun = runs.length;
    runs.push({ kind: "text", text: "text" });
    for (const footnoteRefId of notes) {
      runs.push({ kind: "text", text: "1", footnoteRefId });
    }
    return {
      fromRun,
      toRun: runs.length - 1,
      fromChar: 0,
      toChar: 1,
      width: 40,
      lineHeight: LINE,
      ascent: 12,
      descent: 4,
    };
  });
  return {
    block: { kind: "paragraph", id, runs, attrs: { spacing: { after } } },
    measure: {
      kind: "paragraph",
      lines,
      totalHeight: lines.length * LINE + after,
    },
  };
};

const single = (
  id: string,
  blocks: FlowBlock[],
  measures: Measure[],
  height: number,
): { block: TableBlock; measure: TableMeasure } => ({
  block: {
    kind: "table",
    id,
    columnWidths: [100],
    rows: [
      { id: `${id}r`, cells: [{ id: `${id}c`, blocks, padding: NO_PADDING }] },
    ],
  },
  measure: {
    kind: "table",
    columnWidths: [100],
    totalWidth: 100,
    totalHeight: height,
    rows: [{ height, cells: [{ width: 100, height, blocks: measures }] }],
  },
});

type Placed = {
  row: number;
  cell: number;
  top: number;
  bottom: number;
  notes: number[];
};

/** The table, and where each of its lines is from the top of its row. */
const buildTable = ({ rows, header }: Case) => {
  const heights = new Map<number, number>();
  const lines: Placed[] = [];
  const blocks: TableBlock["rows"] = [];
  const measured: TableMeasure["rows"] = [];
  for (const [row, cells] of rows.entries()) {
    const contents = cells.map((cell, index) => {
      const count = cell.paragraphs.reduce((sum, item) => sum + item.lines, 0);
      const byLine = Array.from({ length: count }, (): number[] => []);
      for (const { line, height } of cell.notes) {
        const id = heights.size + 1;
        heights.set(id, height);
        byLine[line % count]?.push(id);
      }
      const children: FlowBlock[] = [];
      const measures: Measure[] = [];
      const own: Placed[] = [];
      let y = 0;
      let from = 0;
      for (const [at, { lines: size, after }] of cell.paragraphs.entries()) {
        const notes = byLine.slice(from, from + size);
        from += size;
        const id = `r${String(row)}c${String(index)}p${String(at)}`;
        for (const [line, ids] of notes.entries()) {
          own.push({
            row,
            cell: index,
            top: y + line * LINE,
            bottom: y + (line + 1) * LINE,
            notes: ids,
          });
        }
        const item = paragraph(id, notes, after);
        // The last paragraph of a cell may stand in a table of its own.
        if (cell.nested && at === cell.paragraphs.length - 1) {
          const height = size * LINE + after;
          const inner = single(id, [item.block], [item.measure], height);
          children.push(inner.block);
          measures.push(inner.measure);
        } else {
          children.push(item.block);
          measures.push(item.measure);
        }
        y += size * LINE + after;
      }
      return { children, measures, own, height: y, align: cell.align };
    });
    const height = Math.max(...contents.map((content) => content.height));
    for (const content of contents) {
      const offset = content.align === "bottom" ? height - content.height : 0;
      for (const line of content.own) {
        lines.push({
          ...line,
          top: line.top + offset,
          bottom: line.bottom + offset,
        });
      }
    }
    blocks.push({
      id: `r${String(row)}`,
      ...(header && row === 0 ? { isHeader: true } : {}),
      cells: contents.map(({ children, align }, index): TableCell => ({
        id: `r${String(row)}c${String(index)}`,
        blocks: children,
        padding: NO_PADDING,
        verticalAlign: align,
      })),
    });
    measured.push({
      height,
      cells: contents.map((content) => ({
        width: 100,
        height: content.height,
        blocks: content.measures,
      })),
    });
  }
  const block: TableBlock = {
    kind: "table",
    id: "table",
    columnWidths: [100, 100],
    rows: blocks,
  };
  const measure: TableMeasure = {
    kind: "table",
    columnWidths: [100, 100],
    totalWidth: 200,
    totalHeight: measured.reduce((sum, { height }) => sum + height, 0),
    rows: measured,
  };
  return { block, measure, lines, heights };
};

const layoutCase = (
  input: Case,
  anchor?: number,
  horzAnchor: "page" | "margin" | "text" = "margin",
  vertAnchor: "page" | "margin" | "text" = "page",
) => {
  const table = buildTable(input);
  if (anchor !== undefined) {
    table.block.floating = { vertAnchor, tblpY: anchor, horzAnchor };
  }
  const above = paragraph(
    "above",
    Array.from({ length: input.above }, () => []),
  );
  const options: LayoutOptions = {
    pageSize: { w: 500, h: BODY + 2 * MARGIN },
    margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
    footnoteSeparator: { height: SEPARATOR, ruleTop: 4 },
    footnoteHeightById: table.heights,
    ...(input.columns === 2 ? { columns: { count: 2, gap: 10 } } : {}),
  };
  const layout = layoutDocument(
    [...(input.above > 0 ? [above.block] : []), table.block],
    [...(input.above > 0 ? [above.measure] : []), table.measure],
    options,
  );
  return { ...table, layout };
};

const tablesOn = (page: Layout["pages"][number]): TableFragment[] =>
  page.fragments.filter(
    (fragment): fragment is TableFragment => fragment.kind === "table",
  );

/** Whether a fragment paints a line, read from its rows and clips alone. */
const shows = (fragment: TableFragment, line: Placed): boolean => {
  if (line.row < fragment.fromRow || line.row >= fragment.toRow) return false;
  const band = fragment.cellBands?.[line.row - fragment.fromRow]?.[line.cell];
  const top = band?.top ?? fragment.topClip ?? 0;
  const bottom =
    band?.bottom ?? fragment.bottomClip ?? Number.POSITIVE_INFINITY;
  return line.top >= top - 0.05 && line.bottom <= bottom + 0.05;
};

describe("footnotes of a table row that breaks", () => {
  test(
    "each stands on the page of the line that refers to it, below the body",
    async () => {
      await assertProperty(
        fc.property(caseArb, (input) => {
          const { layout, lines, heights } = layoutCase(input);
          const pagesOf = (line: Placed) =>
            layout.pages.flatMap((page) =>
              tablesOn(page)
                .filter((fragment) => shows(fragment, line))
                .map(() => page.number),
            );
          for (const line of lines) {
            const shown = pagesOf(line);
            expect(shown).toHaveLength(1);
            for (const id of line.notes) {
              expect({
                id,
                pages: layout.pages
                  .filter((page) => page.footnoteIds?.includes(id))
                  .map((page) => page.number),
              }).toEqual({ id, pages: shown });
            }
          }
          for (const page of layout.pages) {
            const ids = page.footnoteIds ?? [];
            expect(new Set(ids).size).toBe(ids.length);
            const reserved = ids.reduce(
              (sum, id) => sum + (heights.get(id) ?? 0),
              ids.length > 0 ? SEPARATOR : 0,
            );
            const notedHeights = new Set(
              lines
                .filter(
                  (line) =>
                    line.notes.length > 0 &&
                    tablesOn(page).some((fragment) => shows(fragment, line)),
                )
                .map((line) => `${String(line.row)} ${String(line.top)}`),
            );
            // Lines side by side can cite more than a page holds below them.
            if (reserved + LINE > BODY && notedHeights.size <= 1) continue;
            for (const fragment of page.fragments) {
              if (!("height" in fragment)) continue;
              expect(fragment.y + fragment.height).toBeLessThanOrEqual(
                MARGIN + BODY - reserved + 0.05,
              );
            }
          }
        }),
        { id: "tables.split-row-notes-by-line", numRuns: 300 },
      );
    },
    propertyTestTimeout(60_000),
  );

  for (const offset of [-40, 40]) {
    test(`a text anchor at ${offset} px shows every cell line once after preceding text`, () => {
      const cell = (count: number, nested: boolean): Cell => ({
        paragraphs: [{ lines: count, after: 0 }],
        notes: [],
        align: "top",
        nested,
      });
      const above = 4;
      const { layout, lines } = layoutCase(
        { above, columns: 1, rows: [[cell(37, true), cell(27, false)]] },
        offset,
        "page",
        "text",
      );
      const pieces = layout.pages.flatMap(tablesOn);
      expect(pieces.length).toBeGreaterThanOrEqual(3);
      expect(pieces[0]?.y).toBe(MARGIN + above * LINE + Math.max(0, offset));
      for (const piece of pieces) {
        expect(piece.y + piece.height).toBeLessThanOrEqual(
          MARGIN + BODY + 0.05,
        );
      }
      expect(lines).toHaveLength(64);
      for (const line of lines) {
        expect(pieces.filter((piece) => shows(piece, line))).toHaveLength(1);
      }
    });
  }

  test(
    "every line and note of a tall anchored table appears on exactly one sheet",
    async () => {
      await assertProperty(
        fc.property(
          fc.boolean(),
          fc.boolean(),
          fc.integer({ min: 0, max: BODY + 2 * MARGIN }),
          fc.integer({ min: 0, max: 8 }),
          fc.constantFrom("page" as const, "margin" as const, "text" as const),
          fc.constantFrom("page" as const, "margin" as const),
          fc.integer({ min: 18, max: 42 }),
          fc.constantFrom(1 as const, 2 as const),
          (
            nested,
            header,
            anchor,
            above,
            horzAnchor,
            vertAnchor,
            count,
            columns,
          ) => {
            const plain: Cell = {
              paragraphs: [{ lines: 1, after: 0 }],
              notes: [],
              align: "top",
              nested: false,
            };
            const tall: Cell = {
              ...plain,
              paragraphs: [{ lines: count, after: 0 }],
              notes: [{ line: count - 2, height: 24 }],
              nested,
            };
            const { layout, lines } = layoutCase(
              {
                columns,
                header,
                above,
                rows: [...(header ? [[plain, plain]] : []), [tall, plain]],
              },
              anchor,
              horzAnchor,
              vertAnchor,
            );
            expect(layout.pages[0]?.fragments.length).toBeGreaterThan(0);
            expect(layout.pages.length).toBeLessThanOrEqual(count + 1);
            for (const page of layout.pages) {
              let bottom =
                page === layout.pages[0] ? MARGIN + above * LINE : MARGIN;
              for (const fragment of tablesOn(page)) {
                if (horzAnchor !== "text" || fragment.x === MARGIN) {
                  expect(fragment.y).toBeGreaterThanOrEqual(bottom);
                  bottom = fragment.y + fragment.height;
                }
                const reserve = page.footnoteIds?.length ? 24 + SEPARATOR : 0;
                expect(
                  fragment.y + fragment.height + reserve,
                ).toBeLessThanOrEqual(MARGIN + BODY + 0.05);
              }
            }
            for (const line of lines) {
              if (header && line.row === 0) continue;
              const shown = layout.pages.flatMap((page) =>
                tablesOn(page)
                  .filter((fragment) => shows(fragment, line))
                  .map(() => page.number),
              );
              expect(shown).toHaveLength(1);
              if (line.notes.length) {
                expect(
                  layout.pages
                    .filter((page) => page.footnoteIds?.includes(1))
                    .map((page) => page.number),
                ).toEqual(shown);
              }
            }
          },
        ),
        { id: "tables.anchored-lines-by-page", numRuns: 120 },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a line without a note can finish before a staggered reference",
    async () => {
      await assertProperty(
        fc.property(
          fc.boolean(),
          fc.integer({ min: 1, max: LINE - 1 }),
          fc.integer({ min: 0, max: BODY - SEPARATOR - LINE - 1 }),
          (header, after, spare) => {
            for (const above of [0, 2]) {
              const room = BODY - (header ? LINE : 0);
              const height = Math.max(1, room - LINE - SEPARATOR - spare);
              const plain: Cell = {
                paragraphs: [{ lines: 1, after: 0 }],
                notes: [],
                align: "top",
                nested: false,
              };
              const { layout, lines } = layoutCase({
                header,
                above,
                columns: 1,
                rows: [
                  ...(header ? [[plain, plain]] : []),
                  [
                    { ...plain, paragraphs: [{ lines: 1, after }] },
                    { ...plain, align: "bottom", notes: [{ line: 0, height }] },
                  ],
                ],
              });
              if (LINE + after + height + SEPARATOR <= room) {
                const body = layout.pages
                  .flatMap(tablesOn)
                  .filter((fragment) => fragment.toRow > Number(header));
                expect(body).toHaveLength(1);
                expect(body[0]?.topClip).toBeUndefined();
                expect(body[0]?.bottomClip).toBeUndefined();
              }
              for (const line of lines.filter(
                (item) => item.row === Number(header),
              )) {
                const pages = layout.pages.filter((page) =>
                  tablesOn(page).some((fragment) => shows(fragment, line)),
                );
                expect(pages).toHaveLength(1);
                if (line.notes.length > 0) {
                  expect(pages[0]?.footnoteIds).toEqual([1]);
                }
              }
              for (const page of layout.pages) {
                const reserve = page.footnoteIds?.length
                  ? height + SEPARATOR
                  : 0;
                for (const fragment of tablesOn(page)) {
                  expect(
                    fragment.y + fragment.height + reserve,
                  ).toBeLessThanOrEqual(MARGIN + BODY + 0.05);
                }
              }
            }
          },
        ),
        {
          id: "tables.staggered-note-with-plain-neighbor",
          numRuns: 200,
          examples: [[false, 12, 28]],
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("staggered single-line nested table cells split cleanly (1-line, multi-row, 2-deep) with notes in either cell", () => {
    const checkNoOverlap = (
      layout: Layout,
      heights: ReadonlyMap<number, number>,
      expectedNotes: readonly number[],
    ) => {
      const seenNotes: number[] = [];
      for (const page of layout.pages) {
        const ids = page.footnoteIds ?? [];
        seenNotes.push(...ids);
        const reserved = ids.reduce(
          (sum, id) => sum + (heights.get(id) ?? 0),
          ids.length > 0 ? SEPARATOR : 0,
        );
        for (const fragment of tablesOn(page)) {
          expect(fragment.y + fragment.height).toBeLessThanOrEqual(
            MARGIN + BODY - reserved + 0.05,
          );
        }
      }
      expect(seenNotes.toSorted((a, b) => a - b)).toEqual([...expectedNotes]);
    };

    // 1. Single-line nested table with notes in both nested and plain cells.
    const oneLine = layoutCase({
      above: 0,
      columns: 1,
      rows: [
        [
          {
            paragraphs: [{ lines: 1, after: 0 }],
            notes: [
              { line: 0, height: 31 },
              { line: 0, height: 33 },
            ],
            align: "bottom",
            nested: false,
          },
          {
            paragraphs: [{ lines: 1, after: 8 }],
            notes: [
              { line: 0, height: 47 },
              { line: 0, height: 37 },
              { line: 0, height: 43 },
            ],
            align: "top",
            nested: true,
          },
        ],
      ],
    });
    expect(oneLine.layout.pages.length).toBe(2);
    checkNoOverlap(oneLine.layout, oneLine.heights, [1, 2, 3, 4, 5]);

    // 2. Multi-row nested table with notes in the nested cell and the plain cell.
    const multiRowNested = layoutCase({
      above: 0,
      columns: 1,
      rows: [
        [
          {
            paragraphs: [{ lines: 1, after: 0 }],
            notes: [
              { line: 0, height: 50 },
              { line: 0, height: 50 },
            ],
            align: "bottom",
            nested: false,
          },
          {
            paragraphs: [{ lines: 2, after: 8 }],
            notes: [
              { line: 0, height: 50 },
              { line: 1, height: 50 },
            ],
            align: "top",
            nested: true,
          },
        ],
      ],
    });
    expect(multiRowNested.layout.pages.length).toBeGreaterThanOrEqual(2);
    checkNoOverlap(multiRowNested.layout, multiRowNested.heights, [1, 2, 3, 4]);

    // 3. Two-deep single-line nested table staggered against a bottom-aligned plain cell.
    const innerLeaf = paragraph("leaf", [[1, 2]], 8);
    const innerTable = single(
      "inner",
      [innerLeaf.block],
      [innerLeaf.measure],
      LINE + 8,
    );
    const midTable = single(
      "mid",
      [innerTable.block],
      [innerTable.measure],
      LINE + 8,
    );
    const plainLeaf = paragraph("plain", [[3, 4]], 0);
    const twoDeepBlock: TableBlock = {
      kind: "table",
      id: "outer",
      columnWidths: [100, 100],
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "r0c0",
              blocks: [plainLeaf.block],
              padding: NO_PADDING,
              verticalAlign: "bottom",
            },
            {
              id: "r0c1",
              blocks: [midTable.block],
              padding: NO_PADDING,
              verticalAlign: "top",
            },
          ],
        },
      ],
    };
    const twoDeepMeasure: TableMeasure = {
      kind: "table",
      columnWidths: [100, 100],
      totalWidth: 200,
      totalHeight: LINE + 8,
      rows: [
        {
          height: LINE + 8,
          cells: [
            { width: 100, height: LINE, blocks: [plainLeaf.measure] },
            { width: 100, height: LINE + 8, blocks: [midTable.measure] },
          ],
        },
      ],
    };
    const twoDeepHeights = new Map([
      [1, 60],
      [2, 60],
      [3, 50],
      [4, 50],
    ]);
    const twoDeepLayout = layoutDocument([twoDeepBlock], [twoDeepMeasure], {
      pageSize: { w: 500, h: BODY + 2 * MARGIN },
      margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
      footnoteSeparator: { height: SEPARATOR, ruleTop: 4 },
      footnoteHeightById: twoDeepHeights,
    });
    expect(twoDeepLayout.pages.length).toBe(2);
    checkNoOverlap(twoDeepLayout, twoDeepHeights, [1, 2, 3, 4]);
  });

  test("uncuttable single-line nested rows (aligned, cantSplit, exact height) place without looping", () => {
    // Aligned single-line cells (same bottom): ends.size < 2, cannot split.
    const aligned = layoutCase({
      above: 0,
      columns: 1,
      rows: [
        [
          {
            paragraphs: [{ lines: 1, after: 0 }],
            notes: [
              { line: 0, height: 60 },
              { line: 0, height: 60 },
            ],
            align: "top",
            nested: false,
          },
          {
            paragraphs: [{ lines: 1, after: 0 }],
            notes: [
              { line: 0, height: 60 },
              { line: 0, height: 60 },
            ],
            align: "top",
            nested: true,
          },
        ],
      ],
    });
    expect(aligned.layout.pages.length).toBe(1);

    // cantSplit and exact height keep the staggered nested row unsplit on page 1.
    for (const override of [
      { cantSplit: true },
      { heightRule: "exact" as const },
    ]) {
      const built = buildTable({
        above: 0,
        columns: 1,
        rows: [
          [
            {
              paragraphs: [{ lines: 1, after: 0 }],
              notes: [
                { line: 0, height: 31 },
                { line: 0, height: 33 },
              ],
              align: "bottom",
              nested: false,
            },
            {
              paragraphs: [{ lines: 1, after: 8 }],
              notes: [
                { line: 0, height: 47 },
                { line: 0, height: 37 },
                { line: 0, height: 43 },
              ],
              align: "top",
              nested: true,
            },
          ],
        ],
      });
      Object.assign(built.block.rows[0]!, override);
      const layout = layoutDocument([built.block], [built.measure], {
        pageSize: { w: 500, h: BODY + 2 * MARGIN },
        margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
        footnoteSeparator: { height: SEPARATOR, ruleTop: 4 },
        footnoteHeightById: built.heights,
      });
      expect(layout.pages.length).toBe(1);
    }
  });
});
