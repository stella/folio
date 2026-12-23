import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import type {
  FlowBlock,
  LayoutOptions,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableFragment,
  TableMeasure,
} from "./types";

const LINE = 16;
const PAGE_H = 260;
const MARGIN = 20;
const FOOTER_SEP = 10;

const OPTIONS: LayoutOptions = {
  pageSize: { w: 400, h: PAGE_H },
  margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
  footnoteSeparator: { height: FOOTER_SEP, ruleTop: 4 },
};

function makeParagraph(
  id: string,
  lineCount: number,
  footnoteRefId?: number,
  footnoteLineIndex = lineCount - 1,
): { block: ParagraphBlock; measure: ParagraphMeasure } {
  const refLine = Math.max(0, Math.min(lineCount - 1, footnoteLineIndex));
  const runs: ParagraphBlock["runs"] = Array.from(
    { length: lineCount },
    (_, i) => ({
      kind: "text" as const,
      text: "text",
      ...(i === refLine && footnoteRefId !== undefined
        ? { footnoteRefId }
        : {}),
    }),
  );
  const lines = Array.from({ length: lineCount }, (_, i) => ({
    fromRun: i,
    toRun: i,
    fromChar: 0,
    toChar: 4,
    width: 120,
    height: LINE,
    lineHeight: LINE,
    ascent: 12,
    descent: 4,
    baseline: 12,
  }));
  return {
    block: { kind: "paragraph", id, runs },
    measure: { kind: "paragraph", lines, totalHeight: lineCount * LINE },
  };
}

type RowSpec = {
  lines: number;
  cantSplit: boolean;
  isHeader?: boolean;
  exactHeight?: boolean;
  mergeWithNext?: boolean;
  footnoteRefId?: number;
  footnoteLineIndex?: number;
};

function makeTable(
  id: string,
  rowSpecs: readonly RowSpec[],
): { block: TableBlock; measure: TableMeasure } {
  const rows: TableBlock["rows"] = [];
  const measuredRows: TableMeasure["rows"] = [];
  let totalHeight = 0;

  let r = 0;
  while (r < rowSpecs.length) {
    const spec = rowSpecs[r]!;
    const canMerge =
      spec.mergeWithNext === true &&
      !spec.isHeader &&
      r + 1 < rowSpecs.length &&
      !rowSpecs[r + 1]?.isHeader;

    if (canMerge) {
      const next = rowSpecs[r + 1]!;
      const h0 = spec.lines * LINE;
      const h1 = next.lines * LINE;
      const mergedLines = spec.lines + next.lines;
      const pMerged = makeParagraph(`${id}-r${r}-m`, mergedLines);
      const p0 = makeParagraph(
        `${id}-r${r}-p`,
        spec.lines,
        spec.footnoteRefId,
        spec.footnoteLineIndex,
      );
      const p1 = makeParagraph(
        `${id}-r${r + 1}-p`,
        next.lines,
        next.footnoteRefId,
        next.footnoteLineIndex,
      );
      rows.push({
        id: `${id}-r${r}`,
        ...(spec.cantSplit ? { cantSplit: true } : {}),
        ...(spec.exactHeight
          ? { height: h0, heightRule: "exact" as const }
          : {}),
        cells: [
          {
            id: `${id}-r${r}-c0`,
            rowSpan: 2,
            blocks: [pMerged.block],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
          },
          {
            id: `${id}-r${r}-c1`,
            blocks: [p0.block],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
          },
        ],
      });
      rows.push({
        id: `${id}-r${r + 1}`,
        ...(next.cantSplit ? { cantSplit: true } : {}),
        ...(next.exactHeight
          ? { height: h1, heightRule: "exact" as const }
          : {}),
        cells: [
          {
            id: `${id}-r${r + 1}-c1`,
            blocks: [p1.block],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
          },
        ],
      });
      measuredRows.push({
        height: h0,
        cells: [
          { width: 180, height: h0 + h1, blocks: [pMerged.measure] },
          { width: 180, height: h0, blocks: [p0.measure] },
        ],
      });
      measuredRows.push({
        height: h1,
        cells: [{ width: 180, height: h1, blocks: [p1.measure] }],
      });
      totalHeight += h0 + h1;
      r += 2;
      continue;
    }

    const p = makeParagraph(
      `${id}-r${r}-p`,
      spec.lines,
      spec.footnoteRefId,
      spec.footnoteLineIndex,
    );
    const h = spec.lines * LINE;
    rows.push({
      id: `${id}-r${r}`,
      ...(spec.isHeader ? { isHeader: true } : {}),
      ...(spec.cantSplit ? { cantSplit: true } : {}),
      ...(spec.exactHeight ? { height: h, heightRule: "exact" as const } : {}),
      cells: [
        {
          id: `${id}-r${r}-c0`,
          blocks: [p.block],
          padding: { top: 0, right: 0, bottom: 0, left: 0 },
        },
      ],
    });
    measuredRows.push({
      height: h,
      cells: [{ width: 360, height: h, blocks: [p.measure] }],
    });
    totalHeight += h;
    r += 1;
  }

  const colCount = rows.some((row) => row.cells.length > 1) ? 2 : 1;
  const columnWidths = colCount === 2 ? [180, 180] : [360];
  // Pad 1-cell rows in 2-column tables so every row matches columnWidths.
  if (colCount === 2) {
    for (let i = 0; i < rows.length; i += 1) {
      const row = rows[i]!;
      if (row.cells.length === 1) {
        row.cells[0]!.colSpan = 2;
      }
    }
  }

  return {
    block: {
      kind: "table",
      id,
      columnWidths,
      rows,
    },
    measure: {
      kind: "table",
      columnWidths,
      totalWidth: 360,
      totalHeight,
      rows: measuredRows,
    },
  };
}

describe("table splitting with footnotes (property)", () => {
  test(
    "random tables and footnotes keep positive slices, preserve rows, avoid overlap, and place notes on their reference line's page",
    () => {
      const itemArb = fc.oneof(
        fc.record({
          kind: fc.constant("para" as const),
          lines: fc.integer({ min: 1, max: 4 }),
          hasNote: fc.boolean(),
          noteHeight: fc.integer({ min: 12, max: 36 }),
          noteLineFrac: fc.integer({ min: 0, max: 3 }),
        }),
        fc.record({
          kind: fc.constant("table" as const),
          hasHeader: fc.boolean(),
          headerLines: fc.integer({ min: 1, max: 5 }),
          rows: fc.array(
            fc.record({
              lines: fc.integer({ min: 1, max: 6 }),
              cantSplit: fc.boolean(),
              exactHeight: fc.boolean(),
              mergeWithNext: fc.boolean(),
              hasNote: fc.boolean(),
              noteHeight: fc.integer({ min: 12, max: 30 }),
              noteLineFrac: fc.integer({ min: 0, max: 5 }),
            }),
            { minLength: 1, maxLength: 5 },
          ),
        }),
      );

      fc.assert(
        fc.property(
          fc.array(itemArb, { minLength: 1, maxLength: 7 }),
          fc.constantFrom(1 as const, 2 as const),
          fc.integer({ min: 0, max: 140 }),
          (items, columnCount, carriedPage2Height) => {
            const blocks: FlowBlock[] = [];
            const measures: Measure[] = [];
            const footnoteHeightById = new Map<number, number>();
            const noteOwner = new Map<
              number,
              | { kind: "para"; blockId: string; lineIndex: number }
              | {
                  kind: "tableRow";
                  blockId: string;
                  row: number;
                  lineTopInBand: number;
                }
            >();
            const tableRowCounts = new Map<string, number>();
            const tableRowTops = new Map<string, number[]>();
            let nextNoteId = 1;

            for (let i = 0; i < items.length; i += 1) {
              const item = items[i]!;
              if (item.kind === "para") {
                const id = `p-${i}`;
                const noteId = item.hasNote ? nextNoteId++ : undefined;
                const refLine = Math.min(item.lines - 1, item.noteLineFrac);
                if (noteId !== undefined) {
                  footnoteHeightById.set(noteId, item.noteHeight);
                  noteOwner.set(noteId, {
                    kind: "para",
                    blockId: id,
                    lineIndex: refLine,
                  });
                }
                const p = makeParagraph(id, item.lines, noteId, refLine);
                blocks.push(p.block);
                measures.push(p.measure);
              } else {
                const id = `t-${i}`;
                const specs: RowSpec[] = [];
                if (item.hasHeader) {
                  specs.push({
                    lines: item.headerLines,
                    cantSplit: true,
                    isHeader: true,
                  });
                }
                for (let r = 0; r < item.rows.length; r += 1) {
                  const row = item.rows[r]!;
                  const noteId = row.hasNote ? nextNoteId++ : undefined;
                  const refLine = Math.min(row.lines - 1, row.noteLineFrac);
                  const rowIndex = specs.length;
                  if (noteId !== undefined) {
                    footnoteHeightById.set(noteId, row.noteHeight);
                    noteOwner.set(noteId, {
                      kind: "tableRow",
                      blockId: id,
                      row: rowIndex,
                      lineTopInBand: refLine * LINE,
                    });
                  }
                  specs.push({
                    lines: row.lines,
                    cantSplit: row.cantSplit,
                    exactHeight: row.exactHeight,
                    mergeWithNext: row.mergeWithNext,
                    ...(noteId !== undefined
                      ? { footnoteRefId: noteId, footnoteLineIndex: refLine }
                      : {}),
                  });
                }
                const t = makeTable(id, specs);
                blocks.push(t.block);
                measures.push(t.measure);
                tableRowCounts.set(id, specs.length);
                const tops: number[] = [];
                let y = 0;
                for (const rm of t.measure.rows) {
                  tops.push(y);
                  y += rm.height;
                }
                tableRowTops.set(id, tops);
              }
            }

            const footnoteCarriedHeights =
              carriedPage2Height > 0
                ? new Map<number, number>([[2, carriedPage2Height]])
                : undefined;

            const layout = layoutDocument(blocks, measures, {
              ...OPTIONS,
              footnoteHeightById,
              ...(footnoteCarriedHeights ? { footnoteCarriedHeights } : {}),
              ...(columnCount === 2 ? { columns: { count: 2, gap: 16 } } : {}),
            });

            // 1. Layout settles in a bounded number of pages.
            expect(layout.pages.length).toBeGreaterThan(0);
            expect(layout.pages.length).toBeLessThan(80);

            // 2. Every table slice has strictly positive height, no row is lost
            // or doubled, and each footnote appears on at most one page.
            const notePage = new Map<number, number>();
            const seenTableRows = new Map<
              string,
              Map<number, { start: boolean; end: boolean; slices: number }>
            >();
            const allTableFrags: { pageNumber: number; tf: TableFragment }[] =
              [];
            for (const page of layout.pages) {
              for (const frag of page.fragments) {
                if (frag.kind === "table") {
                  allTableFrags.push({ pageNumber: page.number, tf: frag });
                }
              }
            }

            for (const page of layout.pages) {
              for (const id of page.footnoteIds ?? []) {
                if (notePage.has(id)) {
                  throw new Error(
                    `footnote ${id} placed on both page ${notePage.get(id)} and ${page.number}`,
                  );
                }
                notePage.set(id, page.number);
              }
            }

            for (let idx = 0; idx < allTableFrags.length; idx += 1) {
              const { pageNumber, tf } = allTableFrags[idx]!;
              if (!(tf.height > 0)) {
                throw new Error(
                  `non-positive table slice height ${tf.height} for ${tf.blockId} on page ${pageNumber}`,
                );
              }
              if (
                tf.topClip !== undefined &&
                tf.bottomClip !== undefined &&
                tf.bottomClip <= tf.topClip
              ) {
                throw new Error(
                  `non-positive table slice span [${tf.topClip}, ${tf.bottomClip}] for ${tf.blockId} on page ${pageNumber}`,
                );
              }

              const hasMoreSlicesOfBand = allTableFrags
                .slice(idx + 1)
                .some(
                  ({ tf: later }) =>
                    later.blockId === tf.blockId &&
                    later.fromRow === tf.fromRow &&
                    later.toRow === tf.toRow,
                );
              const tableMap =
                seenTableRows.get(String(tf.blockId)) ?? new Map();
              seenTableRows.set(String(tf.blockId), tableMap);
              for (let r = tf.fromRow; r < tf.toRow; r += 1) {
                const entry = tableMap.get(r) ?? {
                  start: false,
                  end: false,
                  slices: 0,
                };
                if (tf.topClip === undefined || tf.topClip === 0) {
                  if (entry.start) {
                    throw new Error(`row ${tf.blockId}:${r} started twice`);
                  }
                  entry.start = true;
                }
                if (tf.bottomClip === undefined || !hasMoreSlicesOfBand) {
                  if (entry.end) {
                    throw new Error(`row ${tf.blockId}:${r} ended twice`);
                  }
                  entry.end = true;
                }
                entry.slices += 1;
                tableMap.set(r, entry);
              }
            }

            // 3. Every table row is placed without being lost or doubled.
            for (const [tableId, count] of tableRowCounts) {
              const map = seenTableRows.get(tableId);
              if (!map) {
                throw new Error(`table ${tableId} missing from layout`);
              }
              for (let r = 0; r < count; r += 1) {
                const entry = map.get(r);
                if (!entry?.start || !entry?.end) {
                  throw new Error(
                    `table ${tableId} row ${r} incomplete: ${JSON.stringify(entry)}`,
                  );
                }
              }
            }

            // 4. Every footnote is placed on the page of the LINE that refers to it.
            for (const [noteId, owner] of noteOwner) {
              const placedOn = notePage.get(noteId);
              if (placedOn === undefined) {
                throw new Error(`footnote ${noteId} not placed on any page`);
              }
              const page = layout.pages.find((p) => p.number === placedOn);
              const hasOwnerLine = page?.fragments.some((f) => {
                if (owner.kind === "para") {
                  return (
                    f.kind === "paragraph" &&
                    f.blockId === owner.blockId &&
                    owner.lineIndex >= f.fromLine &&
                    owner.lineIndex < f.toLine
                  );
                }
                if (
                  f.kind !== "table" ||
                  f.blockId !== owner.blockId ||
                  owner.row < f.fromRow ||
                  owner.row >= f.toRow
                ) {
                  return false;
                }
                const isClippedExactRow =
                  f.toRow === f.fromRow + 1 &&
                  blocks.some(
                    (b) =>
                      b.kind === "table" &&
                      b.id === f.blockId &&
                      b.rows[owner.row]?.heightRule === "exact",
                  );
                if (isClippedExactRow) {
                  return true;
                }
                const tops = tableRowTops.get(owner.blockId) ?? [];
                const bandOrigin = tops[f.fromRow] ?? 0;
                const rowOffset = (tops[owner.row] ?? 0) - bandOrigin;
                const lineMid = rowOffset + owner.lineTopInBand + LINE / 2;
                const sliceTop = f.topClip ?? 0;
                const sliceBottom = f.bottomClip ?? Number.POSITIVE_INFINITY;
                return lineMid >= sliceTop && lineMid <= sliceBottom;
              });
              if (!hasOwnerLine) {
                throw new Error(
                  `footnote ${noteId} on page ${placedOn} without referencing line ${JSON.stringify(owner)}`,
                );
              }
            }
          },
        ),
        propertyConfig({ numRuns: 150 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test("regression (Finding 4): repeated header taller than remaining space after carried footnote never produces a zero/negative slice or stalls", () => {
    // Page body height = 220px. Header row = 80px.
    // Page 1 holds spacer (48px) + header (80px) + exact inner row 1 (64px) + 1 line of row 2 (16px) = 208px,
    // so the merged band enters page 2 at consumed = 80px (> exact row 1's 64px).
    // Page 2 has 200px carried footnote -> only 20px body room left (< 80px header!).
    // Without the fix, canRepeatHeaders still repeats the 80px header, making sliceAvail = -60px,
    // so consumed + sliceAvail = 20px searches backwards into exact row 1 [0, 64], producing a
    // negative slice and clippedThrough = 64 <= 80 (stalling / non-positive fragment height).
    const spacer = makeParagraph("spacer", 3); // 48px
    const table = makeTable("t-carried", [
      { lines: 5, cantSplit: true, isHeader: true }, // 80px header
      { lines: 4, cantSplit: false, exactHeight: true, mergeWithNext: true }, // 64px exact inner row
      { lines: 6, cantSplit: false }, // 96px continuation
    ]);

    const layout = layoutDocument(
      [spacer.block, table.block],
      [spacer.measure, table.measure],
      {
        ...OPTIONS,
        footnoteCarriedHeights: new Map([[2, 200]]),
      },
    );

    const tableFrags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");

    expect(tableFrags.length).toBeGreaterThan(0);
    for (const frag of tableFrags) {
      expect(frag.height).toBeGreaterThan(0);
      if (frag.topClip !== undefined && frag.bottomClip !== undefined) {
        expect(frag.bottomClip).toBeGreaterThan(frag.topClip);
      }
    }
    // Every body row (1 and 2) must complete.
    expect(
      tableFrags.some((f) => f.toRow === 3 && f.bottomClip === undefined),
    ).toBe(true);
  });

  test("attributes footnotes using cell vertical alignment and nested table line positions", () => {
    // Tall 2-column row (16 lines = 256px > 220px body):
    // Col 0 has 16 lines so the row splits at ~192px onto page 2.
    // Col 1 is bottom-aligned with a 1-line paragraph citing footnote 1 ->
    // its line sits at y = 240..256 (page 2), so footnote 1 must land on page 2.
    const col0 = makeParagraph("c0-p", 16);
    const col1 = makeParagraph("c1-p", 1, 1);
    const rowHeight = 16 * LINE;
    const table: TableBlock = {
      kind: "table",
      id: "t-valign",
      columnWidths: [180, 180],
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              blocks: [col0.block],
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
            },
            {
              id: "c1",
              verticalAlign: "bottom",
              blocks: [col1.block],
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
            },
          ],
        },
      ],
    };
    const measure: TableMeasure = {
      kind: "table",
      columnWidths: [180, 180],
      totalWidth: 360,
      totalHeight: rowHeight,
      rows: [
        {
          height: rowHeight,
          cells: [
            { width: 180, height: rowHeight, blocks: [col0.measure] },
            { width: 180, height: rowHeight, blocks: [col1.measure] },
          ],
        },
      ],
    };
    const layout = layoutDocument([table], [measure], {
      ...OPTIONS,
      footnoteHeightById: new Map([[1, 20]]),
    });
    expect(layout.pages.length).toBe(2);
    expect(layout.pages[0]?.footnoteIds ?? []).toEqual([]);
    expect(layout.pages[1]?.footnoteIds).toEqual([1]);
  });
});
