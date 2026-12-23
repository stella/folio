import { describe, expect, test } from "bun:test";
import fc from "fast-check";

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
  footnoteSeparatorHeight: FOOTER_SEP,
};

function makeParagraph(
  id: string,
  lineCount: number,
  footnoteRefId?: number,
): { block: ParagraphBlock; measure: ParagraphMeasure } {
  const runs: ParagraphBlock["runs"] = Array.from(
    { length: lineCount },
    (_, i) => ({
      kind: "text" as const,
      text: "text",
      ...(i === lineCount - 1 && footnoteRefId !== undefined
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

function makeTable(
  id: string,
  rowSpecs: readonly {
    lines: number;
    cantSplit: boolean;
    footnoteRefId?: number;
  }[],
): { block: TableBlock; measure: TableMeasure } {
  const rows: TableBlock["rows"] = [];
  const measuredRows: TableMeasure["rows"] = [];
  let totalHeight = 0;

  for (let r = 0; r < rowSpecs.length; r += 1) {
    const spec = rowSpecs[r]!;
    const p = makeParagraph(`${id}-r${r}-p`, spec.lines, spec.footnoteRefId);
    const h = spec.lines * LINE;
    rows.push({
      id: `${id}-r${r}`,
      ...(spec.cantSplit ? { cantSplit: true } : {}),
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
  }

  return {
    block: {
      kind: "table",
      id,
      columnWidths: [360],
      rows,
    },
    measure: {
      kind: "table",
      columnWidths: [360],
      totalWidth: 360,
      totalHeight,
      rows: measuredRows,
    },
  };
}

describe("table splitting with footnotes (property)", () => {
  test("random tables and footnotes never overlap, keep notes with references, and preserve every row", () => {
    const itemArb = fc.oneof(
      fc.record({
        kind: fc.constant("para" as const),
        lines: fc.integer({ min: 1, max: 4 }),
        hasNote: fc.boolean(),
        noteHeight: fc.integer({ min: 12, max: 36 }),
      }),
      fc.record({
        kind: fc.constant("table" as const),
        rows: fc.array(
          fc.record({
            lines: fc.integer({ min: 1, max: 6 }),
            cantSplit: fc.boolean(),
            hasNote: fc.boolean(),
            noteHeight: fc.integer({ min: 12, max: 30 }),
          }),
          { minLength: 1, maxLength: 5 },
        ),
      }),
    );

    fc.assert(
      fc.property(
        fc.array(itemArb, { minLength: 1, maxLength: 8 }),
        (items) => {
          const blocks: FlowBlock[] = [];
          const measures: Measure[] = [];
          const footnoteHeightById = new Map<number, number>();
          const noteOwner = new Map<
            number,
            | { kind: "para"; blockId: string }
            | { kind: "tableRow"; blockId: string; row: number }
          >();
          const tableRowCounts = new Map<string, number>();
          let nextNoteId = 1;

          for (let i = 0; i < items.length; i += 1) {
            const item = items[i]!;
            if (item.kind === "para") {
              const id = `p-${i}`;
              const noteId = item.hasNote ? nextNoteId++ : undefined;
              if (noteId !== undefined) {
                footnoteHeightById.set(noteId, item.noteHeight);
                noteOwner.set(noteId, { kind: "para", blockId: id });
              }
              const p = makeParagraph(id, item.lines, noteId);
              blocks.push(p.block);
              measures.push(p.measure);
            } else {
              const id = `t-${i}`;
              const specs: {
                lines: number;
                cantSplit: boolean;
                footnoteRefId?: number;
              }[] = [];
              for (
                let rowIndex = 0;
                rowIndex < item.rows.length;
                rowIndex += 1
              ) {
                const row = item.rows[rowIndex]!;
                const noteId = row.hasNote ? nextNoteId++ : undefined;
                if (noteId !== undefined) {
                  footnoteHeightById.set(noteId, row.noteHeight);
                  noteOwner.set(noteId, {
                    kind: "tableRow",
                    blockId: id,
                    row: rowIndex,
                  });
                }
                specs.push(
                  noteId !== undefined
                    ? {
                        lines: row.lines,
                        cantSplit: row.cantSplit,
                        footnoteRefId: noteId,
                      }
                    : { lines: row.lines, cantSplit: row.cantSplit },
                );
              }
              const t = makeTable(id, specs);
              blocks.push(t.block);
              measures.push(t.measure);
              tableRowCounts.set(id, specs.length);
            }
          }

          const layout = layoutDocument(blocks, measures, {
            ...OPTIONS,
            footnoteHeightById,
          });

          // 1. Layout settles in a bounded number of pages.
          expect(layout.pages.length).toBeGreaterThan(0);
          expect(layout.pages.length).toBeLessThan(60);

          // 2. No table fragment overlaps the footnote area on its page.
          const notePage = new Map<number, number>();
          const seenTableRows = new Map<
            string,
            Map<number, { start: boolean; end: boolean; slices: number }>
          >();

          for (const page of layout.pages) {
            const noteReserve = page.footnoteReservedHeight ?? 0;
            const bodyLimit = PAGE_H - MARGIN - noteReserve;
            for (const id of page.footnoteIds ?? []) {
              if (notePage.has(id)) {
                throw new Error(
                  `footnote ${id} placed on both page ${notePage.get(id)} and ${page.number}`,
                );
              }
              notePage.set(id, page.number);
            }
            for (const frag of page.fragments) {
              if (frag.kind !== "table") continue;
              const tf: TableFragment = frag;
              if (tf.y + tf.height > bodyLimit + 0.01) {
                throw new Error(
                  `table ${tf.blockId} rows ${tf.fromRow}..${tf.toRow} on page ${page.number} overlaps footnotes: y+h=${tf.y + tf.height} > bodyLimit=${bodyLimit} (noteReserve=${noteReserve})`,
                );
              }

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
                if (tf.bottomClip === undefined) {
                  if (entry.end) {
                    throw new Error(`row ${tf.blockId}:${r} ended twice`);
                  }
                  entry.end = true;
                }
                entry.slices += 1;
                tableMap.set(r, entry);
              }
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

          // 4. Every footnote is placed on the page of its referencing paragraph/row.
          for (const [noteId, owner] of noteOwner) {
            const placedOn = notePage.get(noteId);
            if (placedOn === undefined) {
              throw new Error(`footnote ${noteId} not placed on any page`);
            }
            const page = layout.pages.find((p) => p.number === placedOn);
            const hasOwner = page?.fragments.some((f) => {
              if (owner.kind === "para") {
                return f.kind === "paragraph" && f.blockId === owner.blockId;
              }
              return (
                f.kind === "table" &&
                f.blockId === owner.blockId &&
                owner.row >= f.fromRow &&
                owner.row < f.toRow
              );
            });
            if (!hasOwner) {
              throw new Error(
                `footnote ${noteId} on page ${placedOn} without owner ${JSON.stringify(owner)}`,
              );
            }
          }
        },
      ),
      { numRuns: 200 },
    );
  });

  test("regression: table with footnotes followed by footnote paragraph and table", () => {
    const t0 = makeTable("t-0", [
      { lines: 6, cantSplit: false, footnoteRefId: 1 },
      { lines: 3, cantSplit: false, footnoteRefId: 2 },
    ]);
    const p1 = makeParagraph("p-1", 1, 3);
    const t2 = makeTable("t-2", [{ lines: 1, cantSplit: false }]);
    const footnoteHeightById = new Map<number, number>([
      [1, 28],
      [2, 21],
      [3, 16],
    ]);
    const layout = layoutDocument(
      [t0.block, p1.block, t2.block],
      [t0.measure, p1.measure, t2.measure],
      { ...OPTIONS, footnoteHeightById },
    );
    for (const page of layout.pages) {
      const bodyLimit = PAGE_H - MARGIN - (page.footnoteReservedHeight ?? 0);
      for (const frag of page.fragments) {
        if (frag.kind === "table") {
          expect(frag.y + frag.height).toBeLessThanOrEqual(bodyLimit + 0.01);
        }
      }
    }
    const allNoteIds = layout.pages.flatMap((p) => p.footnoteIds ?? []);
    expect(allNoteIds.sort((a, b) => a - b)).toEqual([1, 2, 3]);
  });
});
