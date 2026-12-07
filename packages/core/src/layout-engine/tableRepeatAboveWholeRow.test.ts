/**
 * A continuation page repeats a table's header rows (§17.4.49 `w:tblHeader`)
 * above the next body row. When that row cannot split (`w:cantSplit`, or an
 * exact `w:trHeight`) and the page holds it alone but not below the repeat,
 * compatibility mode 15 leaves the repeat out, while earlier modes keep the
 * repeat; a `w:cantSplit` row then stays whole and runs past the bottom
 * margin (an exact row's clip is covered in `tableRowBreak.test.ts`).
 */

import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { layoutDocument } from "./index";
import { clearAllCaches } from "./measure";
import {
  installCanvasMeasureProvider,
  resetCanvasContext,
} from "./measure/measureContainer";
import { tableHeaderGroupStartForCompatibility } from "./tableHeaderCompatibility";
import type {
  FlowBlock,
  LayoutOptions,
  Measure,
  ParagraphMeasure,
  TableBlock,
  TableFragment,
  TableMeasure,
  TableRow,
} from "./types";

const originalDocument = globalThis.document;

beforeEach(() => {
  installCanvasMeasureProvider();
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: {
      createElement: () => ({
        getContext: () => ({
          font: "",
          measureText: (text: string) => ({ width: text.length * 7 }),
        }),
      }),
    },
  });
  clearAllCaches();
  resetCanvasContext();
});

afterEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: originalDocument,
  });
  clearAllCaches();
  resetCanvasContext();
});

// Content box: 200 - 40 - 40 = 120 px.
const PAGE: Omit<LayoutOptions, "tableHeaderGroupStart"> = {
  pageSize: { w: 300, h: 200 },
  margins: { top: 40, right: 40, bottom: 40, left: 40 },
  pageGap: 20,
};

const lines = (count: number, lineHeight: number): ParagraphMeasure => ({
  kind: "paragraph",
  lines: Array.from({ length: count }, () => ({
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 1,
    width: 10,
    ascent: lineHeight - 4,
    descent: 4,
    lineHeight,
  })),
  totalHeight: count * lineHeight,
});

type RowSpec = {
  id: string;
  lineCount: number;
  lineHeight: number;
  row?: Partial<TableRow>;
};

const table = (
  specs: readonly RowSpec[],
): { block: TableBlock; measure: TableMeasure } => {
  const block: TableBlock = {
    kind: "table",
    id: "t",
    columnWidths: [220],
    rows: specs.map(({ id, row }) => ({
      id,
      ...row,
      cells: [
        {
          id: `${id}-cell`,
          padding: { top: 0, right: 0, bottom: 0, left: 0 },
          blocks: [
            {
              kind: "paragraph",
              id: `${id}-p`,
              runs: [{ kind: "text", text: id }],
            },
          ],
        },
      ],
    })),
  };
  const measure: TableMeasure = {
    kind: "table",
    rows: specs.map(({ lineCount, lineHeight }) => ({
      cells: [
        {
          blocks: [lines(lineCount, lineHeight)],
          width: 220,
          height: lineCount * lineHeight,
        },
      ],
      height: lineCount * lineHeight,
    })),
    columnWidths: [220],
    totalWidth: 220,
    totalHeight: specs.reduce(
      (sum, { lineCount, lineHeight }) => sum + lineCount * lineHeight,
      0,
    ),
  };
  return { block, measure };
};

/** A 20 px header, a 100 px row that fills page one, then `last`. */
const continuationTable = (last: Partial<TableRow>) =>
  table([
    { id: "header", lineCount: 1, lineHeight: 20, row: { isHeader: true } },
    { id: "first", lineCount: 5, lineHeight: 20 },
    // 110 px: a page holds it alone, but not below the 20 px repeat.
    { id: "last", lineCount: 5, lineHeight: 22, row: last },
  ]);

const pageTables = (
  { block, measure }: { block: TableBlock; measure: TableMeasure },
  compatibilityMode: number | undefined,
): TableFragment[][] =>
  layoutDocument([block as FlowBlock], [measure as Measure], {
    ...PAGE,
    tableHeaderGroupStart:
      tableHeaderGroupStartForCompatibility(compatibilityMode),
  }).pages.map((page) =>
    page.fragments.filter(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    ),
  );

const UNSPLITTABLE_ROWS = [
  ["a cantSplit row", { cantSplit: true }],
  ["an exact-height row", { height: 110, heightRule: "exact" }],
] as const satisfies readonly (readonly [string, Partial<TableRow>])[];

describe("repeated header rows above a row that cannot split", () => {
  test.each(UNSPLITTABLE_ROWS)(
    "mode 15 leaves the repeat out above %s",
    (_label, last) => {
      const pages = pageTables(continuationTable(last), 15);

      expect(pages).toHaveLength(2);
      const [continued] = pages[1] ?? [];
      expect(continued).toMatchObject({
        fromRow: 2,
        toRow: 3,
        y: PAGE.margins.top,
        height: 110,
      });
      expect(continued?.headerRowCount).toBeUndefined();
      expect(continued?.topClip).toBeUndefined();
      expect(continued?.bottomClip).toBeUndefined();
    },
  );

  test.each([14, undefined])(
    "keeps the repeat above a whole cantSplit row in mode %p",
    (mode) => {
      const pages = pageTables(continuationTable({ cantSplit: true }), mode);

      expect(pages).toHaveLength(2);
      expect(pages[1]).toHaveLength(1);
      const [continued] = pages[1] ?? [];
      expect(continued).toMatchObject({
        fromRow: 2,
        toRow: 3,
        headerRowCount: 1,
        y: PAGE.margins.top,
        height: 130,
      });
      expect(continued?.bottomClip).toBeUndefined();
    },
  );

  test("still splits a cantSplit row taller than the page below the repeat", () => {
    const pages = pageTables(
      table([
        { id: "header", lineCount: 1, lineHeight: 20, row: { isHeader: true } },
        { id: "first", lineCount: 5, lineHeight: 20 },
        { id: "last", lineCount: 7, lineHeight: 20, row: { cantSplit: true } },
      ]),
      15,
    );

    const continued = pages.slice(1).flat();
    expect(continued.length).toBeGreaterThan(1);
    expect(continued.at(0)).toMatchObject({ headerRowCount: 1 });
    expect(continued.every((fragment) => fragment.height <= 120)).toBe(true);
  });

  test("keeps the repeat above a row that fits below it", () => {
    const pages = pageTables(
      table([
        { id: "header", lineCount: 1, lineHeight: 20, row: { isHeader: true } },
        { id: "first", lineCount: 5, lineHeight: 20 },
        { id: "last", lineCount: 5, lineHeight: 20, row: { cantSplit: true } },
      ]),
      15,
    );

    expect(pages[1]).toEqual([
      expect.objectContaining({ fromRow: 2, toRow: 3, headerRowCount: 1 }),
    ]);
  });
});
