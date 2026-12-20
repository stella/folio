/**
 * A position in a table, at any depth of nesting, has one place on a page:
 * a click on its selection returns it, and both are where the page paints the
 * text.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { buildDisplayList } from "../../display-list/build/buildDisplayList";
import type { DisplayPrimitive } from "../../display-list/types";
import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import {
  intersectBands,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
  Layout,
  Measure,
  ParagraphBlock,
  TableBlock,
  TableCell,
} from "../../layout-engine/types";
import { clickToPosition } from "./clickToPosition";
import { getPageTop, hitTest } from "./hitTest";
import { type SelectionRect, selectionToRects } from "./selectionRects";

const EPSILON = 0.02;
const CHAR_WIDTH = 5;
const MARGIN = 20;
/** Wide enough that the narrowest nested cell breaks no word. */
const COLUMN_WIDTH = 340;

type CellSpec = {
  /** The words of each paragraph; none leaves it empty. */
  readonly paragraphs: readonly number[];
  readonly nested: TableSpec | undefined;
  readonly align: "top" | "center" | "bottom";
};

type RowSpec = {
  readonly cells: readonly CellSpec[];
  readonly exact: number | undefined;
  readonly cantSplit: boolean;
  /** The first cell covers the next row too. */
  readonly merged: boolean;
};

type TableSpec = {
  readonly rows: readonly RowSpec[];
  readonly header: boolean;
  readonly bidi: boolean;
  readonly cellSpacing: number;
  readonly padding: number;
};

const tableArbitrary = (
  nested: fc.Arbitrary<TableSpec | undefined>,
  maxRows: number,
): fc.Arbitrary<TableSpec> =>
  fc.constantFrom(1, 2).chain((columns) =>
    fc.record({
      rows: fc.array(
        fc.record({
          cells: fc.array(
            fc.record({
              paragraphs: fc.array(fc.integer({ min: 0, max: 24 }), {
                minLength: 1,
                maxLength: 3,
              }),
              nested,
              align: fc.constantFrom("top", "center", "bottom"),
            }),
            { minLength: columns, maxLength: columns },
          ),
          exact: fc.option(fc.integer({ min: 4, max: 90 }), {
            nil: undefined,
            freq: 4,
          }),
          cantSplit: fc.boolean(),
          merged: columns === 2 ? fc.boolean() : fc.constant(false),
        }),
        { minLength: 1, maxLength: maxRows },
      ),
      header: fc.boolean(),
      bidi: fc.boolean(),
      cellSpacing: fc.constantFrom(0, 0, 3),
      padding: fc.constantFrom(0, 4),
    }),
  );

const none = fc.constant(undefined);
const innermost = tableArbitrary(none, 3);
const middle = tableArbitrary(
  fc.option(innermost, { freq: 3 }).map((spec) => spec ?? undefined),
  4,
);
const outer = tableArbitrary(
  fc.option(middle, { freq: 2 }).map((spec) => spec ?? undefined),
  7,
);

type Story = {
  readonly id: string;
  readonly start: number;
  readonly words: readonly string[];
  readonly header: boolean;
  /**
   * In a nested table the page aligns to its cell's right edge. The display
   * list paints every nested table at the left one, so only the page and the
   * height of this text compare with it.
   */
  readonly alignedRight: boolean;
};

type Built = { next: number; readonly stories: Story[] };

type BuildOptions = {
  readonly spec: TableSpec;
  readonly id: string;
  readonly width: number;
  readonly built: Built;
  readonly inHeader: boolean;
  readonly alignedRight: boolean;
};

/** Every word names its paragraph and its place in it. */
const buildParagraph = (
  id: string,
  count: number,
  {
    built,
    inHeader,
    alignedRight,
  }: Pick<BuildOptions, "built" | "inHeader" | "alignedRight">,
): ParagraphBlock => {
  const story = built.stories.length;
  const words = Array.from(
    { length: count },
    (_, index) => `s${String(story)}w${String(index)}.`,
  );
  const text = words.join(" ");
  const pmStart = built.next;
  built.next += text.length + 2;
  built.stories.push({
    id,
    start: pmStart + 1,
    words,
    header: inHeader,
    alignedRight,
  });
  return {
    kind: "paragraph",
    id,
    pmStart,
    pmEnd: pmStart + text.length + 2,
    runs:
      text.length === 0
        ? []
        : [
            {
              kind: "text",
              text,
              pmStart: pmStart + 1,
              pmEnd: pmStart + 1 + text.length,
            },
          ],
  };
};

const buildTable = ({
  spec,
  id,
  width,
  built,
  inHeader,
  alignedRight,
}: BuildOptions): TableBlock => {
  const pmStart = built.next;
  built.next += 1;
  const columns = spec.rows[0]?.cells.length ?? 1;
  const columnWidth = width / columns;
  let covered = false;
  const rows = spec.rows.map((row, rowIndex) => {
    const header = inHeader || (spec.header && rowIndex === 0);
    const isLast = rowIndex === spec.rows.length - 1;
    const skipsFirst = covered;
    covered = row.merged && !skipsFirst && !isLast;
    built.next += 1;
    const cells = row.cells.flatMap((cell, cellIndex): TableCell[] => {
      if (cellIndex === 0 && skipsFirst) {
        return [];
      }
      const cellId = `${id}r${String(rowIndex)}c${String(cellIndex)}`;
      built.next += 1;
      const options = { built, inHeader: header, alignedRight };
      const [first = 0, ...rest] = cell.paragraphs;
      const blocks: FlowBlock[] = [
        buildParagraph(`${cellId}p0`, first, options),
      ];
      if (cell.nested) {
        blocks.push(
          buildTable({
            ...options,
            alignedRight: alignedRight || cell.nested.bidi,
            spec: cell.nested,
            id: `${cellId}t`,
            // Inside the cell: past it, the click is the next cell's.
            width: columnWidth - 2 * spec.padding - 4 * spec.cellSpacing,
          }),
        );
      }
      for (const [index, count] of rest.entries()) {
        blocks.push(
          buildParagraph(`${cellId}p${String(index + 1)}`, count, options),
        );
      }
      built.next += 1;
      const pad = spec.padding;
      return [
        {
          id: cellId,
          blocks,
          verticalAlign: cell.align,
          padding: { top: pad, right: pad, bottom: pad, left: pad },
          ...(cellIndex === 0 && covered ? { rowSpan: 2 } : {}),
        },
      ];
    });
    built.next += 1;
    return {
      id: `${id}r${String(rowIndex)}`,
      cells,
      cantSplit: row.cantSplit,
      ...(spec.header && rowIndex === 0 ? { isHeader: true } : {}),
      ...(row.exact === undefined
        ? {}
        : { height: row.exact, heightRule: "exact" as const }),
    };
  });
  built.next += 1;
  return {
    kind: "table",
    id,
    rows,
    columnWidths: Array.from({ length: columns }, () => columnWidth),
    layout: "fixed",
    bidi: spec.bidi,
    cellSpacing: spec.cellSpacing,
    pmStart,
    pmEnd: built.next,
  };
};

type Document = {
  readonly layout: Layout;
  readonly blocks: FlowBlock[];
  readonly measures: Measure[];
  readonly stories: readonly Story[];
};

const layOutTable = (
  table: TableBlock,
  {
    built,
    width,
    pageHeight,
  }: {
    readonly built: Built;
    readonly width: number;
    readonly pageHeight: number;
  },
): Document => {
  const blocks = resolveEffectiveParagraphSpacingTree([table]);
  const measures = measureBlocks(blocks, width, NO_FIELD_VALUES);
  const layout = layoutDocument(blocks, measures, {
    pageSize: { w: width + 2 * MARGIN, h: pageHeight },
    margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
  });
  return { layout, blocks, measures, stories: built.stories };
};

const layOut = (spec: TableSpec, pageHeight: number): Document => {
  const built: Built = { next: 0, stories: [] };
  const width = COLUMN_WIDTH * (spec.rows[0]?.cells.length ?? 1);
  const table = buildTable({
    spec,
    id: "t",
    width,
    built,
    inHeader: false,
    alignedRight: false,
  });
  return layOutTable(table, { built, width, pageHeight });
};

const rectsOf = (
  { layout, blocks, measures }: Document,
  from: number,
  to: number,
): SelectionRect[] => selectionToRects(layout, blocks, measures, from, to);

const clickAt = (
  { layout, blocks, measures }: Document,
  point: { readonly x: number; readonly y: number },
): number | null => {
  const { fragmentHit, tableCellHit } = hitTest(
    layout,
    blocks,
    measures,
    point,
  );
  return fragmentHit && clickToPosition(fragmentHit, tableCellHit);
};

const near = (left: number, right: number): boolean =>
  Math.abs(left - right) <= EPSILON;

const checkPositions = (document: Document): void => {
  const { layout, stories } = document;
  for (const { id, start, words } of stories) {
    const text = words.join(" ");
    const end = start + text.length;
    for (let position = start; position <= end; position += 1) {
      const at = `${id} at ${String(position)}`;
      const after =
        position < end || start === end
          ? rectsOf(document, position, position + 1)
          : [];
      // The space a line wraps at hangs past its cell, over the next one.
      const hangs = text[position - start] === " ";
      for (const { x, y, width, height, pageIndex } of hangs ? [] : after) {
        const page = layout.pages[pageIndex] ?? panic("A rect has a page.");
        // A row taller than its page runs off it, where no click lands.
        if (y + height / 2 >= getPageTop(layout, pageIndex) + page.size.h) {
          continue;
        }
        // Nearer the character's leading edge, so it resolves to its start.
        const clicked = clickAt(document, {
          x: x + width / 4,
          y: y + height / 2,
        });
        if (clicked !== position) {
          throw new Error(`${at}: a click on it gives ${String(clicked)}`);
        }
      }
    }
  }
};

type PaintedWord = {
  readonly word: string;
  readonly pageIndex: number;
  readonly x: number;
  readonly baseline: number;
  readonly clip: VisibleBand;
};

const paintedWords = ({
  layout,
  blocks,
  measures,
}: Document): PaintedWord[] => {
  const blockLookup = new Map(
    blocks.map((block, index) => [
      String(block.id),
      { block, measure: measures[index] ?? panic("Every block is measured.") },
    ]),
  );
  const painted: PaintedWord[] = [];
  const read = (
    primitives: readonly DisplayPrimitive[],
    clip: VisibleBand,
    pageIndex: number,
  ): void => {
    for (const primitive of primitives) {
      if (primitive.kind === "clipGroup") {
        const { yPx, heightPx } = primitive.rect;
        const inner = { top: yPx, bottom: yPx + heightPx };
        read(primitive.children, intersectBands(clip, inner), pageIndex);
        continue;
      }
      if (primitive.kind !== "glyphRun") {
        continue;
      }
      for (const match of primitive.text.matchAll(/s\d+w\d+\./gu)) {
        painted.push({
          word: match[0],
          pageIndex,
          x: primitive.xPx + match.index * CHAR_WIDTH,
          baseline: primitive.baselineYPx,
          clip,
        });
      }
    }
  };
  for (const [pageIndex, page] of buildDisplayList({
    layout,
    blockLookup,
  }).pages.entries()) {
    read(page.primitives, { top: -Infinity, bottom: Infinity }, pageIndex);
  }
  return painted;
};

const checkPaint = (document: Document): void => {
  const painted = paintedWords(document);
  for (const { start, words, header, alignedRight } of document.stories) {
    const sameX = (run: PaintedWord, rect: SelectionRect): boolean =>
      alignedRight || near(run.x, rect.x);
    let position = start;
    for (const word of words) {
      const rects = rectsOf(document, position, position + word.length);
      position += word.length + 1;
      const shown = painted.filter((run) => run.word === word);
      for (const rect of rects) {
        if (
          !shown.some(
            (run) => run.pageIndex === rect.pageIndex && sameX(run, rect),
          )
        ) {
          throw new Error(`${word}: selected where the page paints none of it`);
        }
      }
      for (const run of shown) {
        const onPage = rects.filter(
          (rect) => rect.pageIndex === run.pageIndex && sameX(run, rect),
        );
        // A repeated header row belongs to the page that owns it.
        const repeated =
          header &&
          document.layout.pages[run.pageIndex]?.fragments.some(
            (fragment) => fragment.kind === "table" && fragment.fromRow > 0,
          );
        const visible =
          run.baseline > run.clip.top + EPSILON &&
          run.baseline < run.clip.bottom - EPSILON;
        if (repeated || !visible) {
          continue;
        }
        const y = run.baseline + getPageTop(document.layout, run.pageIndex);
        if (!onPage.some((rect) => rect.y <= y && y <= rect.y + rect.height)) {
          throw new Error(
            `${word}: painted at ${String(y)}, selected at ${JSON.stringify(rects)}`,
          );
        }
      }
    }
  }
};

const checkTable = (spec: TableSpec, pageHeight: number): void => {
  withFakeTextMeasure(
    () => {
      const document = layOut(spec, pageHeight);
      checkPositions(document);
      checkPaint(document);
    },
    { charWidth: fixedCharWidth(CHAR_WIDTH) },
  );
};

const reachedFeatures = (spec: TableSpec, pageHeight: number): Set<string> => {
  const reached = new Set<string>();
  withFakeTextMeasure(
    () => {
      const document = layOut(spec, pageHeight);
      const { layout, stories } = document;
      const fragments = layout.pages.flatMap((page) =>
        page.fragments.flatMap((fragment) =>
          fragment.kind === "table" ? [fragment] : [],
        ),
      );
      if (fragments.some(({ topClip }) => topClip !== undefined)) {
        reached.add("split row");
      }
      if (
        fragments.some(
          ({ continuesFromPrev, headerRowCount }) =>
            continuesFromPrev === true && (headerRowCount ?? 0) > 0,
        )
      ) {
        reached.add("repeated header");
      }
      for (const { id, start } of stories) {
        const depth = id.split("t").length - 2;
        const shown = rectsOf(document, start, start + 1).length > 0;
        reached.add(`${shown ? "shown" : "hidden"} at depth ${String(depth)}`);
      }
      for (const row of spec.rows.slice(0, -1)) {
        if (row.merged) {
          reached.add("merged cell");
        }
      }
    },
    { charWidth: fixedCharWidth(CHAR_WIDTH) },
  );
  return reached;
};

const pageHeightArbitrary = fc.integer({ min: 160, max: 420 });

const textCell = (words: number, nested?: TableSpec): CellSpec => ({
  paragraphs: [words],
  nested,
  align: "top",
});

const textRow = (cell: CellSpec, exact?: number): RowSpec => ({
  cells: [cell],
  exact,
  cantSplit: false,
  merged: false,
});

const tableOf = (
  rows: readonly RowSpec[],
  options: Partial<TableSpec> = {},
): TableSpec => ({
  rows,
  header: false,
  bidi: false,
  cellSpacing: 0,
  padding: 0,
  ...options,
});

type PlacementCase = {
  readonly name: string;
  readonly table?: Pick<
    TableBlock,
    "indent" | "indentCompatibility" | "justification"
  >;
  readonly row?: Pick<TableBlock["rows"][number], "justification">;
  /** The part of the free width left of the table. */
  readonly share?: number;
  readonly shift?: number;
};

const NESTED_PADDING = 4;

/** Where a narrow nested table's text starts, and the width it leaves free. */
const nestedTextX = ({
  table,
  row,
}: PlacementCase): { readonly x: number; readonly free: number } => {
  const built: Built = { next: 0, stories: [] };
  const nestedWidth = 100;
  const outerTable = buildTable({
    spec: tableOf([textRow(textCell(1, tableOf([textRow(textCell(1))])))]),
    id: "t",
    width: COLUMN_WIDTH,
    built,
    inHeader: false,
    alignedRight: false,
  });
  const cell = outerTable.rows[0]?.cells[0] ?? panic("The table has a cell.");
  const nestedTable = cell.blocks.find((block) => block.kind === "table");
  if (!nestedTable) {
    panic("The cell holds a nested table.");
  }
  Object.assign(nestedTable, table, { columnWidths: [nestedWidth] });
  for (const nestedRow of nestedTable.rows) {
    Object.assign(nestedRow, row);
    for (const nestedCell of nestedRow.cells) {
      nestedCell.padding = {
        top: 0,
        right: NESTED_PADDING,
        bottom: 0,
        left: NESTED_PADDING,
      };
    }
  }
  const document = layOutTable(outerTable, {
    built,
    width: COLUMN_WIDTH,
    pageHeight: 400,
  });
  const nested = built.stories[1] ?? panic("The nested table has text.");
  const [rect] = rectsOf(document, nested.start, nested.start + 1);
  return {
    x: rect?.x ?? panic("The nested text is shown."),
    free: COLUMN_WIDTH - nestedWidth,
  };
};

describe("text in table cells", () => {
  // Text a cell turns is left out: its lines run down the page, and neither
  // selection nor hit testing turns with them yet.
  test(
    "a selection, a click on it and the paint agree",
    async () => {
      await assertProperty(
        fc.property(outer, pageHeightArbitrary, checkTable),
        { numRuns: 60, id: "placed table text agrees" },
      );
    },
    propertyTestTimeout(90_000),
  );

  test(
    "the generator reaches every case the law covers",
    () => {
      const reached = new Set<string>();
      for (const [spec, pageHeight] of fc.sample(
        fc.tuple(outer, pageHeightArbitrary),
        { numRuns: 200, seed: 7 },
      )) {
        for (const feature of reachedFeatures(spec, pageHeight)) {
          reached.add(feature);
        }
      }
      expect([...reached].toSorted()).toEqual([
        "hidden at depth 0",
        "hidden at depth 1",
        "hidden at depth 2",
        "merged cell",
        "repeated header",
        "shown at depth 0",
        "shown at depth 1",
        "shown at depth 2",
        "split row",
      ]);
    },
    propertyTestTimeout(30_000),
  );

  test("a cell and a table nested in it each place their text", () => {
    checkTable(
      tableOf([textRow(textCell(3, tableOf([textRow(textCell(2))])))]),
      400,
    );
  });

  test.each([
    { name: "centred", table: { justification: "center" }, share: 0.5 },
    { name: "right-aligned", table: { justification: "right" }, share: 1 },
    { name: "indented", table: { indent: 12 }, shift: 12 },
    {
      name: "indented to its text",
      table: { indentCompatibility: { type: "legacy" } },
      shift: -NESTED_PADDING,
    },
    {
      name: "centred by its row",
      row: { justification: "center" },
      share: 0.5,
    },
  ] as const satisfies readonly PlacementCase[])(
    "a nested table $name is placed where the page paints it",
    (placement: PlacementCase) => {
      withFakeTextMeasure(
        () => {
          const plain = nestedTextX({ name: "plain" });
          const { x, free } = nestedTextX(placement);
          expect(x - plain.x).toBeCloseTo(
            placement.shift ?? (placement.share ?? 0) * free,
            3,
          );
        },
        { charWidth: fixedCharWidth(CHAR_WIDTH) },
      );
    },
  );

  test("a click beside a nested table goes to its nearest row", () => {
    withFakeTextMeasure(
      () => {
        const rows = Array.from({ length: 4 }, () => textRow(textCell(1)));
        const document = layOut(
          tableOf([
            {
              ...textRow(textCell(0)),
              cells: [textCell(1, tableOf(rows)), textCell(400)],
            },
          ]),
          900,
        );
        const last = document.stories[4] ?? panic("The nested table has rows.");
        const [rect] = rectsOf(document, last.start, last.start + 1);
        if (!rect) {
          panic("The last nested row is shown.");
        }
        expect(
          clickAt(document, {
            x: rect.x + rect.width / 4,
            y: rect.y + rect.height + 40,
          }),
        ).toBe(last.start);
      },
      { charWidth: fixedCharWidth(CHAR_WIDTH) },
    );
  });

  test("a repeated header row is selected only on the page that owns it", () => {
    withFakeTextMeasure(
      () => {
        const document = layOut(
          tableOf(
            Array.from({ length: 30 }, () => textRow(textCell(2))),
            { header: true },
          ),
          200,
        );
        const { layout, stories } = document;
        const start = stories[0]?.start ?? -1;
        expect(layout.pages.length).toBeGreaterThan(1);
        expect(
          rectsOf(document, start, start + 4).map(({ pageIndex }) => pageIndex),
        ).toEqual([0]);
      },
      { charWidth: fixedCharWidth(CHAR_WIDTH) },
    );
  });
});
