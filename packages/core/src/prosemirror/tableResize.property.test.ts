import { panic } from "better-result";
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { serializeTableFormatting } from "../docx/serializer/tableSerializer";
import { columnDragStep } from "../paged-layout/tableColumnResize";
import { expectTableAttrs, expectTableCellAttrs } from "./attrs";
import { tableAttrsToFormatting } from "./conversion/fromProseDoc";
import { schema } from "./schema";
import {
  columnResizeCommand,
  extentDragStep,
  MIN_CELL_WIDTH_TWIPS,
  rightEdgeResizeCommand,
  tableDragStep,
  tableGridResizeCommand,
} from "./tableResize";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const partitions = (cuts: readonly boolean[]) => {
  const spans: number[] = [];
  let span = 1;
  for (const cut of cuts) {
    if (cut) {
      spans.push(span);
      span = 1;
    } else span++;
  }
  spans.push(span);
  return spans;
};

const resizeCase = fc
  .array(fc.integer({ min: 300, max: 4000 }), { minLength: 2, maxLength: 8 })
  .chain((widths) =>
    fc.record({
      widths: fc.constant(widths),
      cuts: fc.array(fc.boolean(), {
        minLength: widths.length - 1,
        maxLength: widths.length - 1,
      }),
      column: fc.integer({ min: 0, max: widths.length - 2 }),
      newLeft: fc.integer({ min: 300, max: 4000 }),
      newRight: fc.integer({ min: 300, max: 4000 }),
    }),
  );

const tableDocument = (widths: number[], spans: number[]) => {
  const rows = [
    spans,
    [widths.length],
    widths.map(() => 1),
    widths.map(() => 1),
  ].map((rowSpans, rowIndex) => {
    let column = 0;
    return schema.node(
      "tableRow",
      { height: 900 },
      rowSpans.map((colspan, cellIndex) => {
        const width = widths
          .slice(column, column + colspan)
          .reduce((total, value) => total + value, 0);
        column += colspan;
        return schema.node(
          "tableCell",
          {
            colspan,
            width,
            widthType: "dxa",
            colwidth: Array.from({ length: colspan }, () => 30),
            ...(rowIndex === 2 && cellIndex === 0
              ? { _omittedGridSlot: "before" }
              : {}),
            ...(rowIndex === 3 && cellIndex === rowSpans.length - 1
              ? { _omittedGridSlot: "after" }
              : {}),
          },
          schema.node(
            "paragraph",
            null,
            (rowIndex === 2 && cellIndex === 0) ||
              (rowIndex === 3 && cellIndex === rowSpans.length - 1)
              ? undefined
              : schema.text("cell"),
          ),
        );
      }),
    );
  });
  return schema.node(
    "doc",
    null,
    schema.node(
      "table",
      { columnWidths: widths, _originalFormatting: { layout: "autofit" } },
      rows,
    ),
  );
};

type AssertResizeOptions = {
  before: PMNode;
  after: PMNode;
  widths: number[];
  firstColumn: number;
  lastColumn: number;
};

const assertResize = ({
  before,
  after,
  widths,
  firstColumn,
  lastColumn,
}: AssertResizeOptions) => {
  const beforeTable = before.firstChild;
  const table = after.firstChild;
  if (!beforeTable || !table) panic("A resize fixture must contain its table.");
  expect(expectTableAttrs(table).columnWidths).toEqual(widths);
  expect(
    serializeTableFormatting(tableAttrsToFormatting(expectTableAttrs(table))),
  ).toContain('<w:tblLayout w:type="fixed"/>');
  table.forEach((row, _rowOffset, rowIndex) => {
    expect(row.attrs).toEqual(beforeTable.child(rowIndex).attrs);
    let column = 0;
    row.forEach((cell, _cellOffset, cellIndex) => {
      const original = beforeTable.child(rowIndex).child(cellIndex);
      const attrs = expectTableCellAttrs(cell);
      const originalAttrs = expectTableCellAttrs(original);
      const end = column + attrs.colspan;
      const overlaps = column <= lastColumn && end > firstColumn;
      if (overlaps) {
        expect(attrs.width).toBe(
          widths.slice(column, end).reduce((total, value) => total + value, 0),
        );
        expect(attrs.widthType).toBe("dxa");
        expect(attrs.colwidth).toBeUndefined();
        expect(cell.attrs["colwidth"]).toBeNull();
      } else expect(cell).toBe(original);
      expect(attrs.colspan).toBe(originalAttrs.colspan);
      expect(attrs._omittedGridSlot).toBe(originalAttrs._omittedGridSlot);
      expect(cell.content).toBe(original.content);
      column = end;
    });
    expect(column).toBe(widths.length);
  });
};

test(
  "column resizing preserves every cell's covered grid width",
  async () => {
    await assertProperty(
      fc.property(resizeCase, ({ widths, cuts, column, newLeft, newRight }) => {
        for (const type of ["pair", "rightEdge"] as const) {
          const before = tableDocument(widths, partitions(cuts));
          let dispatches = 0;
          const view = new EditorView(document.createElement("div"), {
            state: EditorState.create({ doc: before }),
            dispatchTransaction(transaction) {
              dispatches++;
              view.updateState(view.state.apply(transaction));
            },
          });
          try {
            const expected = [...widths];
            const firstColumn = type === "pair" ? column : widths.length - 1;
            const lastColumn = type === "pair" ? column + 1 : firstColumn;
            expected[firstColumn] = newLeft;
            switch (type) {
              case "pair":
                expected[lastColumn] = newRight;
                columnResizeCommand({
                  pmStart: 0,
                  colIdx: column,
                  newLeft,
                  newRight,
                })(view.state, (tr) => view.dispatch(tr), view);
                break;
              case "rightEdge":
                rightEdgeResizeCommand({
                  pmStart: 0,
                  colIdx: firstColumn,
                  newWidth: newLeft,
                })(view.state, (tr) => view.dispatch(tr), view);
                break;
              default: {
                const exhaustive: never = type;
                panic(`Unknown resize type ${exhaustive}`);
              }
            }
            expect(dispatches).toBe(1);
            assertResize({
              before,
              after: view.state.doc,
              widths: expected,
              firstColumn,
              lastColumn,
            });
          } finally {
            view.destroy();
          }
        }
      }),
      {
        id: "column resizing preserves every cell's covered grid width",
        numRuns: 80,
        examples: [
          [
            {
              widths: [1000, 1000, 1000],
              cuts: [false, true],
              column: 1,
              newLeft: 1200,
              newRight: 800,
            },
          ],
          [
            {
              widths: [1000, 1000, 1000],
              cuts: [false, true],
              column: 0,
              newLeft: 1200,
              newRight: 800,
            },
          ],
        ],
      },
    );
  },
  propertyTestTimeout(20_000),
);

test("whole-grid resizing follows vertical merges and rejects invalid vectors atomically", () => {
  const cell = (rowspan: number) =>
    schema.node("tableCell", { rowspan }, schema.node("paragraph"));
  const doc = schema.node(
    "doc",
    null,
    schema.node("table", null, [
      schema.node("tableRow", null, [cell(2), cell(1)]),
      schema.node("tableRow", null, [cell(1)]),
    ]),
  );
  const state = EditorState.create({ doc });
  for (const columnWidths of [
    [900],
    [900, 1100, 1200],
    [299, 900],
    [900, 1.5],
    [900, NaN],
    [Infinity, 900],
    [Number.MAX_SAFE_INTEGER, 900],
  ]) {
    expect(
      tableGridResizeCommand({
        pmStart: 0,
        columnWidths,
        rowHeights: [500, 500],
      })(state, () => panic("Unexpected resize")),
    ).toBe(false);
  }
  for (const rowHeights of [[900], [199, 900], [NaN, 900], [900, 900.5]]) {
    expect(
      tableGridResizeCommand({
        pmStart: 0,
        columnWidths: [900, 1200],
        rowHeights,
      })(state, () => panic("Unexpected resize")),
    ).toBe(false);
  }
  expect(
    tableGridResizeCommand({ pmStart: 1, columnWidths: [900, 1200] })(state),
  ).toBe(false);
  let resized = doc;
  expect(
    tableGridResizeCommand({ pmStart: 0, columnWidths: [900, 1200] })(
      state,
      (tr) => {
        resized = tr.doc;
      },
    ),
  ).toBe(true);
  expect(expectTableCellAttrs(resized.child(0).child(1).child(0)).width).toBe(
    1200,
  );
});

const dragArbitrary = fc.record({
  zoom: fc.constantFrom(0.25, 0.5, 0.75, 1, 1.1, 1.5, 2, 4),
  start: fc.integer({ min: 0, max: 4000 }),
  moves: fc.array(fc.integer({ min: 0, max: 4000 }), {
    minLength: 1,
    maxLength: 60,
  }),
});

test(
  "a border ends where the pointer does, or at its limit, whatever the moves before",
  async () => {
    await assertProperty(
      fc.property(
        dragArbitrary,
        fc.integer({ min: -60_000, max: 0 }),
        fc.integer({ min: 0, max: 60_000 }),
        ({ zoom, start, moves }, least, most) => {
          let anchor = start;
          let twips = 0;
          let offset = 0;
          let pointer = start;
          for (const move of moves) {
            pointer = move;
            const step = tableDragStep({
              anchor,
              pointer,
              zoom,
              least: least - twips,
              most: most - twips,
            });
            anchor = step.nextAnchor;
            twips += step.twips;
            offset += step.offset;
          }
          expect(Number.isInteger(twips)).toBe(true);
          const asked = ((pointer - start) * 15) / zoom;
          const wanted = Math.min(Math.max(asked, least), most);
          expect(Math.abs(twips - wanted)).toBeLessThanOrEqual(0.5 + 1e-6);
          // The handle is painted where the committed border will be.
          expect(offset).toBeCloseTo(twips / 15, 6);
        },
      ),
      { id: "core:table-border-drag", numRuns: 200 },
    );
  },
  propertyTestTimeout(10_000),
);

test(
  "a drag leaves each column and row at its minimum or as it was",
  async () => {
    const width = fc.integer({ min: 100, max: 6000 });
    await assertProperty(
      fc.property(
        dragArbitrary,
        width,
        width,
        fc.boolean(),
        ({ zoom, start, moves }, left, right, bidi) => {
          let column = { widths: { left, right }, nextAnchor: start };
          let row = { extent: left, nextAnchor: start };
          for (const pointer of moves) {
            const before = column.widths;
            column = columnDragStep({
              anchor: column.nextAnchor,
              pointer,
              zoom,
              widths: before,
              bidi,
            });
            const { widths } = column;
            expect(widths.left + widths.right).toBe(left + right);
            if (widths.left !== before.left)
              expect(
                Math.min(widths.left, widths.right),
              ).toBeGreaterThanOrEqual(MIN_CELL_WIDTH_TWIPS);
            const { extent } = row;
            row = extentDragStep({
              anchor: row.nextAnchor,
              pointer,
              zoom,
              extent,
              minimum: MIN_CELL_WIDTH_TWIPS,
            });
            if (row.extent !== extent)
              expect(row.extent).toBeGreaterThanOrEqual(MIN_CELL_WIDTH_TWIPS);
          }
        },
      ),
      { id: "core:table-border-minimum", numRuns: 200 },
    );
  },
  propertyTestTimeout(10_000),
);
