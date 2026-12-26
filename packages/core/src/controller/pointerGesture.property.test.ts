import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { TABLE_CLASS_NAMES } from "../layout-painter/renderTable";
import { schema } from "../prosemirror/schema";
import { writePaintedTableStart } from "../utils/paintedPositions";
import {
  BODY_SURFACE,
  createPointerGesture,
  type GestureSurface,
  isTableResizeHandle,
} from "./pointerGesture";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const paragraph = (text: string) =>
  schema.node("paragraph", null, [schema.text(text)]);

const tableOf = (rows: string[][], columnWidths: number[] | null) =>
  schema.node(
    "table",
    { columnWidths },
    rows.map((cells) =>
      schema.node(
        "tableRow",
        { height: 600, heightRule: "atLeast" },
        cells.map((text) => schema.node("tableCell", null, [paragraph(text)])),
      ),
    ),
  );

const documentOf = (...blocks: PMNode[]) => schema.node("doc", null, blocks);

const DOC = documentOf(
  paragraph("before"),
  tableOf(
    [
      ["one", "two"],
      ["three", "four"],
    ],
    [2000, 2000],
  ),
  paragraph("between"),
  tableOf([["five", "six"]], null),
  paragraph("after"),
);

const tablePositions = (doc: PMNode) => {
  const found: number[] = [];
  doc.forEach((node, pos) => {
    if (node.type.name === "table") found.push(pos);
  });
  return found;
};

const HANDLE_CLASSES = [
  TABLE_CLASS_NAMES.resizeHandle,
  TABLE_CLASS_NAMES.rowResizeHandle,
  TABLE_CLASS_NAMES.tableEdgeHandleBottom,
  TABLE_CLASS_NAMES.tableEdgeHandleRight,
] as const;

type HandleOptions = {
  className: (typeof HANDLE_CLASSES)[number];
  tablePos: number;
  index?: number;
  bidi?: boolean;
};

const handleOf = ({
  className,
  tablePos,
  index = 0,
  bidi = false,
}: HandleOptions) => {
  const handle = document.createElement("div");
  handle.className = className;
  handle.dataset["columnIndex"] = String(index);
  handle.dataset["rowIndex"] = String(index);
  if (bidi) handle.dataset["bidi"] = "true";
  handle.style.left = "100px";
  handle.style.top = "50px";
  writePaintedTableStart(handle, tablePos);
  return handle;
};

const ORIGIN = { clientX: 0, clientY: 0 };

const surface = fc.constantFrom<GestureSurface[]>(BODY_SURFACE, {
  type: "headerFooter",
  kind: "header",
  rId: "rId1",
});
const coordinate = fc.integer({ min: -400, max: 400 });
const zoomLevel = fc.constantFrom(0.25, 0.5, 1, 1.1, 2, 4);
const point = fc.record({ clientX: coordinate, clientY: coordinate });
const position = fc.integer({ min: 0, max: DOC.content.size + 5 });

const step = fc.oneof(
  fc.record({
    type: fc.constant("beginDrag" as const),
    surface,
    pmPos: fc.option(position),
    cells: fc.constantFrom("pastText" as const, "firstMove" as const),
  }),
  fc.record({
    type: fc.constant("beginResize" as const),
    surface,
    className: fc.constantFrom(...HANDLE_CLASSES),
    tablePos: fc.constantFrom(...tablePositions(DOC)),
    index: fc.integer({ min: 0, max: 3 }),
    bidi: fc.boolean(),
    zoom: zoomLevel,
  }),
  fc.record({
    type: fc.constant("move" as const),
    pmPos: position,
    clientX: coordinate,
    clientY: coordinate,
  }),
  fc.constant({ type: "clearAnchor" as const }),
  fc.constant({ type: "end" as const }),
);

describe("the pointer gesture", () => {
  test(
    "runs at most one gesture, and ending it leaves none and no marked handle",
    async () => {
      await assertProperty(
        fc.property(fc.array(step, { maxLength: 40 }), (steps) => {
          const gesture = createPointerGesture();
          const handles: HTMLElement[] = [];
          const marked = () =>
            handles.filter((handle) => handle.classList.contains("dragging"));
          for (const taken of [...steps, { type: "end" as const }]) {
            switch (taken.type) {
              case "beginDrag": {
                const { pmPos, cells } = taken;
                gesture.beginDrag({
                  surface: taken.surface,
                  anchor: pmPos ?? 0,
                  press: pmPos === null ? null : { doc: DOC, pmPos },
                  cells,
                  buttons: 1,
                });
                expect(gesture.current.type).toBe("textDrag");
                break;
              }
              case "beginResize": {
                const handle = handleOf(taken);
                handles.push(handle);
                expect(
                  gesture.beginResize({
                    handle,
                    point: ORIGIN,
                    zoom: taken.zoom,
                    buttons: 1,
                    surface: taken.surface,
                    doc: DOC,
                  }),
                ).toBe(true);
                break;
              }
              case "move": {
                const { type } = gesture.current;
                const resized = gesture.resizeTo(taken);
                const dragged = gesture.dragTo({
                  doc: DOC,
                  pmPos: taken.pmPos,
                  clientX: taken.clientX,
                });
                // A move reaches one gesture, and none while idle.
                expect(resized && dragged !== null).toBe(false);
                if (type === "idle")
                  expect([resized, dragged]).toEqual([false, null]);
                break;
              }
              case "clearAnchor":
                gesture.clearTextAnchor();
                expect(gesture.dragSurface()).toBeNull();
                break;
              case "end": {
                const { current, textAnchor } = gesture;
                const committed = gesture.end(() => DOC);
                expect(gesture.current).toEqual({ type: "idle" });
                expect(gesture.textAnchor).toBe(textAnchor);
                if (!("handle" in current)) expect(committed).toBeNull();
                expect(gesture.end(() => DOC)).toBeNull();
                break;
              }
              default:
                taken satisfies never;
            }
            const { current } = gesture;
            expect(marked()).toEqual(
              "handle" in current ? [current.handle] : [],
            );
          }
        }),
        { id: "one-gesture-at-a-time", numRuns: 200 },
      );
    },
    propertyTestTimeout(5000),
  );

  test(
    "a resize stays within its limits and commits what the drag measured",
    async () => {
      const [tablePos = panic("Expected a table")] = tablePositions(DOC);
      await assertProperty(
        fc.property(
          fc.constantFrom(...HANDLE_CLASSES),
          fc.boolean(),
          zoomLevel,
          fc.array(point, { maxLength: 12 }),
          (className, bidi, zoom, moves) => {
            const gesture = createPointerGesture();
            gesture.beginResize({
              handle: handleOf({ className, tablePos, bidi }),
              point: ORIGIN,
              zoom,
              buttons: 1,
              surface: BODY_SURFACE,
              doc: DOC,
            });
            for (const move of moves) gesture.resizeTo(move);
            const { current } = gesture;
            const { command } =
              gesture.end(() => DOC) ?? panic("Expected a resize");
            let state = EditorState.create({ doc: DOC });
            command(state, (transaction) => {
              state = state.apply(transaction);
            });
            const table = state.doc.nodeAt(tablePos) ?? panic("Lost the table");
            const [left, right] = table.attrs["columnWidths"];
            const height = table.child(0).attrs["height"];
            switch (current.type) {
              case "columnResize":
                expect({ left, right }).toEqual(
                  current.widths ?? panic("Expected widths"),
                );
                expect(left + right).toBe(4000);
                expect(Math.min(left, right)).toBeGreaterThanOrEqual(300);
                break;
              case "rowResize":
                expect(height).toBe(current.height);
                expect(height).toBeGreaterThanOrEqual(200);
                break;
              case "rightEdgeResize":
                expect(left).toBe(current.width);
                expect(left).toBeGreaterThanOrEqual(300);
                expect(right).toBe(2000);
                break;
              default:
                panic("Expected a resize");
            }
          },
        ),
        { id: "resize-commits-its-measure", numRuns: 200 },
      );
    },
    propertyTestTimeout(5000),
  );
});

test("each handle the painter draws starts a resize, and nothing else does", () => {
  for (const className of HANDLE_CLASSES)
    expect(isTableResizeHandle(handleOf({ className, tablePos: 0 }))).toBe(
      true,
    );
  const cell = document.createElement("div");
  cell.className = TABLE_CLASS_NAMES.cell;
  expect(isTableResizeHandle(cell)).toBe(false);
  expect(
    createPointerGesture().beginResize({
      handle: cell,
      point: ORIGIN,
      zoom: 1,
      buttons: 1,
      surface: BODY_SURFACE,
      doc: DOC,
    }),
  ).toBe(false);
});

test("a table without a grid takes no width resize", () => {
  const [, tablePos = panic("Expected a second table")] = tablePositions(DOC);
  for (const className of [
    TABLE_CLASS_NAMES.resizeHandle,
    TABLE_CLASS_NAMES.tableEdgeHandleRight,
  ]) {
    const gesture = createPointerGesture();
    gesture.beginResize({
      handle: handleOf({ className, tablePos }),
      point: ORIGIN,
      zoom: 1,
      buttons: 1,
      surface: BODY_SURFACE,
      doc: DOC,
    });
    expect(gesture.resizeTo({ clientX: 40, clientY: 0 })).toBe(true);
    expect(gesture.end(() => DOC)).toBeNull();
  }
});

describe("a document that changes under a resize", () => {
  const widthsOf = (doc: PMNode) =>
    tablePositions(doc).map((pos) => doc.nodeAt(pos)?.attrs["columnWidths"]);
  const three = documentOf(
    paragraph("before"),
    tableOf([["one", "two"]], [2000, 2000]),
    paragraph("between"),
    tableOf([["one", "two"]], [2000, 2000]),
    paragraph("between"),
    tableOf([["one", "two"]], [2000, 2000]),
    paragraph("after"),
  );
  /** Drag a border of the middle table, and commit in `after`. */
  const resizeMiddle = (after: PMNode | null) => {
    const [, tablePos = panic("Expected a middle table")] =
      tablePositions(three);
    const gesture = createPointerGesture();
    const handle = handleOf({
      className: TABLE_CLASS_NAMES.resizeHandle,
      tablePos,
    });
    gesture.beginResize({
      handle,
      point: ORIGIN,
      zoom: 1,
      buttons: 1,
      surface: BODY_SURFACE,
      doc: three,
    });
    gesture.resizeTo({ clientX: 20, clientY: 0 });
    const commit = gesture.end(() => after);
    expect(gesture.current.type).toBe("idle");
    expect(handle.classList.contains("dragging")).toBe(false);
    if (commit === null || after === null) return null;
    let state = EditorState.create({ doc: after });
    commit.command(state, (transaction) => {
      state = state.apply(transaction);
    });
    return widthsOf(state.doc);
  };

  test(
    "commits in the table it started on, wherever edits around it move it",
    async () => {
      const [first = 0, middle = 0] = tablePositions(three);
      const last = tablePositions(three).at(2) ?? 0;
      const outside = fc.constantFrom(
        1,
        first + 4,
        middle - 1,
        last + 4,
        three.content.size - 1,
      );
      await assertProperty(
        fc.property(outside, fc.integer({ min: 1, max: 80 }), (at, length) => {
          const { doc } = EditorState.create({ doc: three }).tr.insertText(
            "x".repeat(length),
            at,
          );
          expect(resizeMiddle(doc)).toEqual([
            [2000, 2000],
            [2300, 1700],
            [2000, 2000],
          ]);
        }),
        { id: "resize-follows-its-table", numRuns: 100 },
      );
    },
    propertyTestTimeout(5000),
  );

  test("commits nothing when its table changed, moved out or was replaced", () => {
    const [, middle = 0] = tablePositions(three);
    const { tr } = EditorState.create({ doc: three });
    const table = three.nodeAt(middle) ?? panic("Expected a table");
    expect(resizeMiddle(tr.insertText("x", middle + 4).doc)).toBeNull();
    const without = EditorState.create({ doc: three }).tr.delete(
      middle,
      middle + table.nodeSize,
    );
    expect(resizeMiddle(without.doc)).toBeNull();
    expect(resizeMiddle(schema.nodeFromJSON(three.toJSON()))).toBeNull();
    expect(
      resizeMiddle(documentOf(paragraph("x"), table, table, paragraph("y"))),
    ).toBeNull();
    expect(resizeMiddle(null)).toBeNull();
  });

  /** Drag a border of the table at `tablePos` in `before`, and commit in `after`. */
  const resizeIn = (before: PMNode, tablePos: number, after: PMNode) => {
    const gesture = createPointerGesture();
    gesture.beginResize({
      handle: handleOf({ className: TABLE_CLASS_NAMES.resizeHandle, tablePos }),
      point: ORIGIN,
      zoom: 1,
      buttons: 1,
      surface: BODY_SURFACE,
      doc: before,
    });
    gesture.resizeTo({ clientX: 20, clientY: 0 });
    const commit = gesture.end(() => after);
    if (commit === null) return null;
    let state = EditorState.create({ doc: after });
    commit.command(state, (transaction) => {
      state = state.apply(transaction);
    });
    return widthsOf(state.doc);
  };
  const rebuilt = (doc: PMNode) => schema.nodeFromJSON(doc.toJSON());
  const one = () => tableOf([["one", "two"]], [2000, 2000]);
  const other = () => tableOf([["three", "four"]], [2000, 2000]);

  test("follows a rebuilt table that kept its content", () => {
    const before = documentOf(paragraph("x"), other(), paragraph("y"), one());
    const after = rebuilt(
      documentOf(paragraph("longer"), other(), paragraph("y"), one()),
    );
    const [, tablePos = 0] = tablePositions(before);
    expect(resizeIn(before, tablePos, after)).toEqual([
      [2000, 2000],
      [2300, 1700],
    ]);
  });

  test("follows no rebuilt table it cannot tell from another", () => {
    const [first = 0] = tablePositions(documentOf(paragraph("x"), one()));
    const single = documentOf(paragraph("x"), one(), paragraph("y"));
    const twins = documentOf(paragraph("x"), one(), paragraph("y"), one());
    expect(resizeIn(single, first, rebuilt(twins))).toBeNull();
    // One of two equal tables is gone: the other may not be the one dragged.
    expect(resizeIn(twins, first, rebuilt(single))).toBeNull();
    const changed = documentOf(paragraph("x"), other(), paragraph("y"));
    expect(resizeIn(single, first, changed)).toBeNull();
  });
});

describe("a row without a stated height", () => {
  const doc = documentOf(
    schema.node("table", { columnWidths: [2000] }, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [paragraph("one")]),
      ]),
    ]),
  );
  /** The height a press on the row's border starts from, and its commit. */
  const startingHeight = (zoom: number, rowPx: number) => {
    const table = document.createElement("div");
    table.className = TABLE_CLASS_NAMES.table;
    const row = document.createElement("div");
    row.dataset["rowIndex"] = "0";
    row.getBoundingClientRect = () => new DOMRect(0, 0, 100, rowPx * zoom);
    const handle = handleOf({
      className: TABLE_CLASS_NAMES.rowResizeHandle,
      tablePos: 0,
    });
    table.append(row, handle);
    const gesture = createPointerGesture();
    const pointer = { clientX: 0, clientY: 400 };
    gesture.beginResize({
      handle,
      point: pointer,
      zoom,
      buttons: 1,
      surface: BODY_SURFACE,
      doc,
    });
    gesture.resizeTo(pointer);
    const { current } = gesture;
    const { command } = gesture.end(() => doc) ?? panic("Expected a resize");
    let state = EditorState.create({ doc });
    command(state, (transaction) => {
      state = state.apply(transaction);
    });
    const committed = state.doc.child(0).child(0).attrs["height"];
    expect(current).toMatchObject({ type: "rowResize", height: committed });
    return committed;
  };

  test("starts from its unscaled painted height", () => {
    expect([0.5, 1, 2].map((zoom) => startingHeight(zoom, 40))).toEqual([
      600, 600, 600,
    ]);
  });

  test("starts from the unpainted height when it has no box", () => {
    expect([0.5, 1, 2].map((zoom) => startingHeight(zoom, 0))).toEqual([
      450, 450, 450,
    ]);
  });
});

test("a move with the button up ends only a gesture whose press held it", () => {
  for (const [atPress, inMove, missed] of [
    [1, 1, false],
    [1, 0, true],
    [1, 2, true],
    [0, 0, false],
  ] as const) {
    const gesture = createPointerGesture();
    expect(gesture.missedRelease({ buttons: inMove })).toBe(false);
    gesture.beginDrag({
      surface: BODY_SURFACE,
      anchor: 1,
      press: null,
      cells: "pastText",
      buttons: atPress,
    });
    expect(gesture.missedRelease({ buttons: inMove })).toBe(missed);
  }
});
