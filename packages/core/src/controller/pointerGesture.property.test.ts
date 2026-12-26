import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import fc from "fast-check";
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
    () => {
      assertProperty(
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
                const committed = gesture.end();
                expect(gesture.current).toEqual({ type: "idle" });
                expect(gesture.textAnchor).toBe(textAnchor);
                if (!("handle" in current)) expect(committed).toBeNull();
                expect(gesture.end()).toBeNull();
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
    () => {
      const [tablePos = panic("Expected a table")] = tablePositions(DOC);
      assertProperty(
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
              surface: BODY_SURFACE,
              doc: DOC,
            });
            for (const move of moves) gesture.resizeTo(move);
            const { current } = gesture;
            const { command } = gesture.end() ?? panic("Expected a resize");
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
      surface: BODY_SURFACE,
      doc: DOC,
    });
    expect(gesture.resizeTo({ clientX: 40, clientY: 0 })).toBe(true);
    expect(gesture.end()).toBeNull();
  }
});
