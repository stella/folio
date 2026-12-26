import { acquireHarnessDom } from "../../../../test/harnessDom";

const releaseDom = acquireHarnessDom();

import { afterAll, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { schema } from "@stll/folio-core/prosemirror/schema";

import { requireNodeType } from "../../../../test/schemaTypes";
import { useTableResize } from "./useTableResize";

afterAll(releaseDom);

const resizedRowHeight = (height: number, pointerDelta: number): number => {
  const paragraph = requireNodeType(schema, "paragraph").create(
    null,
    schema.text("before"),
  );
  const cell = requireNodeType(schema, "tableCell").createAndFill();
  if (!cell) throw new Error("Expected a table cell");
  const row = requireNodeType(schema, "tableRow").create(
    { height, heightRule: "exact" },
    [cell],
  );
  const table = requireNodeType(schema, "table").create(
    { columnWidths: [3000] },
    [row],
  );
  const doc = requireNodeType(schema, "doc").create(null, [paragraph, table]);
  const tablePosition = paragraph.nodeSize;
  const container = document.createElement("div");
  document.body.append(container);
  const view = new EditorView(container, {
    state: EditorState.create({ doc }),
  });
  const layoutTable = document.createElement("div");
  layoutTable.className = "layout-table";
  const layoutRow = document.createElement("div");
  layoutRow.dataset["rowIndex"] = "0";
  layoutTable.append(layoutRow);
  const handle = document.createElement("div");
  handle.className = "layout-table-row-resize-handle";
  handle.dataset["rowIndex"] = "0";
  handle.dataset["tablePmStart"] = String(tablePosition);
  handle.style.top = "50px";
  layoutTable.append(handle);
  container.append(layoutTable);

  const resize = useTableResize({
    runCommand: (target, command) => {
      command(target.state, (tr) => target.dispatch(tr), target);
    },
  });
  let mouseDown: MouseEvent | undefined;
  handle.addEventListener("mousedown", (event) => {
    mouseDown = event;
  });
  handle.dispatchEvent(new MouseEvent("mousedown", { clientY: 50 }));
  if (!mouseDown || !resize.tryStartResize(mouseDown, view))
    throw new Error("Expected the row resize handle to start a drag");

  const uninstall = resize.install();
  document.dispatchEvent(
    new MouseEvent("mousemove", { clientY: 50 + pointerDelta }),
  );
  document.dispatchEvent(
    new MouseEvent("mouseup", { clientY: 50 + pointerDelta }),
  );

  const updatedTable = view.state.doc.nodeAt(tablePosition);
  const updatedRow = updatedTable?.child(0);
  const updatedHeight = updatedRow?.attrs["height"];
  uninstall();
  view.destroy();
  container.remove();
  if (typeof updatedHeight !== "number")
    throw new Error("Expected the resized row to keep an explicit height");
  return updatedHeight;
};

test("dragging a row below the minimum commits the minimum height", () => {
  expect(resizedRowHeight(300, -8)).toBe(200);
});

test("dragging a short spacer row upward preserves its height", () => {
  expect(resizedRowHeight(100, -4)).toBe(100);
});

const HANDLES = {
  column: {
    className: "layout-table-resize-handle",
    axis: "x",
  },
  rightEdge: {
    className: "layout-table-edge-handle-right",
    axis: "x",
  },
  row: {
    className: "layout-table-row-resize-handle",
    axis: "y",
  },
} as const;

/**
 * Drag a handle through `path`, in screen pixels from where it was pressed, on
 * a page painted at `zoom`.
 */
const dragAtZoom = (
  kind: keyof typeof HANDLES,
  {
    zoom,
    path,
    zoomAtPress = zoom,
    bidi = false,
    paintedRowHeight,
  }: {
    zoom: number;
    path: readonly number[];
    /** The scale the page is still painted at when the handle is pressed. */
    zoomAtPress?: number;
    bidi?: boolean;
    /** The unscaled painted height of a row that states none. */
    paintedRowHeight?: number;
  },
) => {
  const { className, axis } = HANDLES[kind];
  const cells = [0, 1].map(() => {
    const cell = requireNodeType(schema, "tableCell").createAndFill();
    if (!cell) throw new Error("Expected a table cell");
    return cell;
  });
  const table = requireNodeType(schema, "table").create(
    { columnWidths: [3000, 3000] },
    [
      requireNodeType(schema, "tableRow").create(
        { height: paintedRowHeight === undefined ? 1500 : null },
        cells,
      ),
    ],
  );
  const container = document.createElement("div");
  document.body.append(container);
  const view = new EditorView(container, {
    state: EditorState.create({
      doc: requireNodeType(schema, "doc").create(null, [
        table,
        requireNodeType(schema, "paragraph").create(),
      ]),
    }),
  });
  let paintedZoom = zoomAtPress;
  const page = document.createElement("div");
  page.className = "layout-page";
  page.style.height = "1000px";
  page.getBoundingClientRect = () =>
    new DOMRect(0, 0, 800 * paintedZoom, 1000 * paintedZoom);
  const layoutTable = document.createElement("div");
  layoutTable.className = "layout-table";
  const layoutRow = document.createElement("div");
  layoutRow.dataset["rowIndex"] = "0";
  layoutRow.getBoundingClientRect = () =>
    new DOMRect(0, 0, 100, (paintedRowHeight ?? 100) * paintedZoom);
  layoutTable.append(layoutRow);
  page.append(layoutTable);
  container.append(page);
  const handle = document.createElement("div");
  handle.className = className;
  handle.dataset["rowIndex"] = "0";
  handle.dataset["columnIndex"] = kind === "rightEdge" ? "1" : "0";
  handle.dataset["tablePmStart"] = "0";
  if (bidi) handle.dataset["bidi"] = "true";
  handle.style.left = "200px";
  handle.style.top = "100px";
  layoutTable.append(handle);
  const resize = useTableResize({
    runCommand: (target, command) => {
      command(target.state, (tr) => target.dispatch(tr), target);
    },
  });
  handle.addEventListener("mousedown", (event) => {
    resize.tryStartResize(event, view);
  });
  const at = (offset: number) =>
    axis === "x" ? { clientX: 400 + offset } : { clientY: 400 + offset };
  handle.dispatchEvent(new MouseEvent("mousedown", at(0)));
  paintedZoom = zoom;
  const uninstall = resize.install();
  for (const pointer of path)
    document.dispatchEvent(new MouseEvent("mousemove", at(pointer)));
  document.dispatchEvent(new MouseEvent("mouseup", at(path.at(-1) ?? 0)));
  const resized = view.state.doc.nodeAt(0);
  const sizes: unknown =
    kind === "row"
      ? [resized?.child(0).attrs["height"]]
      : resized?.attrs["columnWidths"];
  const moved =
    axis === "x"
      ? Number.parseFloat(handle.style.left) - 200
      : Number.parseFloat(handle.style.top) - 100;
  uninstall();
  view.destroy();
  container.remove();
  return { sizes, movedOnScreen: moved * zoom };
};

for (const zoom of [0.5, 1, 2]) {
  // 60 screen pixels, in one move and in single-pixel moves.
  for (const steps of [1, 60]) {
    test(`at ${zoom * 100}% zoom every border ends at the pointer after ${steps} moves`, () => {
      const pointer = 60;
      const twips = (pointer * 15) / zoom;
      const path = Array.from(
        { length: steps },
        (_, step) => (pointer * (step + 1)) / steps,
      );
      const drag = { zoom, path };

      const column = dragAtZoom("column", drag);
      expect(column.sizes).toEqual([3000 + twips, 3000 - twips]);
      expect(column.movedOnScreen).toBeCloseTo(pointer, 6);

      const edge = dragAtZoom("rightEdge", drag);
      expect(edge.sizes).toEqual([3000, 3000 + twips]);
      expect(edge.movedOnScreen).toBeCloseTo(pointer, 6);

      const row = dragAtZoom("row", drag);
      expect(row.sizes).toEqual([1500 + twips]);
      expect(row.movedOnScreen).toBeCloseTo(pointer, 6);
    });
  }
}

test("a row without a stated height starts from its unscaled painted height", () => {
  const paintedHeights = [0.5, 1, 2].map((zoom) =>
    dragAtZoom("row", { zoom, path: [0], paintedRowHeight: 40 }),
  );
  expect(paintedHeights.map(({ sizes }) => sizes)).toEqual([
    [600],
    [600],
    [600],
  ]);
});

for (const zoom of [0.5, 1, 2]) {
  test(`at ${zoom * 100}% zoom a border dragged past its minimum waits for the pointer to return`, () => {
    for (const kind of ["column", "rightEdge", "row"] as const) {
      const direct = dragAtZoom(kind, { zoom, path: [-20] });
      expect(direct.movedOnScreen).toBeCloseTo(-20, 6);
      const returned = dragAtZoom(kind, { zoom, path: [-2000, -1500, -20] });
      expect(returned.sizes).toEqual(direct.sizes);
      expect(returned.movedOnScreen).toBeCloseTo(-20, 6);
    }
    const past = { zoom, path: [-1000, -2000] };
    expect(dragAtZoom("column", past).sizes).toEqual([300, 5700]);
    expect(dragAtZoom("rightEdge", past).sizes).toEqual([3000, 300]);
    expect(dragAtZoom("row", past).sizes).toEqual([200]);
  });
}

test("a drag started while a zoom animates follows the scale on screen", () => {
  const drag = { zoom: 2, zoomAtPress: 1.25, path: [60] };
  const column = dragAtZoom("column", drag);
  expect(column.sizes).toEqual([3450, 2550]);
  expect(column.movedOnScreen).toBeCloseTo(60, 6);
});

test("a column border of a right-to-left table resizes the mirrored columns", () => {
  const column = dragAtZoom("column", { zoom: 1, path: [60], bidi: true });
  expect(column.sizes).toEqual([2100, 3900]);
  expect(column.movedOnScreen).toBeCloseTo(60, 6);
});
