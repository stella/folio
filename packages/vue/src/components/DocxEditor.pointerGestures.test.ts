import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";

import {
  BODY,
  COLUMN_HANDLE,
  EDGE_HANDLE,
  gestureDocx,
  type GestureEditor,
  type GestureSource,
  HEADER,
  installGestureDom,
  POINTER_GESTURE_CHECKS,
  pointerOf,
  ROW_HANDLE,
  sizeScrollRoot,
  table,
  tablesIn,
} from "@stll/folio-core/__tests__/pointerGestureChecks";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { DocxEditorRef } from "./DocxEditor/types";

const releaseDom = acquireHarnessDom();
registerVueSfcLoader();
const uninstallGestureDom = installGestureDom();

const { createApp, defineComponent, h, nextTick, shallowRef } =
  await import("vue");
const { default: DocxEditor } = await import("./DocxEditor.vue");

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});
afterAll(() => {
  uninstallGestureDom();
  releaseDom();
});

const DEADLINE_MS = 4000;

const until = async (done: () => boolean): Promise<void> => {
  const deadline = performance.now() + DEADLINE_MS;
  while (!done() && performance.now() < deadline)
    // oxlint-disable-next-line no-await-in-loop -- each turn has to settle before the next look.
    await new Promise((resolve) => setTimeout(resolve, 5));
};

const mount = async (
  source: GestureSource,
  initialZoom = 1,
): Promise<GestureEditor> => {
  const container = document.createElement("div");
  document.body.append(container);
  const editor = shallowRef<DocxEditorRef | null>(null);
  const documentBuffer = await gestureDocx(source);
  const app = createApp(
    defineComponent({
      setup: () => () =>
        h(DocxEditor, {
          ref: editor,
          accessibleName: "Document editor",
          documentBuffer,
          initialZoom,
          showToolbar: false,
        }),
    }),
  );
  app.mount(container);
  cleanups.push(() => {
    app.unmount();
    container.remove();
  });
  await until(() => container.querySelector(BODY) !== null);
  const held = editor.value ?? panic("Expected the mounted editor");
  held.ensureEditorView({ focus: false });
  const pages = held.getEditorRef() ?? panic("Expected the pages");
  const query = (selector: string) =>
    container.querySelector<HTMLElement>(selector) ??
    panic(`No ${selector} is painted.`);
  if (source.header) expect(held.openHeaderFooter("header", 1)).toBe(true);
  await nextTick();
  return {
    query,
    view: () => pages.getView() ?? panic("Expected a body view"),
    headerView: () =>
      pages.getHfView(query(HEADER).dataset["rid"] ?? "") ??
      panic("Expected a header view"),
    scrollRoot: sizeScrollRoot(held.getScrollRoot()),
    step: async (run) => {
      // Vue drops an event at a listener attached in the same millisecond.
      await new Promise((resolve) => setTimeout(resolve, 2));
      run();
      await nextTick();
    },
  };
};

for (const [name, { source, run }] of Object.entries(POINTER_GESTURE_CHECKS))
  test(name, async () => run(await mount(source)));

const HANDLES = {
  column: { selector: COLUMN_HANDLE, axis: "x", side: "left" },
  rightEdge: { selector: EDGE_HANDLE, axis: "x", side: "left" },
  row: { selector: ROW_HANDLE, axis: "y", side: "top" },
} as const;

type DragOptions = {
  zoom: number;
  /** The pointer's screen positions, from where the handle was pressed. */
  path: readonly number[];
  /** The scale the page is still painted at when the handle is pressed. */
  zoomAtPress?: number;
  bidi?: boolean;
};

/** Drag a handle of a new editor's table through `path`. */
const dragAtZoom = async (
  kind: keyof typeof HANDLES,
  { zoom, path, zoomAtPress, bidi = false }: DragOptions,
) => {
  const { selector, axis, side } = HANDLES[kind];
  const editor = await mount(
    {
      body: {
        ...table(
          [
            ["A", "B"],
            ["C", "D"],
          ],
          { rowHeight: 1500, bidi },
        ),
        columnWidths: [3000, 3000],
      },
    },
    zoom,
  );
  const { press, move, release } = pointerOf(editor);
  const handle = editor.query(selector);
  const start = Number.parseFloat(handle.style[side]);
  // The page has no box here unless a test gives it one.
  const paintAt = (scale: number) => {
    const page = editor.query(".layout-page");
    const height = Number.parseFloat(page.style.height) * scale;
    page.getBoundingClientRect = () => new DOMRect(0, 0, 800, height);
  };
  if (zoomAtPress !== undefined) paintAt(zoomAtPress);
  await press(handle, "mousedown", { [axis]: 400 });
  if (zoomAtPress !== undefined) paintAt(zoom);
  for (const pointer of path)
    // oxlint-disable-next-line no-await-in-loop -- pointer moves are sequential.
    await move({ [axis]: 400 + pointer });
  const moved = Number.parseFloat(handle.style[side]) - start;
  await release();
  const resized =
    tablesIn(editor.view().state.doc)[0]?.node ?? panic("Lost the table");
  const sizes: unknown =
    kind === "row"
      ? [resized.child(0).attrs["height"]]
      : resized.attrs["columnWidths"];
  return { sizes, movedOnScreen: moved * zoom };
};

for (const zoom of [0.5, 1, 2]) {
  // 60 screen pixels, in one move and in single-pixel moves.
  for (const steps of [1, 60]) {
    test(`at ${zoom * 100}% zoom every border ends at the pointer after ${steps} moves`, async () => {
      const pointer = 60;
      const twips = (pointer * 15) / zoom;
      const path = Array.from(
        { length: steps },
        (_, step) => (pointer * (step + 1)) / steps,
      );
      const drag = { zoom, path };

      const column = await dragAtZoom("column", drag);
      expect(column.sizes).toEqual([3000 + twips, 3000 - twips]);
      expect(column.movedOnScreen).toBeCloseTo(pointer, 6);

      const edge = await dragAtZoom("rightEdge", drag);
      expect(edge.sizes).toEqual([3000, 3000 + twips]);
      expect(edge.movedOnScreen).toBeCloseTo(pointer, 6);

      const row = await dragAtZoom("row", drag);
      expect(row.sizes).toEqual([1500 + twips]);
      expect(row.movedOnScreen).toBeCloseTo(pointer, 6);
    });
  }
}

for (const zoom of [0.5, 1, 2]) {
  test(`at ${zoom * 100}% zoom a border dragged past its minimum waits for the pointer to return`, async () => {
    for (const kind of ["column", "rightEdge", "row"] as const) {
      // oxlint-disable-next-line no-await-in-loop -- one editor at a time.
      const direct = await dragAtZoom(kind, { zoom, path: [-20] });
      expect(direct.movedOnScreen).toBeCloseTo(-20, 6);
      // oxlint-disable-next-line no-await-in-loop -- one editor at a time.
      const returned = await dragAtZoom(kind, {
        zoom,
        path: [-2000, -1500, -20],
      });
      expect(returned.sizes).toEqual(direct.sizes);
      expect(returned.movedOnScreen).toBeCloseTo(-20, 6);
    }
    const past = { zoom, path: [-1000, -2000] };
    expect((await dragAtZoom("column", past)).sizes).toEqual([300, 5700]);
    expect((await dragAtZoom("rightEdge", past)).sizes).toEqual([3000, 300]);
    expect((await dragAtZoom("row", past)).sizes).toEqual([200]);
  });
}

test("a drag started while a zoom animates follows the scale on screen", async () => {
  const column = await dragAtZoom("column", {
    zoom: 2,
    zoomAtPress: 1.25,
    path: [60],
  });
  expect(column.sizes).toEqual([3450, 2550]);
  expect(column.movedOnScreen).toBeCloseTo(60, 6);
});

test("a column border of a right-to-left table resizes the mirrored columns", async () => {
  const column = await dragAtZoom("column", {
    zoom: 1,
    path: [60],
    bidi: true,
  });
  expect(column.sizes).toEqual([2100, 3900]);
  expect(column.movedOnScreen).toBeCloseTo(60, 6);
});
