import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import type { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { itemAt } from "../../../../test/itemAt";
import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";
import { stubCanvas } from "./stubCanvas.test-support";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const COLUMN_WIDTH = 3000;
const ROW_HEIGHT = 1500;

const tableDocument = (rowHeight: number) => {
  const document = createEmptyDocument({ initialText: "Before" });
  document.package.document.content.push({
    type: "table",
    columnWidths: [COLUMN_WIDTH, COLUMN_WIDTH],
    rows: [
      {
        type: "tableRow",
        formatting: {
          height: { value: rowHeight, type: "dxa" },
          heightRule: "atLeast",
        },
        // With ids the document opens as it is; without them it is prepared
        // and painted a second time, which can replace a pressed handle.
        cells: ["A", "B"].map((text) => ({
          type: "tableCell",
          content: [
            {
              type: "paragraph",
              paraId: `0000000${text}`,
              content: [{ type: "run", content: [{ type: "text", text }] }],
            },
          ],
        })),
      },
    ],
  });
  return document;
};

const tableSizes = (view: EditorView) => {
  let sizes: { widths: unknown; height: unknown } | undefined;
  view.state.doc.descendants((node) => {
    if (node.type.name !== "table") return true;
    sizes = {
      widths: node.attrs["columnWidths"],
      height: node.child(0).attrs["height"],
    };
    return false;
  });
  return sizes ?? panic("The table is absent.");
};

const createProbe = () => {
  const views: EditorView[] = [];
  return {
    views,
    onEditorViewReady: (view: EditorView | null) => {
      if (view) views.push(view);
    },
  };
};

const POINTER_DELTA = 60;

const HANDLES = {
  column: { selector: ".layout-table-resize-handle", axis: "clientX" },
  rightEdge: { selector: ".layout-table-edge-handle-right", axis: "clientX" },
  row: { selector: ".layout-table-edge-handle-bottom", axis: "clientY" },
} as const;

type DragOptions = {
  zoom: number;
  /** The pointer's screen positions, from where the handle was pressed. */
  path: readonly number[];
  rowHeight?: number;
};

/** Drag one handle of a new editor's table; returns the table's new sizes. */
const dragAtZoom = async (
  kind: keyof typeof HANDLES,
  { zoom, path, rowHeight = ROW_HEIGHT }: DragOptions,
) => {
  const { selector, axis } = HANDLES[kind];
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const { views, onEditorViewReady } = createProbe();
  const restoreCanvas = stubCanvas();
  try {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            document={tableDocument(rowHeight)}
            initialZoom={zoom}
            showToolbar={false}
            onEditorViewReady={onEditorViewReady}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      editor.current?.ensureEditorView({ focus: false });
    });
    // The pages are painted before the view that takes a resize exists.
    await actUntil(
      () => views.length > 0 && container.querySelector(selector) !== null,
    );
    const handle =
      container.querySelector<HTMLElement>(selector) ??
      panic(`No handle ${selector}.`);
    const side = axis === "clientX" ? "left" : "top";
    const start = Number.parseFloat(handle.style[side]);
    const fire = (target: EventTarget, type: string, offset: number) =>
      act(async () => {
        target.dispatchEvent(
          new MouseEvent(type, {
            bubbles: true,
            cancelable: true,
            [axis]: 400 + offset,
          }),
        );
      });
    await fire(handle, "mousedown", 0);
    for (const offset of path) {
      // oxlint-disable-next-line no-await-in-loop -- pointer moves are sequential.
      await fire(window, "mousemove", offset);
    }
    const moved = Number.parseFloat(handle.style[side]) - start;
    await fire(window, "mouseup", path.at(-1) ?? 0);
    return {
      ...tableSizes(itemAt(views, -1)),
      movedOnScreen: moved * zoom,
    };
  } finally {
    await act(async () => root.unmount());
    container.remove();
    restoreCanvas();
  }
};

const SINGLE_PIXEL_MOVES = Array.from(
  { length: POINTER_DELTA },
  (_, index) => index + 1,
);

for (const zoom of [0.5, 1, 2]) {
  const twips = (POINTER_DELTA * 15) / zoom;
  for (const [kind, sizes] of [
    [
      "column",
      {
        widths: [COLUMN_WIDTH + twips, COLUMN_WIDTH - twips],
        height: ROW_HEIGHT,
      },
    ],
    [
      "rightEdge",
      { widths: [COLUMN_WIDTH, COLUMN_WIDTH + twips], height: ROW_HEIGHT },
    ],
    [
      "row",
      { widths: [COLUMN_WIDTH, COLUMN_WIDTH], height: ROW_HEIGHT + twips },
    ],
  ] as const)
    test(`at ${zoom * 100}% zoom a dragged ${kind} border ends at the pointer`, async () => {
      const { movedOnScreen, ...resized } = await dragAtZoom(kind, {
        zoom,
        path: SINGLE_PIXEL_MOVES,
      });
      expect(resized).toEqual(sizes);
      expect(movedOnScreen).toBeCloseTo(POINTER_DELTA, 6);
    }, 15_000);
}

for (const kind of ["column", "rightEdge", "row"] as const)
  test(`a ${kind} border dragged past its minimum waits for the pointer to return`, async () => {
    const zoom = 2;
    const direct = await dragAtZoom(kind, { zoom, path: [-20] });
    expect(direct.movedOnScreen).toBeCloseTo(-20, 6);
    const returned = await dragAtZoom(kind, {
      zoom,
      path: [-2000, -1500, -20],
    });
    expect(returned.widths).toEqual(direct.widths);
    expect(returned.height).toBe(direct.height);
    expect(returned.movedOnScreen).toBeCloseTo(-20, 6);
  }, 15_000);

test("a row shorter than the minimum keeps its height when dragged up", async () => {
  const row = await dragAtZoom("row", { zoom: 1, path: [-4], rowHeight: 100 });
  expect(row.height).toBe(100);
}, 15_000);
