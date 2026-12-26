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

const tableDocument = () => {
  const document = createEmptyDocument({ initialText: "Before" });
  document.package.document.content.push({
    type: "table",
    columnWidths: [COLUMN_WIDTH, COLUMN_WIDTH],
    rows: [
      {
        type: "tableRow",
        formatting: {
          height: { value: ROW_HEIGHT, type: "dxa" },
          heightRule: "atLeast",
        },
        cells: ["A", "B"].map((text) => ({
          type: "tableCell",
          content: [
            {
              type: "paragraph",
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

/** Drag one handle in single-pixel moves; returns the table's new sizes. */
const dragAtZoom = async (
  zoom: number,
  selector: string,
  axis: "clientX" | "clientY",
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const { views, onEditorViewReady } = createProbe();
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
            document={tableDocument()}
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
    await actUntil(() => container.querySelector(selector) !== null);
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
    for (let offset = 1; offset <= POINTER_DELTA; offset++) {
      // oxlint-disable-next-line no-await-in-loop -- pointer moves are sequential.
      await fire(window, "mousemove", offset);
    }
    const moved = Number.parseFloat(handle.style[side]) - start;
    await fire(window, "mouseup", POINTER_DELTA);
    return {
      ...tableSizes(itemAt(views, -1)),
      movedOnScreen: moved * zoom,
    };
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
};

for (const zoom of [0.5, 1, 2]) {
  test(`at ${zoom * 100}% zoom every table border ends at the pointer`, async () => {
    const twips = (POINTER_DELTA * 15) / zoom;

    const column = await dragAtZoom(
      zoom,
      ".layout-table-resize-handle",
      "clientX",
    );
    expect(column.widths).toEqual([COLUMN_WIDTH + twips, COLUMN_WIDTH - twips]);
    expect(column.movedOnScreen).toBeCloseTo(POINTER_DELTA, 6);

    const edge = await dragAtZoom(
      zoom,
      ".layout-table-edge-handle-right",
      "clientX",
    );
    expect(edge.widths).toEqual([COLUMN_WIDTH, COLUMN_WIDTH + twips]);
    expect(edge.movedOnScreen).toBeCloseTo(POINTER_DELTA, 6);

    const row = await dragAtZoom(
      zoom,
      ".layout-table-edge-handle-bottom",
      "clientY",
    );
    expect(row.height).toBe(ROW_HEIGHT + twips);
    expect(row.movedOnScreen).toBeCloseTo(POINTER_DELTA, 6);
  });
}
