/**
 * What a pointer gesture on the pages does, checked through a mounted editor of
 * either host: the painted elements take the events and the check answers hit
 * testing.
 */
import { panic } from "better-result";
import { expect } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";

import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import type { Table } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

export const BODY = ".layout-page-content";
export const HEADER = ".layout-page-header";
const SCROLL_ROOT_HEIGHT = 1000;
const HEADER_RID = "rIdHeader";

const paragraph = (text: string) => ({
  type: "paragraph" as const,
  content: [
    { type: "run" as const, content: [{ type: "text" as const, text }] },
  ],
});

export const table = (
  rows: string[][],
  { bidi = false, rowHeight }: { bidi?: boolean; rowHeight?: number } = {},
): Table => ({
  type: "table",
  columnWidths: [2000, 2000],
  ...(bidi ? { formatting: { bidi: true } } : {}),
  rows: rows.map((cells) => ({
    type: "tableRow" as const,
    ...(rowHeight === undefined
      ? {}
      : { formatting: { height: { value: rowHeight, type: "dxa" as const } } }),
    cells: cells.map((text) => ({
      type: "tableCell" as const,
      content: [paragraph(text)],
    })),
  })),
});

export type GestureSource = {
  body?: Table;
  /** A second body table, a paragraph under the first. */
  below?: Table;
  header?: Table;
};

export const gestureDocx = async ({
  body = table([
    ["alpha", "beta"],
    ["gamma", "delta"],
  ]),
  below,
  header,
}: GestureSource) => {
  const source = createEmptyDocument({ initialText: "Before" });
  source.package.document.content.push(body, paragraph("After"));
  if (below) source.package.document.content.push(below, paragraph("End"));
  if (header) {
    source.package.headers = new Map([
      [
        HEADER_RID,
        {
          type: "header",
          hdrFtrType: "default",
          content: [header, paragraph("Head")],
        },
      ],
    ]);
    source.package.document.finalSectionProperties = {
      ...source.package.document.finalSectionProperties,
      headerReferences: [{ type: "default", rId: HEADER_RID }],
    };
  }
  return (await ensureParaIds(await createDocx(source))).docx;
};

type HitTesting = {
  elementsFromPoint: (x: number, y: number) => Element[];
  caretPositionFromPoint: (
    x: number,
    y: number,
  ) => { offsetNode: Node; offset: number } | null;
};

/** Answer hit testing with `offset` in the painted text, wherever the pointer is. */
export const hitText = (
  root: ParentNode,
  text: string,
  offset: number,
): void => {
  const span =
    [...root.querySelectorAll<HTMLElement>("span")].find(
      (element) => element.textContent === text && element.dataset["pmStart"],
    ) ?? panic(`"${text}" is not painted.`);
  const node = span.firstChild ?? panic(`"${text}" has no text.`);
  const chain: Element[] = [];
  for (
    let element: Element | null = span;
    element;
    element = element.parentElement
  )
    chain.push(element);
  Object.assign(document, {
    elementsFromPoint: () => chain,
    caretPositionFromPoint: () => ({ offsetNode: node, offset }),
  } satisfies HitTesting);
};

export type GestureEditor = {
  query: (selector: string) => HTMLElement;
  view: () => EditorView;
  headerView: () => EditorView;
  scrollRoot: HTMLElement;
  /** Run a step and let the host finish what it renders after it. */
  step: (run: () => void) => Promise<void>;
};

type PointerAt = {
  x?: number;
  y?: number;
  shiftKey?: boolean;
  /** The buttons held; by default the primary one from press to release. */
  buttons?: number;
};

export const pointerOf = ({ query, step }: GestureEditor) => {
  let held = 0;
  const press = (
    /** An element, or a selector read when the event is sent. */
    target: EventTarget | string,
    type: "mousedown" | "mousemove" | "mouseup",
    { x = 0, y = 0, shiftKey = false, buttons }: PointerAt = {},
  ) =>
    step(() => {
      if (type !== "mousemove") held = type === "mousedown" ? 1 : 0;
      const element = typeof target === "string" ? query(target) : target;
      element.dispatchEvent(
        new MouseEvent(type, {
          bubbles: true,
          cancelable: true,
          button: 0,
          buttons: buttons ?? held,
          clientX: x,
          clientY: y,
          shiftKey,
        }),
      );
    });
  const move = (at: PointerAt) => press(document, "mousemove", at);
  return {
    press,
    move,
    /** Drag to `x`, away from the edges that scroll. */
    dragTo: (x: number) => move({ x, y: SCROLL_ROOT_HEIGHT / 2 }),
    release: () => press(document, "mouseup"),
  };
};

/**
 * Nothing is laid out here: give the scroll root a height, so a pointer in the
 * middle of it does not scroll.
 */
export const sizeScrollRoot = (root: HTMLElement | null): HTMLElement => {
  if (root === null) return panic("Expected a scroll root");
  root.getBoundingClientRect = () => new DOMRect(0, 0, 800, SCROLL_ROOT_HEIGHT);
  return root;
};

export const tablesIn = (doc: PMNode) => {
  const found: { node: PMNode; pos: number }[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name === "table") found.push({ node, pos });
  });
  return found;
};

export const widthsIn = (doc: PMNode) =>
  tablesIn(doc).map(({ node }) => node.attrs["columnWidths"]);

export const cellPositions = (doc: PMNode) => {
  const cells: number[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name === "tableCell") cells.push(pos);
  });
  return cells;
};

export const cellSelectionOf = (selection: unknown) => {
  if (!(selection instanceof CellSelection))
    return panic("Expected a cell selection");
  return [selection.$anchorCell.pos, selection.$headCell.pos];
};

export const COLUMN_HANDLE = `${BODY} .layout-table-resize-handle`;
export const ROW_HANDLE = `${BODY} .layout-table-row-resize-handle`;
export const EDGE_HANDLE = `${BODY} .layout-table-edge-handle-right`;

/** Stand in for what the pages read from a browser; returns the undo. */
export const installGestureDom = (): (() => void) => {
  const canvas = Object.getOwnPropertyDescriptor(
    HTMLCanvasElement.prototype,
    "getContext",
  );
  // This DOM has no canvas to measure text with.
  Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
    configurable: true,
    value: () => ({
      font: "",
      measureText: (text: string) => ({
        width: text.length * 7,
        actualBoundingBoxAscent: 12,
        actualBoundingBoxDescent: 4,
        fontBoundingBoxAscent: 12,
        fontBoundingBoxDescent: 4,
      }),
    }),
  });
  resetCanvasContext();
  // Nor does it draw a cell selection as a browser does: the text range it
  // reports for one would replace it.
  const swallow = (event: Event) => event.stopImmediatePropagation();
  globalThis.addEventListener("selectionchange", swallow, true);
  return () => {
    globalThis.removeEventListener("selectionchange", swallow, true);
    if (canvas)
      Object.defineProperty(HTMLCanvasElement.prototype, "getContext", canvas);
    resetCanvasContext();
  };
};

const INSERT_BUTTON =
  'button[aria-label^="Insert row"], button[aria-label^="Insert column"]';
const insertButtonShown = () => document.querySelector(INSERT_BUTTON) !== null;

type GestureCheck = {
  source: GestureSource;
  run: (editor: GestureEditor) => Promise<void>;
};

/** What both hosts do. */
export const POINTER_GESTURE_CHECKS: Record<string, GestureCheck> = {
  "a column border drag marks its handle, moves it and commits the pair": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      const handle = query(COLUMN_HANDLE);
      const left = Number.parseFloat(handle.style.left);
      await press(handle, "mousedown", { x: 100 });
      expect(handle.classList.contains("dragging")).toBe(true);
      await move({ x: 110 });
      await move({ x: 120 });
      expect(Number.parseFloat(handle.style.left)).toBe(left + 20);
      expect(widthsIn(view().state.doc)).toEqual([[2000, 2000]]);
      await release();
      expect(handle.classList.contains("dragging")).toBe(false);
      expect(widthsIn(view().state.doc)).toEqual([[2300, 1700]]);
    },
  },
  "a row border drag stops at the minimum height": {
    source: {
      body: table([["alpha", "beta"]], { rowHeight: 600 }),
    },
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      const handle = query(`${BODY} .layout-table-edge-handle-bottom`);
      await press(handle, "mousedown", { y: 100 });
      await move({ y: 0 });
      await release();
      expect(handle.classList.contains("dragging")).toBe(false);
      expect(tablesIn(view().state.doc)[0]?.node.child(0).attrs["height"]).toBe(
        200,
      );
    },
  },
  "a row shorter than the minimum keeps its height when dragged up": {
    source: { body: table([["alpha", "beta"]], { rowHeight: 100 }) },
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      await press(
        query(`${BODY} .layout-table-edge-handle-bottom`),
        "mousedown",
        { y: 100 },
      );
      await move({ y: 96 });
      await release();
      expect(tablesIn(view().state.doc)[0]?.node.child(0).attrs["height"]).toBe(
        100,
      );
    },
  },
  "an inner row border drag sets the height of the row above it": {
    source: {
      body: table(
        [
          ["alpha", "beta"],
          ["gamma", "delta"],
        ],
        { rowHeight: 600 },
      ),
    },
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      await press(query(ROW_HANDLE), "mousedown", { y: 100 });
      await move({ y: 110 });
      await release();
      const resized = tablesIn(view().state.doc)[0]?.node;
      expect([
        resized?.child(0).attrs["height"],
        resized?.child(1).attrs["height"],
      ]).toEqual([750, 600]);
    },
  },
  "a right edge drag resizes the last column alone": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      await press(query(EDGE_HANDLE), "mousedown", { x: 100 });
      await move({ x: 120 });
      await release();
      expect(widthsIn(view().state.doc)).toEqual([[2000, 2300]]);
    },
  },
  "a border drag in a header table commits in the header": {
    source: {
      header: table([["one", "two"]]),
    },
    run: async (editor) => {
      const { query, view, headerView } = editor;
      const { press, move, release } = pointerOf(editor);
      await press(query(`${HEADER} .layout-table-resize-handle`), "mousedown", {
        x: 100,
      });
      await move({ x: 120 });
      await release();
      expect(widthsIn(headerView().state.doc)).toEqual([[2300, 1700]]);
      expect(widthsIn(view().state.doc)).toEqual([[2000, 2000]]);
    },
  },
  "a drag inside a cell selects text and one into another cell selects cells": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, dragTo, release } = pointerOf(editor);
      const body = query(BODY);
      hitText(body, "alpha", 1);
      await press(query(`${BODY} .layout-table-cell`), "mousedown");
      hitText(body, "alpha", 3);
      await dragTo(10);
      const doc = view().state.doc;
      const [alpha = -1, , , delta = -1] = cellPositions(doc);
      const { from, to } = view().state.selection;
      expect(view().state.selection).not.toBeInstanceOf(CellSelection);
      expect(doc.textBetween(from, to)).toBe("lp");
      hitText(body, "delta", 2);
      await dragTo(60);
      expect(cellSelectionOf(view().state.selection)).toEqual([alpha, delta]);
      // Back in the first cell the drag keeps selecting cells.
      hitText(body, "alpha", 2);
      await dragTo(10);
      expect(cellSelectionOf(view().state.selection)).toEqual([alpha, alpha]);
      await release();
      // The pointer selects nothing once released.
      hitText(body, "delta", 2);
      await dragTo(60);
      expect(cellSelectionOf(view().state.selection)).toEqual([alpha, alpha]);
    },
  },
  "a drag held at the edge scrolls and extends the selection": {
    source: {},
    run: async (editor) => {
      const { query, view, scrollRoot } = editor;
      const { press, move, release } = pointerOf(editor);
      const body = query(BODY);
      hitText(body, "Before", 1);
      await press(query(`${BODY} .layout-paragraph`), "mousedown");
      hitText(body, "Before", 2);
      const nativeFrame = globalThis.requestAnimationFrame;
      const frames: FrameRequestCallback[] = [];
      globalThis.requestAnimationFrame = (callback) => frames.push(callback);
      const runFrames = () =>
        editor.step(() => {
          for (const frame of frames.splice(0)) frame(performance.now());
        });
      try {
        await move({ x: 10, y: SCROLL_ROOT_HEIGHT - 1 });
        // The page moved under a pointer that stays where it is.
        hitText(body, "After", 3);
        const selected = () => {
          const { from, to } = view().state.selection;
          return view().state.doc.textBetween(from, to);
        };
        expect(selected()).toBe("e");
        await runFrames();
        expect(selected()).toBe("eforealphabetagammadeltaAft");
        expect(scrollRoot.scrollTop).toBeGreaterThan(0);
        await release();
        hitText(body, "Before", 2);
        await runFrames();
        expect(selected()).toBe("eforealphabetagammadeltaAft");
      } finally {
        globalThis.requestAnimationFrame = nativeFrame;
      }
    },
  },
  "a right-to-left column border drag grows the column on its left": {
    source: {
      body: table([["alpha", "beta"]], { bidi: true }),
    },
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move, release } = pointerOf(editor);
      await press(query(COLUMN_HANDLE), "mousedown", { x: 100 });
      await move({ x: 120 });
      await release();
      expect(widthsIn(view().state.doc)).toEqual([[1700, 2300]]);
    },
  },
  "a drag past the end of a cell's text selects the whole cell": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, dragTo, release } = pointerOf(editor);
      const body = query(BODY);
      hitText(body, "alpha", 1);
      await press(query(`${BODY} .layout-table-cell`), "mousedown");
      // Stuck on one position before the end: text, however far the pointer goes.
      hitText(body, "alpha", 3);
      for (const x of [10, 20, 30, 40]) await dragTo(x);
      expect(view().state.selection).not.toBeInstanceOf(CellSelection);
      hitText(body, "alpha", 5);
      for (const x of [50, 51, 55]) await dragTo(x);
      expect(view().state.selection).not.toBeInstanceOf(CellSelection);
      await dragTo(56);
      const [alpha = -1] = cellPositions(view().state.doc);
      expect(cellSelectionOf(view().state.selection)).toEqual([alpha, alpha]);
      await release();
    },
  },
  "a border drag commits in its own table after an edit above it": {
    source: { below: table([["epsilon", "zeta"]]) },
    run: async (editor) => {
      const { query, view, step } = editor;
      const { press, move, release } = pointerOf(editor);
      const secondTable = [
        ...query(BODY).querySelectorAll<HTMLElement>(".layout-table"),
      ].at(1);
      const handle =
        secondTable?.querySelector<HTMLElement>(
          ".layout-table-resize-handle",
        ) ?? panic("Expected a second table");
      await press(handle, "mousedown", { x: 100 });
      await move({ x: 120 });
      const lastCell = cellPositions(view().state.doc).at(3) ?? 0;
      const typed = "long enough to reach past the second table";
      await step(() => {
        const body = view();
        const { dom, state } = body;
        body.dispatch(
          state.tr.setSelection(TextSelection.create(state.doc, lastCell + 2)),
        );
        dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: typed,
          }),
        );
      });
      expect(view().state.doc.textContent).toContain(typed);
      await release();
      expect(widthsIn(view().state.doc)).toEqual([
        [2000, 2000],
        [2300, 1700],
      ]);
    },
  },
  "a drag from a cell into the text below it stays a text selection": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, dragTo, release } = pointerOf(editor);
      const body = query(BODY);
      hitText(body, "delta", 1);
      await press(query(`${BODY} .layout-table-cell`), "mousedown");
      hitText(body, "After", 3);
      for (const x of [10, 11, 20, 30]) {
        await dragTo(x);
        const { doc, selection } = view().state;
        expect(selection).not.toBeInstanceOf(CellSelection);
        expect(doc.textBetween(selection.from, selection.to)).toBe("eltaAft");
      }
      await release();
    },
  },
  "a resize whose release was not seen commits where it last was": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, move } = pointerOf(editor);
      const handle = query(COLUMN_HANDLE);
      await press(handle, "mousedown", { x: 100 });
      await move({ x: 120 });
      await move({ x: 160, buttons: 0 });
      expect(handle.classList.contains("dragging")).toBe(false);
      expect(widthsIn(view().state.doc)).toEqual([[2300, 1700]]);
      await move({ x: 200, buttons: 0 });
      expect(widthsIn(view().state.doc)).toEqual([[2300, 1700]]);
    },
  },
  "a drag whose release was not seen stops selecting": {
    source: {},
    run: async (editor) => {
      const { query, view } = editor;
      const { press, dragTo, move } = pointerOf(editor);
      const body = query(BODY);
      hitText(body, "alpha", 1);
      await press(query(`${BODY} .layout-table-cell`), "mousedown");
      hitText(body, "alpha", 3);
      await dragTo(10);
      hitText(body, "alpha", 5);
      // Another button held is no drag.
      await move({ x: 30, y: SCROLL_ROOT_HEIGHT / 2, buttons: 2 });
      await dragTo(40);
      const { doc, selection } = view().state;
      expect(doc.textBetween(selection.from, selection.to)).toBe("lp");
    },
  },
  "the insert button does not appear while a gesture runs": {
    source: {},
    run: async (editor) => {
      const { press, release } = pointerOf(editor);
      const cell = `${BODY} .layout-table-cell`;
      // Nothing is laid out here, so the origin is on both table edges.
      for (const selector of [COLUMN_HANDLE, ROW_HANDLE, EDGE_HANDLE]) {
        await press(selector, "mousedown");
        await press(cell, "mousemove");
        expect([selector, insertButtonShown()]).toEqual([selector, false]);
        await release();
      }
      await press(cell, "mousemove");
      expect(insertButtonShown()).toBe(true);
    },
  },
};

/** What only React does. */
export const REACT_GESTURE_CHECKS: Record<string, GestureCheck> = {
  "a press takes the insert button away until the gesture ends": {
    source: {},
    run: async (editor) => {
      const { query } = editor;
      const { press, release } = pointerOf(editor);
      const pages = query(BODY);
      // Nothing is laid out here, so the origin is on both table edges.
      await press(pages, "mousemove");
      const cell = query(`${BODY} .layout-table-cell`);
      await press(cell, "mousemove");
      expect(insertButtonShown()).toBe(true);
      for (const selector of [COLUMN_HANDLE, ROW_HANDLE, EDGE_HANDLE]) {
        await press(query(selector), "mousedown");
        expect(insertButtonShown()).toBe(false);
        await press(cell, "mousemove");
        expect(insertButtonShown()).toBe(false);
        await release();
        await press(query(`${BODY} .layout-table-cell`), "mousemove");
        expect(insertButtonShown()).toBe(true);
      }
      hitText(pages, "alpha", 1);
      await press(query(`${BODY} .layout-table-cell`), "mousedown");
      await press(query(`${BODY} .layout-table-cell`), "mousemove");
      expect(insertButtonShown()).toBe(false);
      await release();
    },
  },
  "a drag inside a header cell selects the cell at its first move": {
    source: {
      header: table([["one", "two"]]),
    },
    run: async (editor) => {
      const { query, view, headerView } = editor;
      const { press, dragTo, release } = pointerOf(editor);
      const header = query(HEADER);
      const bodySelection = view().state.selection;
      hitText(header, "one", 1);
      await press(query(`${HEADER} .layout-table-cell`), "mousedown");
      hitText(header, "one", 2);
      await dragTo(10);
      const [one = -1, two = -1] = cellPositions(headerView().state.doc);
      expect(cellSelectionOf(headerView().state.selection)).toEqual([one, one]);
      hitText(header, "two", 2);
      await dragTo(60);
      expect(cellSelectionOf(headerView().state.selection)).toEqual([one, two]);
      // Out of the table the header drag selects text again.
      hitText(header, "Head", 2);
      await dragTo(60);
      expect(headerView().state.selection).not.toBeInstanceOf(CellSelection);
      await release();
      expect(view().state.selection.eq(bodySelection)).toBe(true);
    },
  },
  "a shift-click in a header extends from the last drag's anchor": {
    source: {
      header: table([["one", "two"]]),
    },
    run: async (editor) => {
      const { query, headerView } = editor;
      const { press, dragTo, release } = pointerOf(editor);
      const header = query(HEADER);
      const target = [...header.querySelectorAll("span")].find(
        (span) => span.textContent === "Head",
      );
      if (!target) return panic("Expected the header text");
      hitText(header, "Head", 1);
      await press(target, "mousedown");
      hitText(header, "Head", 2);
      await dragTo(10);
      await release();
      hitText(header, "Head", 4);
      await press(target, "mousedown", { x: 40, shiftKey: true });
      await release();
      const { from, to } = headerView().state.selection;
      expect(headerView().state.doc.textBetween(from, to)).toBe("ead");
    },
  },
};
