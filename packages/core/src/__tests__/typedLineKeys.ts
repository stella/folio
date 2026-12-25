/**
 * The line keys (Up, Down, Home, End) pressed right after a typed letter or
 * while a document opens, for both editors: each mounts itself and runs the
 * same list here.
 */

import { panic } from "better-result";
import { expect } from "bun:test";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { itemAt } from "../../../../test/itemAt";
import { clearAllCaches } from "../layout-engine/measure/cache";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import type { Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import {
  PAINTED_START_SELECTOR,
  readPaintedStart,
} from "../utils/paintedPositions";
import { tableFromSpec } from "./tableOperationDocument";

const LETTER_WIDTH = 8;
const LINE_SELECTOR = ".layout-page-content .layout-line";

/** The layout measures through a canvas, which happy-dom doesn't draw. */
const equalLetters = {
  font: "",
  fontKerning: "auto",
  measureText: (text: string) => ({
    width: text.length * LETTER_WIDTH,
    actualBoundingBoxAscent: 8,
    actualBoundingBoxDescent: 2,
  }),
};

/** The letters of its painted line before a place in it. */
const lettersBefore = (node: Node, offset: number): number => {
  const line = (node instanceof Element ? node : node.parentElement)?.closest(
    ".layout-line",
  );
  if (!line) return 0;
  const before = document.createRange();
  before.setStart(line, 0);
  before.setEnd(node, offset);
  return before.toString().length;
};

/**
 * happy-dom lays nothing out. Every letter is equally wide here, for the
 * layout and for the painted boxes, so a column is a place on the page.
 */
export const installEqualLetters = (): (() => void) => {
  const canvas = HTMLCanvasElement.prototype;
  const getContext =
    Object.getOwnPropertyDescriptor(canvas, "getContext") ??
    panic("Expected the canvas context method");
  const useContext = (descriptor: PropertyDescriptor) => {
    Object.defineProperty(canvas, "getContext", descriptor);
    resetCanvasContext();
    clearAllCaches();
  };
  const rangeRect = Range.prototype.getBoundingClientRect;
  const elementRect = Element.prototype.getBoundingClientRect;
  useContext({ configurable: true, value: () => equalLetters });
  Range.prototype.getBoundingClientRect = function (this: Range) {
    return new DOMRect(
      lettersBefore(this.startContainer, this.startOffset) * LETTER_WIDTH,
      0,
      this.toString().length * LETTER_WIDTH,
      16,
    );
  };
  Element.prototype.getBoundingClientRect = function (this: Element) {
    return new DOMRect(
      lettersBefore(this, 0) * LETTER_WIDTH,
      0,
      (this.textContent?.length ?? 0) * LETTER_WIDTH,
      16,
    );
  };
  return () => {
    useContext(getContext);
    Range.prototype.getBoundingClientRect = rangeRect;
    Element.prototype.getBoundingClientRect = elementRect;
  };
};

/** One letter more than this wraps on the default page. */
const FULL_LINE = `${"M".repeat(38)} ${"M".repeat(39)}`;
const LINES = ["MMMMMMMM", "MMMM", "MMMMMMMM", FULL_LINE, "MMMMMMMM"];

type Place = [paragraph: number, column: number];

const KEYS: { name: string; key: string; caret: Place; lands: Place }[] = [
  { name: "Down", key: "ArrowDown", caret: [0, 2], lands: [1, 3] },
  { name: "Up", key: "ArrowUp", caret: [2, 2], lands: [1, 3] },
  { name: "End", key: "End", caret: [0, 2], lands: [0, 9] },
  { name: "Home", key: "Home", caret: [2, 2], lands: [2, 0] },
  // The letter moves the last word, and the caret with it, to a new line.
  {
    name: "Home in a wrapped word",
    key: "Home",
    caret: [3, 78],
    lands: [3, 39],
  },
  { name: "End in a wrapped word", key: "End", caret: [3, 41], lands: [3, 79] },
  {
    name: "Up from a wrapped word",
    key: "ArrowUp",
    caret: [3, 41],
    lands: [3, 3],
  },
  {
    name: "Down from a wrapped word",
    key: "ArrowDown",
    caret: [3, 41],
    lands: [4, 3],
  },
];

export type LineKeyEditor = {
  view: EditorView;
  pages: HTMLElement;
  /** Runs `step` in one task, the way the host delivers an event. */
  step: <Result>(step: () => Result) => Promise<Result>;
};

/** Typing, keys, caret moves and the redraw wait for one body view. */
const lineKeyDriver = ({ view, pages, step }: LineKeyEditor) => {
  const input = (inputType: string, data: string | null = null) =>
    view.dom.dispatchEvent(
      new InputEvent("beforeinput", {
        bubbles: true,
        cancelable: true,
        inputType,
        data,
      }),
    );
  const press = (key: string): Place => {
    view.dom.dispatchEvent(
      new KeyboardEvent("keydown", { bubbles: true, cancelable: true, key }),
    );
    const { $head } = view.state.selection;
    return [$head.index(0), $head.parentOffset];
  };
  const placeCaret = ([paragraph, column]: Place) => {
    let start = 1;
    for (let index = 0; index < paragraph; index += 1)
      start += view.state.doc.child(index).nodeSize;
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, start + column),
      ),
    );
  };
  const painted = () => {
    const starts = [
      ...pages.querySelectorAll<HTMLElement>(
        `.layout-page-content ${PAINTED_START_SELECTOR}`,
      ),
    ].map((element) => readPaintedStart(element) ?? 0);
    return {
      text: [...pages.querySelectorAll(LINE_SELECTOR)]
        .map((line) => line.textContent)
        .join(""),
      lastStart: Math.max(...starts),
    };
  };
  /** What `painted` reads once the pages show the document. */
  const current = () => {
    const { doc } = view.state;
    const last = doc.lastChild ?? panic("Expected a paragraph");
    return {
      text: doc.textContent,
      lastStart: doc.content.size - last.nodeSize + 1,
    };
  };
  const redrawn = async () => {
    const started = performance.now();
    while (
      !Bun.deepEquals(painted(), current()) &&
      performance.now() - started < 3000
    )
      await step(() => new Promise((resolve) => setTimeout(resolve, 4)));
    expect(painted()).toEqual(current());
  };
  const typeLines = async (lines: readonly string[]) => {
    await step(() => {
      for (const [index, line] of lines.entries()) {
        if (index > 0) input("insertParagraph");
        input("insertText", line);
      }
    });
    await redrawn();
  };
  return { input, press, placeCaret, painted, current, redrawn, typeLines };
};

export const checkLineKeysAfterTyping = async (
  editor: LineKeyEditor,
): Promise<void> => {
  const { step, pages, view } = editor;
  const { input, press, placeCaret, painted, current, redrawn, typeLines } =
    lineKeyDriver(editor);

  await typeLines(LINES);

  for (const { name, key, caret, lands } of KEYS) {
    const lines = () => pages.querySelectorAll(LINE_SELECTOR).length;
    const linesBefore = lines();
    await step(() => placeCaret(caret));
    const atOnce = await step(() => {
      input("insertText", "M");
      const { doc } = view.state;
      expect(painted()).not.toEqual(current());
      const place = press(key);
      // The key paints what was typed before it, and edits nothing.
      expect(painted()).toEqual(current());
      expect(view.state.doc).toBe(doc);
      return place;
    });
    expect({ name, place: atOnce }).toEqual({ name, place: lands });
    expect(lines() - linesBefore).toBe(caret[0] === 3 ? 1 : 0);

    // Back to the document before the letter, then with the redraw between.
    const takeBack = () =>
      step(() => {
        placeCaret([caret[0], caret[1] + 1]);
        input("deleteContentBackward");
      });
    await takeBack();
    await redrawn();
    await step(() => placeCaret(caret));
    await step(() => input("insertText", "M"));
    await redrawn();
    expect({ name, place: await step(() => press(key)) }).toEqual({
      name,
      place: lands,
    });
    await takeBack();
    await redrawn();
  }
};

/**
 * Down keeps its column across moves in one document and starts from its own
 * caret in a second one. The first document leaves a column (the end of a long
 * line) at the very place the second document's caret then stands, on the
 * same line, at another column.
 */
export const checkLineKeysAfterLoad = async ({
  load,
  ...first
}: LineKeyEditor & {
  /** Loads an empty document and resolves to the body view showing it. */
  load: () => Promise<EditorView>;
}): Promise<void> => {
  const before = lineKeyDriver(first);
  await before.typeLines(["MMMMMMMM", "MM", "MMMMMMMM"]);
  await first.step(() => before.placeCaret([0, 8]));
  expect(await first.step(() => before.press("ArrowDown"))).toEqual([1, 2]);
  expect(await first.step(() => before.press("ArrowDown"))).toEqual([2, 8]);

  const view = await load();
  const after = lineKeyDriver({ ...first, view });
  await after.typeLines(Array.from({ length: 4 }, () => "MMMMMMMM"));
  // The position the first document's last step left, one column in.
  await first.step(() => after.placeCaret([2, 2]));
  expect(await first.step(() => after.press("ArrowDown"))).toEqual([3, 2]);
};

const documentOfLines = (
  lines: readonly string[],
  options?: Parameters<typeof createEmptyDocument>[0],
): Document => {
  const document = createEmptyDocument(options);
  document.package.document.content = lines.flatMap(
    (line) =>
      createEmptyDocument({ initialText: line }).package.document.content,
  );
  return document;
};

/** Where a document's opening stands when the key or the press arrives. */
const OPENING_POINTS = ["fonts loading", "fonts loaded", "painted"] as const;

const OPENING_KEYS = [
  { key: "End", caret: [0, 2], lands: [0, 8] },
  { key: "Home", caret: [2, 2], lands: [2, 0] },
  { key: "ArrowDown", caret: [0, 3], lands: [1, 3] },
  { key: "ArrowUp", caret: [2, 3], lands: [1, 3] },
] as const satisfies { key: string; caret: Place; lands: Place }[];

/** The preview of page 1 gives way to the pages within this time. */
const OPENING_SETTLED_MS = 150;

/**
 * An API call can make a document's view before its pages are painted: the
 * page container then shows the document it replaced. A key by line and a press
 * act on the opened document's pages at every point of the opening, and no
 * later pass replaces the pages they were read from.
 */
export const checkPagesWhileOpening = async ({
  open,
  holdFonts,
  relayout,
  pages,
  step,
}: Pick<LineKeyEditor, "pages" | "step"> & {
  /** Make the next openings wait for `fonts` before their first layout. */
  holdFonts: (fonts: Promise<boolean>) => void;
  /** The host asks for a layout. */
  relayout: () => void;
  /** Load the document and resolve to the body view an API call makes. */
  open: (document: Document) => Promise<EditorView>;
}): Promise<void> => {
  const pause = (ms: number) =>
    step(() => new Promise((resolve) => setTimeout(resolve, ms)));
  const firstLine = () => pages.querySelector(LINE_SELECTOR);
  const layouts = { completed: 0 };
  globalThis.__folioLayoutInstrumentation = {
    onLayoutComplete: () => {
      layouts.completed += 1;
    },
  };
  for (const point of OPENING_POINTS) {
    for (const input of [...OPENING_KEYS, "press", "relayout"] as const) {
      const fonts = Promise.withResolvers<boolean>();
      holdFonts(fonts.promise);
      const view = await open(
        documentOfLines(["MMMMMMMM", "MMMM", "MMMMMMMM"]),
      );
      const { press, placeCaret, painted, current, redrawn } = lineKeyDriver({
        view,
        pages,
        step,
      });
      if (point !== "fonts loading") fonts.resolve(true);
      if (point === "painted") await redrawn();
      const read = await step(() => {
        if (input === "press") {
          (firstLine() ?? pages.firstElementChild ?? pages).dispatchEvent(
            new MouseEvent("pointerdown", { bubbles: true }),
          );
        } else if (input === "relayout") {
          relayout();
        } else {
          placeCaret(input.caret);
          expect({ point, key: input.key, place: press(input.key) }).toEqual({
            point,
            key: input.key,
            place: input.lands,
          });
        }
        expect({ point, painted: painted() }).toEqual({
          point,
          painted: current(),
        });
        return layouts.completed;
      });
      fonts.resolve(true);
      await pause(OPENING_SETTLED_MS);
      expect({ point, input, later: layouts.completed - read }).toEqual({
        point,
        input,
        later: 0,
      });
      // The next document replaces pages of another length and page setup.
      await open(documentOfLines(["MM"], { marginTop: 2880 }));
      await pause(OPENING_SETTLED_MS);
    }
  }
  globalThis.__folioLayoutInstrumentation = undefined;
};

const DEFAULT_MARGIN = { twips: 1440, painted: "96px" };
const OTHER_MARGIN = { twips: 2880, painted: "192px" };

/** Every paragraph has its id, so both editors take the document over at once. */
const documentWithTable = (): Document => {
  const document = documentOfLines(["MMMMMMMM"]);
  const linesBelow = documentOfLines(["MM"]);
  const table = tableFromSpec({
    rows: 1,
    columns: 1,
    cells: [{ row: 0, column: 0, rowSpan: 1, columnSpan: 1, text: "" }],
  });
  const cell = itemAt(itemAt(table.rows, 0).cells, 0);
  cell.content = createEmptyDocument({
    initialText: "MM",
  }).package.document.content.filter((block) => block.type === "paragraph");
  document.package.document.content.push(
    table,
    ...linesBelow.package.document.content,
  );
  return document;
};

/** The same content, paragraph identifiers included, on other pages. */
const withTopMargin = (document: Document, marginTop: number): Document => {
  const copy = structuredClone(document);
  copy.package.document.finalSectionProperties = {
    ...copy.package.document.finalSectionProperties,
    marginTop,
  };
  return copy;
};

/**
 * A document that differs from the one it replaces in its page setup only, not
 * in its content, still needs its own layout, and a press gets it at once. Until
 * then a pointer over the pages of the replaced document takes no table
 * position from them.
 */
export const checkPageSetupWhileOpening = async ({
  focus,
  holdFonts,
  load,
  surface,
  step,
}: Pick<LineKeyEditor, "step"> & {
  /** The host focuses the editor, which makes the body view. */
  focus: () => void;
  /** Make the next openings wait for `fonts` before their first layout. */
  holdFonts: (fonts: Promise<boolean>) => void;
  /** Load the document without asking for its body view. */
  load: (document: Document) => Promise<void>;
  /** The element around the pages and the controls over them. */
  surface: HTMLElement;
}): Promise<void> => {
  const settled = () =>
    step(
      () => new Promise((resolve) => setTimeout(resolve, OPENING_SETTLED_MS)),
    );
  const topMargin = () =>
    surface.querySelector<HTMLElement>(".layout-page-content")?.style.top;
  const insertRowShown = async () => {
    await step(() =>
      (
        surface.querySelector(".layout-table-cell") ??
        panic("Expected a painted table")
      ).dispatchEvent(
        new MouseEvent("mousemove", { bubbles: true, clientX: 0, clientY: 0 }),
      ),
    );
    return surface.querySelector('button[aria-label^="Insert row"]') !== null;
  };
  const document = documentWithTable();
  for (const input of ["press", "focus"] as const) {
    // `focus` makes the view first, and the press comes after it.
    holdFonts(Promise.resolve(true));
    await load(withTopMargin(document, DEFAULT_MARGIN.twips));
    await settled();
    expect({ input, top: topMargin() }).toEqual({
      input,
      top: DEFAULT_MARGIN.painted,
    });
    expect(await insertRowShown()).toBe(true);

    const fonts = Promise.withResolvers<boolean>();
    holdFonts(fonts.promise);
    await load(withTopMargin(document, OTHER_MARGIN.twips));
    expect({ input, top: topMargin() }).toEqual({
      input,
      top: DEFAULT_MARGIN.painted,
    });
    expect({ input, insertRow: await insertRowShown() }).toEqual({
      input,
      insertRow: false,
    });
    if (input === "focus") {
      await step(focus);
      expect({ input, insertRow: await insertRowShown() }).toEqual({
        input,
        insertRow: false,
      });
    }
    const atPress = await step(() => {
      surface
        .querySelector(LINE_SELECTOR)
        ?.dispatchEvent(new MouseEvent("pointerdown", { bubbles: true }));
      return topMargin();
    });
    expect({ input, top: atPress }).toEqual({
      input,
      top: OTHER_MARGIN.painted,
    });
    fonts.resolve(true);
    await settled();
    expect({ input, top: topMargin() }).toEqual({
      input,
      top: OTHER_MARGIN.painted,
    });
    expect(await insertRowShown()).toBe(true);
  }
};
