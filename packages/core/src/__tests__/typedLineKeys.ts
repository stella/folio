/**
 * The line keys (Up, Down, Home, End) pressed right after a typed letter, for
 * both editors: each mounts itself and runs the same list here.
 */

import { panic } from "better-result";
import { expect } from "bun:test";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { clearAllCaches } from "../layout-engine/measure/cache";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import {
  PAINTED_START_SELECTOR,
  readPaintedStart,
} from "../utils/paintedPositions";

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
