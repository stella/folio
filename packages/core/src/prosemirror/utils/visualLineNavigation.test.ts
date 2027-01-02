import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import type { Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { schema } from "../schema";
import {
  createVisualLineState,
  findPositionOnLineAtClientX,
  getCaretClientX,
  handleVisualLineKeyDown,
} from "./visualLineNavigation";

type FakeElement = {
  closest: () => FakeElement | null;
  dataset: Record<string, string>;
  querySelector: () => FakeElement | null;
  querySelectorAll: () => FakeElement[];
};

const element = (dataset: Record<string, string> = {}): FakeElement => ({
  closest: () => null,
  dataset,
  querySelector: () => null,
  querySelectorAll: () => [],
});

describe("findPositionOnLineAtClientX", () => {
  test("uses an empty run's own position for a trailing blank line", () => {
    const paragraph = element({ pmStart: "10" });
    const emptyRun = element({ pmStart: "24", pmEnd: "25" });
    emptyRun.closest = () => paragraph;
    const line = element();
    line.querySelector = () => emptyRun;
    line.querySelectorAll = () => [emptyRun];

    expect(
      findPositionOnLineAtClientX(line as unknown as HTMLElement, 800),
    ).toBe(24);
  });

  test("falls back to the paragraph content start for a structural empty line", () => {
    const paragraph = element({ pmStart: "30" });
    const emptyRun = element();
    emptyRun.closest = () => paragraph;
    const line = element();
    line.querySelector = () => emptyRun;

    expect(
      findPositionOnLineAtClientX(line as unknown as HTMLElement, 200),
    ).toBe(31);
  });
});

/**
 * Painted-layout stand-in for the vertical-navigation tests: enough of the DOM
 * surface that `visualLineNavigation` reads (pm ranges, class names, rects,
 * ranges inside the text stream) to exercise the real geometry. Character
 * advance is uniform, so a client X maps to a character offset exactly.
 */
/** These pages are painted once, for the state under test. */
const finishLayout = () => undefined;

const CHAR_WIDTH = 8;
const LINE_HEIGHT = 18;
const SPACE_ADVANCE = 4;
const CONTENT_LEFT = 100;

type FakeText = {
  nodeType: 3;
  length: number;
  owner: FakeHTMLElement;
  offsetInOwner: number;
};

const rect = (values: Partial<DOMRect>): DOMRect =>
  ({
    x: values.left ?? 0,
    y: values.top ?? 0,
    left: values.left ?? 0,
    top: values.top ?? 0,
    right: values.right ?? 0,
    bottom: values.bottom ?? 0,
    width: values.width ?? 0,
    height: values.height ?? 0,
    toJSON: () => values,
  }) as DOMRect;

class FakeHTMLElement {
  dataset: Record<string, string> = {};
  readonly childNodes: unknown[] = [];
  readonly classList = {
    contains: (className: string) => this.classes.has(className),
  };
  private readonly classes: Set<string>;
  private readonly children: FakeHTMLElement[] = [];
  private readonly rect: Partial<DOMRect>;
  private parent: FakeHTMLElement | null = null;

  constructor(classes: string[] = [], rectInput: Partial<DOMRect> = {}) {
    this.classes = new Set(classes);
    this.rect = rectInput;
  }

  get ownerDocument(): { createRange: () => Range } {
    return fakeDocument;
  }

  get previousElementSibling(): FakeHTMLElement | null {
    const siblings = this.parent?.children ?? [];
    const index = siblings.indexOf(this);
    return index > 0 ? (siblings.at(index - 1) ?? null) : null;
  }

  get nextElementSibling(): FakeHTMLElement | null {
    const siblings = this.parent?.children ?? [];
    const index = siblings.indexOf(this);
    return index === -1 ? null : (siblings.at(index + 1) ?? null);
  }

  append(...children: FakeHTMLElement[]): void {
    for (const child of children) {
      child.parent = this;
      this.children.push(child);
      this.childNodes.push(child);
    }
  }

  appendText(text: string): void {
    this.childNodes.push({
      nodeType: 3,
      length: text.length,
      owner: this,
      offsetInOwner: 0,
    } satisfies FakeText);
  }

  querySelectorAll(selector: string): FakeHTMLElement[] {
    const out: FakeHTMLElement[] = [];
    this.collect(selector, out);
    return out;
  }

  querySelector(selector: string): FakeHTMLElement | null {
    return this.querySelectorAll(selector).at(0) ?? null;
  }

  closest(selector: string): FakeHTMLElement | null {
    return this.matches(selector)
      ? this
      : (this.parent?.closest(selector) ?? null);
  }

  getBoundingClientRect(): DOMRect {
    return rect(this.rect);
  }

  getAttribute(name: string): string | null {
    if (name === "data-collapsed-leading-spaces") {
      return this.dataset["collapsedLeadingSpaces"] ?? null;
    }
    if (name === "data-collapsed-trailing-spaces") {
      return this.dataset["collapsedTrailingSpaces"] ?? null;
    }
    return null;
  }

  private collect(selector: string, out: FakeHTMLElement[]): void {
    for (const child of this.children) {
      if (child.matches(selector)) out.push(child);
      child.collect(selector, out);
    }
  }

  private matches(selector: string): boolean {
    if (selector.endsWith("span[data-pm-start][data-pm-end]")) {
      return (
        this.classes.has("layout-run-text") &&
        this.dataset["pmStart"] !== undefined &&
        this.dataset["pmEnd"] !== undefined
      );
    }
    if (selector.endsWith(".layout-empty-run"))
      return this.classes.has("layout-empty-run");
    if (selector.endsWith(".layout-line"))
      return this.classes.has("layout-line");
    if (selector.endsWith(".layout-paragraph"))
      return this.classes.has("layout-paragraph");
    return false;
  }
}

/** Collapsed line-edge spaces paint at zero width, so every offset inside one
 *  measures at the span's own left edge — the browser behaviour the painted
 *  caret geometry compensates for. */
const fakeDocument = {
  createRange: (): Range => {
    let start: FakeText | null = null;
    let startOffset = 0;
    return {
      setStart: (node: unknown, offset: number) => {
        start = node as FakeText;
        startOffset = offset;
      },
      setEnd: () => undefined,
      getBoundingClientRect: () => {
        if (!start) return rect({});
        const owner = start.owner;
        const left = owner.getBoundingClientRect().left;
        const collapsed = owner.dataset["collapsedTrailingSpaces"] === "true";
        return rect({
          left: collapsed ? left : left + startOffset * CHAR_WIDTH,
          top: 0,
          height: LINE_HEIGHT,
        });
      },
    } as unknown as Range;
  },
};

type LineSpec = {
  text: string;
  pmStart: number;
  left: number;
  /** The line shows a piece of one value, which takes the place up to `pmEnd`. */
  value?: { pmEnd: number; shows: "start" | "end" | "none" };
  /** The line also shows a differently formatted piece from the value's middle. */
  hasMiddlePiece?: boolean;
};

/** One wrapped paragraph: each line carries its visible text plus, where the
 *  line ends in a space, the painter's collapsed zero-width trailing-space run
 *  that keeps the space addressable. */
const buildContainer = (lines: readonly LineSpec[]): HTMLElement => {
  const container = new FakeHTMLElement();
  const page = new FakeHTMLElement(["layout-page"]);
  const content = new FakeHTMLElement(["layout-page-content"]);
  const paragraph = new FakeHTMLElement(["layout-paragraph"]);
  paragraph.dataset["pmStart"] = "0";
  container.append(page);
  page.append(content);
  content.append(paragraph);

  for (const [index, spec] of lines.entries()) {
    const top = index * LINE_HEIGHT;
    const lineEl = new FakeHTMLElement(["layout-line"], {
      left: spec.left,
      top,
      right: spec.left + spec.text.length * CHAR_WIDTH,
      bottom: top + LINE_HEIGHT,
      height: LINE_HEIGHT,
    });
    paragraph.append(lineEl);

    const visible = spec.text.replace(/ +$/u, "");
    const visibleEl = new FakeHTMLElement(["layout-run-text"], {
      left: spec.left,
      top,
      right: spec.left + visible.length * CHAR_WIDTH,
      bottom: top + LINE_HEIGHT,
      width: visible.length * CHAR_WIDTH,
      height: LINE_HEIGHT,
    });
    visibleEl.dataset["pmStart"] = String(spec.pmStart);
    visibleEl.dataset["pmEnd"] = String(
      spec.value?.pmEnd ?? spec.pmStart + visible.length,
    );
    if (spec.value) visibleEl.dataset["shownEnd"] = spec.value.shows;
    visibleEl.appendText(visible);
    lineEl.append(visibleEl);
    if (spec.hasMiddlePiece) {
      const left = spec.left + visible.length * CHAR_WIDTH;
      const middleEl = new FakeHTMLElement(["layout-run-text"], {
        left,
        top,
        right: left + CHAR_WIDTH,
        bottom: top + LINE_HEIGHT,
        width: CHAR_WIDTH,
        height: LINE_HEIGHT,
      });
      Object.assign(middleEl.dataset, visibleEl.dataset, {
        shownEnd: "none",
      });
      middleEl.appendText("m");
      lineEl.append(middleEl);
    }

    const spaces = spec.text.slice(visible.length);
    if (spaces.length === 0) continue;
    const spacesLeft = spec.left + visible.length * CHAR_WIDTH;
    const spacesEl = new FakeHTMLElement(["layout-run-text"], {
      left: spacesLeft,
      top,
      right: spacesLeft,
      bottom: top + LINE_HEIGHT,
      width: 0,
      height: 0,
    });
    spacesEl.dataset["pmStart"] = String(spec.pmStart + visible.length);
    spacesEl.dataset["pmEnd"] = String(spec.pmStart + spec.text.length);
    spacesEl.dataset["collapsedTrailingSpaces"] = "true";
    spacesEl.dataset["collapsedSpaceAdvance"] = String(SPACE_ADVANCE);
    spacesEl.appendText(spaces);
    lineEl.append(spacesEl);
  }

  return container as unknown as HTMLElement;
};

/** "one two three four" wrapped after "two " and after "three ". */
const WRAPPED_LINES: readonly LineSpec[] = [
  { text: "one two ", pmStart: 1, left: CONTENT_LEFT },
  { text: "three ", pmStart: 9, left: CONTENT_LEFT },
  { text: "four", pmStart: 15, left: CONTENT_LEFT },
];
/** The caret position shared by the end of line 0 and the start of line 1. */
const WRAP_BOUNDARY = 9;

const createView = (): EditorView => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("one two three four")]),
  ]);
  const view = {
    state: EditorState.create({ doc }),
    dispatch(tr: Transaction) {
      view.state = view.state.apply(tr);
    },
  };
  return view as unknown as EditorView;
};

const placeCaret = (view: EditorView, pos: number): void => {
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)),
  );
};

const arrow = (key: "ArrowDown" | "ArrowUp"): KeyboardEvent =>
  ({ key, ctrlKey: false, metaKey: false, shiftKey: false }) as KeyboardEvent;

let originalHTMLElement: unknown;

beforeEach(() => {
  originalHTMLElement = globalThis.HTMLElement;
  Object.assign(globalThis, { HTMLElement: FakeHTMLElement });
});

afterEach(() => {
  Object.assign(globalThis, { HTMLElement: originalHTMLElement });
});

describe("getCaretClientX", () => {
  test("measures a caret after a collapsed trailing space where the caret is painted", () => {
    const container = buildContainer(WRAPPED_LINES);
    const visibleRight = CONTENT_LEFT + "one two".length * CHAR_WIDTH;

    expect(getCaretClientX(container, WRAP_BOUNDARY)).toBe(
      visibleRight + SPACE_ADVANCE,
    );
  });
});

describe("handleVisualLineKeyDown", () => {
  test("re-resolves the visual line when the caret moved since the last step", () => {
    const container = buildContainer(WRAPPED_LINES);
    const state = createVisualLineState();
    const view = createView();

    placeCaret(view, WRAP_BOUNDARY);
    expect(
      handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
        container,
        finishLayout,
      }),
    ).toBe(true);
    const firstStep = view.state.selection.from;
    expect(firstStep).toBe(14);

    // A click (or find result, or agent edit) puts the caret back without any
    // key the handler sees: the next step must start from where the caret is.
    placeCaret(view, WRAP_BOUNDARY);
    expect(
      handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
        container,
        finishLayout,
      }),
    ).toBe(true);

    expect(view.state.selection.from).toBe(firstStep);
  });

  test("re-measures the sticky column when the caret moved since the last step", () => {
    const container = buildContainer(WRAPPED_LINES);
    const state = createVisualLineState();
    const view = createView();

    placeCaret(view, WRAP_BOUNDARY);
    handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
      container,
      finishLayout,
    });

    // Second character of line 1, far left of the column the step above kept.
    placeCaret(view, 10);
    handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
      container,
      finishLayout,
    });

    expect(view.state.selection.from).toBe(16);
  });

  test("keeps stepping down when a step lands on a position two lines share", () => {
    const indented: LineSpec[] = [
      { text: "one two ", pmStart: 1, left: CONTENT_LEFT },
      { text: "three ", pmStart: 9, left: CONTENT_LEFT + 200 },
      { text: "four", pmStart: 15, left: CONTENT_LEFT },
    ];
    const container = buildContainer(indented);
    const state = createVisualLineState();
    const view = createView();

    placeCaret(view, WRAP_BOUNDARY);
    handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
      container,
      finishLayout,
    });
    // The indented line starts right of the sticky column, so the step lands on
    // its first position — the same position that ends the line above.
    expect(view.state.selection.from).toBe(WRAP_BOUNDARY);

    handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
      container,
      finishLayout,
    });

    expect(view.state.selection.from).toBe(19);
  });

  test("keeps the column through a short line and back", () => {
    // "one two three four" wrapped with a short line in the middle.
    const container = buildContainer([
      { text: "one two ", pmStart: 1, left: CONTENT_LEFT },
      { text: "t", pmStart: 9, left: CONTENT_LEFT },
      { text: "hree four", pmStart: 10, left: CONTENT_LEFT },
    ]);
    const state = createVisualLineState();
    const view = createView();
    placeCaret(view, 5);

    const heads = (
      ["ArrowDown", "ArrowDown", "ArrowUp", "ArrowUp"] as const
    ).map((key) => {
      handleVisualLineKeyDown(state, view, arrow(key), {
        container,
        finishLayout,
      });
      return view.state.selection.head;
    });

    expect(heads).toEqual([10, 14, 10, 5]);
  });

  test("leaves the keys of an input method to the browser", () => {
    const container = buildContainer(WRAPPED_LINES);
    const keys: Partial<KeyboardEvent>[] = [
      { isComposing: true },
      { keyCode: 229 },
    ];
    for (const key of ["ArrowUp", "ArrowDown", "Home", "End"] as const) {
      for (const sign of keys) {
        const view = createView();
        placeCaret(view, 11);
        const { state } = view;
        expect(
          handleVisualLineKeyDown(
            createVisualLineState(),
            view,
            { ...arrow("ArrowDown"), key, ...sign },
            { container, finishLayout },
          ),
        ).toBe(false);
        expect(view.state).toBe(state);
      }
    }
  });
});

const lineKey = (
  key: "Home" | "End",
  modifiers: Partial<
    Pick<KeyboardEvent, "shiftKey" | "ctrlKey" | "metaKey" | "altKey">
  > = {},
): KeyboardEvent =>
  ({
    key,
    ctrlKey: false,
    metaKey: false,
    altKey: false,
    shiftKey: false,
    ...modifiers,
  }) as KeyboardEvent;

describe("handleVisualLineKeyDown: Home and End", () => {
  // A click leaves the caret mid-line; the key that follows must act on that
  // caret in the editor's state at once. Nothing here reads a DOM selection or
  // waits for an event: the position is decided as the key is handled, so no
  // later write of the state's selection can put the caret back.
  test("Home and End move a clicked caret to the edges of its painted line", () => {
    const container = buildContainer(WRAPPED_LINES);
    const view = createView();

    placeCaret(view, 5);
    expect(
      handleVisualLineKeyDown(createVisualLineState(), view, lineKey("Home"), {
        container,
        finishLayout,
      }),
    ).toBe(true);
    expect(view.state.selection.head).toBe(1);

    placeCaret(view, 5);
    expect(
      handleVisualLineKeyDown(createVisualLineState(), view, lineKey("End"), {
        container,
        finishLayout,
      }),
    ).toBe(true);
    expect(view.state.selection.head).toBe(WRAP_BOUNDARY);
  });

  test("Home on a wrapped line goes to that line's start, not the paragraph's", () => {
    const container = buildContainer(WRAPPED_LINES);
    const view = createView();

    placeCaret(view, 12);
    handleVisualLineKeyDown(createVisualLineState(), view, lineKey("Home"), {
      container,
      finishLayout,
    });
    expect(view.state.selection.head).toBe(WRAP_BOUNDARY);

    placeCaret(view, 12);
    handleVisualLineKeyDown(createVisualLineState(), view, lineKey("End"), {
      container,
      finishLayout,
    });
    expect(view.state.selection.head).toBe(15);
  });

  test("Shift+End extends the selection from where it was", () => {
    const container = buildContainer(WRAPPED_LINES);
    const view = createView();

    placeCaret(view, 10);
    handleVisualLineKeyDown(
      createVisualLineState(),
      view,
      lineKey("End", { shiftKey: true }),
      { container, finishLayout },
    );
    expect(view.state.selection.anchor).toBe(10);
    expect(view.state.selection.head).toBe(15);
  });

  test("Home and End keep to the end of a wrapped value their line shows", () => {
    const [VALUE_START, VALUE_END] = [5, 14];
    const piece = (
      text: string,
      shows: "start" | "end" | "none",
    ): LineSpec => ({
      text,
      pmStart: VALUE_START,
      left: CONTENT_LEFT,
      value: { pmEnd: VALUE_END, shows },
      hasMiddlePiece: shows !== "none",
    });
    const container = buildContainer([
      piece("first", "start"),
      piece("middle", "none"),
      piece("last", "end"),
    ]);
    const view = createView();
    for (const position of [VALUE_START, VALUE_END]) {
      for (const key of ["Home", "End"] as const) {
        placeCaret(view, position);
        handleVisualLineKeyDown(createVisualLineState(), view, lineKey(key), {
          container,
          finishLayout,
        });
        expect({ key, head: view.state.selection.head }).toEqual({
          key,
          head: position,
        });
      }
    }
  });

  test("ArrowDown and ArrowUp pass through a value on several lines", () => {
    const [VALUE_START, VALUE_END] = [5, 14];
    const value = (
      text: string,
      shows: "start" | "end" | "none",
    ): LineSpec => ({
      text,
      pmStart: VALUE_START,
      left: CONTENT_LEFT,
      value: { pmEnd: VALUE_END, shows },
    });
    const container = buildContainer([
      { text: "one ", pmStart: 1, left: CONTENT_LEFT },
      value("first", "start"),
      value("middle", "none"),
      value("last", "end"),
      { text: "four", pmStart: VALUE_END, left: CONTENT_LEFT },
    ]);
    const walk = (key: "ArrowDown" | "ArrowUp", from: number): number[] => {
      const view = createView();
      const state = createVisualLineState();
      placeCaret(view, from);
      return Array.from({ length: 4 }, () => {
        handleVisualLineKeyDown(state, view, arrow(key), {
          container,
          finishLayout,
        });
        return view.state.selection.head;
      });
    };
    for (const from of [2, VALUE_START]) {
      const heads = walk("ArrowDown", from);
      expect(heads).toEqual(heads.toSorted((a, b) => a - b));
      expect(heads.at(-1)).toBeGreaterThan(VALUE_END);
    }
    for (const from of [16, VALUE_END]) {
      const heads = walk("ArrowUp", from);
      expect(heads).toEqual(heads.toSorted((a, b) => b - a));
      expect(heads.at(-1)).toBeLessThan(VALUE_START);
    }
  });

  test("a vertical step after Home keeps the line-start column", () => {
    const container = buildContainer(WRAPPED_LINES);
    const state = createVisualLineState();
    const view = createView();

    placeCaret(view, 12);
    handleVisualLineKeyDown(state, view, lineKey("Home"), {
      container,
      finishLayout,
    });
    handleVisualLineKeyDown(state, view, arrow("ArrowDown"), {
      container,
      finishLayout,
    });
    expect(view.state.selection.head).toBe(15);
  });

  test("Home and End with a modifier are left to their own commands", () => {
    const container = buildContainer(WRAPPED_LINES);
    const view = createView();
    placeCaret(view, 12);

    for (const modifiers of [
      { ctrlKey: true },
      { metaKey: true },
      { altKey: true },
    ])
      expect(
        handleVisualLineKeyDown(
          createVisualLineState(),
          view,
          lineKey("Home", modifiers),
          { container, finishLayout },
        ),
      ).toBe(false);
    expect(view.state.selection.head).toBe(12);
  });
});
