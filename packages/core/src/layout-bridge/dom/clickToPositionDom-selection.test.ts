import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { TEMPLATE_PREVIEW_RUN_CLASS } from "../../internal/templatePreviewRunClass";
import {
  findPositionInSpan,
  getCaretPositionFromDom,
  getSelectionRectsFromDom,
} from "./clickToPositionDom";

const rect = (values: Partial<DOMRect>): DOMRect =>
  ({
    x: values.left ?? 0,
    y: values.top ?? 0,
    left: values.left ?? 0,
    top: values.top ?? 0,
    right: values.right ?? (values.left ?? 0) + (values.width ?? 0),
    bottom: values.bottom ?? (values.top ?? 0) + (values.height ?? 0),
    width: values.width ?? 0,
    height: values.height ?? 0,
    toJSON: () => values,
  }) as DOMRect;

class FakeText {
  readonly nodeType = 3;
  readonly childNodes: never[] = [];

  constructor(readonly data: string) {}

  get length(): number {
    return this.data.length;
  }
}

class FakeHTMLElement {
  dataset: Record<string, string> = {};
  readonly childNodes: Array<FakeHTMLElement | FakeText> = [];
  private parent: FakeHTMLElement | null = null;
  readonly classList = {
    contains: (className: string) => this.classes.includes(className),
  };

  constructor(
    private readonly classes: string[] = [],
    private readonly elementRect: Partial<DOMRect> = {},
  ) {}

  get offsetHeight(): number {
    return this.elementRect.height ?? 0;
  }

  get firstChild(): FakeHTMLElement | FakeText | null {
    return this.childNodes.at(0) ?? null;
  }

  get ownerDocument(): { createRange: () => Range } {
    return fakeDocument;
  }

  append(...children: Array<FakeHTMLElement | FakeText>): void {
    for (const child of children) {
      if (child instanceof FakeHTMLElement) child.parent = this;
      this.childNodes.push(child);
    }
  }

  querySelectorAll(selector: string): FakeHTMLElement[] {
    const found: FakeHTMLElement[] = [];
    for (const child of this.childNodes) {
      if (!(child instanceof FakeHTMLElement)) continue;
      if (
        selector.includes(".layout-page-content") &&
        child.classes.includes("layout-run-text")
      ) {
        found.push(child);
      }
      found.push(...child.querySelectorAll(selector));
    }
    return found;
  }

  closest(selector: string): FakeHTMLElement | null {
    if (selector === ".layout-page" && this.classes.includes("layout-page"))
      return this;
    return this.parent?.closest(selector) ?? null;
  }

  getBoundingClientRect(): DOMRect {
    return rect(this.elementRect);
  }
}

let rangeStart: { node: FakeText; offset: number } | null;
let rangeEnd: { node: FakeText; offset: number } | null;
let boundaryGeometry:
  ((boundary: { node: FakeText; offset: number }) => DOMRect) | undefined;
const fakeDocument = {
  caretPositionFromPoint: () => nativeCaret,
  createRange: () =>
    ({
      setStart: (node: FakeText, offset: number) => {
        rangeStart = { node, offset };
      },
      setEnd: (node: FakeText, offset: number) => {
        rangeEnd = { node, offset };
      },
      getClientRects: () => [
        rect({ left: 20, top: 30, width: 80, height: 16 }),
      ],
      getBoundingClientRect: () =>
        rangeStart && boundaryGeometry
          ? boundaryGeometry(rangeStart)
          : rect({ left: 40, top: 30, width: 0, height: 16 }),
    }) as unknown as Range,
};

type NestedRunOptions = {
  classes?: string[];
  parts?: readonly [string, string, string];
  pmEnd?: number;
};

const buildNestedRun = ({
  parts = ["Alpha beta ", "gamma ", "delta"],
  pmEnd = 32,
  classes = ["layout-run-text"],
}: NestedRunOptions = {}): {
  container: HTMLElement;
  first: FakeText;
  middle: FakeText;
  last: FakeText;
  run: HTMLElement;
} => {
  const container = new FakeHTMLElement();
  const page = new FakeHTMLElement(["layout-page"]);
  page.dataset["pageNumber"] = "2";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const run = new FakeHTMLElement(classes);
  run.dataset["pmStart"] = "10";
  run.dataset["pmEnd"] = String(pmEnd);
  const first = new FakeText(parts[0]);
  const middle = new FakeText(parts[1]);
  const last = new FakeText(parts[2]);
  const firstFragment = new FakeHTMLElement();
  const middleFragment = new FakeHTMLElement();
  const nestedMiddleFragment = new FakeHTMLElement();
  const lastFragment = new FakeHTMLElement();
  firstFragment.append(first);
  nestedMiddleFragment.append(middle);
  middleFragment.append(new FakeHTMLElement(), nestedMiddleFragment);
  lastFragment.append(last);
  run.append(firstFragment, middleFragment, lastFragment);
  container.append(page);
  page.append(content);
  content.append(run);
  return {
    container: container as unknown as HTMLElement,
    first,
    middle,
    last,
    run: run as unknown as HTMLElement,
  };
};

const buildTabRun = (): HTMLElement => {
  const container = new FakeHTMLElement();
  const page = new FakeHTMLElement(["layout-page"]);
  page.dataset["pageNumber"] = "1";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const run = new FakeHTMLElement(["layout-run-text", "layout-run-tab"], {
    left: 25,
    top: 35,
    width: 48,
    height: 16,
  });
  run.dataset["pmStart"] = "4";
  run.dataset["pmEnd"] = "5";
  run.append(new FakeText("\u00a0"));
  container.append(page);
  page.append(content);
  content.append(run);
  return container as unknown as HTMLElement;
};

let originalHTMLElement: unknown;
let originalNode: unknown;
let nativeCaret: { offsetNode: FakeText; offset: number } | null;

beforeEach(() => {
  rangeStart = null;
  rangeEnd = null;
  nativeCaret = null;
  boundaryGeometry = undefined;
  originalHTMLElement = globalThis.HTMLElement;
  originalNode = globalThis.Node;
  Object.assign(globalThis, {
    HTMLElement: FakeHTMLElement,
    Node: { TEXT_NODE: 3 },
  });
});

afterEach(() => {
  Object.assign(globalThis, {
    HTMLElement: originalHTMLElement,
    Node: originalNode,
  });
});

describe("getSelectionRectsFromDom", () => {
  test("a full range queries only the pages exposed by scrolling", () => {
    const { container } = buildNestedRun();
    let top = 0;
    const queried: number[] = [];
    const shells = Array.from({ length: 200 }, (_, index) => {
      const page = new FakeHTMLElement(["layout-page"], {
        top: index * 100,
        bottom: (index + 1) * 100,
        right: 100,
      });
      page.dataset["pageNumber"] = String(index + 1);
      const run = new FakeHTMLElement(["layout-run-text"]);
      run.dataset["pmStart"] = String(index);
      run.dataset["pmEnd"] = String(index + 1);
      run.append(new FakeText("A"));
      page.append(run);
      const query = page.querySelectorAll.bind(page);
      page.querySelectorAll = (selector) => {
        queried.push(index);
        return query(selector);
      };
      return page;
    });
    Object.assign(container, {
      closest: () => container,
      getBoundingClientRect: () => rect({ top, bottom: top + 150, right: 100 }),
      getElementsByClassName: () => ({
        length: shells.length,
        item: (index: number) => shells.at(index),
      }),
    });

    for (const index of [0, 100, 198, 50]) {
      top = index * 100 + 50;
      queried.length = 0;
      const selection = getSelectionRectsFromDom(container, 0, 200, rect({}));
      expect(queried).toEqual([index, index + 1]);
      expect(selection.map((box) => box.pageIndex)).toEqual(queried);
    }
  });

  test("paints a run whose text is split into nested spacing fragments", () => {
    const { container, first, last } = buildNestedRun();

    const selection = getSelectionRectsFromDom(container, 10, 32, rect({}));

    expect(selection).toEqual([
      { x: 20, y: 30, width: 80, height: 16, pageIndex: 1 },
    ]);
    expect(rangeStart).toEqual({ node: first, offset: 0 });
    expect(rangeEnd).toEqual({ node: last, offset: 5 });
  });

  test("maps partial selections across nested fragment boundaries", () => {
    const { container, first, last } = buildNestedRun();

    getSelectionRectsFromDom(container, 16, 29, rect({}));

    expect(rangeStart).toEqual({ node: first, offset: 6 });
    expect(rangeEnd).toEqual({ node: last, offset: 2 });
  });

  test("retains a tab run's complete visual width", () => {
    expect(getSelectionRectsFromDom(buildTabRun(), 4, 5, rect({}))).toEqual([
      { x: 25, y: 35, width: 48, height: 16, pageIndex: 0 },
    ]);
  });

  test("maps native hit-testing in a nested fragment to the logical run offset", () => {
    const { middle, run } = buildNestedRun();
    nativeCaret = { offsetNode: middle, offset: 2 };

    expect(findPositionInSpan(run, 50, 30)).toBe(23);
  });

  test("places a caret inside a nested fragment", () => {
    const { container, middle } = buildNestedRun();

    const caret = getCaretPositionFromDom(container, 23, rect({}));

    expect(caret).toEqual({
      type: "shown",
      caret: { x: 40, y: 30, height: 16, pageIndex: 1 },
    });
    expect(rangeStart).toEqual({ node: middle, offset: 2 });
    expect(rangeEnd).toEqual({ node: middle, offset: 2 });
  });

  test("maps an atomic field's two carets to its complete nested result", () => {
    const { container, first, last } = buildNestedRun({
      parts: ["Clause ", "4", ".2"],
      pmEnd: 11,
    });

    getCaretPositionFromDom(container, 10, rect({}));
    expect(rangeStart).toEqual({ node: first, offset: 0 });
    getCaretPositionFromDom(container, 11, rect({}));
    expect(rangeStart).toEqual({ node: last, offset: 2 });
    expect(rangeEnd).toEqual({ node: last, offset: 2 });

    getSelectionRectsFromDom(container, 10, 11, rect({}));
    expect(rangeStart).toEqual({ node: first, offset: 0 });
    expect(rangeEnd).toEqual({ node: last, offset: 2 });
  });

  test.each([
    ["ltr", "a field result", 11],
    ["rtl", "a field result", 11],
    ["ltr", "a template value", 22],
    ["rtl", "a template value", 22],
  ] as const)(
    "a %s hit on %s goes to its nearest end",
    (direction, kind, pmEnd) => {
      const { run, first, middle, last } = buildNestedRun({
        parts: ["Clause ", "4", ".2"],
        pmEnd,
        classes:
          kind === "a template value"
            ? ["layout-run-text", TEMPLATE_PREVIEW_RUN_CLASS]
            : ["layout-run-text"],
      });
      const nodes = [first, middle, last];
      boundaryGeometry = ({ node, offset }) => {
        let textOffset = offset;
        for (const text of nodes) {
          if (text === node) break;
          textOffset += text.length;
        }
        return rect({
          left: direction === "ltr" ? textOffset * 10 : 100 - textOffset * 10,
          top: 30,
          bottom: 46,
          height: 16,
        });
      };
      nativeCaret = { offsetNode: middle, offset: 0 };

      expect(findPositionInSpan(run, 20, 35)).toBe(
        direction === "ltr" ? 10 : pmEnd,
      );
      expect(findPositionInSpan(run, 80, 35)).toBe(
        direction === "ltr" ? pmEnd : 10,
      );
    },
  );
});
