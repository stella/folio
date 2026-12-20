import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { RenderedDomContextImpl } from "../../render-dom/RenderedDomContext";
import { getCaretPositionFromDom } from "./clickToPositionDom";

class FakeHTMLElement {
  dataset: Record<string, string> = {};
  readonly style: { height?: string } = {};
  readonly childNodes: unknown[] = [];
  private first: unknown;
  private readonly rect: Partial<DOMRect>;
  private readonly height: number;
  readonly classList = {
    contains: (className: string) => this.classes.has(className),
  };
  private readonly classes = new Set<string>();
  private readonly children: FakeHTMLElement[] = [];
  private parent: FakeHTMLElement | null = null;

  constructor(
    classes: string[] = [],
    rectInput: Partial<DOMRect> = {},
    heightInput = 0,
  ) {
    this.rect = rectInput;
    this.height = heightInput;
    for (const className of classes) {
      this.classes.add(className);
    }
  }

  get firstChild(): unknown {
    return this.first;
  }

  set firstChild(value: unknown) {
    this.first = value;
    if (value !== undefined && this.childNodes.length === 0)
      this.childNodes.push(value);
  }

  get offsetHeight(): number {
    return this.height;
  }

  get offsetWidth(): number {
    return 0;
  }

  get nextElementSibling(): FakeHTMLElement | null {
    if (!this.parent) {
      return null;
    }
    const index = this.parent.children.indexOf(this);
    return this.parent.children.at(index + 1) ?? null;
  }

  get previousElementSibling(): FakeHTMLElement | null {
    if (!this.parent) {
      return null;
    }
    const index = this.parent.children.indexOf(this);
    return index > 0 ? (this.parent.children.at(index - 1) ?? null) : null;
  }

  get ownerDocument(): { createRange: () => Range } {
    return fakeDocument;
  }

  append(...children: FakeHTMLElement[]): void {
    for (const child of children) {
      child.parent = this;
      this.children.push(child);
      this.childNodes.push(child);
    }
  }

  querySelectorAll(selector: string): FakeHTMLElement[] {
    const out: FakeHTMLElement[] = [];
    this.collect(selector, out);
    return out;
  }

  querySelector(selector: string): FakeHTMLElement | null {
    return this.querySelectorAll(selector).at(0) ?? null;
  }

  closest(selector: string): this | null {
    if (this.matches(selector)) {
      return this;
    }
    return this.parent?.closest(selector) ?? null;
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
      if (child.matches(selector)) {
        out.push(child);
      }
      child.collect(selector, out);
    }
  }

  private matches(selector: string): boolean {
    if (selector === ".layout-page-content span[data-pm-start][data-pm-end]") {
      return (
        this.classes.has("layout-run-text") &&
        this.dataset["pmStart"] !== undefined &&
        this.dataset["pmEnd"] !== undefined
      );
    }
    if (
      selector === ".layout-page-content .layout-paragraph" ||
      selector === ".layout-paragraph"
    ) {
      return this.classes.has("layout-paragraph");
    }
    if (selector === "span[data-pm-start][data-pm-end]") {
      return (
        this.classes.has("layout-run-text") &&
        this.dataset["pmStart"] !== undefined &&
        this.dataset["pmEnd"] !== undefined
      );
    }
    if (selector === ".layout-page") {
      return this.classes.has("layout-page");
    }
    if (selector === ".layout-line") {
      return this.classes.has("layout-line");
    }
    return false;
  }
}

const textNode = { nodeType: 3, length: 5 };
let rangeHeight = 18;
let rangeTop = 20;
const fakeDocument = {
  createRange: () =>
    ({
      setStart: () => undefined,
      setEnd: () => undefined,
      getBoundingClientRect: () =>
        rect({ left: 12, top: rangeTop, height: rangeHeight }),
    }) as Range,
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

/** A page the painter wrote its layout height on, painted at `scale`. */
const paintedPage = (scale: number): FakeHTMLElement => {
  const page = new FakeHTMLElement(
    ["layout-page"],
    { width: 816 * scale, height: 1056 * scale },
    1056,
  );
  page.style.height = "1056px";
  return page;
};

const buildContainer = (): HTMLElement => {
  const container = new FakeHTMLElement();
  const page = paintedPage(1);
  page.dataset["pageNumber"] = "1";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const line = new FakeHTMLElement(["layout-line"], {}, 80);
  const span = new FakeHTMLElement(
    ["layout-run-text"],
    { left: 10, top: 20 },
    18,
  );
  span.dataset["pmStart"] = "1";
  span.dataset["pmEnd"] = "6";
  span.firstChild = textNode;

  container.append(page);
  page.append(content);
  content.append(line);
  line.append(span);

  return container as unknown as HTMLElement;
};

const buildCollapsedTrailingSpaceContainer = (): HTMLElement => {
  const container = new FakeHTMLElement();
  const page = paintedPage(1);
  page.dataset["pageNumber"] = "1";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const line = new FakeHTMLElement(
    ["layout-line"],
    { left: 10, top: 15, width: 80, height: 80 },
    80,
  );
  const visible = new FakeHTMLElement(
    ["layout-run-text"],
    { left: 10, top: 20, right: 30, bottom: 38, width: 20, height: 18 },
    18,
  );
  visible.dataset["pmStart"] = "1";
  visible.dataset["pmEnd"] = "6";
  visible.firstChild = textNode;
  const spaces = new FakeHTMLElement(["layout-run-text"], {
    left: 30,
    top: 70,
    right: 30,
    bottom: 70,
    width: 0,
    height: 0,
  });
  spaces.dataset["pmStart"] = "6";
  spaces.dataset["pmEnd"] = "8";
  spaces.dataset["collapsedTrailingSpaces"] = "true";
  spaces.dataset["collapsedSpaceAdvance"] = "4";
  spaces.firstChild = { nodeType: 3, length: 2 };

  container.append(page);
  page.append(content);
  content.append(line);
  const following = new FakeHTMLElement(["layout-run-text"], {
    left: 30,
    top: 70,
  });
  following.dataset["pmStart"] = "8";
  following.dataset["pmEnd"] = "10";
  following.dataset["collapsedTrailingSpaces"] = "true";
  following.dataset["collapsedSpaceAdvance"] = "3";
  following.firstChild = { nodeType: 3, length: 2 };
  line.append(visible, spaces, following);

  return container as unknown as HTMLElement;
};

const buildCollapsedLeadingSpaceContainer = (): HTMLElement => {
  const container = new FakeHTMLElement();
  const page = paintedPage(1);
  page.dataset["pageNumber"] = "1";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const line = new FakeHTMLElement(
    ["layout-line"],
    { left: 10, top: 15, width: 80, height: 80 },
    80,
  );
  const spaces = new FakeHTMLElement(["layout-run-text"], {
    left: 10,
    top: 70,
    right: 10,
    bottom: 70,
    width: 0,
    height: 0,
  });
  spaces.dataset["pmStart"] = "1";
  spaces.dataset["pmEnd"] = "3";
  spaces.dataset["collapsedLeadingSpaces"] = "true";
  spaces.firstChild = { nodeType: 3, length: 2 };
  const visible = new FakeHTMLElement(
    ["layout-run-text"],
    { left: 10, top: 20, right: 30, bottom: 38, width: 20, height: 18 },
    18,
  );
  visible.dataset["pmStart"] = "3";
  visible.dataset["pmEnd"] = "8";
  visible.firstChild = textNode;

  container.append(page);
  page.append(content);
  content.append(line);
  line.append(spaces, visible);

  return container as unknown as HTMLElement;
};

const buildUnpaintedPrefixContainer = (
  target: "empty" | "tab" = "empty",
): HTMLElement => {
  // Painted at twice its own size.
  const container = new FakeHTMLElement(
    [],
    { left: 0, top: 0, right: 400, bottom: 1000, width: 400, height: 1000 },
    500,
  );
  const page = paintedPage(2);
  page.dataset["pageNumber"] = "1";
  const content = new FakeHTMLElement(["layout-page-content"]);
  const paragraph = new FakeHTMLElement(
    ["layout-paragraph"],
    { left: 20, top: 30, right: 180, bottom: 48, width: 160, height: 18 },
    18,
  );
  paragraph.dataset["pmStart"] = "10";
  paragraph.dataset["pmEnd"] = "14";
  const line = new FakeHTMLElement(
    ["layout-line"],
    { left: 20, top: 30, right: 180, bottom: 66, width: 160, height: 36 },
    18,
  );
  const emptyTextSlot = new FakeHTMLElement(
    target === "tab"
      ? ["layout-run-text", "layout-run-tab"]
      : ["layout-run-text"],
    { left: 70, top: 30, right: 70, bottom: 30, width: 0, height: 0 },
  );
  emptyTextSlot.dataset["pmStart"] = "12";
  emptyTextSlot.dataset["pmEnd"] = target === "tab" ? "13" : "12";

  container.append(page);
  page.append(content);
  content.append(paragraph);
  paragraph.append(line);
  line.append(emptyTextSlot);

  return container as unknown as HTMLElement;
};

let originalHTMLElement: unknown;
let originalNode: unknown;

beforeEach(() => {
  rangeHeight = 18;
  rangeTop = 20;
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

describe("getCaretPositionFromDom caret height", () => {
  test("uses the collapsed range height instead of the full line height", () => {
    rangeHeight = 18;

    const caret = getCaretPositionFromDom(buildContainer(), 3, rect({}));

    expect(caret).toMatchObject({ type: "shown", caret: { height: 18 } });
  });

  test("anchors a caret after an unpainted inline prefix to the first painted text slot", () => {
    const caret = getCaretPositionFromDom(
      buildUnpaintedPrefixContainer(),
      11,
      rect({}),
    );

    expect(caret).toEqual({
      type: "shown",
      caret: { x: 70, y: 30, height: 36, pageIndex: 0 },
    });
  });

  test.each(["empty", "tab"] as const)(
    "normalizes a transformed %s anchor back into document coordinates",
    (target) => {
      const context = new RenderedDomContextImpl(
        buildUnpaintedPrefixContainer(target),
      );

      expect(context.getCoordinatesForPosition(11)).toEqual({
        type: "shown",
        caret: { x: 35, y: 15, height: 18 },
      });
    },
  );

  test("falls back to line height when the range reports zero height", () => {
    rangeHeight = 0;

    const caret = getCaretPositionFromDom(buildContainer(), 3, rect({}));

    expect(caret).toMatchObject({ type: "shown", caret: { height: 80 } });
  });

  test("anchors collapsed trailing-space carets to the visible run", () => {
    rangeTop = 70;
    const caret = getCaretPositionFromDom(
      buildCollapsedTrailingSpaceContainer(),
      7,
      rect({}),
    );

    expect(caret).toEqual({
      type: "shown",
      caret: { x: 34, y: 20, height: 18, pageIndex: 0 },
    });
  });

  test("prefers collapsed trailing-space geometry at the shared run boundary", () => {
    rangeTop = 70;
    const caret = getCaretPositionFromDom(
      buildCollapsedTrailingSpaceContainer(),
      6,
      rect({}),
    );

    expect(caret).toEqual({
      type: "shown",
      caret: { x: 30, y: 20, height: 18, pageIndex: 0 },
    });
  });

  test("advances through adjacent collapsed runs at each run's own width", () => {
    const container = buildCollapsedTrailingSpaceContainer();
    for (const [offset, x] of [30, 34, 38, 41, 44].entries()) {
      const caret = getCaretPositionFromDom(container, 6 + offset, rect({}));
      expect(caret).toEqual({
        type: "shown",
        caret: { x, y: 20, height: 18, pageIndex: 0 },
      });
    }
  });

  test("keeps collapsed leading-space geometry at the shared run boundary", () => {
    rangeTop = 70;
    const caret = getCaretPositionFromDom(
      buildCollapsedLeadingSpaceContainer(),
      3,
      rect({}),
    );

    expect(caret).toEqual({
      type: "shown",
      caret: { x: 10, y: 20, height: 18, pageIndex: 0 },
    });
  });
});
