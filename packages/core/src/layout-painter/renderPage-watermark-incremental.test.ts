import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { clearAllCaches } from "../layout-engine/measure/cache";
import { measureTextBoxBlock } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import type {
  FieldRun,
  HeaderFooterContent,
  MeasuredLine,
  Page,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../layout-engine/types";
import type { Watermark } from "../types/document";
import type { BlockLookup } from "./index";
import { renderPages } from "./renderPage";
import { PARAGRAPH_CLASS_NAMES } from "./renderParagraph";
import { TEXTBOX_CLASS_NAMES } from "./renderTextBox";

let fakeElementCount = 0;

class FakeElement {
  className = "";
  dataset: Record<string, string> = {};
  style: Record<string, string> = {};
  children: FakeElement[] = [];
  parentElement: FakeElement | null = null;
  private ownText = "";
  readonly attributes = new Map<string, string>();
  readonly classList: { add: (...names: string[]) => void };
  readonly tagName: string;

  constructor(tagName: string) {
    this.tagName = tagName;
    this.classList = {
      add: (...names: string[]) => {
        const classes = new Set(this.className.split(/\s+/u).filter(Boolean));
        for (const name of names) {
          classes.add(name);
        }
        this.className = Array.from(classes).join(" ");
      },
    };
  }

  /**
   * Distinct per element: these fakes cannot be compared node by node, so a
   * repainted page's content is replaced whole, which is what this suite
   * covers.
   */
  readonly localName = `fake-${String((fakeElementCount += 1))}`;

  get firstChild(): FakeElement | null {
    return this.children.at(0) ?? null;
  }

  get innerHTML(): string {
    return this.textContent;
  }

  set innerHTML(_value: string) {
    for (const child of this.children) {
      child.parentElement = null;
    }
    this.children = [];
    this.ownText = "";
  }

  get textContent(): string {
    return (
      this.ownText + this.children.map((child) => child.textContent).join("")
    );
  }

  set textContent(value: string) {
    this.ownText = value;
    this.children = [];
  }

  append(...children: FakeElement[]): void {
    for (const child of children) {
      this.attach(child);
      this.children.push(child);
    }
  }

  prepend(...children: FakeElement[]): void {
    for (let index = children.length - 1; index >= 0; index--) {
      const child = children[index];
      if (!child) {
        continue;
      }
      this.attach(child);
      this.children.unshift(child);
    }
  }

  appendChild(child: FakeElement): FakeElement {
    this.append(child);
    return child;
  }

  before(...children: FakeElement[]): void {
    const parent = this.parentElement;
    if (!parent) {
      return;
    }
    let index = parent.children.indexOf(this);
    if (index === -1) {
      return;
    }
    for (const child of children) {
      parent.attach(child);
      parent.children.splice(index, 0, child);
      index++;
    }
  }

  insertBefore(child: FakeElement, before: FakeElement | null): FakeElement {
    if (!before) {
      this.append(child);
      return child;
    }

    const index = this.children.indexOf(before);
    if (index === -1) {
      this.append(child);
      return child;
    }

    this.attach(child);
    this.children.splice(index, 0, child);
    return child;
  }

  replaceWith(replacement: FakeElement): void {
    const parent = this.parentElement;
    if (!parent) {
      return;
    }
    const index = parent.children.indexOf(this);
    if (index === -1) {
      return;
    }
    replacement.remove();
    replacement.parentElement = parent;
    parent.children[index] = replacement;
    this.parentElement = null;
  }

  remove(): void {
    const parent = this.parentElement;
    if (!parent) {
      return;
    }
    const index = parent.children.indexOf(this);
    if (index !== -1) {
      parent.children.splice(index, 1);
    }
    this.parentElement = null;
  }

  setAttribute(name: string, value: string): void {
    this.attributes.set(name, value);
  }

  dispatchEvent(_event: Event): boolean {
    return true;
  }

  getContext(_contextId: "2d"): CanvasRenderingContext2D {
    return {
      font: "",
      measureText(text: string) {
        return {
          width: text.length * 5,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
        };
      },
    } as CanvasRenderingContext2D;
  }

  getBoundingClientRect(): DOMRect {
    return {
      bottom: 0,
      height: 0,
      left: 0,
      right: 0,
      top: 0,
      width: 0,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect;
  }

  /** These pages mount inside no editor scroll root, so no ancestor matches. */
  closest(): FakeElement | null {
    return null;
  }

  querySelector(selector: string): FakeElement | null {
    return findByClass(
      this,
      classFromSelector(selector),
      isScopeChild(selector),
    );
  }

  querySelectorAll(selector: string): FakeElement[] {
    const out: FakeElement[] = [];
    collectByClass(
      this,
      classFromSelector(selector),
      out,
      isScopeChild(selector),
    );
    return out;
  }

  private attach(child: FakeElement): void {
    child.remove();
    child.parentElement = this;
  }
}

const CLASS_SELECTOR_RE = /\.(?<cls>[\w-]+)/u;

const classFromSelector = (selector: string): string =>
  CLASS_SELECTOR_RE.exec(selector)?.groups?.["cls"] ?? "";

const isScopeChild = (selector: string): boolean =>
  selector.includes(":scope >");

const hasClass = (element: FakeElement, className: string): boolean =>
  element.className.split(/\s+/u).includes(className);

function findByClass(
  root: FakeElement,
  className: string,
  directChildOnly: boolean,
): FakeElement | null {
  for (const child of root.children) {
    if (hasClass(child, className)) {
      return child;
    }
    if (directChildOnly) {
      continue;
    }
    const inner = findByClass(child, className, false);
    if (inner) {
      return inner;
    }
  }
  return null;
}

function collectByClass(
  root: FakeElement,
  className: string,
  out: FakeElement[],
  directChildOnly: boolean,
): void {
  for (const child of root.children) {
    if (hasClass(child, className)) {
      out.push(child);
    }
    if (!directChildOnly) {
      collectByClass(child, className, out, false);
    }
  }
}

const fakeDocument = {
  createElement(tagName: string): FakeElement {
    return new FakeElement(tagName);
  },
  createTextNode(text: string): FakeElement {
    const node = new FakeElement("#text");
    node.textContent = text;
    return node;
  },
};

class FakeIntersectionObserver {
  observe(): void {}
  unobserve(): void {}
  disconnect(): void {}
}

class FakeCustomEvent<T> {
  readonly bubbles: boolean;
  readonly cancelable: boolean;
  readonly detail: T | null;
  readonly type: string;

  constructor(type: string, init: CustomEventInit<T> = {}) {
    this.type = type;
    this.detail = init.detail ?? null;
    this.bubbles = init.bubbles ?? false;
    this.cancelable = init.cancelable ?? false;
  }
}

const originalGlobalDescriptors = new Map<
  string,
  PropertyDescriptor | undefined
>();

function setGlobal(name: string, value: unknown): void {
  if (!originalGlobalDescriptors.has(name)) {
    originalGlobalDescriptors.set(
      name,
      Object.getOwnPropertyDescriptor(globalThis, name),
    );
  }
  Object.defineProperty(globalThis, name, {
    configurable: true,
    value,
    writable: true,
  });
}

function restoreGlobals(): void {
  for (const [name, descriptor] of originalGlobalDescriptors) {
    if (descriptor) {
      Object.defineProperty(globalThis, name, descriptor);
    } else {
      Reflect.deleteProperty(globalThis, name);
    }
  }
  originalGlobalDescriptors.clear();
}

const watermarkByHeaderRId = new Map<string, Watermark>([
  ["h1", { kind: "text", text: "DRAFT" }],
]);

function makePages(firstPageHeaderRId: string): Page[] {
  return Array.from({ length: 8 }, (_unused, index) =>
    makePage(index + 1, index === 0 ? firstPageHeaderRId : "h1"),
  );
}

function makePage(number: number, headerRId: string): Page {
  return {
    number,
    logicalNumber: number,
    sectionPageNumber: number,
    fragments: [],
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    size: { w: 816, h: 1056 },
    headerFooterRefs: { headerDefault: headerRId },
  };
}

const fieldRun: FieldRun = {
  kind: "field",
  fieldType: "OTHER",
  instruction: "PAGEREF _Target",
  fallback: "?",
  pmStart: 10,
  pmEnd: 11,
};

const fieldParagraph: ParagraphBlock = {
  kind: "paragraph",
  id: "field-paragraph",
  runs: [fieldRun],
};

const fieldLine: MeasuredLine = {
  fromRun: 0,
  fromChar: 0,
  toRun: 0,
  toChar: 1,
  width: 10,
  ascent: 8,
  descent: 2,
  lineHeight: 12,
};

/** The field's line as measured with `text`, which every painter draws. */
const fieldMeasureShowing = (text: string): ParagraphMeasure => ({
  kind: "paragraph",
  lines: [{ ...fieldLine, fieldText: new Map([[0, { type: "fixed", text }]]) }],
  totalHeight: 12,
});

const fieldFragment: ParagraphFragment = {
  kind: "paragraph",
  blockId: "field-paragraph",
  x: 72,
  y: 72,
  width: 600,
  height: 12,
  fromLine: 0,
  toLine: 1,
};

const fieldBlockLookupShowing = (text: string): BlockLookup =>
  new Map([
    [
      "field-paragraph",
      { block: fieldParagraph, measure: fieldMeasureShowing(text) },
    ],
  ]);

const fieldHeaderContentShowing = (text: string): HeaderFooterContent => ({
  blocks: [fieldParagraph],
  measures: [fieldMeasureShowing(text)],
  height: 24,
  textSig: `field-header-${text}`,
});

function makeFieldPages(): Page[] {
  return Array.from({ length: 8 }, (_unused, index) => ({
    number: index + 1,
    logicalNumber: index + 1,
    sectionPageNumber: index + 1,
    fragments: index === 0 ? [fieldFragment] : [],
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    size: { w: 816, h: 1056 },
  }));
}

function makeEmptyPages(): Page[] {
  return Array.from({ length: 8 }, (_unused, index) => ({
    number: index + 1,
    logicalNumber: index + 1,
    sectionPageNumber: index + 1,
    fragments: [],
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    size: { w: 816, h: 1056 },
  }));
}

describe("renderPages watermark overlays", () => {
  beforeEach(() => {
    setGlobal("HTMLElement", FakeElement);
    setGlobal("IntersectionObserver", FakeIntersectionObserver);
    setGlobal("CustomEvent", FakeCustomEvent);
    setGlobal("window", { innerHeight: 900 });
  });

  afterEach(() => {
    restoreGlobals();
  });

  function virtualHost() {
    const container = fakeDocument.createElement("div");
    // SAFETY: this test double implements the DOM calls the page painter uses.
    const host = container as unknown as HTMLElement;
    const options = { document: fakeDocument as unknown as Document };
    return { container, host, options };
  }

  test("new and appended shells follow portrait and landscape sections in order", () => {
    const { container, host, options } = virtualHost();
    const pages = makePages("h1");
    const landscape = { ...makePage(9, "h1"), size: { w: 1056, h: 816 } };
    renderPages([...pages, landscape, makePage(10, "h1")], host, options);
    renderPages(
      [...pages, landscape, makePage(10, "h1"), { ...landscape, number: 11 }],
      host,
      options,
    );
    expect(
      container.children
        .slice(-4)
        .map(({ style, dataset }) => [
          style["width"],
          style["height"],
          dataset["pageNumber"],
          dataset["pageIndex"],
        ]),
    ).toEqual([
      ["816px", "1056px", "8", "7"],
      ["1056px", "816px", "9", "8"],
      ["816px", "1056px", "10", "9"],
      ["1056px", "816px", "11", "10"],
    ]);
  });

  test("unpainted shells retain styles until geometry or paint options change", () => {
    const { container, host, options } = virtualHost();
    renderPages(makePages("h1"), host, options);
    const shell = container.children.at(-1);
    if (!shell) throw new TypeError("expected last page shell");
    const writes: string[] = [];
    shell.style = new Proxy(shell.style, {
      set: (target, key, value) => {
        writes.push(String(key));
        return Reflect.set(target, key, value);
      },
    });
    renderPages(makePages("h1"), host, options);
    expect(writes).toEqual([]);

    const pages = makePages("h1");
    const last = pages.at(-1);
    if (!last) throw new TypeError("expected last page");
    last.size = { w: 1056, h: 816 };
    renderPages(pages, host, options);
    expect(shell.style["width"]).toBe("1056px");
    expect(shell.style["height"]).toBe("816px");
    renderPages(pages, host, { ...options, backgroundColor: "ivory" });
    expect(container.children.at(-1)?.style["backgroundColor"]).toBe("ivory");
    renderPages(pages, host, { ...options, showMarginGuides: true });
    const guide = ":scope > .layout-page-margin-guide";
    expect(container.children.at(-1)?.querySelector(guide)).toBeTruthy();
    renderPages(pages, host, options);
    expect(container.children.at(-1)?.querySelector(guide)).toBeNull();
  });

  test("removes a stale per-header watermark during an incremental rerender", () => {
    const { container, host, options } = virtualHost();
    const watermarked = { ...options, watermarkByHeaderRId };

    renderPages(makePages("h1"), host, watermarked);
    const firstShell = container.children.at(0);
    if (!firstShell) {
      throw new TypeError("expected first page shell");
    }
    expect(
      firstShell.querySelector(":scope > .layout-page-watermark")?.textContent,
    ).toBe("DRAFT");

    renderPages(makePages("h2"), host, watermarked);

    expect(container.children.at(0)).toBe(firstShell);
    expect(
      firstShell.querySelector(":scope > .layout-page-watermark"),
    ).toBeNull();
  });

  test("an incremental rerender puts a new watermark under the header and footer", () => {
    const container = fakeDocument.createElement("div");
    const options = {
      document: fakeDocument as unknown as Document,
      watermarkByHeaderRId,
    };

    renderPages(makePages("h2"), container as unknown as HTMLElement, options);
    const firstShell = container.children.at(0);
    if (!firstShell) {
      throw new TypeError("expected first page shell");
    }
    renderPages(makePages("h1"), container as unknown as HTMLElement, options);

    expect(container.children.at(0)).toBe(firstShell);
    const indexOfClass = (className: string): number =>
      firstShell.children.findIndex((child) =>
        child.className.split(" ").includes(className),
      );
    const watermark = indexOfClass("layout-page-watermark");
    expect(watermark).toBeGreaterThanOrEqual(0);
    expect(watermark).toBeLessThan(indexOfClass("layout-page-header"));
    expect(indexOfClass("layout-page-footer")).toBeLessThan(
      indexOfClass("layout-page-content"),
    );
  });

  test("repaints rendered pages when a line's measured field text changes", () => {
    const container = fakeDocument.createElement("div");
    const pages = makeFieldPages();
    const document = fakeDocument as unknown as Document;

    renderPages(pages, container as unknown as HTMLElement, {
      blockLookup: fieldBlockLookupShowing("2"),
      document,
    });
    const firstShell = container.children.at(0);
    if (!firstShell) {
      throw new TypeError("expected first page shell");
    }
    expect(firstShell.textContent).toBe("2");

    renderPages(pages, container as unknown as HTMLElement, {
      blockLookup: fieldBlockLookupShowing("4"),
      document,
    });

    expect(container.children.at(0)).toBe(firstShell);
    expect(firstShell.textContent).toBe("4");
  });

  test("repaints rendered headers when their measured field text changes", () => {
    const container = fakeDocument.createElement("div");
    const pages = makeEmptyPages();
    const document = fakeDocument as unknown as Document;

    renderPages(pages, container as unknown as HTMLElement, {
      document,
      headerContent: fieldHeaderContentShowing("2"),
    });
    expect(container.children.at(0)?.textContent).toBe("2");

    // A header's content is part of every page, so new text rebuilds them.
    renderPages(pages, container as unknown as HTMLElement, {
      document,
      headerContent: fieldHeaderContentShowing("4"),
    });

    expect(container.children.at(0)?.textContent).toBe("4");
  });

  test("a full rebuild preserves a foreign overlay child and keeps it above the pages", () => {
    const container = fakeDocument.createElement("div");
    // A host (e.g. React via createPortal) puts an overlay layer — the HF
    // caret/selection — into the same container the painter owns. The
    // full-rebuild clear must not wipe it; `innerHTML = ""` did, throwing
    // `removeChild: not a child` when React next reconciled the portal.
    const overlay = fakeDocument.createElement("div");
    overlay.className = "hf-overlay";
    container.append(overlay);

    renderPages(makePages("h1"), container as unknown as HTMLElement, {
      document: fakeDocument as unknown as Document,
    });

    expect(container.children.includes(overlay)).toBe(true);
    // Pages were painted, and the overlay stays last (above them).
    expect(container.children.length).toBeGreaterThan(1);
    expect(container.children.at(-1)).toBe(overlay);
    expect(container.children.at(0)).not.toBe(overlay);
  });
});

const headingBox: TextBoxBlock = {
  kind: "textBox",
  id: "heading-box",
  width: 200,
  height: 60,
  margins: { top: 0, bottom: 0, left: 0, right: 0 },
  content: [
    {
      kind: "paragraph",
      id: "heading",
      runs: [{ kind: "text", text: "Alpha beta gamma delta", bold: true }],
    },
  ],
};

const headingBoxFragment: TextBoxFragment = {
  kind: "textBox",
  blockId: "heading-box",
  x: 72,
  y: 72,
  width: 200,
  height: 60,
};

function makeHeadingPages(): Page[] {
  return Array.from({ length: 8 }, (_unused, index) => ({
    number: index + 1,
    logicalNumber: index + 1,
    sectionPageNumber: index + 1,
    fragments: index === 0 ? [headingBoxFragment] : [],
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    size: { w: 816, h: 1056 },
  }));
}

/**
 * The heading measured twice: first while its face is still loading, so the
 * canvas answers with a wider fallback face, then after the face has loaded
 * and the caches were dropped, as a relayout on a font load does.
 */
function measureHeadingAcrossFontLoad(): {
  beforeLoad: TextBoxMeasure;
  afterLoad: TextBoxMeasure;
} {
  let faceLoaded = false;
  const measured: { beforeLoad?: TextBoxMeasure; afterLoad?: TextBoxMeasure } =
    {};
  withFakeTextMeasure(
    () => {
      measured.beforeLoad = measureTextBoxBlock(headingBox, NO_FIELD_VALUES);
      faceLoaded = true;
      clearAllCaches();
      measured.afterLoad = measureTextBoxBlock(headingBox, NO_FIELD_VALUES);
    },
    { charWidth: () => (faceLoaded ? 6 : 10) },
  );
  const { beforeLoad, afterLoad } = measured;
  if (!beforeLoad || !afterLoad) {
    throw new TypeError("expected the heading to be measured");
  }
  return { beforeLoad, afterLoad };
}

const headingLookup = (measure: TextBoxMeasure): BlockLookup =>
  new Map([["heading-box", { block: headingBox, measure }]]);

describe("renderPages repaint after a font load", () => {
  beforeEach(() => {
    setGlobal("HTMLElement", FakeElement);
    setGlobal("IntersectionObserver", FakeIntersectionObserver);
    setGlobal("CustomEvent", FakeCustomEvent);
    setGlobal("window", { innerHeight: 900 });
  });

  afterEach(() => {
    restoreGlobals();
  });

  test("repaints a fixed-size text box whose lines rebreak once its face loads", () => {
    const { beforeLoad, afterLoad } = measureHeadingAcrossFontLoad();
    const paintedLines = (measure: TextBoxMeasure): number =>
      measure.innerMeasures.reduce(
        (lines, inner) =>
          lines + (inner.kind === "paragraph" ? inner.lines.length : 0),
        0,
      );
    // The fallback face is wider, so the heading wraps; the loaded face fits it.
    expect(paintedLines(beforeLoad)).toBe(2);
    expect(paintedLines(afterLoad)).toBe(1);

    const container = fakeDocument.createElement("div");
    const pages = makeHeadingPages();
    renderPages(pages, container as unknown as HTMLElement, {
      blockLookup: headingLookup(beforeLoad),
      document: fakeDocument as unknown as Document,
    });
    const firstShell = container.children.at(0);
    if (!firstShell) {
      throw new TypeError("expected first page shell");
    }
    const lineCount = (): number | undefined =>
      firstShell
        .querySelector(`.${TEXTBOX_CLASS_NAMES.textBox}`)
        ?.querySelectorAll(`.${PARAGRAPH_CLASS_NAMES.line}`).length;
    expect(lineCount()).toBe(2);

    renderPages(pages, container as unknown as HTMLElement, {
      blockLookup: headingLookup(afterLoad),
      document: fakeDocument as unknown as Document,
    });

    expect(container.children.at(0)).toBe(firstShell);
    expect(lineCount()).toBe(1);
  });
});
