// eigenpal/docx-editor#868 — a justified paragraph with a first-line indent
// must justify its first line to the FULL content width. The first-line shift
// is realized purely by `text-indent`; narrowing the justify box by `firstLine`
// as well double-counted the indent, leaving the first line's right edge short
// of the right margin while body lines reached it.

import { describe, expect, test } from "bun:test";

import { DEFAULT_FIELD_CLOCK } from "../fields/fieldClock";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { clearTextWidthCache } from "../layout-engine/measure/cache";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import type {
  MeasuredLine,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
} from "../layout-engine/types";
import { renderLine, renderParagraphFragment } from "./renderParagraph";

type FakeStyle = Record<string, string | undefined> &
  Partial<
    Pick<
      CSSStyleDeclaration,
      "textAlign" | "textAlignLast" | "transform" | "width" | "wordSpacing"
    >
  >;

function createFakeStyle(): FakeStyle {
  const store: FakeStyle = {};
  return new Proxy(store, {
    get(target, prop: string) {
      if (prop === "setProperty") {
        return (key: string, value: string) => {
          target[key] = value;
        };
      }
      if (prop === "getPropertyValue") {
        return (key: string) => target[key] ?? "";
      }
      return target[prop];
    },
    set(target, prop: string, value: string) {
      target[prop] = value;
      return true;
    },
  });
}

class FakeElement {
  className = "";
  dataset: Record<string, string> = {};
  innerHTML = "";
  textContent = "";
  dir = "";
  style = createFakeStyle();
  children: FakeElement[] = [];
  classList = {
    add: (...tokens: string[]) => {
      this.className = [this.className, ...tokens].filter(Boolean).join(" ");
    },
  };
  readonly tagName: string;

  constructor(tagName: string) {
    this.tagName = tagName;
  }

  append(...children: FakeElement[]): void {
    this.children.push(...children);
  }
  prepend(...children: FakeElement[]): void {
    this.children.unshift(...children);
  }
  appendChild(child: FakeElement): FakeElement {
    this.children.push(child);
    return child;
  }
  getContext(): {
    font: string;
    measureText: (text: string) => { width: number };
  } | null {
    if (this.tagName !== "canvas") {
      return null;
    }
    return { font: "", measureText: (t: string) => ({ width: t.length * 7 }) };
  }
}

const fakeDocument = {
  createElement(tagName: string): FakeElement {
    return new FakeElement(tagName);
  },
} as unknown as Document;

function paintedVisualSpaceContraction(
  element: FakeElement,
  ancestorScale = 1,
): number {
  const transformScale = /^scaleX\(([^)]+)\)$/u
    .exec(element.style.transform ?? "")
    ?.at(1);
  const effectiveScale =
    ancestorScale * (transformScale ? Number(transformScale) : 1);
  const wordSpacing = Number.parseFloat(element.style.wordSpacing ?? "0");
  const asciiSpaces = [...element.textContent].filter(
    (character) => character === " ",
  ).length;
  let contraction = -wordSpacing * asciiSpaces * effectiveScale;
  for (const child of element.children) {
    contraction += paintedVisualSpaceContraction(child, effectiveScale);
  }
  return contraction;
}

function renderJustifiedFirstLine(
  firstLine: number,
  tracked = false,
  listMarkerTracked = false,
): {
  firstLineEl: HTMLElement;
  fragmentEl: HTMLElement;
} {
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: "p1",
    runs: [
      {
        kind: "text",
        text: "first second third fourth fifth sixth",
        ...(tracked ? { isInsertion: true } : {}),
      },
    ],
    attrs: {
      alignment: "justify",
      indent: { firstLine },
      ...(listMarkerTracked
        ? { listMarkerRevision: { kind: "ins" as const } }
        : {}),
    },
  };
  const line = (toChar: number, fromChar: number, width: number) => ({
    fromRun: 0,
    fromChar,
    toRun: 0,
    toChar,
    width,
    ascent: 10,
    descent: 3,
    lineHeight: 14,
  });
  const measure: ParagraphMeasure = {
    kind: "paragraph",
    // Two lines: the first is justified, the second is the (left-aligned) last.
    // The first line's measured capacity is 400 - 30 = 370px. The painter
    // keeps the outer line box at 400px and lets text-indent reserve those
    // 30px; the measured content itself cannot occupy the full 400px.
    lines: [line(18, 0, 370), line(36, 18, 380)],
    totalHeight: 28,
  };
  const fragment: ParagraphFragment = {
    kind: "paragraph",
    blockId: "p1",
    x: 0,
    y: 0,
    width: 400, // no left/right indent → availableWidth === 400
    height: 28,
    fromLine: 0,
    toLine: 2,
  };

  const originalDocument = globalThis.document;
  Object.defineProperty(globalThis, "document", {
    value: fakeDocument,
    configurable: true,
  });
  clearTextWidthCache();
  resetCanvasContext();
  try {
    const fragmentEl = renderParagraphFragment(
      fragment,
      block,
      measure,
      {
        fieldClock: DEFAULT_FIELD_CLOCK,
        pageNumber: 1,
        totalPages: 1,
        section: "body",
      },
      { document: fakeDocument },
    );
    return { firstLineEl: fragmentEl.children[0] as HTMLElement, fragmentEl };
  } finally {
    clearTextWidthCache();
    resetCanvasContext();
    Object.defineProperty(globalThis, "document", {
      value: originalDocument,
      configurable: true,
    });
  }
}

describe("Issue #868 — justify first line to full content width on indented paragraphs", () => {
  test("marks changed paragraph fragments for review bars", () => {
    const { fragmentEl } = renderJustifiedFirstLine(0, true);
    expect(fragmentEl.dataset["trackedChanges"]).toBe("true");
  });

  test("marks list-marker-only changes for review bars", () => {
    const { fragmentEl } = renderJustifiedFirstLine(0, false, true);
    expect(fragmentEl.dataset["trackedChanges"]).toBe("true");
  });

  test("first line justify box is the full content width, not narrowed by firstLine", () => {
    const { firstLineEl } = renderJustifiedFirstLine(30);
    // availableWidth is the full 400px content width; the first-line shift is
    // applied via text-indent, NOT by shrinking the justify box to 370px.
    expect(firstLineEl.style.width).toBe("400px");
    expect(firstLineEl.style.textIndent).toBe("30px");
    expect(firstLineEl.style.textAlign).toBe("justify");
  });

  test("overfull justified lines use negative word spacing instead of browser expansion", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-overfull",
      runs: [{ kind: "text", text: "alpha beta gamma" }],
      attrs: { alignment: "justify" },
    };
    const line = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 16,
      width: 110,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
    });

    expect(lineEl.style.width).toBe("100px");
    expect(lineEl.style.textAlign).toBe("left");
    expect(lineEl.style.textAlignLast).toBe("auto");
    expect(lineEl.style.wordSpacing).toBe("0");
    expect(
      (lineEl as unknown as FakeElement).children.at(0)?.style.wordSpacing,
    ).toBe("-5px");
  });

  test("compresses an overfull final justified line without expanding an underfull one", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-contraction",
      runs: [{ kind: "text", text: "alpha beta gamma" }],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line = (
      width: number,
      admission: "admitted" | "unadmitted",
    ): MeasuredLine => {
      const measuredLine = {
        fromRun: 0,
        fromChar: 0,
        toRun: 0,
        toChar: 16,
        width,
        ascent: 10,
        descent: 3,
        lineHeight: 14,
      } satisfies MeasuredLine;
      if (admission === "unadmitted") {
        return measuredLine;
      }
      return {
        ...measuredLine,
        justificationPaint: { type: "space-contraction", contractionPx: 2 },
      };
    };
    const options = {
      availableWidth: 100,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    };

    const overfull = renderLine(
      block,
      line(102, "admitted"),
      "justify",
      fakeDocument,
      options,
    );
    const unadmitted = renderLine(
      block,
      line(103, "unadmitted"),
      "justify",
      fakeDocument,
      options,
    );
    const underfull = renderLine(
      block,
      line(90, "admitted"),
      "justify",
      fakeDocument,
      options,
    );

    expect(overfull.style.width).toBe("100px");
    expect(overfull.style.wordSpacing).toBe("0");
    expect(
      (overfull as unknown as FakeElement).children.at(0)?.style.wordSpacing,
    ).toBe("-1px");
    expect(unadmitted.style.width).toBeUndefined();
    expect(unadmitted.style.wordSpacing).toBeUndefined();
    expect(underfull.style.width).toBeUndefined();
    expect(underfull.style.wordSpacing).toBeUndefined();
  });

  test("contracts only measured ASCII spaces when the final line also contains NBSP", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-fixed-space",
      runs: [{ kind: "text", text: "alpha beta\u00a0gamma" }],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 16,
      width: 102,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 2 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    });

    expect(lineEl.style.wordSpacing).toBe("0");
    const paintedRun = (lineEl as unknown as FakeElement).children.at(0);
    expect(paintedRun?.children.at(0)?.style.wordSpacing).toBe("-2px");
    expect(paintedRun?.children.at(1)?.textContent).toBe("\u00a0");
    expect(paintedRun?.children.at(1)?.style.wordSpacing).toBe("0");
  });

  test("contracts beside hanging CJK punctuation without pulling the hanging glyph inward", () => {
    const text = `${"a ".repeat(50)}bb。`;
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-cjk-hanging",
      runs: [{ kind: "text", text, language: { eastAsia: "zh-CN" } }],
      attrs: {
        alignment: "justify",
        listMarker: "1.",
        overflowPunctuation: true,
      },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: text.length,
      width: 103,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 2 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    });

    expect(lineEl.style.wordSpacing).toBe("0");
    expect(
      (lineEl as unknown as FakeElement).children.at(0)?.style.wordSpacing,
    ).toBe("-0.04px");
  });

  test("compensates final-list space contraction inside 50% scaled text", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-half-scale",
      runs: [{ kind: "text", text: "alpha beta gamma", horizontalScale: 50 }],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 16,
      width: 204,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 4 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 200,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    }) as unknown as FakeElement;

    expect(lineEl.children.at(0)?.style.wordSpacing).toBe("-4px");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(4);
  });

  test("compensates final-list space contraction through a 150% scaled field wrapper", () => {
    const fieldText = "甲 alpha beta";
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-field-one-half-scale",
      runs: [
        {
          kind: "field",
          fieldType: "OTHER",
          instruction: "REF target",
          fallback: fieldText,
          pmStart: 1,
          horizontalScale: 150,
          eastAsiaFontFamily: "Noto Sans CJK SC",
        },
      ],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 204,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 4 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 200,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
      context: {
        fieldClock: DEFAULT_FIELD_CLOCK,
        pageNumber: 1,
        totalPages: 1,
        section: "body",
        bookmarkText: new Map([["target", fieldText]]),
      },
    }) as unknown as FakeElement;
    const fieldWrapper = lineEl.children.at(0);
    const latinSegment = fieldWrapper?.children.at(1);

    expect(fieldWrapper?.style.transform).toBe("scaleX(1.5)");
    expect(fieldWrapper?.style.width).toBe("122px");
    expect(latinSegment?.style.wordSpacing).toBe("-1.3333333333333333px");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(4);
  });

  test("allocates mixed-scale final-list contraction in visual coordinates", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-mixed-scale",
      runs: [
        { kind: "text", text: "a b", horizontalScale: 50 },
        { kind: "text", text: "c d", horizontalScale: 150 },
        { kind: "text", text: "e f" },
      ],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 3,
      width: 306,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 6 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 300,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    }) as unknown as FakeElement;

    expect(lineEl.children.map((child) => child.style.wordSpacing)).toEqual([
      "-4px",
      "-1.3333333333333333px",
      "-2px",
    ]);
    expect(lineEl.children.map((child) => child.style.width)).toEqual([
      "8.5px",
      "29.5px",
      undefined,
    ]);
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(6);
  });

  test("a scaled run before the last tab keeps its natural advance for that tab", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-scaled-tab-advance",
      runs: [
        { kind: "text", text: "a b", horizontalScale: 50 },
        { kind: "tab" },
        { kind: "text", text: "c d" },
      ],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 3,
      width: 104,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 4 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    }) as unknown as FakeElement;
    const scaledRun = lineEl.children.at(0);
    const tab = lineEl.children.find((child) =>
      child.className.includes("layout-run-tab"),
    );

    // Only the text after the last tab contracts, so the scaled run keeps its
    // natural 50% advance and the tab is resolved from there.
    expect(scaledRun?.style.width).toBe("10.5px");
    expect(tab?.style.width).toBe("37.5px");
    expect(paintedVisualSpaceContraction(lineEl.children.at(-1)!)).toBeCloseTo(
      4,
    );
  });

  test("excludes zero-scale spaces from final-list contraction", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-zero-scale",
      runs: [
        { kind: "text", text: "a b", horizontalScale: 0 },
        { kind: "text", text: "c d" },
        {
          kind: "field",
          fieldType: "OTHER",
          fallback: "甲 e f",
          eastAsiaFontFamily: "Noto Sans CJK SC",
          horizontalScale: 0,
        },
      ],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 1,
      width: 204,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 4 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 200,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
      context: {
        fieldClock: DEFAULT_FIELD_CLOCK,
        pageNumber: 1,
        totalPages: 1,
        section: "body",
      },
    }) as unknown as FakeElement;

    expect(lineEl.children.at(0)?.style.transform).toBe("scaleX(0)");
    expect(lineEl.children.at(0)?.style.wordSpacing).toBeUndefined();
    expect(lineEl.children.at(1)?.style.wordSpacing).toBe("-4px");
    expect(lineEl.children.at(2)?.style.transform).toBe("scaleX(0)");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(4);
  });

  test("keeps MathML whitespace neutral while final text opts into contraction", () => {
    const finalText = " alpha beta";
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-final-line-math-neutral-spacing",
      runs: [
        {
          kind: "math",
          display: "inline",
          ommlXml:
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>m n\u00a0o\u2003p</m:t></m:r></m:oMath>',
          plainText: "m n\u00a0o\u2003p",
        },
        { kind: "text", text: finalText },
      ],
      attrs: { alignment: "justify", listMarker: "1." },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 1,
      toChar: finalText.length,
      width: 102,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
      justificationPaint: { type: "space-contraction", contractionPx: 2 },
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
    });
    const children = (lineEl as unknown as FakeElement).children;

    expect(lineEl.style.wordSpacing).toBe("0");
    expect(children.at(0)?.style.wordSpacing).not.toBe("-1px");
    expect(children.at(1)?.style.wordSpacing).toBe("-1px");
  });

  test("counts resolved field text when compressing an overfull line", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-resolved-field-spaces",
      runs: [
        {
          kind: "field",
          fieldType: "OTHER",
          instruction: "REF target",
          fallback: "fallback",
          pmStart: 1,
        },
      ],
      attrs: { alignment: "justify" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 110,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
      context: {
        fieldClock: DEFAULT_FIELD_CLOCK,
        pageNumber: 1,
        totalPages: 1,
        section: "body",
        bookmarkText: new Map([["target", "alpha beta gamma"]]),
      },
    });

    expect(lineEl.style.wordSpacing).toBe("0");
    expect(
      (lineEl as unknown as FakeElement).children.at(0)?.style.wordSpacing,
    ).toBe("-5px");
  });

  test("does not treat native math spaces as compressible line spaces", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-native-math-spaces",
      runs: [
        {
          kind: "math",
          display: "inline",
          ommlXml:
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a b</m:t></m:r></m:oMath>',
          plainText: "a b",
        },
      ],
      attrs: { alignment: "justify" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 110,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
    });

    expect(lineEl.style.wordSpacing).toBeUndefined();
  });

  test("underfull justified tab lines distribute their remaining width explicitly", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-underfull-tab",
      runs: [
        { kind: "text", text: "6.3.2" },
        { kind: "tab" },
        { kind: "text", text: "alpha beta" },
      ],
      attrs: { alignment: "justify" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 10,
      width: 80,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
    }) as unknown as FakeElement;

    expect(lineEl.style.width).toBe("100px");
    expect(lineEl.style.textAlign).toBe("left");
    expect(lineEl.style.textAlignLast).toBe("auto");
    expect(lineEl.style.wordSpacing).toBe("0");
    // The text after the tab takes the whole 20px over its one space.
    expect(lineEl.children.at(-1)?.style.wordSpacing).toBe("20px");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(-20);
  });

  test("spaces between the last tab and its text keep their natural advance", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-tab-leading-spaces",
      runs: [
        { kind: "text", text: "a b" },
        { kind: "tab" },
        { kind: "text", text: "  alpha beta gamma", pmStart: 10, pmEnd: 28 },
      ],
      attrs: { alignment: "justify" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 18,
      width: 80,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
    }) as unknown as FakeElement;
    const runOf = (text: string): FakeElement | undefined =>
      lineEl.children.find((child) => child.textContent === text);

    // The text before the tab and the spaces at the tab's stop keep their
    // spacing; the two spaces between words take the whole 20px.
    expect(runOf("a b")?.style.wordSpacing).toBeUndefined();
    expect(runOf("  ")?.style.wordSpacing).toBeUndefined();
    expect(runOf("  ")?.dataset["pmEnd"]).toBe("12");
    expect(runOf("alpha beta gamma")?.style.wordSpacing).toBe("10px");
    expect(runOf("alpha beta gamma")?.dataset["pmStart"]).toBe("12");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(-20);
  });

  test("text an end stop places on a line a break closes keeps its spacing", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-end-stop-break",
      runs: [
        { kind: "text", text: "a b" },
        { kind: "tab" },
        { kind: "text", text: "c d" },
        { kind: "lineBreak" },
        { kind: "text", text: "next" },
      ],
      attrs: { alignment: "justify" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 3,
      toChar: 0,
      width: 60,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
      tabStops: [{ val: "end", pos: 1200 }],
    }) as unknown as FakeElement;

    expect(lineEl.style.wordSpacing).toBe("0");
    expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(0);
  });

  test("does not distribute space into a positive first-line indent", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-first-line-tab-capacity",
      runs: [{ kind: "tab" }, { kind: "text", text: "alpha beta" }],
      attrs: { alignment: "justify", indent: { firstLine: 30 } },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 1,
      toChar: 10,
      // The measurer subtracts the 30px first-line shift from the 100px
      // paragraph width. This line already fills that complete 70px budget.
      width: 70,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
      firstLineIndentPx: 30,
    });

    // The line box stays at the full paragraph width so CSS text-indent can
    // place the first line. Explicit word spacing must use the remaining 70px
    // capacity, or it expands the text by the indent and overruns the margin.
    expect(lineEl.style.width).toBe("100px");
    expect(lineEl.style.wordSpacing).toBe("0");
    expect(lineEl.style.textAlign).toBe("left");
    expect(
      paintedVisualSpaceContraction(lineEl as unknown as FakeElement),
    ).toBeCloseTo(0);
  });

  test("includes a hanging first-line region in justified tab capacity", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-underfull-hanging-tab",
      runs: [
        { kind: "text", text: "6.3.2" },
        { kind: "tab" },
        { kind: "text", text: "alpha beta" },
      ],
      attrs: { alignment: "justify", indent: { left: 20, hanging: 20 } },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 10,
      width: 110,
      ascent: 10,
      descent: 3,
      lineHeight: 14,
    };

    const lineEl = renderLine(block, line, "justify", fakeDocument, {
      availableWidth: 100,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
      firstLineIndentPx: -20,
    });

    expect(lineEl.style.width).toBe("100px");
    expect(
      paintedVisualSpaceContraction(lineEl as unknown as FakeElement),
    ).toBeCloseTo(-10);
  });

  test("justifies a hanging-list marker line through the full right edge", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-list-justify-width",
      runs: [{ kind: "text", text: "Item text" }],
      attrs: {
        alignment: "justify",
        listMarker: "1.",
        indent: { left: 36, hanging: 36 },
      },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 9,
      width: 90,
      ascent: 10,
      descent: 2,
      lineHeight: 12,
    };

    withFakeTextMeasure(
      () => {
        const originalDocument = globalThis.document;
        Object.defineProperty(globalThis, "document", {
          value: fakeDocument,
          configurable: true,
        });
        resetCanvasContext();
        try {
          const lineEl = renderLine(block, line, "justify", fakeDocument, {
            availableWidth: 100,
            isLastLine: false,
            isFirstLine: true,
            finalLineStretches: false,
            firstLineIndentPx: -36,
            leftIndentPx: 36,
          }) as unknown as FakeElement;

          expect(lineEl.style["width"]).toBe("136px");
        } finally {
          resetCanvasContext();
          Object.defineProperty(globalThis, "document", {
            value: originalDocument,
            configurable: true,
          });
        }
      },
      { charWidth: fixedCharWidth(7) },
    );
  });

  test("does not widen a zero-left hanging-list line past the right edge", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-zero-left-list-justify-width",
      runs: [{ kind: "text", text: "Item text" }],
      attrs: {
        alignment: "justify",
        listMarker: "1.",
        indent: { left: 0, hanging: 36 },
      },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 9,
      width: 90,
      ascent: 10,
      descent: 2,
      lineHeight: 12,
    };

    withFakeTextMeasure(
      () => {
        const originalDocument = globalThis.document;
        Object.defineProperty(globalThis, "document", {
          value: fakeDocument,
          configurable: true,
        });
        resetCanvasContext();
        try {
          const lineEl = renderLine(block, line, "justify", fakeDocument, {
            availableWidth: 100,
            isLastLine: false,
            isFirstLine: true,
            finalLineStretches: false,
            firstLineIndentPx: -36,
            leftIndentPx: 0,
          }) as unknown as FakeElement;

          expect(lineEl.style["width"]).toBe("100px");
        } finally {
          resetCanvasContext();
          Object.defineProperty(globalThis, "document", {
            value: originalDocument,
            configurable: true,
          });
        }
      },
      { charWidth: fixedCharWidth(7) },
    );
  });

  test("contracts an overfull first line of a hanging list against the text room past the marker", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p-hanging-list-overfull-first-line",
      runs: [{ kind: "text", text: "alpha beta gamma delta" }],
      attrs: {
        alignment: "justify",
        listMarker: "1.",
        indent: { left: 36, hanging: 36 },
      },
    };
    // The marker and its tab fill the 36px hanging slot, so the measured
    // first line has the same 100px of text room as the body lines. The
    // admitted line overflows it by 6px across three spaces.
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 22,
      width: 106,
      ascent: 10,
      descent: 2,
      lineHeight: 12,
    };

    withFakeTextMeasure(
      () => {
        const originalDocument = globalThis.document;
        Object.defineProperty(globalThis, "document", {
          value: fakeDocument,
          configurable: true,
        });
        resetCanvasContext();
        try {
          const lineEl = renderLine(block, line, "justify", fakeDocument, {
            availableWidth: 100,
            isLastLine: false,
            isFirstLine: true,
            finalLineStretches: false,
            firstLineIndentPx: -36,
            leftIndentPx: 36,
          }) as unknown as FakeElement;

          expect(lineEl.style["width"]).toBe("136px");
          expect(lineEl.style["textAlign"]).toBe("left");
          expect(lineEl.style["wordSpacing"]).toBe("0");
          expect(paintedVisualSpaceContraction(lineEl)).toBeCloseTo(6);
        } finally {
          resetCanvasContext();
          Object.defineProperty(globalThis, "document", {
            value: originalDocument,
            configurable: true,
          });
        }
      },
      { charWidth: fixedCharWidth(7) },
    );
  });
});
