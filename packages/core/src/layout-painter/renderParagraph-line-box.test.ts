import { describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import type {
  MeasuredLine,
  ParagraphBlock,
  TextRun,
} from "../layout-engine/types";
import { CHARACTER_FILL_BAND_ATTRIBUTE } from "./characterFillBand";
import { renderLine } from "./renderParagraph";

function createFakeStyle(): Record<string, string> {
  const store: Record<string, string> = {};
  return new Proxy(store, {
    get(target, prop: string) {
      if (prop === "setProperty") {
        return (key: string, value: string) => {
          target[key] = value;
        };
      }
      return target[prop];
    },
    set(target, prop: string, value: string) {
      target[prop] = value;
      return true;
    },
  }) as unknown as Record<string, string>;
}

class FakeElement {
  className = "";
  dataset: Record<string, string> = {};
  style: Record<string, string> = createFakeStyle();
  children: FakeElement[] = [];
  textContent = "";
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
    return {
      font: "",
      measureText(text: string) {
        return { width: text.length * 7 };
      },
    };
  }
}

const fakeDocument = {
  createElement(tagName: string): FakeElement {
    return new FakeElement(tagName);
  },
} as unknown as Document;

function findTabEl(lineEl: FakeElement): FakeElement | undefined {
  return lineEl.children.find((child) =>
    child.className.includes("layout-run-tab"),
  );
}

function findTabEls(lineEl: FakeElement): FakeElement[] {
  return lineEl.children.filter((child) =>
    child.className.includes("layout-run-tab"),
  );
}

describe("renderLine box model", () => {
  test("fixed and minimum spacing place text on its baseline without moving the next line", () => {
    withFakeTextMeasure(() => {
      for (const fontFamily of ["Calibri", "Times New Roman"]) {
        const sample = (
          spacing?: NonNullable<ParagraphBlock["attrs"]>["spacing"],
        ) => {
          const block: ParagraphBlock = {
            kind: "paragraph",
            id: "spacing",
            runs: [
              { kind: "text", text: "One line", fontSize: 11, fontFamily },
            ],
            ...(spacing ? { attrs: { spacing } } : {}),
          };
          const line = measureParagraph(block, 400, {
            fieldValues: NO_FIELD_VALUES,
          }).lines.at(0);
          if (!line) throw new TypeError("Missing measured line");
          const el = renderLine(block, line, undefined, fakeDocument);
          const cssCenter = (line.lineHeight + line.ascent - line.descent) / 2;
          const relativeTop = Number.parseFloat(el.style.top || "0");
          expect(el.style.height).toBe(`${line.lineHeight}px`);
          return {
            baseline: cssCenter + relativeTop,
            lineHeight: line.lineHeight,
          };
        };
        const natural = sample();
        for (const [line, expected] of [
          [12, 9.6],
          [24, 19.2],
          [40, 32],
        ] as const) {
          const fixed = sample({ lineRule: "exact", lineUnit: "px", line });
          expect(fixed.lineHeight).toBeCloseTo(line);
          expect(fixed.baseline).toBeCloseTo(expected);
          const minimum = sample({ lineRule: "atLeast", lineUnit: "px", line });
          const legacy = sample({
            lineRule: "exact",
            lineUnit: "px",
            line,
            preserveExactBaseline: true,
          });
          expect(legacy.baseline).toBeCloseTo(Math.min(line, natural.baseline));
          expect(legacy.lineHeight).toBe(line);
          const height = Math.max(line, natural.lineHeight);
          expect(minimum.lineHeight).toBeCloseTo(height);
          expect(minimum.baseline).toBeCloseTo(
            natural.baseline + height - natural.lineHeight,
          );
        }
      }
    });
  });

  test("does not create a text measurer for an ordinary unscaled line", () => {
    let canvasCreations = 0;
    const countingDocument = {
      createElement(tagName: string): FakeElement {
        if (tagName === "canvas") {
          canvasCreations += 1;
        }
        return new FakeElement(tagName);
      },
    } as unknown as Document;
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "unscaled-line",
      runs: [{ kind: "text", text: "No tabs or scaling" }],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "No tabs or scaling".length,
      width: 112,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, countingDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;

    expect(lineEl.children.at(0)?.textContent).toBe("No tabs or scaling");
    expect(canvasCreations).toBe(0);
  });

  test("measures a horizontally scaled run to reserve its painted advance", () => {
    let canvasCreations = 0;
    const countingDocument = {
      createElement(tagName: string): FakeElement {
        if (tagName === "canvas") {
          canvasCreations += 1;
        }
        return new FakeElement(tagName);
      },
    } as unknown as Document;
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "scaled-line",
      runs: [{ kind: "text", text: "scaled", horizontalScale: 50 }],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "scaled".length,
      width: 21,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, countingDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;

    expect(lineEl.children.at(0)?.style["width"]).toBe("21px");
    expect(canvasCreations).toBe(1);
  });

  test("paints no-break hyphens without changing document positions", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "no-break-hyphen",
      runs: [
        { kind: "text", text: "non\u2011breaking", pmStart: 10, pmEnd: 22 },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "non\u2011breaking".length,
      width: 84,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 84,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const text = lineEl.children.at(0);

    expect(text?.textContent).toBe("non-breaking");
    expect(text?.dataset["pmStart"]).toBe("10");
    expect(text?.dataset["pmEnd"]).toBe("22");
  });

  test("paints a discretionary hyphen without assigning it a document position", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "discretionary-hyphen",
      runs: [
        {
          kind: "text",
          text: "hyphenation",
          pmStart: 10,
          pmEnd: 21,
          bold: true,
        },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 6,
      width: 49,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
      discretionaryHyphen: { runIndex: 0 },
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 49,
      isLastLine: false,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [text, hyphen] = lineEl.children;

    expect(text?.textContent).toBe("hyphen");
    expect(text?.dataset["pmStart"]).toBe("10");
    expect(text?.dataset["pmEnd"]).toBe("16");
    expect(hyphen?.textContent).toBe("-");
    expect(hyphen?.dataset["discretionaryHyphen"]).toBe("true");
    expect(hyphen?.dataset["pmStart"]).toBeUndefined();
    expect(hyphen?.dataset["pmEnd"]).toBeUndefined();
    expect(hyphen?.style["fontWeight"]).toBe("700");
  });

  test("paints pair kerning only when the authored threshold is met", () => {
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 4,
      width: 28,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };
    const render = (kerningMinPt?: number) =>
      renderLine(
        {
          kind: "paragraph",
          id: "kerning",
          runs: [
            {
              kind: "text",
              text: "AVAV",
              fontSize: 11,
              ...(kerningMinPt !== undefined ? { kerningMinPt } : {}),
            },
          ],
        },
        line,
        undefined,
        fakeDocument,
        {
          availableWidth: 360,
          isLastLine: true,
          isFirstLine: true,
          finalLineStretches: false,
          leftIndentPx: 0,
        },
      ) as unknown as FakeElement;

    expect(render().children.at(0)?.style["fontKerning"]).toBe("none");
    expect(render(12).children.at(0)?.style["fontKerning"]).toBe("none");
    expect(render(10).children.at(0)?.style["fontKerning"]).toBe("normal");
  });

  test("uses content-box and visible overflow so highlighted text is not clipped", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "highlighted-placeholder",
      runs: [
        {
          kind: "text",
          text: "COMPANY NAME",
          highlight: "yellow",
        },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "COMPANY NAME".length,
      width: 100,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 288,
    }) as unknown as FakeElement;

    expect(lineEl.style["boxSizing"]).toBe("content-box");
    expect(lineEl.style["overflow"]).toBe("visible");
  });

  test("collapses paintless trailing spaces without losing their document positions", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "right-aligned-reference",
      runs: [{ kind: "text", text: "Reference   ", pmStart: 10, pmEnd: 22 }],
      attrs: { alignment: "right" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "Reference   ".length,
      width: 63,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, "right", fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [text, spaces] = lineEl.children;

    expect(text?.textContent).toBe("Reference");
    expect(text?.dataset["pmStart"]).toBe("10");
    expect(text?.dataset["pmEnd"]).toBe("19");
    expect(spaces?.textContent).toBe("   ");
    expect(spaces?.dataset["pmStart"]).toBe("19");
    expect(spaces?.dataset["pmEnd"]).toBe("22");
    expect(spaces?.dataset["collapsedTrailingSpaces"]).toBe("true");
    expect(Number(spaces?.dataset["collapsedSpaceAdvance"])).toBeGreaterThan(0);
    expect(spaces?.style["fontSize"]).toBe("0");
  });

  test("collapses trailing spaces split across authored runs", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "split-trailing-spaces",
      runs: [
        { kind: "text", text: "Reference", pmStart: 10, pmEnd: 19 },
        { kind: "text", text: " ", pmStart: 19, pmEnd: 20 },
        { kind: "text", text: "  ", pmStart: 20, pmEnd: 22 },
      ],
      attrs: { alignment: "right" },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 2,
      toChar: 2,
      width: 63,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, "right", fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;

    expect(lineEl.children.map((child) => child.textContent)).toEqual([
      "Reference",
      " ",
      "  ",
    ]);
    expect(lineEl.children.map((child) => child.style["fontSize"])).toEqual([
      undefined,
      "0",
      "0",
    ]);
  });

  test("stops underline, strikethrough, highlight, and character shading at trailing ASCII spaces", () => {
    const cases: Array<{
      name: string;
      run: Partial<TextRun>;
      isLastLine: boolean;
      checkUnformatted: (el: FakeElement | undefined) => void;
    }> = [
      {
        name: "underline at paragraph end",
        run: { underline: true },
        isLastLine: true,
        checkUnformatted: (el) => {
          expect(el?.style["textDecorationLine"]).toBeUndefined();
          expect(el?.style["boxShadow"]).toBeUndefined();
        },
      },
      {
        name: "strikethrough on wrapped line",
        run: { strike: true },
        isLastLine: false,
        checkUnformatted: (el) => {
          expect(el?.style["textDecorationLine"]).toBeUndefined();
        },
      },
      {
        name: "highlight on wrapped line",
        run: { highlight: "#FFFF00" },
        isLastLine: false,
        checkUnformatted: (el) => {
          expect(el?.style["backgroundColor"]).toBeUndefined();
        },
      },
      {
        name: "character shading at paragraph end",
        run: { shading: "#D9EAD3" },
        isLastLine: true,
        checkUnformatted: (el) => {
          expect(el?.style["backgroundColor"]).toBeUndefined();
        },
      },
    ];

    for (const testCase of cases) {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: `trailing-formatted-${testCase.name}`,
        runs: [
          {
            kind: "text",
            text: "Signature   ",
            pmStart: 10,
            pmEnd: 22,
            ...testCase.run,
          },
        ],
        attrs: { alignment: "right" },
      };
      const line: MeasuredLine = {
        fromRun: 0,
        fromChar: 0,
        toRun: 0,
        toChar: "Signature   ".length,
        width: 84,
        ascent: 12,
        descent: 3,
        lineHeight: 15,
      };

      const lineEl = renderLine(block, line, "right", fakeDocument, {
        availableWidth: 360,
        isLastLine: testCase.isLastLine,
        isFirstLine: true,
        finalLineStretches: false,
        leftIndentPx: 0,
      }) as unknown as FakeElement;
      const [text, spaces] = lineEl.children;

      expect(lineEl.children).toHaveLength(2);
      expect(text?.textContent).toBe("Signature");
      expect(text?.dataset["pmStart"]).toBe("10");
      expect(text?.dataset["pmEnd"]).toBe("19");
      expect(spaces?.textContent).toBe("   ");
      expect(spaces?.dataset["pmStart"]).toBe("19");
      expect(spaces?.dataset["pmEnd"]).toBe("22");
      expect(spaces?.dataset["collapsedTrailingSpaces"]).toBe("true");
      expect(Number(spaces?.dataset["collapsedSpaceAdvance"])).toBeGreaterThan(
        0,
      );
      expect(spaces?.style["fontSize"]).toBe("0");
      testCase.checkUnformatted(spaces);
    }
  });

  test("keeps trailing ideographic space U+3000 underlined while collapsing trailing ASCII spaces", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "trailing-ideographic-space",
      runs: [
        {
          kind: "text",
          text: "Item\u3000  ",
          underline: { style: "single" },
          pmStart: 1,
          pmEnd: 8,
        },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "Item\u3000  ".length,
      width: 60,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [visible, asciiSpaces] = lineEl.children;

    expect(visible?.textContent).toBe("Item\u3000");
    expect(visible?.style["textDecorationLine"]).toBe("underline");
    expect(asciiSpaces?.textContent).toBe("  ");
    expect(asciiSpaces?.dataset["collapsedTrailingSpaces"]).toBe("true");
    expect(asciiSpaces?.style["textDecorationLine"]).toBeUndefined();
  });

  test("collapses ordinary spaces at the start of a soft-wrapped line", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "soft-wrapped-leading-spaces",
      runs: [
        { kind: "text", text: "alpha   Reference", pmStart: 10, pmEnd: 27 },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: "alpha".length,
      toRun: 0,
      toChar: "alpha   Reference".length,
      width: 63,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [spaces, text] = lineEl.children;

    expect(spaces?.textContent).toBe("   ");
    expect(spaces?.dataset["pmStart"]).toBe("15");
    expect(spaces?.dataset["pmEnd"]).toBe("18");
    expect(spaces?.dataset["collapsedLeadingSpaces"]).toBe("true");
    expect(spaces?.style["fontSize"]).toBe("0");
    expect(spaces?.style["letterSpacing"]).toBe("0");
    expect(spaces?.style["wordSpacing"]).toBe("0");
    expect(text?.textContent).toBe("Reference");
    expect(text?.dataset["pmStart"]).toBe("18");
    expect(text?.dataset["pmEnd"]).toBe("27");
  });

  test("keeps authored paragraph-leading spaces paintable", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "authored-leading-spaces",
      runs: [{ kind: "text", text: "   Reference" }],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: "   Reference".length,
      width: 84,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [text] = lineEl.children;

    expect(lineEl.children).toHaveLength(1);
    expect(text?.textContent).toBe("   Reference");
    expect(text?.dataset["collapsedLeadingSpaces"]).toBeUndefined();
    expect(text?.style["fontSize"]).toBeUndefined();
  });

  test("keeps spaces after a manual line break paintable", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "manual-break-leading-spaces",
      runs: [{ kind: "lineBreak" }, { kind: "text", text: "   Reference" }],
    };
    const line: MeasuredLine = {
      fromRun: 1,
      fromChar: 0,
      toRun: 1,
      toChar: "   Reference".length,
      width: 84,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const [text] = lineEl.children;

    expect(lineEl.children).toHaveLength(1);
    expect(text?.textContent).toBe("   Reference");
    expect(text?.dataset["collapsedLeadingSpaces"]).toBeUndefined();
    expect(text?.style["fontSize"]).toBeUndefined();
  });

  test("paints underlined tabs inside the line box without a text underline mark", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "signature-line",
      runs: [
        { kind: "text", text: "By:" },
        { kind: "tab", underline: { style: "single" } },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 1,
      toChar: 1,
      width: 200,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;

    const tabEl = findTabEl(lineEl);
    expect(tabEl).toBeDefined();
    expect(tabEl?.style["boxShadow"]).toBe("inset 0 -1px 0 currentColor");
    expect(tabEl?.style["borderBottom"]).toBeUndefined();
    expect(tabEl?.style["textDecorationLine"]).toBe("");
  });

  test("paints consecutive tabs on the document default grid", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "authored-default-tabs",
      runs: [
        { kind: "text", text: "1234567" },
        { kind: "tab" },
        { kind: "tab" },
        { kind: "text", text: "x" },
      ],
      attrs: { defaultTabStopTwips: 600 },
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 3,
      toChar: 1,
      width: 127,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 200,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;

    const tabs = findTabEls(lineEl);
    expect(tabs).toHaveLength(2);
    expect(tabs[0]?.style["width"]).toBe("31px");
    expect(tabs[1]?.style["width"]).toBe("40px");
  });

  test("does not underline raised footnote reference markers", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "footnote-marker",
      runs: [
        {
          kind: "text",
          text: "9",
          footnoteRefId: 9,
          superscript: true,
          underline: { style: "single" },
        },
        {
          kind: "text",
          text: "4",
          endnoteRefId: 4,
          superscript: true,
        },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 1,
      toChar: 1,
      width: 10,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const noteMarker = lineEl.children.at(0);

    // eigenpal/docx-editor#846: raised via a paint-only `position`/`top`
    // offset, never `vertical-align` (which would inflate the line box).
    expect(noteMarker?.style["verticalAlign"]).not.toBe("super");
    expect(noteMarker?.style["position"]).toBe("relative");
    expect(noteMarker?.style["top"]).toBe("-0.4em");
    expect(noteMarker?.style["textDecorationLine"]).toBeUndefined();
    expect(noteMarker?.dataset["noteKind"]).toBe("footnote");
    expect(noteMarker?.dataset["noteId"]).toBe("9");
    expect(lineEl.children.at(1)?.dataset).toMatchObject({
      noteKind: "endnote",
      noteId: "4",
    });
  });

  test("sizes superscript markers from the run font instead of the parent line", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "footnote-marker",
      runs: [
        {
          kind: "text",
          text: "8",
          fontFamily: "Times New Roman",
          fontSize: 10,
          superscript: true,
        },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 10,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const noteMarker = lineEl.children.at(0);

    // eigenpal/docx-editor#846: paint-only offset, font size still derived
    // from the run (folio keeps `getRaisedRunFontSize`, not a hardcoded ratio).
    expect(noteMarker?.style["verticalAlign"]).not.toBe("super");
    expect(noteMarker?.style["position"]).toBe("relative");
    expect(noteMarker?.style["top"]).toBe("-0.4em");
    expect(noteMarker?.style["fontFamily"]).toContain("Times New Roman");
    // 10pt text raises at 6.5pt.
    expect(noteMarker?.style["fontSize"]).toBe(`${(6.5 * 96) / 72}px`);
  });

  test("renders underlined interior whitespace as a rule segment", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "underlined-space",
      runs: [
        { kind: "text", text: "  ", underline: { style: "single" } },
        { kind: "text", text: "X" },
      ],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 1,
      toChar: 1,
      width: 28,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const space = lineEl.children.at(0);

    expect(space?.style["boxShadow"]).toBe("inset 0 -1px 0 currentColor");
    expect(space?.style["borderBottom"]).toBeUndefined();
    expect(space?.style["textDecorationLine"]).toBe("");
  });

  test("keeps underlines continuous through glyph descenders and spaces", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "continuous-underline",
      runs: [{ kind: "text", text: "g y", underline: { style: "single" } }],
    };
    const line: MeasuredLine = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 3,
      width: 20,
      ascent: 12,
      descent: 3,
      lineHeight: 15,
    };

    const lineEl = renderLine(block, line, undefined, fakeDocument, {
      availableWidth: 360,
      isLastLine: true,
      isFirstLine: true,
      finalLineStretches: false,
      leftIndentPx: 0,
    }) as unknown as FakeElement;
    const textRun = lineEl.children.at(0);

    expect(textRun?.textContent).toBe("g y");
    expect(textRun?.style["textDecorationLine"]).toBe("underline");
    expect(textRun?.style["text-decoration-skip-ink"]).toBe("none");
    expect(textRun?.style["text-decoration-skip-spaces"]).toBe("none");
  });
});

test("character fills stay at the logical line origin as ink moves", () => {
  const release = acquireHarnessDom();
  try {
    for (const baselineShiftPx of [9, -3, 0]) {
      const line = renderLine(
        {
          kind: "paragraph",
          id: "marked",
          runs: [{ kind: "text", text: "A", highlight: "yellow" }],
        },
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 1,
          width: 10,
          ascent: 8,
          descent: 2,
          lineHeight: 40,
          baselineShiftPx,
          characterFillBand: { topPx: 0, heightPx: 40 },
        },
        undefined,
        document,
        {
          availableWidth: 360,
          isLastLine: true,
          isFirstLine: true,
          finalLineStretches: false,
          leftIndentPx: 0,
        },
      );
      expect(parseFloat(line.style.top || "0")).toBe(baselineShiftPx);
      expect(line.getAttribute(CHARACTER_FILL_BAND_ATTRIBUTE)).toBe(
        String(-baselineShiftPx) + ":40",
      );
    }
  } finally {
    release();
  }
});
