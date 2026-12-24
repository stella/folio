import { beforeAll, describe, expect, test } from "bun:test";

import type { ParagraphAttrs, ParagraphBlock, Run } from "../types";
import {
  fixedCharWidth,
  sizeProportionalCharWidth,
  smallCapsAwareCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { hashParagraphBlock } from "./cache";
import { preloadHyphenationDictionaries } from "./hyphenationPreload";
import {
  defaultLineBreakProvider,
  resetLineBreakProvider,
  setLineBreakProvider,
} from "./lineBreakProvider";
import { createWordChunker, findMaxFittingLength } from "./lineFitting";
import {
  buildFontString,
  buildRunFontStyle,
  docxScriptFontSize,
} from "./measureHelpers";
import {
  clampFloatingWrapMargins,
  getRunCharWidths,
  measureParagraph,
  NO_FIELD_VALUES,
} from "./measureParagraph";
import {
  getFontMetrics,
  getMeasureProvider,
  measureTextWidth,
  setMeasureProvider,
} from "./measureProvider";
import { SMALL_CAPS_SCALE } from "./smallCapsCasing";

const PT_TO_PX = 96 / 72;

const fakeMeasure = { charWidth: smallCapsAwareCharWidth };
const HEADING_ONE_OUTLINE_LEVEL = {
  kind: "heading",
  level: 0,
} as const satisfies NonNullable<ParagraphAttrs["outlineLevel"]>;

describe("text measurement cache", () => {
  test("reuses canvas text width measurements for identical text and style", () => {
    withFakeTextMeasure((getMeasureCount) => {
      const style = { fontFamily: "Arial", fontSize: 11 };

      expect(measureTextWidth("Repeated legal text", style)).toBe(
        measureTextWidth("Repeated legal text", style),
      );
      expect(getMeasureCount()).toBe(1);
    }, fakeMeasure);
  });

  test("keeps horizontal scale in the text width cache key", () => {
    withFakeTextMeasure((getMeasureCount) => {
      const text = "scaled";
      const normalWidth = measureTextWidth(text, {
        fontFamily: "Arial",
        fontSize: 11,
      });
      const scaledWidth = measureTextWidth(text, {
        fontFamily: "Arial",
        fontSize: 11,
        horizontalScale: 150,
      });

      expect(scaledWidth).toBe(normalWidth * 1.5);
      expect(getMeasureCount()).toBe(2);
    }, fakeMeasure);
  });

  test("enforces the OOXML horizontal scale range in measurement", () => {
    withFakeTextMeasure((getMeasureCount) => {
      const text = "invalid scale";
      const normalWidth = measureTextWidth(text, {
        fontFamily: "Arial",
        fontSize: 11,
      });

      expect(
        measureTextWidth(text, {
          fontFamily: "Arial",
          fontSize: 11,
          horizontalScale: 0,
        }),
      ).toBe(0);
      expect(
        measureTextWidth(text, {
          fontFamily: "Arial",
          fontSize: 11,
          horizontalScale: 600,
        }),
      ).toBe(normalWidth * 6);

      for (const horizontalScale of [
        -50,
        601,
        Number.NaN,
        Number.POSITIVE_INFINITY,
        Number.NEGATIVE_INFINITY,
      ]) {
        expect(
          measureTextWidth(text, {
            fontFamily: "Arial",
            fontSize: 11,
            horizontalScale,
          }),
        ).toBe(normalWidth);
      }
      expect(getMeasureCount()).toBe(3);
    }, fakeMeasure);
  });

  test("keeps enabled kerning in the text width cache key", () => {
    withFakeTextMeasure((getMeasureCount) => {
      const text = "AVAV";
      measureTextWidth(text, {
        fontFamily: "Arial",
        fontSize: 11,
        kerning: false,
      });
      measureTextWidth(text, {
        fontFamily: "Arial",
        fontSize: 11,
        kerning: true,
      });

      expect(getMeasureCount()).toBe(2);
    }, fakeMeasure);
  });
});

describe("script measurement", () => {
  test.each([
    [8, 5],
    [9, 6],
    [10, 6.5],
    [10.5, 7],
    [11, 7],
    [12, 8],
    [72, 48],
    [0.5, 0.5],
  ])(
    "sizes %spt superscript and subscript text at %spt",
    (fontSize, scriptSize) => {
      const baseline = buildRunFontStyle({ fontSize }, "Calibri", 11);
      const superscript = buildRunFontStyle(
        { fontSize, superscript: true },
        "Calibri",
        11,
      );
      const subscript = buildRunFontStyle(
        { fontSize, subscript: true },
        "Calibri",
        11,
      );

      expect(docxScriptFontSize(fontSize)).toBe(scriptSize);
      expect(superscript.fontSize).toBe(scriptSize);
      expect(subscript.fontSize).toBe(scriptSize);
      expect(baseline.fontSize).toBe(fontSize);
    },
  );

  test("applies the same size when the run inherits its font size", () => {
    expect(
      buildRunFontStyle({ superscript: true }, "Calibri", 11).fontSize,
    ).toBe(7);
  });

  test.each(["superscript", "subscript"] as const)(
    "full-size %s metrics follow the consumed text across wrapped lines",
    (script) => {
      withFakeTextMeasure(() => {
        const fullSize = measureParagraph(
          {
            kind: "paragraph",
            id: "full-size-script-reference",
            runs: [{ kind: "text", text: "x", fontSize: 18 }],
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );
        const halfSize = measureParagraph(
          {
            kind: "paragraph",
            id: "half-size-script-reference",
            runs: [{ kind: "text", text: "x", fontSize: 12 }],
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );
        const scriptedBlock: ParagraphBlock = {
          kind: "paragraph",
          id: "full-size-script-line",
          runs: [
            { kind: "text", text: "xxxxxx", fontSize: 12 },
            {
              kind: "text",
              text: "abcdefghijkl",
              fontSize: 18,
              [script]: true,
            },
            { kind: "lineBreak" },
            { kind: "text", text: "x", fontSize: 12 },
          ],
        };
        const scripted = measureParagraph(scriptedBlock, 30, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(scripted.lines).toHaveLength(4);
        const sourceOffset = ({
          runIndex,
          characterIndex,
        }: {
          runIndex: number;
          characterIndex: number;
        }): number => {
          const precedingTextLength = scriptedBlock.runs
            .slice(0, runIndex)
            .reduce(
              (length, run) =>
                length + (run.kind === "text" ? run.text.length : 0),
              0,
            );
          const currentRun = scriptedBlock.runs[runIndex];
          return (
            precedingTextLength +
            (currentRun?.kind === "text" ? characterIndex : 0)
          );
        };
        expect(
          scripted.lines.map((line) => ({
            from: sourceOffset({
              runIndex: line.fromRun,
              characterIndex: line.fromChar,
            }),
            to: sourceOffset({
              runIndex: line.toRun,
              characterIndex: line.toChar,
            }),
          })),
        ).toEqual([
          { from: 0, to: 6 },
          { from: 6, to: 12 },
          { from: 12, to: 18 },
          { from: 18, to: 19 },
        ]);
        const halfSizeLine = halfSize.lines.at(0);
        if (halfSizeLine === undefined) {
          throw new Error("Expected a measured half-size reference line");
        }
        for (const line of [scripted.lines.at(0), scripted.lines.at(3)]) {
          expect(line?.lineHeight).toBeCloseTo(halfSizeLine.lineHeight, 5);
          expect(line?.ascent).toBeCloseTo(halfSizeLine.ascent, 5);
          expect(line?.descent).toBeCloseTo(halfSizeLine.descent, 5);
        }
        for (const line of scripted.lines.slice(1, 3)) {
          expect(line.lineHeight).toBeCloseTo(
            fullSize.lines.at(0)!.lineHeight,
            5,
          );
          expect(line.ascent).toBeCloseTo(fullSize.lines.at(0)!.ascent, 5);
          expect(line.descent).toBeCloseTo(fullSize.lines.at(0)!.descent, 5);
        }
      }, fakeMeasure);
    },
  );
});

describe("run kerning threshold", () => {
  test("disables pair kerning unless the authored threshold is met", () => {
    withFakeTextMeasure(
      () => {
        const runs = [{ kind: "text" as const, text: "AVAV", fontSize: 11 }];
        const charWidth = 4;
        const availableWidth = runs[0]!.text.length * charWidth;
        const base = { kind: "paragraph" as const, id: "kerning", runs };

        expect(
          measureParagraph(base, availableWidth, {
            fieldValues: NO_FIELD_VALUES,
          }).lines,
        ).toHaveLength(2);
        expect(
          measureParagraph(
            { ...base, runs: [{ ...runs[0]!, kerningMinPt: 10 }] },
            availableWidth,
            { fieldValues: NO_FIELD_VALUES },
          ).lines,
        ).toHaveLength(1);
        expect(
          measureParagraph(
            { ...base, runs: [{ ...runs[0]!, kerningMinPt: 12 }] },
            availableWidth,
            { fieldValues: NO_FIELD_VALUES },
          ).lines,
        ).toHaveLength(2);
      },
      {
        charWidth: (_char, _font, fontKerning) =>
          fontKerning === "normal" ? 4 : 5,
      },
    );
  });
});

describe("font metrics cache", () => {
  test("reuses canvas font metrics for identical font styles", () => {
    withFakeTextMeasure((getMeasureCount) => {
      const style = { fontFamily: "Arial", fontSize: 11 };

      expect(getFontMetrics(style)).toEqual(getFontMetrics(style));
      expect(getMeasureCount()).toBe(1);
    }, fakeMeasure);
  });

  test("keeps font variant in the metrics cache key", () => {
    withFakeTextMeasure((getMeasureCount) => {
      getFontMetrics({ fontFamily: "Arial", fontSize: 11 });
      getFontMetrics({
        fontFamily: "Arial",
        fontSize: 11,
        fontVariant: "small-caps",
      });

      expect(getMeasureCount()).toBe(2);
    }, fakeMeasure);
  });

  test("keeps outline level in the paragraph measurement cache key", () => {
    const paragraph = {
      kind: "paragraph" as const,
      id: "outline-cache",
      runs: [],
    };

    expect(hashParagraphBlock(paragraph)).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: {
          outlineLevel: HEADING_ONE_OUTLINE_LEVEL,
          reserveEmptyOutlineHeight: true,
        },
      }),
    );
  });

  test("keeps automatic hyphenation policy in the paragraph measurement cache key", () => {
    const paragraph: ParagraphBlock = {
      kind: "paragraph",
      id: "hyphenation-cache",
      runs: [{ kind: "text", text: "hyphenation", language: { val: "en-US" } }],
    };

    expect(hashParagraphBlock(paragraph)).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: { automaticHyphenation: { enabled: true } },
      }),
    );
    expect(
      hashParagraphBlock({
        ...paragraph,
        attrs: { automaticHyphenation: { enabled: true } },
      }),
    ).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: {
          automaticHyphenation: { enabled: true },
          suppressAutoHyphens: true,
        },
      }),
    );
    expect(
      hashParagraphBlock({
        ...paragraph,
        attrs: {
          automaticHyphenation: { enabled: true, hyphenationZoneTwips: 360 },
        },
      }),
    ).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: {
          automaticHyphenation: { enabled: true, hyphenationZoneTwips: 720 },
        },
      }),
    );
  });

  test("keeps justification compatibility in the paragraph measurement cache key", () => {
    const paragraph = {
      kind: "paragraph",
      id: "compatibility-cache-key",
      runs: [{ kind: "text", text: "Text" }],
      attrs: { alignment: "justify" },
    } as const satisfies ParagraphBlock;

    expect(hashParagraphBlock(paragraph)).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: {
          ...paragraph.attrs,
          justificationCompatibility: { type: "legacy" },
        },
      }),
    );
  });

  test("keeps section line-grid state in the paragraph measurement cache key", () => {
    const paragraph: ParagraphBlock = {
      kind: "paragraph",
      id: "grid-cache",
      runs: [],
    };

    expect(hashParagraphBlock(paragraph)).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: { documentGridLinePitch: 24 },
      }),
    );
    expect(
      hashParagraphBlock({
        ...paragraph,
        attrs: { documentGridLinePitch: 24 },
      }),
    ).not.toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: { documentGridLinePitch: 24, snapToGrid: false },
      }),
    );
    expect(
      hashParagraphBlock({
        ...paragraph,
        attrs: { documentGridLinePitch: 24 },
      }),
    ).toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: { documentGridLinePitch: 24, snapToGrid: true },
      }),
    );
    expect(
      hashParagraphBlock({ ...paragraph, attrs: { alignment: "left" } }),
    ).toBe(
      hashParagraphBlock({
        ...paragraph,
        attrs: { alignment: "left", snapToGrid: false },
      }),
    );
  });
});

describe("empty paragraph line-height floor", () => {
  test("uses mapped font metrics for automatic line-spacing multiples", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "mapped-line-height",
          runs: [
            {
              kind: "text",
              text: "Mapped metrics",
              fontFamily: "Segoe UI",
              fontSize: 10,
            },
          ],
          attrs: {
            spacing: { line: 1.15, lineUnit: "multiplier", lineRule: "auto" },
          },
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines.at(0)?.lineHeight).toBeCloseTo(
        10 * PT_TO_PX * ((2210 + 514) / 2048) * 1.15,
        4,
      );
    }, fakeMeasure);
  });

  test("rounds participating lines up to the active document-grid pitch", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "grid",
          runs: [{ kind: "text", text: "Grid line", fontSize: 11 }],
          attrs: { documentGridLinePitch: 24 },
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines.at(0)?.lineHeight).toBe(24);
    }, fakeMeasure);
  });

  test("honors paragraph grid opt-outs and exact line spacing", () => {
    const base: ParagraphBlock = {
      kind: "paragraph",
      id: "grid-override",
      runs: [{ kind: "text", text: "Independent line", fontSize: 11 }],
      attrs: { documentGridLinePitch: 24 },
    };
    withFakeTextMeasure(() => {
      const unsnapped = measureParagraph(
        { ...base, attrs: { ...base.attrs, snapToGrid: false } },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );
      const exact = measureParagraph(
        {
          ...base,
          attrs: {
            ...base.attrs,
            spacing: { line: 18, lineUnit: "px", lineRule: "exact" },
          },
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(unsnapped.lines.at(0)?.lineHeight).toBeLessThan(24);
      expect(exact.lines.at(0)?.lineHeight).toBe(18);
    }, fakeMeasure);
  });

  test("empty paragraph with line=1.0 auto is floored to 1.15 times fontSize", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "t1",
        pmStart: 0,
        pmEnd: 0,
        runs: [],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Arial Narrow",
          spacing: { line: 1, lineUnit: "multiplier", lineRule: "auto" },
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.totalHeight).toBeCloseTo(11 * PT_TO_PX * 1.15, 1);
  });

  test("empty paragraph with lineRule=exact is not floored", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "t2",
        pmStart: 0,
        pmEnd: 0,
        runs: [],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Arial Narrow",
          spacing: { line: 8, lineUnit: "px", lineRule: "exact" },
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.totalHeight).toBeCloseTo(8, 1);
  });

  test("empty paragraph includes authored spacing", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "t3",
        pmStart: 0,
        pmEnd: 0,
        runs: [],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Arial Narrow",
          spacing: {
            before: 5,
            after: 7,
            line: 1,
            lineUnit: "multiplier",
            lineRule: "auto",
          },
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.totalHeight).toBeCloseTo(11 * PT_TO_PX * 1.15 + 12, 1);
  });

  test("empty top-level outline paragraph reserves two line boxes", () => {
    const paragraph = {
      kind: "paragraph" as const,
      id: "t3-outline",
      pmStart: 0,
      pmEnd: 0,
      runs: [],
      attrs: {
        defaultFontSize: 18,
        defaultFontFamily: "Arial",
      },
    };
    const ordinary = measureParagraph(paragraph, 600, {
      fieldValues: NO_FIELD_VALUES,
    });
    const outlined = measureParagraph(
      {
        ...paragraph,
        attrs: {
          ...paragraph.attrs,
          outlineLevel: HEADING_ONE_OUTLINE_LEVEL,
          reserveEmptyOutlineHeight: true,
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(outlined.lines).toHaveLength(1);
    expect(outlined.lines[0]?.lineHeight).toBeCloseTo(
      (ordinary.lines[0]?.lineHeight ?? 0) * 2,
      1,
    );
    expect(outlined.totalHeight).toBeCloseTo(
      outlined.lines[0]?.lineHeight ?? 0,
      1,
    );
  });

  test("outline metadata does not change non-empty paragraph height", () => {
    const base = {
      kind: "paragraph" as const,
      id: "t3-outline-content",
      pmStart: 0,
      pmEnd: 4,
      runs: [{ kind: "text" as const, text: "text" }],
    };

    withFakeTextMeasure(() => {
      const ordinary = measureParagraph(base, 600, {
        fieldValues: NO_FIELD_VALUES,
      });
      const outlined = measureParagraph(
        { ...base, attrs: { outlineLevel: HEADING_ONE_OUTLINE_LEVEL } },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(outlined.totalHeight).toBe(ordinary.totalHeight);
      expect(outlined.lines).toEqual(ordinary.lines);
    }, fakeMeasure);
  });

  for (const text of ["", " ", "\u00a0"]) {
    test(`visually empty single text run ${JSON.stringify(text)} includes authored spacing`, () => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "t3-text-run",
          pmStart: 0,
          pmEnd: 0,
          runs: [{ kind: "text", text }],
          attrs: {
            defaultFontSize: 11,
            defaultFontFamily: "Arial Narrow",
            spacing: {
              before: 5,
              after: 7,
              line: 1,
              lineUnit: "multiplier",
              lineRule: "auto",
            },
          },
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.totalHeight).toBeCloseTo(
        (measure.lines[0]?.lineHeight ?? 0) + 12,
        1,
      );
    });
  }

  test("visually empty text uses paragraph-mark metrics", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "empty-run-paragraph-mark-metrics",
        pmStart: 0,
        pmEnd: 1,
        runs: [{ kind: "text", text: " ", fontSize: 18, fontFamily: "Arial" }],
        attrs: {
          defaultFontSize: 8,
          defaultFontFamily: "Arial Narrow",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.lines[0]?.lineHeight).toBeCloseTo(8 * PT_TO_PX * 1.15, 1);
  });

  test("format-split visually empty text uses paragraph-mark metrics", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "split-empty-run-paragraph-mark-metrics",
        pmStart: 0,
        pmEnd: 2,
        runs: [
          { kind: "text", text: " ", fontSize: 18 },
          { kind: "text", text: "\u00a0", fontSize: 20 },
        ],
        attrs: { defaultFontSize: 8, defaultFontFamily: "Arial Narrow" },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.lines[0]?.lineHeight).toBeCloseTo(8 * PT_TO_PX * 1.15, 1);
  });

  test("suppressed empty paragraph keeps a zero-height anchor", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "t4",
        pmStart: 0,
        pmEnd: 0,
        runs: [],
        attrs: {
          suppressEmptyParagraphHeight: true,
          defaultFontSize: 11,
          defaultFontFamily: "Arial Narrow",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.totalHeight).toBe(0);
    expect(measure.lines[0]?.lineHeight).toBe(0);
  });

  test("suppressed hidden text keeps a zero-height anchor", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "hidden-text",
        pmStart: 0,
        pmEnd: 21,
        runs: [
          { kind: "text", text: "Internal ", hidden: true },
          { kind: "text", text: "drafting note", hidden: true, italic: true },
        ],
        attrs: { suppressEmptyParagraphHeight: true },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.totalHeight).toBe(0);
    expect(measure.lines).toEqual([
      {
        fromRun: 0,
        fromChar: 0,
        toRun: 1,
        toChar: 13,
        width: 0,
        ascent: 0,
        descent: 0,
        lineHeight: 0,
      },
    ]);
  });

  test("uses paragraph mark metrics for blank hard-break lines", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "hard-break-default-metrics",
          runs: [
            {
              kind: "text",
              text: "first",
              fontSize: 9,
              fontFamily: "Times New Roman",
            },
            { kind: "lineBreak" },
            { kind: "lineBreak" },
            {
              kind: "text",
              text: "last",
              fontSize: 9,
              fontFamily: "Times New Roman",
            },
          ],
          attrs: {
            defaultFontSize: 9,
            defaultFontFamily: "Times New Roman",
            spacing: { line: 1, lineUnit: "multiplier", lineRule: "auto" },
          },
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(3);
      expect(measure.lines[1]?.lineHeight).toBeCloseTo(
        measure.lines[0]?.lineHeight ?? 0,
        5,
      );
    }, fakeMeasure);
  });
});

describe("inline rendered page boundaries", () => {
  test("only cached boundaries before later content start a new line", () => {
    withFakeTextMeasure(() => {
      for (const count of [1, 2, 8]) {
        const markers: Run[] = [];
        for (let index = 0; index < count; index += 1) {
          markers.push(
            { kind: "text", text: "" },
            { kind: "renderedPageBreak" },
          );
        }
        const runs: Run[] = [
          { kind: "text", text: "before" },
          ...markers,
          { kind: "text", text: "after" },
          ...markers,
        ];
        const { lines } = measureParagraph(
          { kind: "paragraph", id: "cached-boundaries", runs },
          600,
          { fieldValues: NO_FIELD_VALUES },
        );
        expect(lines).toHaveLength(2);
        expect(lines.at(1)).toMatchObject({
          fromRun: markers.length + 1,
          toRun: runs.length - 1,
          renderedPageBreakBefore: true,
        });
      }
    }, fakeMeasure);
  });

  test("starts a measured line at a cached mid-paragraph boundary", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "inline-rendered-boundary",
          runs: [
            { kind: "text", text: "before" },
            { kind: "renderedPageBreak" },
            { kind: "text", text: "after" },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
      expect(measure.lines.at(0)).toMatchObject({ fromRun: 0, toRun: 0 });
      expect(measure.lines.at(1)).toMatchObject({
        fromRun: 2,
        toRun: 2,
        renderedPageBreakBefore: true,
      });
    }, fakeMeasure);
  });
});

describe("measureParagraph cross-run line breaking", () => {
  const style = { fontFamily: "Calibri", fontSize: 11 };
  const width = (text: string): number => measureTextWidth(text, style);
  const paragraph = (runs: Run[]): ParagraphBlock => ({
    kind: "paragraph",
    id: "p1",
    runs,
  });
  const lineStartsAtRun = (
    lines: { fromRun: number; fromChar: number }[],
    runIndex: number,
  ): boolean =>
    lines.some((line) => line.fromRun === runIndex && line.fromChar === 0);
  const lineStartsAt = (
    lines: { fromRun: number; fromChar: number }[],
    runIndex: number,
    charIndex: number,
  ): boolean =>
    lines.some(
      (line) => line.fromRun === runIndex && line.fromChar === charIndex,
    );

  test("reuses visible-word measurements for ordinary trailing spaces", () => {
    withFakeTextMeasure(
      (getMeasureCount) => {
        const text = "alpha beta gamma delta epsilon zeta eta theta";
        measureParagraph(paragraph([{ kind: "text", text }]), 1000, {
          fieldValues: NO_FIELD_VALUES,
        });

        // Eight visible words, one shared space measurement, and one font-metrics probe.
        expect(getMeasureCount()).toBe(10);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("reports the same line width however the text is split into runs", () => {
    withFakeTextMeasure(
      () => {
        const whole = measureParagraph(
          paragraph([
            { kind: "text", text: "the the " },
            { kind: "text", text: "confirmation " },
          ]),
          1000,
          { fieldValues: NO_FIELD_VALUES },
        );
        const split = measureParagraph(
          paragraph([
            { kind: "text", text: "the the confirm" },
            { kind: "text", text: "ation " },
          ]),
          1000,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(split.lines).toHaveLength(1);
        expect(split.lines[0]?.width).toBe(whole.lines[0]?.width ?? Number.NaN);
      },
      { charWidth: sizeProportionalCharWidth },
    );
  });

  test("includes scaled letter spacing at the visible-word boundary", () => {
    withFakeTextMeasure(
      () => {
        const run = {
          kind: "text" as const,
          text: "ab cd",
          letterSpacing: 2,
          horizontalScale: 150,
        };
        const fontStyle = buildRunFontStyle(run, "Calibri", 11);
        const expectedWidth = measureTextWidth(run.text, fontStyle);
        const measured = measureParagraph(paragraph([run]), 1000, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(measured.lines[0]?.width).toBe(expectedWidth);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("keeps negatively spaced words together when their full run fits", () => {
    withFakeTextMeasure(
      () => {
        const run = { kind: "text" as const, text: "aa bb", letterSpacing: -2 };
        const measured = measureParagraph(paragraph([run]), 18, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(measured.lines).toHaveLength(1);
        expect(measured.lines[0]?.width).toBe(17);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("applies the preceding run's character spacing at a run boundary", () => {
    withFakeTextMeasure(
      () => {
        // Every character carries the spacing, so "aa " + "bb" spans five
        // characters: 25 px of glyphs and four -2 px gaps.
        const measured = measureParagraph(
          paragraph([
            { kind: "text", text: "aa ", letterSpacing: -2 },
            { kind: "text", text: "bb", letterSpacing: -2 },
          ]),
          17.2,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines).toHaveLength(1);
        expect(measured.lines[0]?.width).toBe(17);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test.each([
    { letterSpacing: 2, expectedWidth: 12 },
    { letterSpacing: -2, expectedWidth: 8 },
  ])(
    "removes consecutive trailing-space advances at $letterSpacing px character spacing",
    ({ letterSpacing, expectedWidth }) => {
      withFakeTextMeasure(
        () => {
          const measured = measureParagraph(
            paragraph([{ kind: "text", text: "aa  ", letterSpacing }]),
            1000,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measured.lines).toHaveLength(1);
          expect(measured.lines[0]?.width).toBe(expectedWidth);
        },
        { charWidth: fixedCharWidth(5) },
      );
    },
  );

  test.each([
    { letterSpacing: 2, expectedWidth: 12 },
    { letterSpacing: -2, expectedWidth: 8 },
  ])(
    "removes consecutive trailing-space advances before a wrap at $letterSpacing px character spacing",
    ({ letterSpacing, expectedWidth }) => {
      withFakeTextMeasure(
        () => {
          const measured = measureParagraph(
            paragraph([{ kind: "text", text: "aa  bb", letterSpacing }]),
            18,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measured.lines).toHaveLength(2);
          expect(measured.lines.map((line) => line.width)).toEqual([
            expectedWidth,
            expectedWidth,
          ]);
        },
        { charWidth: fixedCharWidth(5) },
      );
    },
  );

  test("keeps exact full-string measurement for kerning and literal tabs", () => {
    withFakeTextMeasure(
      () => {
        const baseProvider = getMeasureProvider();
        setMeasureProvider({
          ...baseProvider,
          measureTextWidth: (text, measuredStyle) => {
            const measuredWidth = baseProvider.measureTextWidth(
              text,
              measuredStyle,
            );
            if (measuredStyle.kerning && text === "AV ") {
              return measuredWidth - 2;
            }
            if (text === "a\t") {
              return 40;
            }
            return measuredWidth;
          },
        });

        const kerned = measureParagraph(
          paragraph([{ kind: "text", text: "AV X", kerningMinPt: 1 }]),
          1000,
          { fieldValues: NO_FIELD_VALUES },
        );
        const tabbed = measureParagraph(
          paragraph([{ kind: "text", text: "a\tb" }]),
          1000,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(kerned.lines[0]?.width).toBe(18);
        expect(tabbed.lines[0]?.width).toBe(45);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("keeps an adjacent footnote marker glued to the preceding word", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = [
        { kind: "text", text: "alpha beta." },
        { kind: "text", text: "1", superscript: true, footnoteRefId: 1 },
        { kind: "text", text: " gamma" },
      ];
      const maxWidth = width("alpha beta.") + width("1") - 0.6;
      const { lines } = measureParagraph(paragraph(runs), maxWidth, {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lineStartsAtRun(lines, 1)).toBe(false);
    }, fakeMeasure);
  });

  test("uses authored no-break spaces across formatted runs", () => {
    withFakeTextMeasure(() => {
      const ordinaryWhitespace: Run[] = [
        { kind: "text", text: "alpha o ", language: { val: "cs-CZ" } },
        { kind: "text", text: "beta", bold: true, language: { val: "cs-CZ" } },
      ];
      const noBreakWhitespace: Run[] = [
        { kind: "text", text: "alpha o\u00A0", language: { val: "cs-CZ" } },
        { kind: "text", text: "beta", bold: true, language: { val: "cs-CZ" } },
      ];
      const ordinaryMeasure = measureParagraph(
        paragraph(ordinaryWhitespace),
        width("alpha o"),
        { fieldValues: NO_FIELD_VALUES },
      );
      const noBreakMeasure = measureParagraph(
        paragraph(noBreakWhitespace),
        width("alpha o"),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lineStartsAtRun(ordinaryMeasure.lines, 1)).toBe(true);
      expect(lineStartsAt(noBreakMeasure.lines, 0, "alpha ".length)).toBe(true);
      expect(lineStartsAtRun(noBreakMeasure.lines, 1)).toBe(false);
    }, fakeMeasure);
  });

  test("allows a normal wrap when whitespace precedes the footnote marker", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = [
        { kind: "text", text: "alpha beta " },
        { kind: "text", text: "1", superscript: true, footnoteRefId: 1 },
        { kind: "text", text: " gamma" },
      ];
      const maxWidth = width("alpha beta ") + width("1") - 0.6;
      const { lines } = measureParagraph(paragraph(runs), maxWidth, {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lineStartsAtRun(lines, 1)).toBe(true);
    }, fakeMeasure);
  });

  test("excludes a final collapsible space from paragraph fit width", () => {
    withFakeTextMeasure(() => {
      const text = "parcela č. ";
      const { lines } = measureParagraph(
        paragraph([{ kind: "text", text }]),
        width(text.trimEnd()),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lines).toHaveLength(1);
      expect(lines[0]?.toChar).toBe(text.length);
      expect(lines[0]?.width).toBe(width(text.trimEnd()));
    }, fakeMeasure);
  });

  test("consumes a break-space after the last visible word on a line", () => {
    withFakeTextMeasure(() => {
      const text = "alpha beta gamma";
      const { lines } = measureParagraph(
        paragraph([{ kind: "text", text }]),
        width("alpha beta"),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lines).toHaveLength(2);
      expect(lines[0]?.toChar).toBe("alpha beta ".length);
      expect(lines[0]?.width).toBe(width("alpha beta"));
    }, fakeMeasure);
  });

  test("does not create a whitespace-only line after hard-breaking a long word", () => {
    withFakeTextMeasure(() => {
      const text = "abcdefgh ";
      const { lines } = measureParagraph(
        paragraph([{ kind: "text", text }]),
        width("abcd"),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lines).toHaveLength(2);
      expect(lines[1]?.toChar).toBe(text.length);
      expect(lines[1]?.width).toBe(width("efgh"));
    }, fakeMeasure);
  });

  test("a narrow fit probes short prefixes and can retry without consuming text", () => {
    let measured = 0;
    withFakeTextMeasure(
      () => {
        const text = "a".repeat(4096);
        const nextEnd = createWordChunker(text, style);
        expect(nextEnd(4, false)).toBe(0);
        expect(nextEnd(24, true)).toBe(3);
        expect(nextEnd(16, true)).toBe(5);
        expect(findMaxFittingLength(text, style, 24)).toBe(3);
        expect(measured).toBeGreaterThan(0);
        expect(measured).toBeLessThan(128);
      },
      {
        charWidth: () => {
          measured += 1;
          return 8;
        },
      },
    );
  });

  test("segments each oversized word once across all emergency wraps", () => {
    const text = "a".repeat(257);
    const requests: string[] = [];
    try {
      setLineBreakProvider({
        ...defaultLineBreakProvider,
        findGraphemeBreaks(value, policy) {
          requests.push(value);
          return defaultLineBreakProvider.findGraphemeBreaks(value, policy);
        },
      });
      withFakeTextMeasure(
        () => {
          for (const capacity of [1, 3, 8, 17, 64]) {
            requests.length = 0;
            const { lines } = measureParagraph(
              paragraph([{ kind: "text", text }]),
              capacity * 8,
              { fieldValues: NO_FIELD_VALUES },
            );
            expect(requests).toEqual([text]);
            expect(lines).toHaveLength(Math.ceil(text.length / capacity));
            for (const [index, line] of lines.entries()) {
              expect(line.fromChar).toBe(index * capacity);
              expect(line.toChar).toBe(
                Math.min(text.length, (index + 1) * capacity),
              );
            }
          }
        },
        { charWidth: fixedCharWidth(8) },
      );
    } finally {
      resetLineBreakProvider();
    }
  });

  test("hard-breaks long words only at grapheme boundaries", () => {
    withFakeTextMeasure(
      () => {
        const family = "👨‍👩‍👧‍👦";
        const text = `${family}x`;
        const { lines } = measureParagraph(
          paragraph([{ kind: "text", text }]),
          10,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(lines).toHaveLength(2);
        expect(lines[0]?.toChar).toBe(family.length);
        expect(lines[1]).toMatchObject({
          fromChar: family.length,
          toChar: text.length,
        });
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("keeps a Myanmar spacing mark with its word during emergency wrapping", () => {
    withFakeTextMeasure(
      () => {
        const text = "လေးx";
        const { lines } = measureParagraph(
          paragraph([{ kind: "text", text }]),
          10,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(lines).toHaveLength(2);
        expect(lines[0]).toMatchObject({
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 3,
        });
        expect(lines[1]).toMatchObject({
          fromRun: 0,
          fromChar: 3,
          toRun: 0,
          toChar: text.length,
        });
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("keeps stacked consonants together during emergency wrapping", () => {
    withFakeTextMeasure(
      () => {
        for (const stack of ["ក\u17D2ក", "က\u1039က"]) {
          const text = `${stack}x`;
          const { lines } = measureParagraph(
            paragraph([{ kind: "text", text }]),
            10,
            { fieldValues: NO_FIELD_VALUES },
          );
          expect(lines).toHaveLength(2);
          expect(lines[0]).toMatchObject({ fromChar: 0, toChar: stack.length });
          expect(lines[1]).toMatchObject({
            fromChar: stack.length,
            toChar: text.length,
          });
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("consumes spaces and zero-width spaces at the preceding line's tail", () => {
    withFakeTextMeasure(
      () => {
        for (const text of ["a \u200Bb", "a\u200B b", "a\u200B\u200Bb"]) {
          const { lines } = measureParagraph(
            paragraph([{ kind: "text", text }]),
            5,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(lines).toHaveLength(2);
          expect(lines[0]).toMatchObject({
            fromChar: 0,
            toChar: text.length - 1,
            width: 5,
          });
          expect(lines[1]).toMatchObject({
            fromChar: text.length - 1,
            toChar: text.length,
            width: 5,
          });
        }
      },
      { charWidth: (character) => (character === "\u200B" ? 0 : 5) },
    );
  });

  test("does not soft-wrap overflowed preserved spaces onto their own lines", () => {
    withFakeTextMeasure(() => {
      const spaces = " ".repeat(12);
      const text = `alpha${spaces}beta`;
      const { lines } = measureParagraph(
        paragraph([{ kind: "text", text }]),
        width("alpha"),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lines).toHaveLength(2);
      expect(lines[0]?.width).toBe(width("alpha"));
      expect(lines[1]).toMatchObject({
        fromRun: 0,
        fromChar: "alpha".length + spaces.length,
      });
      expect(lines[1]?.width).toBe(width("beta"));
    }, fakeMeasure);
  });

  test("preserves leading and fitting internal spaces", () => {
    withFakeTextMeasure(() => {
      const text = "  alpha   beta";
      const { lines } = measureParagraph(
        paragraph([{ kind: "text", text }]),
        width(text),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lines).toHaveLength(1);
      expect(lines[0]).toMatchObject({
        fromRun: 0,
        fromChar: 0,
        width: width(text),
      });
    }, fakeMeasure);
  });

  test("preserves leading spaces after an explicit line break", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = [
        { kind: "text", text: "alpha" },
        { kind: "lineBreak" },
        { kind: "text", text: "  beta" },
      ];
      const { lines } = measureParagraph(paragraph(runs), width("  beta"), {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lines).toHaveLength(2);
      expect(lines[1]).toMatchObject({
        fromRun: 2,
        fromChar: 0,
        width: width("  beta"),
      });
    }, fakeMeasure);
  });

  test("keeps a split leading hyphen glued to the preceding run", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = [
        { kind: "text", text: "alpha well" },
        { kind: "text", text: "-known" },
        { kind: "text", text: " topic" },
      ];
      const maxWidth = width("alpha well") + width("-") - 0.6;
      const { lines } = measureParagraph(paragraph(runs), maxWidth, {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lineStartsAt(lines, 0, "alpha ".length)).toBe(true);
      expect(lineStartsAtRun(lines, 1)).toBe(false);
    }, fakeMeasure);
  });

  test("keeps a long format-only split glued as one cluster", () => {
    withFakeTextMeasure(() => {
      const wordRuns: Run[] = "well-known".split("").map((text, index) => ({
        kind: "text",
        text,
        bold: index % 2 === 0,
      }));
      const runs: Run[] = [{ kind: "text", text: "alpha " }, ...wordRuns];
      const maxWidth = width("alpha well-") - 0.6;
      const { lines } = measureParagraph(paragraph(runs), maxWidth, {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lineStartsAtRun(lines, 1)).toBe(true);
      for (let runIndex = 2; runIndex < runs.length; runIndex++) {
        expect(lineStartsAtRun(lines, runIndex)).toBe(false);
      }
    }, fakeMeasure);
  });

  test("hard-breaks oversized glued split words by line capacity", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = "abcdefghijkl".split("").map((text, index) => ({
        kind: "text",
        text,
        bold: index % 2 === 0,
      }));
      const { lines } = measureParagraph(paragraph(runs), width("abcd"), {
        fieldValues: NO_FIELD_VALUES,
      });

      expect(lines[0]).toMatchObject({
        fromRun: 0,
        fromChar: 0,
        toRun: 3,
        toChar: 1,
      });
      expect(lines[1]).toMatchObject({
        fromRun: 4,
        fromChar: 0,
        toRun: 7,
        toChar: 1,
      });
      expect(lines).toHaveLength(3);
    }, fakeMeasure);
  });

  test("keeps glue when the next line can fit a cluster narrowed off the first line", () => {
    withFakeTextMeasure(() => {
      const runs: Run[] = [
        { kind: "text", text: "a " },
        { kind: "text", text: "b", bold: true },
        { kind: "text", text: "cde" },
      ];
      const { lines } = measureParagraph(
        {
          ...paragraph(runs),
          attrs: {
            listMarker: "1.",
            listMarkerSuffix: "nothing",
          },
        },
        width("abcde"),
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(lineStartsAtRun(lines, 1)).toBe(true);
      expect(lineStartsAtRun(lines, 2)).toBe(false);
    }, fakeMeasure);
  });

  test("allows justified lines to keep a slightly overfull word", () => {
    withFakeTextMeasure(() => {
      const text = "alpha beta gamma delta";
      const runs: Run[] = [{ kind: "text", text }];
      const tightWidth = width(text) - 0.8;

      const leftMeasure = measureParagraph(paragraph(runs), tightWidth, {
        fieldValues: NO_FIELD_VALUES,
      });
      const justifiedMeasure = measureParagraph(
        {
          ...paragraph(runs),
          attrs: { alignment: "justify" },
        },
        tightWidth,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(leftMeasure.lines).toHaveLength(2);
      expect(justifiedMeasure.lines).toHaveLength(1);
    }, fakeMeasure);
  });

  test("bounds cross-run word collection for a word split across many tiny runs", () => {
    withFakeTextMeasure(
      () => {
        // 100 single-character runs, well past MAX_CROSS_RUN_SEGMENTS (64),
        // forming one word with no line-break opportunity.
        const runs: Run[] = Array.from({ length: 100 }, (_, index) => ({
          kind: "text",
          text: String.fromCharCode(97 + (index % 26)),
        }));
        const { lines } = measureParagraph(paragraph(runs), 2000, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(lines).toHaveLength(1);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });
});

describe("automatic hyphenation", () => {
  beforeAll(async () => {
    expect((await preloadHyphenationDictionaries(["en-US"])).isOk()).toBe(true);
  });

  const paragraph = (attrs?: ParagraphBlock["attrs"]): ParagraphBlock => ({
    kind: "paragraph",
    id: "automatic-hyphenation",
    runs: [{ kind: "text", text: "hyphenation", language: { val: "en-US" } }],
    attrs,
  });

  test("uses a dictionary break and accounts for the painted hyphen width", () => {
    withFakeTextMeasure(
      () => {
        const measured = measureParagraph(
          paragraph({ automaticHyphenation: { enabled: true } }),
          70,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines).toHaveLength(2);
        expect(measured.lines[0]).toMatchObject({
          fromChar: 0,
          toChar: 6,
          width: 70,
          discretionaryHyphen: { runIndex: 0 },
        });
        expect(measured.lines[1]).toMatchObject({
          fromChar: 6,
          toChar: 11,
          width: 50,
        });
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("hyphenates one lexical word across formatting runs", () => {
    withFakeTextMeasure(
      () => {
        const measured = measureParagraph(
          {
            kind: "paragraph",
            id: "cross-run-automatic-hyphenation",
            runs: [
              { kind: "text", text: "xx inte", language: { val: "en-US" } },
              {
                kind: "text",
                text: "rnationalization",
                color: "#c00000",
                language: { val: "en-US" },
              },
            ],
            attrs: { automaticHyphenation: { enabled: true } },
          },
          90,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines[0]).toMatchObject({
          fromRun: 0,
          fromChar: 0,
          toRun: 1,
          toChar: 1,
          width: 90,
          discretionaryHyphen: { runIndex: 1 },
        });
        expect(measured.lines[1]).toMatchObject({ fromRun: 1, fromChar: 1 });
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("attempts hyphenation only when line-end whitespace exceeds the document zone", () => {
    const measureWithZone = (hyphenationZoneTwips?: number) =>
      measureParagraph(
        {
          kind: "paragraph",
          id: "automatic-hyphenation-zone",
          runs: [
            {
              kind: "text",
              text: "aaaaaaaaaaaaaaaa hyphenation",
              language: { val: "en-US" },
            },
          ],
          attrs: {
            automaticHyphenation: {
              enabled: true,
              ...(hyphenationZoneTwips !== undefined
                ? { hyphenationZoneTwips }
                : {}),
            },
          },
        },
        100,
        { fieldValues: NO_FIELD_VALUES },
      );

    withFakeTextMeasure(
      () => {
        const defaultZone = measureWithZone();
        const zeroZone = measureWithZone(0);

        expect(defaultZone.lines[0]).toMatchObject({
          toChar: "aaaaaaaaaaaaaaaa ".length,
          width: 80,
        });
        expect(defaultZone.lines[0]?.discretionaryHyphen).toBeUndefined();
        expect(zeroZone.lines[0]).toMatchObject({
          toChar: "aaaaaaaaaaaaaaaa hy".length,
          discretionaryHyphen: { runIndex: 0 },
        });
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("leaves the source offsets unchanged when automatic hyphenation is suppressed", () => {
    withFakeTextMeasure(
      () => {
        const measured = measureParagraph(
          paragraph({
            automaticHyphenation: { enabled: true },
            suppressAutoHyphens: true,
          }),
          70,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines[0]).toMatchObject({
          fromChar: 0,
          toChar: 7,
          width: 70,
        });
        expect(measured.lines[0]?.discretionaryHyphen).toBeUndefined();
        expect(measured.lines[1]).toMatchObject({
          fromChar: 7,
          toChar: 11,
          width: 40,
        });
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("honors the consecutive-line limit", () => {
    withFakeTextMeasure(
      () => {
        const measured = measureParagraph(
          {
            kind: "paragraph",
            id: "consecutive-hyphen-limit",
            runs: [
              {
                kind: "text",
                text: "characteristically",
                language: { val: "en-US" },
              },
            ],
            attrs: {
              automaticHyphenation: { enabled: true, consecutiveLineLimit: 1 },
            },
          },
          50,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines[0]?.discretionaryHyphen).toEqual({ runIndex: 0 });
        expect(measured.lines[1]?.discretionaryHyphen).toBeUndefined();
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("treats the DOCX all-caps transform as capitalized text", () => {
    withFakeTextMeasure(
      () => {
        const measured = measureParagraph(
          {
            ...paragraph({
              automaticHyphenation: { enabled: true, doNotHyphenateCaps: true },
            }),
            runs: [
              {
                kind: "text",
                text: "hyphenation",
                language: { val: "en-US" },
                allCaps: true,
              },
            ],
          },
          70,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measured.lines[0]?.discretionaryHyphen).toBeUndefined();
      },
      { charWidth: fixedCharWidth(10) },
    );
  });
});

describe("measureParagraph justified shrink tolerance", () => {
  const fractionalWidth = (char: string): number => (char === "b" ? 0.6 : 1);
  const ordinarySpaceRichWidth = (char: string): number =>
    char === "b" ? 0.4 : 1;
  const text = `${"a".repeat(99)} bbb`;
  const spaceRichText = `${"a ".repeat(20)}${"a".repeat(60)}bbb`;

  test("bases ordinary justified shrink on measured compressible spaces", () => {
    withFakeTextMeasure(
      () => {
        const spaceRichMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-prose-shrink",
            runs: [{ kind: "text", text: spaceRichText }],
            attrs: { alignment: "justify" },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );
        const spacePoorMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-prose-small-space-budget",
            runs: [{ kind: "text", text }],
            attrs: { alignment: "justify" },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(spaceRichMeasure.lines).toHaveLength(1);
        expect(spacePoorMeasure.lines).toHaveLength(2);
      },
      {
        charWidth: ordinarySpaceRichWidth,
      },
    );
  });

  test("does not contract justified lines in legacy compatibility mode", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "legacy-justified-line-fit",
            runs: [{ kind: "text", text: spaceRichText }],
            attrs: {
              alignment: "justify",
              justificationCompatibility: { type: "legacy" },
            },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: ordinarySpaceRichWidth,
      },
    );
  });

  test.each([
    { slack: 0.25, expectedLines: 1, label: "keeps" },
    { slack: 2, expectedLines: 2, label: "drops" },
  ])(
    "$label the last word of a legacy justified line that misses the measure by $slack px",
    ({ slack, expectedLines }) => {
      withFakeTextMeasure(
        () => {
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "legacy-justified-sub-pixel-fit",
              runs: [{ kind: "text", text: `${"a".repeat(9)} b` }],
              attrs: {
                alignment: "justify",
                justificationCompatibility: { type: "legacy" },
              },
            },
            110 - slack,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measure.lines).toHaveLength(expectedLines);
        },
        { charWidth: fixedCharWidth(10) },
      );
    },
  );

  test("does not count non-breaking spaces toward justified shrink capacity", () => {
    const fixedSpaceText = `${"a".repeat(99)}\u00a0bbb`;

    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-fixed-space",
            runs: [{ kind: "text", text: fixedSpaceText }],
            attrs: { alignment: "justify" },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("keeps regular spaces available for justified shrink beside a fixed space", () => {
    const mixedSpaceText = `${"a ".repeat(15)}${"a".repeat(68)}\u00a0bbb`;

    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-mixed-spaces",
            runs: [{ kind: "text", text: mixedSpaceText }],
            attrs: { alignment: "justify" },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
      },
      {
        charWidth: (char) => (char === "b" ? 0.5 : 1),
      },
    );
  });

  test("wraps ordinary prose beyond the constrained shrink capacity", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-prose-shrink-boundary",
            runs: [{ kind: "text", text }],
            attrs: { alignment: "justify" },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: (char) => (char === "b" ? 0.7 : 1),
      },
    );
  });

  test.each([
    { label: "keeps", overflow: 1.6, expectedLines: 1 },
    { label: "wraps", overflow: 1.9, expectedLines: 2 },
  ])(
    "$label a word that overflows ordinary prose by $overflow px against a quarter of its spaces",
    ({ overflow, expectedLines }) => {
      withFakeTextMeasure(
        () => {
          // Seven 1 px spaces contract by at most 1.75 px.
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "justified-prose-space-contraction-boundary",
              runs: [{ kind: "text", text: "a a a a a a a b c" }],
              attrs: { alignment: "justify" },
            },
            80,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measure.lines).toHaveLength(2);
          expect(measure.lines[0]?.toChar).toBe(expectedLines === 1 ? 16 : 14);
        },
        {
          charWidth: (char) => {
            if (char === " ") return 1;
            if (char === "b") return 3 + overflow;
            return 10;
          },
        },
      );
    },
  );

  test.each([
    { label: "keeps", overflow: 0.9, expectedToChar: 16 },
    { label: "wraps", overflow: 1.5, expectedToChar: 14 },
  ])(
    "$label a word overflowing by $overflow px when the shorter line would stretch its spaces by a third",
    ({ overflow, expectedToChar }) => {
      withFakeTextMeasure(
        () => {
          // Without the word, six stretchable 1 px spaces absorb 2 px of slack.
          // Keeping it shrinks seven spaces; both overflows fit a quarter of them.
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "justified-prose-shrink-or-stretch",
              runs: [{ kind: "text", text: "a a a a a a a b c" }],
              attrs: { alignment: "justify" },
            },
            78,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measure.lines).toHaveLength(2);
          expect(measure.lines[0]?.toChar).toBe(expectedToChar);
        },
        {
          charWidth: (char) => {
            if (char === " ") return 1;
            if (char === "b") return 1 + overflow;
            return 10;
          },
        },
      );
    },
  );

  test("contracts a final line admitted within the space budget", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-prose-final-space-contraction",
            runs: [{ kind: "text", text: "a a a a a a a b" }],
            attrs: { alignment: "justify" },
          },
          80,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]?.justificationPaint).toEqual({
          type: "space-contraction",
          contractionPx: expect.closeTo(1.6, 5),
        });
      },
      {
        charWidth: (char) => {
          if (char === " ") return 1;
          if (char === "b") return 4.6;
          return 10;
        },
      },
    );
  });

  test.each([
    {
      label: "accepts modern indented justified prose within the bound",
      overflow: 2.4,
      attrs: {
        alignment: "justify",
        indent: { left: 36 },
      } satisfies ParagraphAttrs,
      maxWidth: 136,
      expectedLines: 1,
      expectedPaint: true,
    },
    {
      label: "rejects modern indented justified prose beyond the bound",
      overflow: 2.6,
      attrs: {
        alignment: "justify",
        indent: { left: 36 },
      } satisfies ParagraphAttrs,
      maxWidth: 136,
      expectedLines: 2,
      expectedPaint: false,
    },
    {
      label: "rejects legacy indented justified prose",
      overflow: 2.4,
      attrs: {
        alignment: "justify",
        indent: { left: 36 },
        justificationCompatibility: { type: "legacy" },
      } satisfies ParagraphAttrs,
      maxWidth: 136,
      expectedLines: 2,
      expectedPaint: false,
    },
    {
      label: "rejects non-justified indented prose",
      overflow: 2.4,
      attrs: {
        alignment: "left",
        indent: { left: 36 },
      } satisfies ParagraphAttrs,
      maxWidth: 136,
      expectedLines: 2,
      expectedPaint: false,
    },
    {
      label:
        "accepts zero-indent non-list justified prose within the space budget",
      overflow: 2.4,
      attrs: {
        alignment: "justify",
        indent: { left: 0 },
      } satisfies ParagraphAttrs,
      maxWidth: 100,
      expectedLines: 1,
      expectedPaint: true,
    },
    {
      label:
        "rejects zero-indent non-list justified prose beyond the space budget",
      overflow: 2.6,
      attrs: {
        alignment: "justify",
        indent: { left: 0 },
      } satisfies ParagraphAttrs,
      maxWidth: 100,
      expectedLines: 2,
      expectedPaint: false,
    },
  ])(
    "$label",
    ({ overflow, attrs, maxWidth, expectedLines, expectedPaint }) => {
      withFakeTextMeasure(
        () => {
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "justified-prose-final-line-contraction",
              runs: [{ kind: "text", text: `${"a ".repeat(10)}bbb` }],
              attrs,
            },
            maxWidth,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measure.lines).toHaveLength(expectedLines);
          expect(
            measure.lines[0]?.justificationPaint?.type === "space-contraction",
          ).toBe(expectedPaint);
        },
        // Ten 1 px words and spaces leave 80 px for the final token, which
        // overflows the 100 px measure by `overflow`.
        { charWidth: (char) => (char === "b" ? (80 + overflow) / 3 : 1) },
      );
    },
  );

  test("ignores unused tab stops when choosing justified prose shrink tolerance", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-unused-tab-stop",
            runs: [{ kind: "text", text: spaceRichText }],
            attrs: {
              alignment: "justify",
              indent: { firstLine: 48 },
              tabs: [{ val: "start", pos: 360 }],
            },
          },
          148,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
      },
      {
        charWidth: ordinarySpaceRichWidth,
      },
    );
  });

  test("keeps literal-tab first-line legal prose on the conservative shrink tolerance", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-literal-tabbed-first-line",
            runs: [
              { kind: "text", text: "x" },
              { kind: "tab" },
              { kind: "text", text },
            ],
            attrs: {
              alignment: "justify",
              indent: { firstLine: 48 },
            },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("uses measured spaces with configured but unused tab stops", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-hanging-tab",
            runs: [{ kind: "text", text: spaceRichText }],
            attrs: {
              alignment: "justify",
              indent: { firstLine: 0 },
              tabs: [{ val: "start", pos: 360 }],
            },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
      },
      {
        charWidth: ordinarySpaceRichWidth,
      },
    );
  });

  test("uses the literal-tab continuation tolerance after the first line", () => {
    const continuationText = `${"a".repeat(101)}c`;
    const continuationWidth = (char: string): number =>
      char === "c" ? 0.65 : 1;

    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-tabbed-continuation",
            runs: [
              { kind: "text", text: "x" },
              { kind: "tab" },
              { kind: "lineBreak" },
              { kind: "text", text: continuationText },
            ],
            attrs: {
              alignment: "justify",
              indent: { firstLine: 48 },
            },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: continuationWidth,
      },
    );
  });

  test("keeps justified list items on the conservative shrink tolerance", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-item",
            runs: [{ kind: "text", text }],
            attrs: {
              alignment: "justify",
              listMarker: "•",
            },
          },
          100,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("bases default list marker shrink on measured compressible spaces", () => {
    withFakeTextMeasure(
      () => {
        const spaceRichMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-space-budget",
            runs: [
              { kind: "text", text: `${"a ".repeat(8)}${"b".repeat(24)}` },
            ],
            attrs: {
              alignment: "justify",
              indent: { left: 24, hanging: 24 },
              listMarker: "1.",
            },
          },
          53,
          { fieldValues: NO_FIELD_VALUES },
        );
        const spacePoorMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-small-space-budget",
            runs: [{ kind: "text", text: `${"a".repeat(29)} bbb` }],
            attrs: {
              alignment: "justify",
              indent: { left: 24, hanging: 24 },
              listMarker: "1.",
            },
          },
          53,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(spaceRichMeasure.lines).toHaveLength(1);
        expect(spacePoorMeasure.lines).toHaveLength(2);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test.each([
    { line: "first", overflow: 0.9, keeps: true },
    { line: "first", overflow: 1.5, keeps: false },
    { line: "continuation", overflow: 0.9, keeps: true },
    { line: "continuation", overflow: 1.5, keeps: false },
  ])(
    "weighs shrink against stretch on a list $line line overflowing by $overflow px",
    ({ line, overflow, keeps }) => {
      withFakeTextMeasure(
        () => {
          const prose = { kind: "text" as const, text: "a a a a a a a b c" };
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: `justified-list-${line}-shrink-or-stretch`,
              runs:
                line === "first"
                  ? [prose]
                  : [{ kind: "text", text: "x" }, { kind: "lineBreak" }, prose],
              attrs: {
                alignment: "justify",
                listMarker: "1.",
                indent: { left: 36, hanging: 36 },
              },
            },
            114,
            { fieldValues: NO_FIELD_VALUES },
          );

          const proseLine = measure.lines[line === "first" ? 0 : 1];
          expect(proseLine?.toChar).toBe(keeps ? 16 : 14);
        },
        {
          charWidth: (char) => {
            if (char === " ") return 1;
            if (char === "b") return 1 + overflow;
            return 10;
          },
        },
      );
    },
  );

  test.each([
    { overflow: 0.9, keeps: true },
    { overflow: 1.5, keeps: false },
  ])(
    "weighs shrink against stretch after a literal tab into a hanging indent overflowing by $overflow px",
    ({ overflow, keeps }) => {
      withFakeTextMeasure(
        () => {
          const measure = measureParagraph(
            {
              kind: "paragraph",
              id: "justified-literal-hanging-tab-shrink-or-stretch",
              runs: [
                { kind: "tab" },
                { kind: "text", text: "a a a a a a a b c" },
              ],
              attrs: {
                alignment: "justify",
                indent: { left: 36, hanging: 36 },
              },
            },
            114,
            { fieldValues: NO_FIELD_VALUES },
          );

          expect(measure.lines[0]?.toRun).toBe(1);
          expect(measure.lines[0]?.toChar).toBe(keeps ? 16 : 14);
        },
        {
          charWidth: (char) => {
            if (char === " ") return 1;
            if (char === "b") return 1 + overflow;
            return 10;
          },
        },
      );
    },
  );

  test("does not shrink spaces before a tab to fit text after it", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-spaces-before-tab",
            // Nine spaces before the tab could absorb the 2 px overflow of
            // "ccc"; the single space after it cannot.
            runs: [
              { kind: "text", text: "a a a a a a a a a" },
              { kind: "tab" },
              { kind: "text", text: "bbbbbbbbbb ccc" },
            ],
            attrs: {
              alignment: "justify",
              indent: { left: 36, hanging: 36 },
            },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[1]?.fromRun).toBe(2);
        expect(measure.lines[1]?.fromChar).toBe(11);
      },
      {
        charWidth: (char) => {
          if (char === " ") return 3;
          if (char === "b") return 10;
          if (char === "c") return 21;
          return 1;
        },
      },
    );
  });

  test("bases full-hanging list continuation shrink on measured spaces", () => {
    withFakeTextMeasure(
      () => {
        const spaceRichMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-continuation",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: spaceRichText },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 36 },
            },
          },
          136.4,
          { fieldValues: NO_FIELD_VALUES },
        );
        const spacePoorMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-small-continuation-budget",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 36 },
            },
          },
          136.4,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(spaceRichMeasure.lines).toHaveLength(2);
        expect(spacePoorMeasure.lines).toHaveLength(3);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("plans space-contraction paint only for an admitted paragraph-tail token", () => {
    const prefix = "a ".repeat(10);
    const tail = "b".repeat(103);

    withFakeTextMeasure(
      () => {
        const finalTokenMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-final-token-contraction",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${prefix}${tail}` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );
        const intermediateTokenMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-intermediate-token-contraction",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${prefix}${tail} c` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(finalTokenMeasure.lines).toHaveLength(2);
        expect(finalTokenMeasure.lines.at(-1)?.justificationPaint?.type).toBe(
          "space-contraction",
        );
        expect(
          finalTokenMeasure.lines.at(-1)?.justificationPaint?.contractionPx,
        ).toBeCloseTo(2.4);
        expect(intermediateTokenMeasure.lines).toHaveLength(3);
        expect(
          intermediateTokenMeasure.lines.at(1)?.justificationPaint,
        ).toBeUndefined();
      },
      { charWidth: (char) => (char === "b" ? 0.8 : 1) },
    );
  });

  test("keeps an admitted plan on the final line before an ignorable cached boundary suffix", () => {
    const prefix = "a ".repeat(10);
    const tail = "b".repeat(103);

    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-final-token-cached-boundary",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${prefix}${tail}` },
              { kind: "renderedPageBreak" },
              { kind: "text", text: "" },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        const plannedLineIndex = measure.lines.findIndex(
          (line) => line.justificationPaint?.type === "space-contraction",
        );
        expect(plannedLineIndex).toBe(measure.lines.length - 1);
        expect(
          measure.lines.at(-1)?.justificationPaint?.contractionPx,
        ).toBeCloseTo(2.4);
      },
      { charWidth: (char) => (char === "b" ? 0.8 : 1) },
    );
  });

  test("separates CJK hanging punctuation from admitted final-list space contraction", () => {
    const finalText = `${"a ".repeat(10)}${"b".repeat(82)}。`;

    withFakeTextMeasure(
      () => {
        const paragraph = (overflowPunctuation: boolean): ParagraphBlock => ({
          kind: "paragraph",
          id: `justified-list-cjk-hanging-${String(overflowPunctuation)}`,
          runs: [
            { kind: "text", text: "first line" },
            { kind: "lineBreak" },
            { kind: "text", text: finalText, language: { eastAsia: "zh-CN" } },
          ],
          attrs: {
            alignment: "justify",
            defaultEastAsiaFontFamily: "MS Mincho",
            listMarker: "1.",
            indent: { left: 36, hanging: 18 },
            overflowPunctuation,
          },
        });

        const hanging = measureParagraph(paragraph(true), 136, {
          fieldValues: NO_FIELD_VALUES,
        });
        const contained = measureParagraph(paragraph(false), 136, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(hanging.lines).toHaveLength(2);
        expect(hanging.lines.at(-1)?.width).toBe(103);
        expect(hanging.lines.at(-1)?.hangingPunctuationWidth).toBe(1);
        expect(hanging.lines.at(-1)?.justificationPaint).toEqual({
          type: "space-contraction",
          contractionPx: 2,
        });
        expect(contained.lines).toHaveLength(3);
        expect(contained.lines.at(-1)?.justificationPaint).toBeUndefined();
      },
      { charWidth: fixedCharWidth(1) },
    );
  });

  test("preserves hanging allowance through collapsed whitespace and clears it after visible content", () => {
    withFakeTextMeasure(
      () => {
        const paragraph = (afterPunctuation: string): ParagraphBlock => ({
          kind: "paragraph",
          id: "justified-list-hanging-first-line",
          runs: [
            { kind: "text", text: "甲。", language: { eastAsia: "zh-CN" } },
            { kind: "text", text: afterPunctuation },
            { kind: "lineBreak" },
            { kind: "text", text: "a" },
          ],
          attrs: {
            alignment: "justify",
            defaultEastAsiaFontFamily: "MS Mincho",
            listMarker: "1.",
            overflowPunctuation: true,
          },
        });

        expect(
          measureParagraph(paragraph(" "), 100, {
            fieldValues: NO_FIELD_VALUES,
          }).lines.at(0)?.hangingPunctuationWidth,
        ).toBe(1);
        expect(
          measureParagraph(paragraph(" a"), 100, {
            fieldValues: NO_FIELD_VALUES,
          }).lines.at(0)?.hangingPunctuationWidth,
        ).toBeUndefined();
      },
      { charWidth: fixedCharWidth(1) },
    );
  });

  test("wraps an unbreakable paragraph tail beyond its sparse ASCII-space budget", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-sparse-final-tail",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${"a".repeat(96)} bbb` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(3);
        expect(measure.lines.at(1)?.toChar).toBe(97);
        expect(measure.lines.at(-1)?.justificationPaint).toBeUndefined();
      },
      { charWidth: (char) => (char === "b" ? 1.2 : 1) },
    );
  });

  test("does not expose a contraction paint plan when a sparse tail needs only rounding", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-rounded-final-tail",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${"a".repeat(96)} bbb` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines.at(-1)?.justificationPaint).toBeUndefined();
      },
      { charWidth: (char) => (char === "b" ? 1.1 : 1) },
    );
  });

  test("does not expose a final-text paint plan for single-line lists or opaque final runs", () => {
    withFakeTextMeasure(
      () => {
        const attrs = {
          alignment: "justify",
          listMarker: "1.",
          indent: { left: 36, hanging: 18 },
        } as const satisfies ParagraphAttrs;
        const singleLine = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-single-line-list-no-final-budget",
            runs: [{ kind: "text", text: "alpha beta" }],
            attrs,
          },
          300,
          { fieldValues: NO_FIELD_VALUES },
        );
        const fieldTail = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-field-tail-no-final-budget",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "field", fieldType: "OTHER", fallback: "alpha beta" },
            ],
            attrs,
          },
          300,
          { fieldValues: NO_FIELD_VALUES },
        );
        const mathTail = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-math-tail-no-final-budget",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: "alpha beta " },
              {
                kind: "math",
                display: "inline",
                ommlXml: "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
                plainText: "x",
              },
            ],
            attrs,
          },
          300,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(singleLine.lines.at(-1)?.justificationPaint).toBeUndefined();
        expect(fieldTail.lines.at(-1)?.justificationPaint).toBeUndefined();
        expect(mathTail.lines.at(-1)?.justificationPaint).toBeUndefined();
      },
      { charWidth: fixedCharWidth(1) },
    );
  });

  test("does not treat non-breaking spaces as compressible list-continuation spaces", () => {
    const continuationText = `${"a".repeat(50)} ${"a".repeat(47)} \u00a0bbb`;

    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-list-nonbreaking-space",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: continuationText },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 36 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(3);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("uses the measured-space budget for full-hanging list continuations", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-standard-list-continuation",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: spaceRichText },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 24, hanging: 24 },
            },
          },
          124.4,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(2);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("counts spaces inside opaque field runs but not native math", () => {
    const opaqueSpaceRichText = `${"a ".repeat(10)}b`;
    const opaqueSpacePoorText = `${"a".repeat(19)} b`;
    const measureOpaqueRun = (run: Run) =>
      measureParagraph(
        {
          kind: "paragraph",
          id: "justified-opaque-run-space-budget",
          runs: [{ kind: "text", text: "x" }, run],
          attrs: { alignment: "justify" },
        },
        21.3,
        { fieldValues: NO_FIELD_VALUES },
      );
    const measureResolvedField = () =>
      measureParagraph(
        {
          kind: "paragraph",
          id: "justified-resolved-field-space-budget",
          runs: [
            { kind: "text", text: "x" },
            {
              kind: "field",
              fieldType: "OTHER",
              fallback: opaqueSpacePoorText,
              pmStart: 1,
            },
          ],
          attrs: { alignment: "justify" },
        },
        21.3,
        {
          fieldValues: new Map([
            [1, { type: "fixed", text: opaqueSpaceRichText }],
          ]),
        },
      );

    withFakeTextMeasure(
      () => {
        const fieldRich = measureOpaqueRun({
          kind: "field",
          fieldType: "OTHER",
          fallback: opaqueSpaceRichText,
        });
        const fieldPoor = measureOpaqueRun({
          kind: "field",
          fieldType: "OTHER",
          fallback: opaqueSpacePoorText,
        });
        const mathRich = measureOpaqueRun({
          kind: "math",
          display: "inline",
          ommlXml:
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a b</m:t></m:r></m:oMath>',
          plainText: opaqueSpaceRichText,
        });

        expect(fieldRich.lines).toHaveLength(1);
        expect(fieldPoor.lines).toHaveLength(2);
        expect(measureResolvedField().lines).toHaveLength(1);
        expect(mathRich.lines).toHaveLength(2);
      },
      { charWidth: fixedCharWidth(1) },
    );
  });

  test("wraps a shallow full-hanging list continuation beyond its one-space budget", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-shallow-list-continuation",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 18, hanging: 18 },
            },
          },
          118,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(3);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("bases inset list continuation fitting on compressible spaces", () => {
    withFakeTextMeasure(
      () => {
        const spaceRichMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-inset-list-space-budget",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text: `${"a ".repeat(10)}${"a".repeat(60)}bbb` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );
        const spacePoorMeasure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-inset-list-small-space-budget",
            runs: [
              { kind: "text", text: "first line" },
              { kind: "lineBreak" },
              { kind: "text", text },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 36, hanging: 18 },
            },
          },
          136,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(spaceRichMeasure.lines).toHaveLength(2);
        expect(spacePoorMeasure.lines).toHaveLength(3);
      },
      {
        charWidth: fractionalWidth,
      },
    );
  });

  test("wraps a trailing token beyond the inset-list continuation allowance", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "justified-inset-list-boundary",
            runs: [
              { kind: "text", text: "x" },
              { kind: "lineBreak" },
              { kind: "text", text: `${"a".repeat(89)} bbb` },
            ],
            attrs: {
              alignment: "justify",
              listMarker: "1.",
              indent: { left: 20, hanging: 10 },
            },
          },
          110,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(3);
      },
      {
        charWidth: (char) => (char === "b" ? 0.465 : 1),
      },
    );
  });
});

describe("measureParagraph document default tab interval", () => {
  test("advances consecutive tabs on the authored grid", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureParagraph(
          {
            kind: "paragraph",
            id: "authored-default-tabs",
            runs: [
              { kind: "text", text: "a".repeat(41) },
              { kind: "tab" },
              { kind: "tab" },
              { kind: "text", text: "x" },
            ],
            attrs: { defaultTabStopTwips: 600 },
          },
          200,
          { fieldValues: NO_FIELD_VALUES },
        );

        expect(measure.lines).toHaveLength(1);
        expect(measure.lines[0]?.width).toBe(121);
      },
      { charWidth: () => 1 },
    );
  });
});

describe("inline image paragraph measurement", () => {
  test("image-only line uses the authored image footprint", () => {
    const imageHeight = 29;
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "img1",
        pmStart: 0,
        pmEnd: 1,
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 186,
            height: imageHeight,
            pmStart: 0,
            pmEnd: 1,
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.lines[0]?.lineHeight).toBe(imageHeight);
    expect(measure.lines[0]?.ascent).toBe(imageHeight);
    expect(measure.lines[0]?.descent).toBe(0);
  });

  test("advances floating-zone y offsets by image-inflated line height", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "img-float",
          runs: [
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 35,
              height: 90,
            },
            { kind: "text", text: "iiii" },
          ],
        },
        40,
        {
          fieldValues: NO_FIELD_VALUES,
          floatingZones: [
            {
              leftMargin: 35,
              rightMargin: 0,
              topY: 20,
              bottomY: 80,
            },
          ],
        },
      );

      expect(measure.lines).toHaveLength(2);
      expect(measure.lines.at(1)?.leftOffset).toBeUndefined();
      expect(measure.lines.at(1)?.width).toBe(20);
    }, fakeMeasure);
  });

  // Regression: a logo + label header line (image flowing alongside text) used
  // to inherit the image-only branch's `imageH + descent*2` line box, which
  // centered the text inside an inflated band and left it floating above the
  // paragraph border (eigenpal #580). Word baseline-aligns the row and sizes
  // the line as `imageH + text descent`.
  test("image-with-text line sizes as imageH + text descent (baseline-aligned)", () => {
    withFakeTextMeasure(() => {
      const imageHeight = 40;
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "logo-label",
          runs: [
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 80,
              height: imageHeight,
            },
            { kind: "text", text: "Header" },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      const line = measure.lines.at(0);
      expect(line).toBeDefined();
      // Line height should equal imageH + a single descent buffer; the
      // image-alone branch would emit imageH + descent*2, so check that the
      // height is strictly less than that.
      const descent = line?.descent ?? 0;
      expect(descent).toBeGreaterThan(0);
      expect(line?.lineHeight).toBe(imageHeight + descent);
      expect(line?.ascent).toBe(imageHeight);
    }, fakeMeasure);
  });

  test("image-only line does not add text descent", () => {
    const imageHeight = 40;
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "logo-alone",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 80,
            height: imageHeight,
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    const line = measure.lines.at(0);
    expect(line).toBeDefined();
    expect(line?.lineHeight).toBe(imageHeight);
    expect(line?.ascent).toBe(imageHeight);
    expect(line?.descent).toBe(0);
  });

  test("embedded-object preview uses its authored box as the exact line height", () => {
    const imageHeight = 40;
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "object-preview",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 80,
            height: imageHeight,
            exactLineHeight: true,
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.lines[0]).toMatchObject({
      lineHeight: imageHeight,
      ascent: imageHeight,
      descent: 0,
    });
    expect(measure.totalHeight).toBe(imageHeight);
  });

  test("inline image footprint includes its wp:inline distT/distB", () => {
    withFakeTextMeasure(() => {
      // distTop/distBottom = 8 each = 16px of extra footprint; the line
      // height must reserve that or the painter's per-image margin spills
      // past the line's reserved height.
      const imageHeight = 20;
      const distTop = 8;
      const distBottom = 8;
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "logo-dist",
          runs: [
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 80,
              height: imageHeight,
              distTop,
              distBottom,
            },
            { kind: "text", text: "Header" },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      const line = measure.lines.at(0);
      expect(line).toBeDefined();
      const descent = line?.descent ?? 0;
      // Footprint = imageHeight + distTop + distBottom; the image-with-text
      // branch adds a single descent buffer below baseline.
      expect(line?.lineHeight).toBe(
        imageHeight + distTop + distBottom + descent,
      );
    }, fakeMeasure);
  });

  // Regression (eigenpal/docx-editor#767, fixes #766): an inline image that
  // wraps to its own line must inflate only the line it lands on. The footprint
  // was recorded on the current line *before* the wrap check, so the preceding
  // text line inflated to image height while the image's own line stayed
  // text-height — and following content painted over the overflowing image.
  test("inline image that wraps reserves its height on its own line, not the text line", () => {
    withFakeTextMeasure(() => {
      const imageHeight = 151;
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "wrap-img",
          runs: [
            { kind: "text", text: "Some preceding text" },
            // One px shy of the column, so any preceding text forces the image
            // onto its own line where it still fits.
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 599,
              height: imageHeight,
            },
            { kind: "text", text: "Description" },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines.length).toBeGreaterThanOrEqual(2);
      // The preceding text line stays text-height, not inflated to the image.
      expect(measure.lines.at(0)?.lineHeight ?? 0).toBeLessThan(imageHeight);
      // The image lands on the next line, which reserves its full height.
      expect(measure.lines.at(1)?.lineHeight ?? 0).toBeGreaterThanOrEqual(
        imageHeight,
      );
    }, fakeMeasure);
  });

  test("inline image that fits inline still grows its shared line to image height", () => {
    withFakeTextMeasure(() => {
      const imageHeight = 151;
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "fit-img",
          runs: [
            { kind: "text", text: "Hi" },
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 100,
              height: imageHeight,
            },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.lineHeight ?? 0).toBeGreaterThanOrEqual(
        imageHeight,
      );
    }, fakeMeasure);
  });

  // An inline image that is the only run on its line stays on that line even
  // when it is wider than the column, instead of being wrapped to a fresh blank
  // row above it — wrapping an image that is already alone can't make it fit.
  // The measurer reserves its intrinsic box (the painter caps the paint with
  // CSS max-width:100%; see measureParagraph.ts). (eigenpal/docx-editor#760.)
  test("inline image wider than the column stays on its line and reserves its full height", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "wide-img",
          runs: [
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 1200,
              height: 800,
            },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      // No spurious leading empty line; the image is the only line.
      expect(measure.lines).toHaveLength(1);
      // The intrinsic height (800) is reserved, never under-reserved.
      expect(measure.lines.at(0)?.lineHeight ?? 0).toBeGreaterThanOrEqual(800);
    }, fakeMeasure);
  });

  // Regression: a 100×200 inline image rotated 90° should reserve a 200×100
  // axis-aligned bbox in the measurer, matching the painter's wrapper span
  // (eigenpal #424 follow-up; gemini/codex review on PR 518). Without this,
  // following text wrapped too early horizontally and the next line could
  // overlap vertically.
  test("rotated inline image reserves its bbox width on the line", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "img-rot-w",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 100,
            height: 200,
            transform: "rotate(90deg)",
          },
        ],
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    const line = measure.lines.at(0);
    expect(line).toBeDefined();
    // bbox width = 200 (swapped from 100×200). The raw run.width would be 100.
    expect(line?.width).toBe(200);
  });

  test("rotated inline image reserves its bbox height on the line", () => {
    const imageWidth = 200;
    const imageHeight = 100;
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "img-rot-h",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: imageWidth,
            height: imageHeight,
            transform: "rotate(90deg)",
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    const line = measure.lines.at(0);
    expect(line).toBeDefined();
    // bbox height = imageWidth (swapped). With the previous bug the line
    // would reserve `imageHeight` (100), which is shorter than the painted
    // bbox (200) and would let the next line overlap the rotated picture.
    expect(line?.ascent).toBeGreaterThanOrEqual(imageWidth);
  });

  test("rotated portrait→landscape inline image wraps onto a new line when bbox exceeds availableWidth", () => {
    withFakeTextMeasure(() => {
      // Container width 150; raw run.width = 100 would fit, but the rotated
      // bbox width = 200 should force a wrap onto its own line.
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "img-rot-wrap",
          runs: [
            { kind: "text", text: "x" },
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 100,
              height: 200,
              transform: "rotate(90deg)",
            },
          ],
        },
        150,
        { fieldValues: NO_FIELD_VALUES },
      );

      // Two lines: leading text on one, the rotated image alone on the next.
      expect(measure.lines.length).toBeGreaterThanOrEqual(2);
      expect(measure.lines.at(-1)?.width).toBe(200);
    }, fakeMeasure);
  });

  test("inline image with no rotation keeps raw width on the line", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "img-no-rot",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 100,
            height: 200,
          },
        ],
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    const line = measure.lines.at(0);
    expect(line).toBeDefined();
    expect(line?.width).toBe(100);
  });
});

describe("math paragraph measurement", () => {
  test("stacked inline math reserves extra line height", () => {
    withFakeTextMeasure(() => {
      const token = (text: string) => ({
        kind: "token" as const,
        text,
        bold: false,
        italic: true,
        operator: false,
      });
      const inlineMeasure = measureParagraph(
        {
          kind: "paragraph",
          id: "math-inline",
          runs: [
            {
              kind: "math",
              display: "inline",
              ommlXml: "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
              mathLayout: token("x"),
              plainText: "x",
              fontSize: 11,
            },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );
      const stackedMeasure = measureParagraph(
        {
          kind: "paragraph",
          id: "math-stacked",
          runs: [
            {
              kind: "math",
              display: "inline",
              ommlXml:
                "<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>",
              mathLayout: {
                kind: "group",
                tag: "mfrac",
                children: [token("a"), token("b")],
              },
              plainText: "a/b",
              fontSize: 11,
            },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      const inlineLineHeight = inlineMeasure.lines.at(0)?.lineHeight ?? 0;
      const stackedLineHeight = stackedMeasure.lines.at(0)?.lineHeight ?? 0;
      expect(stackedLineHeight).toBeGreaterThan(inlineLineHeight + 10);
    }, fakeMeasure);
  });
});

describe("block image rotation measurement", () => {
  // The painter wraps a rotated block image in an axis-aligned bbox
  // (`renderBlockImage`, eigenpal #424). The measurer has to reserve the
  // same rotated bbox height; otherwise the painter's container overflows
  // the line box and the next paragraph paints on top of the rotated
  // landscape image (codex PR #521 review).
  test("rotated block image reserves the rotated bbox height (270deg landscape)", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "rot-block",
        pmStart: 0,
        pmEnd: 1,
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 120,
            height: 60,
            displayMode: "block",
            transform: "rotate(270deg)",
            distTop: 6,
            distBottom: 6,
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    // Rotated bbox of 120x60 at 270deg is 60x120: reserve the 120px
    // rotated height plus the default 6+6 margins, not the intrinsic
    // 60px height the un-rotated path used.
    expect(measure.lines[0]?.lineHeight).toBeGreaterThanOrEqual(120 + 12);
  });

  test("un-rotated block image still reserves the intrinsic height", () => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "noop-block",
        pmStart: 0,
        pmEnd: 1,
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 120,
            height: 60,
            displayMode: "block",
            distTop: 6,
            distBottom: 6,
          },
        ],
        attrs: {
          defaultFontSize: 11,
          defaultFontFamily: "Calibri",
        },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );

    expect(measure.lines[0]?.lineHeight).toBeGreaterThanOrEqual(60 + 12);
    expect(measure.lines[0]?.lineHeight).toBeLessThan(120);
  });

  test("positioned top-and-bottom artwork stays out of paragraph flow", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "positioned-band",
          runs: [
            {
              kind: "image",
              src: "data:image/png;base64,",
              width: 600,
              height: 95,
              displayMode: "block",
              wrapType: "topAndBottom",
              position: {
                horizontal: { relativeTo: "page", posOffset: 0 },
                vertical: { relativeTo: "page", posOffset: 0 },
              },
            },
            { kind: "text", text: "Body text" },
          ],
        },
        600,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(1);
      expect(measure.lines.at(0)?.lineHeight).toBeLessThan(95);
    }, fakeMeasure);
  });
});

describe("paragraph indentation measurement", () => {
  test("negative side indents widen the measured line box", () => {
    withFakeTextMeasure(() => {
      const block = {
        kind: "paragraph" as const,
        id: "negative-indent",
        runs: [
          {
            kind: "text" as const,
            text: "aaaaaaaaaaaaaaaaaaaaaaaaaa",
            fontSize: 11,
          },
        ],
        attrs: {
          indent: {
            left: -20,
            right: -10,
          },
        },
      };

      expect(
        measureParagraph(block, 100, { fieldValues: NO_FIELD_VALUES }).lines,
      ).toHaveLength(1);
    }, fakeMeasure);
  });
});

describe("all-caps paragraph measurement", () => {
  test("builds canvas font strings with the rendered DOCX bold weight", () => {
    const font = buildFontString({
      fontFamily: "Arial",
      fontSize: 12,
      bold: true,
    });

    expect(font).toContain("700");
    expect(font).not.toContain("bold");
  });

  test("measures all-caps runs using uppercase glyph widths", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "caps",
          runs: [{ kind: "text", text: "iiii", allCaps: true }],
        },
        25,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
    }, fakeMeasure);
  });

  test("measures horizontally scaled runs using scaled glyph widths", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "scaled",
          runs: [{ kind: "text", text: "iiii", horizontalScale: 150 }],
        },
        25,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
    }, fakeMeasure);
  });

  test("measures small-caps runs using small-caps glyph widths", () => {
    withFakeTextMeasure(() => {
      const measure = measureParagraph(
        {
          kind: "paragraph",
          id: "small-caps",
          runs: [{ kind: "text", text: "iiii", smallCaps: true }],
        },
        25,
        { fieldValues: NO_FIELD_VALUES },
      );

      expect(measure.lines).toHaveLength(2);
    }, fakeMeasure);
  });

  test("measures a synthesized small cap at SMALL_CAPS_SCALE of the plain glyph's width", () => {
    // Measured at that literal, smaller font size (not the full-size advance
    // scaled by arithmetic — see smallCapsCasing.ts), so it agrees with a
    // shaping backend's own hinting the way an arithmetic post-scale cannot;
    // a size-sensitive fake is what makes that distinction observable.
    withFakeTextMeasure(
      () => {
        const [fullWidth] = getRunCharWidths({ kind: "text", text: "I" });
        const expected = (fullWidth ?? 0) * SMALL_CAPS_SCALE;
        for (const width of getRunCharWidths({
          kind: "text",
          text: "ii",
          smallCaps: true,
        })) {
          expect(width).toBeCloseTo(expected, 9);
        }
      },
      { charWidth: sizeProportionalCharWidth },
    );
  });

  test("includes small-caps formatting in paragraph cache keys", () => {
    const plainHash = hashParagraphBlock({
      kind: "paragraph",
      id: "plain",
      runs: [{ kind: "text", text: "iiii" }],
    });
    const smallCapsHash = hashParagraphBlock({
      kind: "paragraph",
      id: "small-caps",
      runs: [{ kind: "text", text: "iiii", smallCaps: true }],
    });

    expect(smallCapsHash).not.toBe(plainHash);
  });

  test("includes character spacing in paragraph cache keys", () => {
    const plainHash = hashParagraphBlock({
      kind: "paragraph",
      id: "plain",
      runs: [{ kind: "text", text: "iiii" }],
    });
    const spacedHash = hashParagraphBlock({
      kind: "paragraph",
      id: "spaced",
      runs: [{ kind: "text", text: "iiii", letterSpacing: 1.5 }],
    });

    expect(spacedHash).not.toBe(plainHash);
  });

  test("includes the East Asian font in paragraph cache keys", () => {
    // Measurement now depends on eastAsiaFontFamily, so the cache key must too —
    // otherwise a CJK run keeps stale measurements when only its EA face changes.
    const minchoHash = hashParagraphBlock({
      kind: "paragraph",
      id: "mincho",
      runs: [{ kind: "text", text: "日本語", eastAsiaFontFamily: "MS Mincho" }],
    });
    const gothicHash = hashParagraphBlock({
      kind: "paragraph",
      id: "gothic",
      runs: [{ kind: "text", text: "日本語", eastAsiaFontFamily: "MS Gothic" }],
    });

    expect(minchoHash).not.toBe(gothicHash);
  });
});

describe("CJK line breaking", () => {
  test("fills the remaining width on a line before wrapping CJK characters", () => {
    withFakeTextMeasure(
      () => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "cjk-wrap",
          pmStart: 0,
          pmEnd: 8,
          runs: [
            { kind: "text", text: "AAAA" },
            { kind: "text", text: "一二三四", eastAsiaFontFamily: "MS Mincho" },
          ],
        };

        const measure = measureParagraph(block, 50, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.toRun).toBe(1);
        expect(measure.lines[0]?.toChar).toBe(1);
        expect(measure.lines[1]?.fromRun).toBe(1);
        expect(measure.lines[1]?.fromChar).toBe(1);
        expect(measure.lines[1]?.toChar).toBe(4);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("does not wrap preceding Latin text when the next CJK character does not fit", () => {
    withFakeTextMeasure(
      () => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "cjk-wrap-boundary",
          pmStart: 0,
          pmEnd: 8,
          runs: [
            { kind: "text", text: "AAAA" },
            { kind: "text", text: "一二三四", eastAsiaFontFamily: "MS Mincho" },
          ],
        };

        const measure = measureParagraph(block, 45, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.toRun).toBe(0);
        expect(measure.lines[0]?.toChar).toBe(4);
        expect(measure.lines[1]?.fromRun).toBe(1);
        expect(measure.lines[1]?.fromChar).toBe(0);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("justified paragraphs hang punctuation unless w:overflowPunct is disabled", () => {
    withFakeTextMeasure(
      () => {
        const paragraph = (overflowPunctuation?: boolean): ParagraphBlock => ({
          kind: "paragraph",
          id: `cjk-overflow-punctuation-${String(overflowPunctuation)}`,
          runs: [
            { kind: "text", text: "中文。", language: { eastAsia: "zh-CN" } },
          ],
          attrs: {
            alignment: "justify",
            overflowPunctuation,
            defaultEastAsiaFontFamily: "MS Mincho",
          },
        });

        expect(
          measureParagraph(paragraph(false), 20, {
            fieldValues: NO_FIELD_VALUES,
          }).lines,
        ).toHaveLength(2);
        for (const hanging of [
          measureParagraph(paragraph(), 20, { fieldValues: NO_FIELD_VALUES }),
          measureParagraph(paragraph(true), 20, {
            fieldValues: NO_FIELD_VALUES,
          }),
        ]) {
          expect(hanging.lines).toHaveLength(1);
          expect(hanging.lines[0]?.width).toBe(30);
        }
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("keeps Latin punctuation inside the line extent", () => {
    withFakeTextMeasure(
      () => {
        const paragraph: ParagraphBlock = {
          kind: "paragraph",
          id: "latin-overflow-punctuation",
          runs: [{ kind: "text", text: "AB,", language: { val: "en-US" } }],
          attrs: {
            alignment: "justify",
            overflowPunctuation: true,
            defaultEastAsiaFontFamily: "MS Mincho",
          },
        };

        const measure = measureParagraph(paragraph, 20, {
          fieldValues: NO_FIELD_VALUES,
        });

        expect(measure.lines).toHaveLength(2);
        expect(measure.lines[0]?.toChar).toBe(2);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("does not hang opening punctuation", () => {
    withFakeTextMeasure(
      () => {
        const paragraph: ParagraphBlock = {
          kind: "paragraph",
          id: "cjk-opening-punctuation",
          runs: [
            { kind: "text", text: "中文（", language: { eastAsia: "zh-CN" } },
          ],
          attrs: {
            alignment: "justify",
            overflowPunctuation: true,
            defaultEastAsiaFontFamily: "MS Mincho",
          },
        };

        expect(
          measureParagraph(paragraph, 20, { fieldValues: NO_FIELD_VALUES })
            .lines.length,
        ).toBeGreaterThan(1);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("hangs a document-specific prohibited line-start character", () => {
    withFakeTextMeasure(
      () => {
        const paragraph: ParagraphBlock = {
          kind: "paragraph",
          id: "custom-hanging-punctuation",
          runs: [
            { kind: "text", text: "中文※", language: { eastAsia: "zh-CN" } },
          ],
          attrs: {
            alignment: "justify",
            defaultEastAsiaFontFamily: "MS Mincho",
            overflowPunctuation: true,
            lineBreakRules: {
              noLineBreaksBefore: { language: "zh-CN", characters: "※" },
            },
          },
        };

        expect(
          measureParagraph(paragraph, 20, { fieldValues: NO_FIELD_VALUES })
            .lines,
        ).toHaveLength(1);
      },
      { charWidth: fixedCharWidth(10) },
    );
  });

  test("defers multi-code-point hanging punctuation to a custom provider", () => {
    const punctuation = "‼️";
    const text = `AB${punctuation}`;
    try {
      setLineBreakProvider({
        findBreaks: () => [1, 2, text.length],
        findGraphemeBreaks: (value) =>
          value === text ? [1, 2, text.length] : [value.length],
        isHangingPunctuation: (value) => value === punctuation,
      });
      withFakeTextMeasure(
        () => {
          const paragraph: ParagraphBlock = {
            kind: "paragraph",
            id: "custom-multi-code-point-hanging-punctuation",
            runs: [{ kind: "text", text }],
            attrs: {
              alignment: "justify",
              overflowPunctuation: true,
              defaultEastAsiaFontFamily: "MS Mincho",
            },
          };

          const measure = measureParagraph(paragraph, 20, {
            fieldValues: NO_FIELD_VALUES,
          });

          expect(measure.lines).toHaveLength(1);
          expect(measure.lines[0]?.width).toBe(40);
        },
        { charWidth: fixedCharWidth(10) },
      );
    } finally {
      resetLineBreakProvider();
    }
  });
});

describe("tab run line height", () => {
  const lineHeightOf = (runs: Run[]): number => {
    const measure = measureParagraph(
      {
        kind: "paragraph",
        id: "tab-line-height",
        runs,
        attrs: { tabs: [{ val: "start", pos: 1440 }], defaultFontSize: 12 },
      },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );
    expect(measure.lines).toHaveLength(1);
    return measure.lines[0]?.lineHeight ?? 0;
  };

  test("a larger tab run does not raise a line that carries text", () => {
    withFakeTextMeasure(() => {
      const textOnly = lineHeightOf([
        { kind: "text", text: "2.1", fontSize: 10 },
        { kind: "text", text: "Entry", fontSize: 10 },
      ]);
      const withLargeTab = lineHeightOf([
        { kind: "text", text: "2.1", fontSize: 10 },
        { kind: "tab", fontSize: 12 },
        { kind: "text", text: "Entry", fontSize: 10 },
      ]);

      expect(withLargeTab).toBeCloseTo(textOnly, 5);
    }, fakeMeasure);
  });

  test("a line of only tabs takes its height from the paragraph mark", () => {
    withFakeTextMeasure(() => {
      const tabOnly = lineHeightOf([{ kind: "tab", fontSize: 20 }]);
      const markSizedText = lineHeightOf([
        { kind: "text", text: "x", fontSize: 12 },
      ]);

      expect(tabOnly).toBeCloseTo(markSizedText, 5);
    }, fakeMeasure);
  });
});

describe("CJK line height", () => {
  // Word derives a CJK line's height from an East-Asian face, not the run's
  // ascii font: runs whose ascii/eastAsia fonts are Latin (common in real
  // Japanese documents, e.g. w:eastAsia="Century") still render at the default
  // East-Asian face's ≈1.303 single-line ratio, not the Latin ≈1.15. All
  // fixtures use the default 11pt size; no explicit spacing, so
  // lineHeight = fontSizePx × singleLineRatio.
  const fontSizePx = 11 * PT_TO_PX;
  const latinLineHeight = fontSizePx * 1.15; // unmapped "Century" → default ratio
  const cjkLineHeight = fontSizePx * 1.303; // measured East-Asian ratio

  const firstLineHeight = (runs: Run[]): number => {
    const measure = measureParagraph(
      { kind: "paragraph", id: "cjk-height", pmStart: 0, pmEnd: 1, runs },
      600,
      { fieldValues: NO_FIELD_VALUES },
    );
    return measure.lines[0]?.lineHeight ?? 0;
  };

  test("CJK text with a Latin eastAsia font uses the East-Asian fallback ratio", () => {
    withFakeTextMeasure(() => {
      const lineHeight = firstLineHeight([
        {
          kind: "text",
          text: "秘密保持契約",
          fontFamily: "Century",
          eastAsiaFontFamily: "Century",
        },
      ]);

      expect(lineHeight).toBeCloseTo(cjkLineHeight, 2);
    }, fakeMeasure);
  });

  test("CJK text with no eastAsia font uses the East-Asian fallback ratio", () => {
    withFakeTextMeasure(() => {
      const lineHeight = firstLineHeight([
        { kind: "text", text: "秘密保持契約", fontFamily: "Century" },
      ]);

      expect(lineHeight).toBeCloseTo(cjkLineHeight, 2);
    }, fakeMeasure);
  });

  test("CJK text with a real CJK eastAsia font uses that font's own ratio", () => {
    withFakeTextMeasure(() => {
      // SimSun keeps the 1.15 default ratio — landing there (not at the 1.303
      // fallback) proves the eastAsia face itself supplied the line height.
      const simsunHeight = firstLineHeight([
        {
          kind: "text",
          text: "保密协议",
          fontFamily: "Century",
          eastAsiaFontFamily: "SimSun",
        },
      ]);
      const minchoHeight = firstLineHeight([
        {
          kind: "text",
          text: "秘密保持契約",
          fontFamily: "Century",
          eastAsiaFontFamily: "MS Mincho",
        },
      ]);

      expect(simsunHeight).toBeCloseTo(fontSizePx * 1.15, 2);
      expect(minchoHeight).toBeCloseTo(cjkLineHeight, 2);
    }, fakeMeasure);
  });

  test("pure Latin runs keep the ascii font's ratio", () => {
    withFakeTextMeasure(() => {
      const lineHeight = firstLineHeight([
        {
          kind: "text",
          text: "Confidential Agreement",
          fontFamily: "Century",
          eastAsiaFontFamily: "Century",
        },
      ]);

      expect(lineHeight).toBeCloseTo(latinLineHeight, 2);
    }, fakeMeasure);
  });

  test("mixed Latin + CJK line takes the taller CJK height, in either run order", () => {
    withFakeTextMeasure(() => {
      const latinFirst = firstLineHeight([
        { kind: "text", text: "Article 1 ", fontFamily: "Century" },
        {
          kind: "text",
          text: "秘密保持",
          fontFamily: "Century",
          eastAsiaFontFamily: "Century",
        },
      ]);
      const cjkFirst = firstLineHeight([
        {
          kind: "text",
          text: "秘密保持",
          fontFamily: "Century",
          eastAsiaFontFamily: "Century",
        },
        { kind: "text", text: " (Confidentiality)", fontFamily: "Century" },
      ]);

      expect(latinFirst).toBeCloseTo(cjkLineHeight, 2);
      expect(cjkFirst).toBeCloseTo(cjkLineHeight, 2);
    }, fakeMeasure);
  });

  test("a larger Latin font still dominates a smaller CJK run (size precedence preserved)", () => {
    withFakeTextMeasure(() => {
      const lineHeight = firstLineHeight([
        { kind: "text", text: "Heading ", fontFamily: "Century", fontSize: 16 },
        { kind: "text", text: "見出し", fontFamily: "Century", fontSize: 11 },
      ]);

      expect(lineHeight).toBeCloseTo(16 * PT_TO_PX * 1.15, 2);
    }, fakeMeasure);
  });
});

describe("clampFloatingWrapMargins", () => {
  // A near-full-width floating table or image computes a left/right wrap
  // margin that extends past contentWidth (margins are `rectRight` or
  // `contentWidth - (x - distLeft)`, both of which can spill). Without
  // clamping, getFloatingMargins propagates that margin into the line and
  // measureParagraph collapses every wrapped line to ~1 glyph wide — the
  // "single character per line after a wide float" symptom.
  test("zeros margins that exceed content width", () => {
    expect(clampFloatingWrapMargins(698, 0, 671)).toEqual({
      leftMargin: 0,
      rightMargin: 0,
    });
    expect(clampFloatingWrapMargins(0, 700, 671)).toEqual({
      leftMargin: 0,
      rightMargin: 0,
    });
  });

  test("zeros when combined side margins cover the content area", () => {
    expect(clampFloatingWrapMargins(400, 300, 671)).toEqual({
      leftMargin: 0,
      rightMargin: 0,
    });
  });

  test("preserves valid one-sided margins", () => {
    expect(clampFloatingWrapMargins(200, 0, 671)).toEqual({
      leftMargin: 200,
      rightMargin: 0,
    });
    expect(clampFloatingWrapMargins(0, 150, 671)).toEqual({
      leftMargin: 0,
      rightMargin: 150,
    });
  });

  test("clamps negative inputs to 0", () => {
    expect(clampFloatingWrapMargins(-5, -10, 671)).toEqual({
      leftMargin: 0,
      rightMargin: 0,
    });
  });

  test("falls back to contentWidth=1 floor for non-positive contentWidth", () => {
    expect(clampFloatingWrapMargins(0, 0, 0)).toEqual({
      leftMargin: 0,
      rightMargin: 0,
    });
  });
});
