import { describe, expect, test } from "bun:test";
import { inflateSync } from "node:zlib";

import { buildDisplayList } from "../display-list/build/buildDisplayList";
import { BLACK } from "../display-list/primitives";
import type {
  DisplayFontFace,
  DisplayGlyphRun,
  DisplayList,
  DisplayPrimitive,
} from "../display-list/types";
import { UNSUPPORTED_CONSTRUCT } from "../display-list/unsupportedConstructs";
import {
  readShapingTestFont,
  readTestFont,
  SHAPING_TEST_FONTS_INSTALLED,
  SHAPING_TEST_FONTS_SKIP_REASON,
  TEST_FONTS_INSTALLED,
  TEST_FONTS_SKIP_REASON,
} from "../fonts/sfnt/__tests__/testFonts";
import { parseSfnt, type SfntFont } from "../fonts/sfnt/parse";
import { toSfntBytes } from "../fonts/sfnt/woff";
import { layoutDocument } from "../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type { FlowBlock, ParagraphBlock } from "../layout-engine/types";
import type { BlockLookup } from "../layout-painter/index";
import { type PdfFontSource, writePdf } from "./writePdf";

const TIMESTAMP = "2026-01-02T03:04:05Z";
const FONT_SIZE_PX = 16;
const BASELINE_Y_PX = 100;
const RUN_X_PX = 72;
const PAGE_WIDTH_PX = 816;
const PAGE_HEIGHT_PX = 1056;
const NO_FONTS: PdfFontSource = { load: () => [] };

const FACE: DisplayFontFace = {
  family: "Arimo",
  weight: 400,
  italic: false,
  generic: "sans-serif",
  fallbacks: [],
  fontBoxAscentRatio: 0.9,
  fontBoxDescentRatio: 0.2,
};

const latin1 = (bytes: Uint8Array): string =>
  new TextDecoder("latin1").decode(bytes);

const listWith = (
  primitives: readonly DisplayPrimitive[],
  fonts: readonly DisplayFontFace[] = [FACE],
): DisplayList => ({
  pages: [
    {
      pageNumber: 1,
      widthPx: PAGE_WIDTH_PX,
      heightPx: PAGE_HEIGHT_PX,
      orientation: "portrait",
      regions: [],
      primitives,
      links: [],
      comments: [],
    },
  ],
  fonts,
  images: [],
  outline: [],
  metadata: {},
  unsupported: [],
});

const glyphRun = (
  overrides: Partial<DisplayGlyphRun> & {
    readonly text: string;
    readonly advancesPx: readonly number[];
  },
): DisplayGlyphRun => ({
  kind: "glyphRun",
  font: 0,
  fontSizePx: FONT_SIZE_PX,
  color: BLACK,
  xPx: RUN_X_PX,
  baselineYPx: BASELINE_Y_PX,
  direction: "ltr",
  kerning: false,
  smallCaps: false,
  ...overrides,
});

const contentStreamOf = (bytes: Uint8Array): string => {
  const text = latin1(bytes);
  const pattern = /<<((?:(?!<<)[^])*?)\/Length (\d+)>>\nstream\n/gu;
  let match = pattern.exec(text);
  while (match !== null) {
    const [, dict = "", length = "0"] = match;
    const start = match.index + match[0].length;
    if (
      dict.includes("/FlateDecode") &&
      !dict.includes("/Subtype") &&
      !dict.includes("/Length1")
    ) {
      const inflated = latin1(
        inflateSync(bytes.subarray(start, start + Number(length))),
      );
      if (inflated.includes(" cm\n")) {
        return inflated;
      }
    }
    match = pattern.exec(text);
  }
  return "";
};

const textBlocksOf = (content: string): readonly string[] =>
  [...content.matchAll(/BT\n([\s\S]*?)ET\n/gu)].map(([, body = ""]) => body);

const tmMatricesOf = (block: string): readonly (readonly number[])[] =>
  [...block.matchAll(/^([^\n]+) Tm$/gmu)].map(([, args = ""]) =>
    args.split(" ").map(Number),
  );

const naturalAdvance = (font: SfntFont, codePoint: number): number =>
  (Math.round(
    (font.advanceWidthFor(font.glyphIdFor(codePoint)) * 1000) / font.unitsPerEm,
  ) *
    FONT_SIZE_PX) /
  1000;

const writeContent = async (
  list: DisplayList,
  fonts: PdfFontSource = NO_FONTS,
): Promise<string> => {
  const result = await writePdf(list, { fonts, timestamp: TIMESTAMP });
  if (result.isErr()) {
    throw result.error;
  }
  return contentStreamOf(result.value.bytes);
};

describe("PDF horizontal glyph scaling (fallback spans)", () => {
  test.each([0.5, 1.5])(
    "scales multiple glyphs by %d while preserving positioned origins and spacing",
    async (horizontalScale) => {
      const content = await writeContent(
        listWith([
          glyphRun({
            text: "ABC",
            xPx: 72,
            baselineYPx: 100,
            advancesPx: [10, 14, 8],
            adjustments: {
              letterSpacingPx: 2 * horizontalScale,
              horizontalScale,
              wordSpacingPx: 0,
            },
          }),
        ]),
      );
      const blocks = textBlocksOf(content);
      expect(blocks).toHaveLength(1);
      expect(tmMatricesOf(blocks.at(0) ?? "")).toEqual([
        [horizontalScale, 0, 0, -1, 72, 100],
        [horizontalScale, 0, 0, -1, 82, 100],
        [horizontalScale, 0, 0, -1, 96, 100],
      ]);
    },
  );

  test("preserves RTL origins under horizontal scaling", async () => {
    const content = await writeContent(
      listWith([
        glyphRun({
          text: "abc",
          xPx: 100,
          baselineYPx: 50,
          advancesPx: [15, 30, 45],
          direction: "rtl",
          adjustments: {
            letterSpacingPx: 0,
            horizontalScale: 1.5,
            wordSpacingPx: 0,
          },
        }),
      ]),
    );
    const blocks = textBlocksOf(content);
    expect(blocks).toHaveLength(1);
    expect(tmMatricesOf(blocks.at(0) ?? "")).toEqual([
      [1.5, 0, 0, -1, 175, 50],
      [1.5, 0, 0, -1, 145, 50],
      [1.5, 0, 0, -1, 100, 50],
    ]);
  });

  test("does not leak horizontal scale into following neutral runs", async () => {
    const content = await writeContent(
      listWith([
        glyphRun({
          text: "AB",
          xPx: 72,
          baselineYPx: 100,
          advancesPx: [12, 12],
          adjustments: {
            letterSpacingPx: 0,
            horizontalScale: 1.5,
            wordSpacingPx: 0,
          },
        }),
        glyphRun({
          text: "CD",
          xPx: 96,
          baselineYPx: 100,
          advancesPx: [8, 8],
        }),
        glyphRun({
          text: "EF",
          xPx: 112,
          baselineYPx: 100,
          advancesPx: [8, 8],
          adjustments: {
            letterSpacingPx: 0,
            horizontalScale: 1,
            wordSpacingPx: 0,
          },
        }),
      ]),
    );
    const blocks = textBlocksOf(content);
    expect(blocks).toHaveLength(3);
    expect(tmMatricesOf(blocks.at(0) ?? "")).toEqual([
      [1.5, 0, 0, -1, 72, 100],
      [1.5, 0, 0, -1, 84, 100],
    ]);
    expect(tmMatricesOf(blocks.at(1) ?? "")).toEqual([
      [1, 0, 0, -1, 96, 100],
      [1, 0, 0, -1, 104, 100],
    ]);
    expect(tmMatricesOf(blocks.at(2) ?? "")).toEqual([
      [1, 0, 0, -1, 112, 100],
      [1, 0, 0, -1, 120, 100],
    ]);
  });

  test("omits zero-scale runs without failing or affecting neighbouring runs", async () => {
    const content = await writeContent(
      listWith([
        glyphRun({
          text: "Zero",
          xPx: 72,
          baselineYPx: 100,
          advancesPx: [0, 0, 0, 0],
          adjustments: {
            letterSpacingPx: 0,
            horizontalScale: 0,
            wordSpacingPx: 0,
          },
        }),
        glyphRun({
          text: "OK",
          xPx: 72,
          baselineYPx: 120,
          advancesPx: [8, 8],
        }),
      ]),
    );
    const blocks = textBlocksOf(content);
    expect(blocks).toHaveLength(1);
    expect(tmMatricesOf(blocks.at(0) ?? "")).toEqual([
      [1, 0, 0, -1, 72, 120],
      [1, 0, 0, -1, 80, 120],
    ]);
  });
});

describe.skipIf(!TEST_FONTS_INSTALLED)(
  `PDF horizontal glyph scaling (embedded spans; ${TEST_FONTS_SKIP_REASON})`,
  () => {
    const loadArimo = async (): Promise<{
      readonly woff: Uint8Array;
      readonly font: SfntFont;
    }> => {
      const woff = await readTestFont({ family: "arimo" });
      const sfnt = toSfntBytes(woff);
      if (sfnt.isErr()) {
        throw sfnt.error;
      }
      const font = parseSfnt(sfnt.value);
      if (font.isErr()) {
        throw font.error;
      }
      return { woff, font: font.value };
    };

    test.each([0.5, 1.5])(
      "applies %d horizontal scale with zero TJ drift when advances match scaled font widths",
      async (horizontalScale) => {
        const { woff, font } = await loadArimo();
        const text = "Fidelity";
        const scaledAdvances = [...text].map(
          (character) =>
            naturalAdvance(font, character.codePointAt(0) ?? 0) *
            horizontalScale,
        );
        const content = await writeContent(
          listWith([
            glyphRun({
              text,
              xPx: RUN_X_PX,
              baselineYPx: BASELINE_Y_PX,
              advancesPx: scaledAdvances,
              adjustments: {
                letterSpacingPx: 0,
                horizontalScale,
                wordSpacingPx: 0,
              },
            }),
          ]),
          { load: () => [woff] },
        );
        const blocks = textBlocksOf(content);
        expect(blocks).toHaveLength(1);
        const block = blocks.at(0) ?? "";
        expect(tmMatricesOf(block)).toEqual([
          [horizontalScale, 0, 0, -1, RUN_X_PX, BASELINE_Y_PX],
        ]);
        // Every glyph's scaled advance equals its natural width under Tm: no TJ
        // adjustment is emitted, proving advances are not double-scaled.
        expect(block).toMatch(/\[<[0-9A-F]+>\] TJ/u);
      },
    );

    test("expresses TJ spacing adjustments in scaled text-space units", async () => {
      const { woff, font } = await loadArimo();
      const text = "Fidelity";
      const horizontalScale = 1.5;
      const paintedExtraPx = 3;
      const widenedAdvances = [...text].map(
        (character) =>
          naturalAdvance(font, character.codePointAt(0) ?? 0) *
            horizontalScale +
          paintedExtraPx,
      );
      const content = await writeContent(
        listWith([
          glyphRun({
            text,
            xPx: RUN_X_PX,
            baselineYPx: BASELINE_Y_PX,
            advancesPx: widenedAdvances,
            adjustments: {
              letterSpacingPx: paintedExtraPx,
              horizontalScale,
              wordSpacingPx: 0,
            },
          }),
        ]),
        { load: () => [woff] },
      );
      const blocks = textBlocksOf(content);
      expect(blocks).toHaveLength(1);
      const block = blocks.at(0) ?? "";
      expect(tmMatricesOf(block)).toEqual([
        [horizontalScale, 0, 0, -1, RUN_X_PX, BASELINE_Y_PX],
      ]);
      const [, body = ""] = /\[(.*)\] TJ/u.exec(block) ?? [];
      const adjustments = [...body.matchAll(/>(-?[\d.]+)/gu)].map(([, value]) =>
        Number(value),
      );
      expect(adjustments).toHaveLength(text.length);
      for (const adjustment of adjustments) {
        expect(adjustment).toBeCloseTo(
          (-paintedExtraPx * 1000) / (FONT_SIZE_PX * horizontalScale),
          3,
        );
      }
    });

    test("keeps a neutral embedded run unscaled after a scaled embedded run", async () => {
      const { woff, font } = await loadArimo();
      const scaledText = "Wide";
      const neutralText = "Plain";
      const scaledAdvances = [...scaledText].map(
        (character) =>
          naturalAdvance(font, character.codePointAt(0) ?? 0) * 1.5,
      );
      const neutralAdvances = [...neutralText].map((character) =>
        naturalAdvance(font, character.codePointAt(0) ?? 0),
      );
      const scaledWidthPx = scaledAdvances.reduce((sum, w) => sum + w, 0);
      const content = await writeContent(
        listWith([
          glyphRun({
            text: scaledText,
            xPx: RUN_X_PX,
            baselineYPx: BASELINE_Y_PX,
            advancesPx: scaledAdvances,
            adjustments: {
              letterSpacingPx: 0,
              horizontalScale: 1.5,
              wordSpacingPx: 0,
            },
          }),
          glyphRun({
            text: neutralText,
            xPx: RUN_X_PX + scaledWidthPx,
            baselineYPx: BASELINE_Y_PX,
            advancesPx: neutralAdvances,
          }),
        ]),
        { load: () => [woff] },
      );
      const blocks = textBlocksOf(content);
      expect(blocks).toHaveLength(2);
      const scaledBlock = blocks.at(0) ?? "";
      const neutralBlock = blocks.at(1) ?? "";
      expect(tmMatricesOf(scaledBlock)).toEqual([
        [1.5, 0, 0, -1, RUN_X_PX, BASELINE_Y_PX],
      ]);
      expect(scaledBlock).toMatch(/\[<[0-9A-F]+>\] TJ/u);
      const neutralTm = tmMatricesOf(neutralBlock).at(0);
      expect(neutralTm?.slice(0, 4)).toEqual([1, 0, 0, -1]);
      expect(neutralTm?.at(4)).toBeCloseTo(RUN_X_PX + scaledWidthPx, 3);
      expect(neutralTm?.at(5)).toBe(BASELINE_Y_PX);
      expect(neutralBlock).toMatch(/\[<[0-9A-F]+>\] TJ/u);
    });
  },
);

describe.skipIf(!SHAPING_TEST_FONTS_INSTALLED)(
  `PDF horizontal glyph scaling (shaped spans; ${SHAPING_TEST_FONTS_SKIP_REASON})`,
  () => {
    test("scales shaped runs horizontally while preserving vertical mark offsets and avoiding leakage", async () => {
      const arabicWoff = await readShapingTestFont("arabic");
      const arabicFace: DisplayFontFace = {
        ...FACE,
        family: "Noto Sans Arabic",
      };
      // Arabic word with a fatha mark to exercise both shaping and mark offsets.
      const arabicText = "\u0633\u064E\u0644\u0627\u0645";
      const baseAdvances = [10, 0, 10, 10, 10];
      const scale = 1.5;

      const unscaledContent = await writeContent(
        listWith(
          [
            glyphRun({
              text: arabicText,
              xPx: 100,
              baselineYPx: 120,
              advancesPx: baseAdvances,
              direction: "rtl",
            }),
          ],
          [arabicFace],
        ),
        { load: () => [arabicWoff] },
      );
      const scaledContent = await writeContent(
        listWith(
          [
            glyphRun({
              text: arabicText,
              xPx: 100,
              baselineYPx: 120,
              advancesPx: baseAdvances.map((advance) => advance * scale),
              direction: "rtl",
              adjustments: {
                letterSpacingPx: 0,
                horizontalScale: scale,
                wordSpacingPx: 0,
              },
            }),
            glyphRun({
              text: arabicText,
              xPx: 100,
              baselineYPx: 160,
              advancesPx: baseAdvances,
              direction: "rtl",
            }),
          ],
          [arabicFace],
        ),
        { load: () => [arabicWoff] },
      );

      const unscaledMatrices = tmMatricesOf(
        textBlocksOf(unscaledContent).at(0) ?? "",
      );
      const scaledBlocks = textBlocksOf(scaledContent);
      expect(scaledBlocks).toHaveLength(2);
      const scaledMatrices = tmMatricesOf(scaledBlocks.at(0) ?? "");
      const followingNeutralMatrices = tmMatricesOf(scaledBlocks.at(1) ?? "");

      expect(scaledMatrices.length).toBeGreaterThan(0);
      expect(scaledMatrices.length).toBe(unscaledMatrices.length);
      for (const [index, matrix] of scaledMatrices.entries()) {
        expect(matrix.slice(0, 4)).toEqual([scale, 0, 0, -1]);
        // Vertical baseline and mark offsets remain unscaled.
        expect(matrix.at(5)).toBe(unscaledMatrices.at(index)?.at(5));
      }
      for (const matrix of followingNeutralMatrices) {
        expect(matrix.slice(0, 4)).toEqual([1, 0, 0, -1]);
      }
    });
  },
);

describe("display-list builder and PDF export integration", () => {
  test("does not report horizontalScale as unsupported and emits scaled PDF matrices", async () => {
    const margins = { top: 96, right: 96, bottom: 96, left: 96 };
    const pageSize = { w: PAGE_WIDTH_PX, h: PAGE_HEIGHT_PX };
    const contentWidth = pageSize.w - margins.left - margins.right;

    let builtList: DisplayList | undefined;
    withFakeTextMeasure(
      () => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "scaled-paragraph",
          runs: [
            { kind: "text", text: "AB", horizontalScale: 150 },
            { kind: "text", text: "CD" },
          ],
        };
        const blocks: FlowBlock[] = [block];
        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree(blocks),
          contentWidth,
          NO_FIELD_VALUES,
        );
        const blockLookup: BlockLookup = new Map();
        const measure = measures.at(0);
        if (measure !== undefined) {
          blockLookup.set(String(block.id), { block, measure });
        }
        builtList = buildDisplayList({
          layout: layoutDocument(
            resolveEffectiveParagraphSpacingTree(blocks),
            measures,
            { pageSize, margins },
          ),
          blockLookup,
          documentFeatures: { pageBorders: false, watermark: false },
        });
      },
      { charWidth: fixedCharWidth(8) },
    );

    expect(builtList).toBeDefined();
    if (builtList === undefined) {
      throw new Error("Expected display list to be built");
    }
    expect(
      builtList.unsupported.some(
        (entry) => entry.construct === UNSUPPORTED_CONSTRUCT.horizontalScale,
      ),
    ).toBe(false);
    expect(builtList.unsupported).toEqual([]);

    const glyphRuns = (builtList.pages.at(0)?.primitives ?? []).filter(
      (primitive): primitive is DisplayGlyphRun =>
        primitive.kind === "glyphRun",
    );
    expect(glyphRuns).toHaveLength(2);
    expect(glyphRuns.at(0)?.adjustments?.horizontalScale).toBe(1.5);
    expect(glyphRuns.at(1)?.adjustments).toBeUndefined();

    const content = await writeContent(builtList);
    const blocks = textBlocksOf(content);
    expect(blocks).toHaveLength(2);
    expect(tmMatricesOf(blocks.at(0) ?? "").map((m) => m.slice(0, 4))).toEqual([
      [1.5, 0, 0, -1],
      [1.5, 0, 0, -1],
    ]);
    expect(tmMatricesOf(blocks.at(1) ?? "").map((m) => m.slice(0, 4))).toEqual([
      [1, 0, 0, -1],
      [1, 0, 0, -1],
    ]);
  });
});
