import { describe, expect, test } from "bun:test";
/**
 * The four constructs that reach the builder as inputs rather than through
 * `Layout`, plus the two facts a run carries for an editing surface.
 *
 * Each construct is asserted three ways, because the three cases must not
 * collapse into one: supplied means painted, present-but-withheld means
 * reported, and absent from the document means neither.
 */

import type { EmbeddedFont } from "../../fonts/embeddedFonts";
import {
  footnoteHeadHeights,
  settleFootnoteContinuation,
} from "../../layout-engine/footnoteContinuation";
import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { recordTextBoxAnchorBlockId } from "../../layout-engine/measure/textBoxAnchor";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  FieldTextValues,
  FlowBlock,
  FootnoteContent,
  HeaderFooterContent,
  ImageBlock,
  ImageRun,
  Layout,
  LayoutOptions,
  PageMargins,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "../../layout-engine/types";
import type { BlockLookup } from "../../layout-painter/index";
import { HIT_REGION_KINDS } from "../primitives";
import type {
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayList,
  DisplayPrimitive,
} from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import {
  buildDisplayList,
  type BuildDisplayListOptions,
} from "./buildDisplayList";

const CHAR_WIDTH_PX = 5;
const fakeMeasure = { charWidth: fixedCharWidth(CHAR_WIDTH_PX) };

const PAGE_SIZE = { w: 816, h: 1056 };
const MARGINS: PageMargins = {
  top: 96,
  right: 96,
  bottom: 96,
  left: 96,
  header: 48,
  footer: 48,
};
const CONTENT_WIDTH = PAGE_SIZE.w - MARGINS.left - MARGINS.right;

const para = (
  id: string,
  text: string,
  attrs?: ParagraphBlock["attrs"],
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
  ...(attrs === undefined ? {} : { attrs }),
});

type Built = { layout: Layout; blockLookup: BlockLookup };

const buildLayout = (
  blocks: FlowBlock[],
  options: Partial<LayoutOptions> = {},
  fieldValues: FieldTextValues = NO_FIELD_VALUES,
): Built => {
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    fieldValues,
  );
  const blockLookup: BlockLookup = new Map();
  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure) {
      blockLookup.set(String(block.id), { block, measure });
    }
  }
  const layoutOptions: LayoutOptions = {
    pageSize: PAGE_SIZE,
    margins: MARGINS,
    ...options,
  };
  return {
    layout: layoutDocument(
      resolveEffectiveParagraphSpacingTree(blocks),
      measures,
      layoutOptions,
    ),
    blockLookup,
  };
};

const storyContent = (id: string, text: string): HeaderFooterContent => {
  const blocks = [para(id, text)];
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  const measure = measures.at(0);
  return {
    blocks,
    measures,
    height: measure?.kind === "paragraph" ? measure.totalHeight : 0,
  };
};

const storyBlocks = (blocks: FlowBlock[]): HeaderFooterContent => {
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  let height = 0;
  for (const measure of measures) {
    switch (measure.kind) {
      case "paragraph":
      case "table":
        height += measure.totalHeight;
        break;
      case "image":
      case "textBox":
        height += measure.height;
        break;
      case "sectionBreak":
      case "pageBreak":
      case "columnBreak":
        break;
      default:
        measure satisfies never;
    }
  }
  return {
    blocks,
    measures,
    height,
  };
};

const footnoteContent = (id: number, text: string): FootnoteContent => {
  const blocks = [para(`fn-${String(id)}`, text)];
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  const measure = measures.at(0);
  return {
    id,
    displayNumber: id,
    blocks,
    measures,
    height: measure?.kind === "paragraph" ? measure.totalHeight : 0,
  };
};

const flatten = (primitives: readonly DisplayPrimitive[]): DisplayPrimitive[] =>
  primitives.flatMap((primitive) =>
    primitive.kind === "clipGroup" ||
    primitive.kind === "rotateGroup" ||
    primitive.kind === "opacityGroup"
      ? [primitive, ...flatten(primitive.children)]
      : [primitive],
  );

const glyphRuns = (list: DisplayList, pageIndex = 0): DisplayGlyphRun[] =>
  flatten(list.pages.at(pageIndex)?.primitives ?? []).filter(
    (primitive): primitive is DisplayGlyphRun => primitive.kind === "glyphRun",
  );

const constructsOf = (list: DisplayList): string[] =>
  list.unsupported.map((entry) => entry.construct);

const flattenRegions = (
  regions: readonly DisplayHitRegion[],
): DisplayHitRegion[] =>
  regions.flatMap((region) => [region, ...flattenRegions(region.children)]);

const BORDERS: NonNullable<BuildDisplayListOptions["pageBorders"]> = {
  top: { style: "single", size: 8, space: 24, color: { rgb: "FF0000" } },
  bottom: { style: "single", size: 8, space: 24, color: { rgb: "FF0000" } },
  left: { style: "single", size: 8, space: 24, color: { rgb: "FF0000" } },
  right: { style: "single", size: 8, space: 24, color: { rgb: "FF0000" } },
  offsetFrom: "page",
  zOrder: "back",
};

describe("page borders", () => {
  test("supplied borders paint one stroke per authored side", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        pageBorders: BORDERS,
      });
      const lines = (list.pages.at(0)?.primitives ?? []).filter(
        (primitive) => primitive.kind === "line",
      );

      expect(lines).toHaveLength(4);
      expect(constructsOf(list)).not.toContain(
        UNSUPPORTED_CONSTRUCT.pageBorders,
      );
      // `offsetFrom: "page"` insets each side by `w:space`; a 1pt stroke is
      // centred on its path, so the line sits half a thickness further in.
      const top = lines.find(
        (line) => line.kind === "line" && line.y1Px === line.y2Px,
      );
      expect(top?.kind).toBe("line");
      if (top?.kind === "line") {
        expect(top.y1Px).toBeCloseTo(32 + top.stroke.thicknessPx / 2, 6);
        expect(top.stroke.color).toEqual({ r: 255, g: 0, b: 0, a: 1 });
      }
    }, fakeMeasure);
  });

  test("a zOrder=back border paints under the body, a front border over it", () => {
    withFakeTextMeasure(() => {
      const back = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        pageBorders: BORDERS,
      });
      const front = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        pageBorders: { ...BORDERS, zOrder: "front" },
      });

      const firstGlyph = (list: DisplayList): number =>
        (list.pages.at(0)?.primitives ?? []).findIndex(
          (primitive) => primitive.kind === "glyphRun",
        );
      const firstLine = (list: DisplayList): number =>
        (list.pages.at(0)?.primitives ?? []).findIndex(
          (primitive) => primitive.kind === "line",
        );

      expect(firstLine(back)).toBeLessThan(firstGlyph(back));
      expect(firstLine(front)).toBeGreaterThan(firstGlyph(front));
    }, fakeMeasure);
  });

  test("a document that has borders the caller withheld is reported", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        documentFeatures: { pageBorders: true, watermark: false },
      });
      expect(constructsOf(list)).toEqual([UNSUPPORTED_CONSTRUCT.pageBorders]);
    }, fakeMeasure);
  });
});

describe("watermark", () => {
  test("a text watermark paints one rotated, translucent run centred on the page", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        watermark: { kind: "text", text: "DRAFT" },
      });
      const primitives = list.pages.at(0)?.primitives ?? [];
      const rotate = primitives.find(
        (primitive) => primitive.kind === "rotateGroup",
      );

      expect(rotate?.kind).toBe("rotateGroup");
      if (rotate?.kind !== "rotateGroup") {
        return;
      }
      expect(rotate.degrees).toBe(-45);
      expect(rotate.originXPx).toBeCloseTo(PAGE_SIZE.w / 2, 6);
      expect(rotate.originYPx).toBeCloseTo(PAGE_SIZE.h / 2, 6);

      const opacity = rotate.children.at(0);
      expect(opacity?.kind).toBe("opacityGroup");
      if (opacity?.kind !== "opacityGroup") {
        return;
      }
      expect(opacity.opacity).toBe(0.5);
      const run = opacity.children.at(0);
      expect(run?.kind).toBe("glyphRun");
      if (run?.kind === "glyphRun") {
        expect(run.text).toBe("DRAFT");
        const widthPx = run.advancesPx.reduce(
          (sum, advance) => sum + advance,
          0,
        );
        expect(run.xPx + widthPx / 2).toBeCloseTo(PAGE_SIZE.w / 2, 6);
        // No model position: a watermark lives in a header shape, not in the
        // body the caller edits.
        expect(run.pmRange).toBeUndefined();
      }
      expect(constructsOf(list)).not.toContain(UNSUPPORTED_CONSTRUCT.watermark);
    }, fakeMeasure);
  });

  test("a picture watermark with no resolved source is reported, not dropped", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        watermark: { kind: "picture", imageRId: "rId7" },
        documentFeatures: { pageBorders: false, watermark: true },
      });
      expect(constructsOf(list)).toEqual([UNSUPPORTED_CONSTRUCT.watermark]);
      expect(list.unsupported.at(0)?.detail).toContain("rId7");
    }, fakeMeasure);
  });

  test("a picture watermark uses its authored shape box", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        watermark: {
          kind: "picture",
          imageRId: "rId7",
          widthPt: 300,
          heightPt: 120,
        },
        watermarkImageSrc:
          "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
      });
      const image = (list.pages.at(0)?.primitives ?? []).find(
        (primitive) => primitive.kind === "image",
      );

      expect(image?.kind).toBe("image");
      if (image?.kind !== "image") {
        return;
      }
      expect(image.rect).toEqual({
        xPx: 208,
        yPx: 448,
        widthPx: 400,
        heightPx: 160,
      });
      expect(image.opacity).toBe(0.18);
    }, fakeMeasure);
  });

  test("a document that has a watermark the caller withheld is reported", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "A")]),
        documentFeatures: { pageBorders: false, watermark: true },
      });
      expect(constructsOf(list)).toEqual([UNSUPPORTED_CONSTRUCT.watermark]);
    }, fakeMeasure);
  });
});

const FOOTNOTE_ID = 7;

const footnoteBearingLayout = (): Built =>
  buildLayout(
    [
      {
        kind: "paragraph",
        id: "body",
        runs: [
          { kind: "text", text: "Body" },
          {
            kind: "text",
            text: "1",
            footnoteRefId: FOOTNOTE_ID,
            superscript: true,
          },
        ],
      },
    ],
    { footnoteHeightById: new Map([[FOOTNOTE_ID, 20]]) },
  );

describe("footnote bodies", () => {
  test("a supplied body paints inside the reserved band, under the separator rule", () => {
    withFakeTextMeasure(() => {
      const built = footnoteBearingLayout();
      const page = built.layout.pages.at(0);
      expect(page?.footnoteIds).toEqual([FOOTNOTE_ID]);

      const list = buildDisplayList({
        ...built,
        footnoteContentById: new Map([
          [FOOTNOTE_ID, footnoteContent(FOOTNOTE_ID, "Note text")],
        ]),
      });
      const note = glyphRuns(list).find((run) => run.text === "Note text");
      const bandTopPx =
        MARGINS.top +
        (PAGE_SIZE.h - MARGINS.top - MARGINS.bottom) -
        (page?.footnoteReservedHeight ?? 0);

      expect(note).toBeDefined();
      expect(note?.baselineYPx ?? 0).toBeGreaterThan(bandTopPx);
      expect(note?.baselineYPx ?? 0).toBeLessThan(PAGE_SIZE.h - MARGINS.bottom);
      expect(note?.xPx).toBe(MARGINS.left);
      // The band still opens with its rule.
      const rule = (list.pages.at(0)?.primitives ?? []).find(
        (primitive) =>
          primitive.kind === "rect" &&
          primitive.rect.widthPx < CONTENT_WIDTH &&
          primitive.rect.yPx > bandTopPx - 1,
      );
      expect(rule?.kind).toBe("rect");
      expect(constructsOf(list)).not.toContain(
        UNSUPPORTED_CONSTRUCT.footnoteContent,
      );
    }, fakeMeasure);
  });

  test("shading runs through the space between two shaded paragraphs", () => {
    withFakeTextMeasure(() => {
      const SPACE = 12;
      const shading = "ABCDEF";
      const shadingFill = { r: 0xab, g: 0xcd, b: 0xef, a: 1 };
      const blocks = ["First", "Second"].map((text) =>
        para(text, text, { shading, spacing: { before: SPACE } }),
      );
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        CONTENT_WIDTH,
        NO_FIELD_VALUES,
      );
      const height = measures.reduce(
        (total, measure) =>
          total + (measure.kind === "paragraph" ? measure.totalHeight : 0),
        0,
      );
      const list = buildDisplayList({
        ...footnoteBearingLayout(),
        footnoteContentById: new Map([
          [
            FOOTNOTE_ID,
            { id: FOOTNOTE_ID, displayNumber: 1, blocks, measures, height },
          ],
        ]),
      });
      const primitives = flatten(list.pages.at(0)?.primitives ?? []);
      const shaded = primitives.flatMap((primitive) =>
        primitive.kind === "rect" &&
        JSON.stringify(primitive.fill) === JSON.stringify(shadingFill)
          ? [primitive.rect]
          : [],
      );
      const top = Math.min(...shaded.map(({ yPx }) => yPx));
      const bottom = Math.max(
        ...shaded.map(({ yPx, heightPx }) => yPx + heightPx),
      );
      const covered = shaded.reduce((sum, { heightPx }) => sum + heightPx, 0);
      expect(bottom - top).toBeCloseTo(height - SPACE, 3);
      expect(covered).toBeCloseTo(bottom - top, 3);
    }, fakeMeasure);
  });

  test("a page whose bodies were withheld reports them and paints only the rule", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList(footnoteBearingLayout());
      expect(constructsOf(list)).toContain(
        UNSUPPORTED_CONSTRUCT.footnoteContent,
      );
      expect(list.unsupported.at(-1)?.detail).toContain(String(FOOTNOTE_ID));
      expect(glyphRuns(list).map((run) => run.text)).toEqual(["Body", "1"]);
    }, fakeMeasure);
  });

  test("a note block whose measure is of another kind is reported unpainted by its story and block", () => {
    withFakeTextMeasure(() => {
      const picture: ImageBlock = {
        kind: "image",
        id: "fn-picture",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 20,
        height: 10,
      };
      const note = footnoteContent(FOOTNOTE_ID, "Note text");
      const list = buildDisplayList({
        ...footnoteBearingLayout(),
        documentFeatures: { pageBorders: false, watermark: false },
        footnoteContentById: new Map([
          [
            FOOTNOTE_ID,
            {
              ...note,
              measures: measureBlocks(
                resolveEffectiveParagraphSpacingTree([picture]),
                CONTENT_WIDTH,
                NO_FIELD_VALUES,
              ),
            },
          ],
        ]),
      });
      expect(
        list.unsupported.map(({ construct, item }) => [construct, item]),
      ).toEqual([
        [
          UNSUPPORTED_CONSTRUCT.measureMismatch,
          {
            story: { kind: "footnote", id: FOOTNOTE_ID },
            blockId: `fn-${String(FOOTNOTE_ID)}`,
          },
        ],
      ]);
    }, fakeMeasure);
  });

  test("a footnote run carries no model range: the body's positions are not its own", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...footnoteBearingLayout(),
        footnoteContentById: new Map([
          [FOOTNOTE_ID, footnoteContent(FOOTNOTE_ID, "Note text")],
        ]),
      });
      expect(
        glyphRuns(list).find((run) => run.text === "Note text")?.pmRange,
      ).toBeUndefined();
    }, fakeMeasure);
  });

  const footnoteClipGroups = (list: DisplayList, pageIndex: number) =>
    (list.pages.at(pageIndex)?.primitives ?? []).filter(
      (primitive) => primitive.kind === "clipGroup",
    );

  const clipGlyphRuns = (
    primitives: readonly DisplayPrimitive[],
  ): DisplayGlyphRun[] =>
    flatten(primitives).filter(
      (primitive): primitive is DisplayGlyphRun =>
        primitive.kind === "glyphRun",
    );

  test("omits wholly clipped lines across split footnote pages without duplicating glyph runs when splitFootnoteText is visible", () => {
    withFakeTextMeasure(() => {
      const shortPage = { w: 400, h: 240 };
      const shortMargins: PageMargins = {
        top: 40,
        right: 40,
        bottom: 40,
        left: 40,
      };
      const shortContentWidth =
        shortPage.w - shortMargins.left - shortMargins.right;
      const spacing = {
        line: 24,
        lineUnit: "px" as const,
        lineRule: "exact" as const,
      };
      const restLines = Array.from(
        { length: 9 },
        (_, index) => `Note ${String(index + 2).padStart(2, "0")}`,
      );
      const tailLines = ["Tail 01", "Tail 02"];
      const noteBlocks: FlowBlock[] = [
        {
          kind: "paragraph",
          id: "fn-split-body",
          attrs: { spacing },
          runs: [
            { kind: "text", text: "1", superscript: true },
            { kind: "text", text: " Note 01" },
            ...restLines.flatMap((text) => [
              { kind: "lineBreak" as const },
              { kind: "text" as const, text },
            ]),
          ],
        },
        {
          kind: "paragraph",
          id: "fn-split-tail",
          attrs: { spacing },
          runs: [
            { kind: "text", text: "Tail 01" },
            { kind: "lineBreak" },
            { kind: "text", text: "Tail 02" },
          ],
        },
      ];
      const noteMeasures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(noteBlocks),
        shortContentWidth,
        NO_FIELD_VALUES,
      );
      const noteHeight = noteMeasures.reduce(
        (sum, measure) =>
          sum + (measure.kind === "paragraph" ? measure.totalHeight : 0),
        0,
      );
      const note: FootnoteContent = {
        id: FOOTNOTE_ID,
        displayNumber: 1,
        blocks: noteBlocks,
        measures: noteMeasures,
        height: noteHeight,
      };
      const contentById = new Map([[FOOTNOTE_ID, note]]);
      const heightById = new Map([[FOOTNOTE_ID, note.height]]);
      const headHeightById = footnoteHeadHeights(contentById, heightById);
      const bodyBlocks: FlowBlock[] = [
        {
          kind: "paragraph",
          id: "body-split-fn-ref",
          runs: [
            { kind: "text", text: "Body" },
            {
              kind: "text",
              text: "1",
              footnoteRefId: FOOTNOTE_ID,
              superscript: true,
            },
          ],
        },
      ];
      const bodyMeasures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(bodyBlocks),
        shortContentWidth,
        NO_FIELD_VALUES,
      );
      const blockLookup: BlockLookup = new Map();
      for (const [index, block] of bodyBlocks.entries()) {
        const measure = bodyMeasures[index];
        if (measure) {
          blockLookup.set(String(block.id), { block, measure });
        }
      }
      const runLayout = (
        carriedHeights: Map<number, number> | undefined,
        trailingPages: number,
      ) =>
        layoutDocument(
          resolveEffectiveParagraphSpacingTree(bodyBlocks),
          bodyMeasures,
          {
            pageSize: shortPage,
            margins: shortMargins,
            footnoteHeightById: heightById,
            footnoteHeadHeightById: headHeightById,
            footnoteContinuation: { trailingPages },
            ...(carriedHeights
              ? { footnoteCarriedHeights: carriedHeights }
              : {}),
          },
        );
      const { layout } = settleFootnoteContinuation({
        layout: runLayout(undefined, 0),
        contentById,
        used: { carriedHeights: undefined, trailingPages: 0 },
        relayout: runLayout,
      });

      const expectedText = ["1", " Note 01", ...restLines, ...tailLines].join(
        "",
      );
      const visibleList = buildDisplayList({
        layout,
        blockLookup,
        footnoteContentById: contentById,
        splitFootnoteText: "visible",
      });
      expect(visibleList.pages.length).toBeGreaterThanOrEqual(2);

      const perPageTexts: string[][] = [];
      for (
        let pageIndex = 0;
        pageIndex < visibleList.pages.length;
        pageIndex += 1
      ) {
        const clips = footnoteClipGroups(visibleList, pageIndex);
        expect(clips).toHaveLength(1);
        const clip = clips.at(0);
        if (!clip) {
          throw new TypeError("Expected a footnote clipGroup on each page");
        }
        const runs = clipGlyphRuns(clip.children);
        expect(runs.length).toBeGreaterThan(0);
        for (const run of runs) {
          expect(run.baselineYPx).toBeGreaterThanOrEqual(clip.rect.yPx);
          expect(run.baselineYPx).toBeLessThanOrEqual(
            clip.rect.yPx + clip.rect.heightPx,
          );
        }
        perPageTexts.push(runs.map((run) => run.text));
      }
      expect(perPageTexts.flat().join("")).toBe(expectedText);

      // Interactive path (default "complete") retains the full footnote in every clipGroup.
      const completeList = buildDisplayList({
        layout,
        blockLookup,
        footnoteContentById: contentById,
      });
      for (
        let pageIndex = 0;
        pageIndex < completeList.pages.length;
        pageIndex += 1
      ) {
        const clip = footnoteClipGroups(completeList, pageIndex).at(0);
        if (!clip) {
          throw new TypeError("Expected a footnote clipGroup on each page");
        }
        expect(
          clipGlyphRuns(clip.children)
            .map((run) => run.text)
            .join(""),
        ).toBe(expectedText);
      }
    }, fakeMeasure);
  });

  test("keeps partial lines and overhanging inline pictures inside a split footnote clip band", () => {
    withFakeTextMeasure(() => {
      const image: ImageRun = {
        kind: "image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 16,
        height: 16,
        baselineOffsetPx: 20,
      };
      const noteBlocks: FlowBlock[] = [
        {
          kind: "paragraph",
          id: "fn-partial-band",
          attrs: {
            spacing: { line: 20, lineUnit: "px", lineRule: "exact" },
          },
          runs: [
            { kind: "text", text: "Above" },
            { kind: "lineBreak" },
            { kind: "text", text: "Partial" },
            { kind: "lineBreak" },
            { kind: "text", text: "Below" },
            image,
            { kind: "lineBreak" },
            { kind: "text", text: "Clipped" },
          ],
        },
      ];
      const noteMeasures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(noteBlocks),
        CONTENT_WIDTH,
        NO_FIELD_VALUES,
      );
      const noteMeasure = noteMeasures.at(0);
      const note: FootnoteContent = {
        id: FOOTNOTE_ID,
        displayNumber: 1,
        blocks: noteBlocks,
        measures: noteMeasures,
        height: noteMeasure?.kind === "paragraph" ? noteMeasure.totalHeight : 0,
      };
      const built = footnoteBearingLayout();
      const page = built.layout.pages.at(0);
      if (!page) {
        throw new TypeError("Expected a page");
      }
      page.footnoteWindows = [{ noteId: FOOTNOTE_ID, from: 25, to: 35 }];

      const list = buildDisplayList({
        ...built,
        footnoteContentById: new Map([[FOOTNOTE_ID, note]]),
        splitFootnoteText: "visible",
      });
      const clip = footnoteClipGroups(list, 0).at(0);
      if (!clip) {
        throw new TypeError("Expected a footnote clipGroup");
      }
      expect(clipGlyphRuns(clip.children).map((run) => run.text)).toEqual([
        "Partial",
      ]);
      const picture = flatten(clip.children).find(
        (primitive) => primitive.kind === "image",
      );
      if (picture?.kind !== "image") {
        throw new TypeError("Expected clipped inline image");
      }
      expect(picture.rect.yPx).toBeLessThan(clip.rect.yPx + clip.rect.heightPx);
      expect(picture.rect.yPx + picture.rect.heightPx).toBeGreaterThan(
        clip.rect.yPx,
      );
    }, fakeMeasure);
  });

  test("keeps just the visible line of a split footnote table cell", () => {
    withFakeTextMeasure(() => {
      const spacing = {
        line: 24,
        lineUnit: "px" as const,
        lineRule: "exact" as const,
      };
      const table: TableBlock = {
        kind: "table",
        id: "fn-split-table",
        columnWidths: [CONTENT_WIDTH],
        rows: [
          {
            id: "row",
            cells: [
              {
                id: "cell",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  {
                    kind: "paragraph",
                    id: "cell-lines",
                    attrs: { spacing },
                    runs: [
                      { kind: "text", text: "First" },
                      { kind: "lineBreak" },
                      { kind: "text", text: "Middle" },
                      { kind: "lineBreak" },
                      { kind: "text", text: "Last" },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      };
      const noteBlocks: FlowBlock[] = [table];
      const noteMeasures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(noteBlocks),
        CONTENT_WIDTH,
        NO_FIELD_VALUES,
      );
      const noteMeasure = noteMeasures.at(0);
      const note: FootnoteContent = {
        id: FOOTNOTE_ID,
        displayNumber: 1,
        blocks: noteBlocks,
        measures: noteMeasures,
        height: noteMeasure?.kind === "table" ? noteMeasure.totalHeight : 0,
      };
      const built = footnoteBearingLayout();
      const page = built.layout.pages.at(0);
      if (!page) {
        throw new TypeError("Expected a page");
      }
      page.footnoteWindows = [{ noteId: FOOTNOTE_ID, from: 24, to: 48 }];

      const list = buildDisplayList({
        ...built,
        footnoteContentById: new Map([[FOOTNOTE_ID, note]]),
        splitFootnoteText: "visible",
      });
      const clip = footnoteClipGroups(list, 0).at(0);
      if (!clip) {
        throw new TypeError("Expected a footnote clipGroup");
      }
      expect(clipGlyphRuns(clip.children).map((run) => run.text)).toEqual([
        "Middle",
      ]);
    }, fakeMeasure);
  });
});

const SECTION_REFS = [{ headerDefault: "rIdH", footerDefault: "rIdF" }];

describe("header and footer stories", () => {
  test("clips an oversized inline picture in a header at the paper edge", () => {
    withFakeTextMeasure(() => {
      const headerParagraph: ParagraphBlock = {
        kind: "paragraph",
        id: "header-picture-paragraph",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
            width: 800,
            height: 30,
          },
        ],
      };
      const built = buildLayout([para("body", "Body")], {
        sectionHeaderFooterRefs: SECTION_REFS,
      });
      const list = buildDisplayList({
        ...built,
        headerContentByRId: new Map([["rIdH", storyBlocks([headerParagraph])]]),
      });
      const pictureClip = flatten(list.pages.at(0)?.primitives ?? []).find(
        (primitive) =>
          primitive.kind === "clipGroup" &&
          primitive.children.some((child) => child.kind === "image"),
      );

      expect(pictureClip).toMatchObject({
        kind: "clipGroup",
        rect: { xPx: MARGINS.left, widthPx: PAGE_SIZE.w - MARGINS.left },
      });
    }, fakeMeasure);
  });

  test("clips a header-table picture at its cell border box", () => {
    withFakeTextMeasure(() => {
      const picture: ParagraphBlock = {
        kind: "paragraph",
        id: "header-cell-picture-paragraph",
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
            width: 300,
            height: 30,
          },
        ],
      };
      const table: TableBlock = {
        kind: "table",
        id: "header-picture-table",
        columnWidths: [200],
        rows: [
          {
            id: "header-picture-row",
            cells: [
              {
                id: "header-picture-cell",
                blocks: [picture],
                padding: { top: 0, right: 36, bottom: 0, left: 36 },
              },
            ],
          },
        ],
      };
      const built = buildLayout([para("body", "Body")], {
        sectionHeaderFooterRefs: SECTION_REFS,
      });
      const list = buildDisplayList({
        ...built,
        headerContentByRId: new Map([["rIdH", storyBlocks([table])]]),
      });
      const cellClip = flatten(list.pages.at(0)?.primitives ?? []).find(
        (primitive) =>
          primitive.kind === "clipGroup" &&
          primitive.rect.widthPx === 164 &&
          primitive.children.some((child) => child.kind === "image"),
      );

      if (cellClip?.kind !== "clipGroup") {
        throw new Error("Expected the header picture to be cell-clipped");
      }
      expect(cellClip.rect).toMatchObject({ xPx: 132, widthPx: 164 });
      expect(cellClip.rect.xPx + cellClip.rect.widthPx).toBe(296);
      const image = cellClip.children.find((child) => child.kind === "image");
      expect(image?.rect).toMatchObject({ xPx: 132, widthPx: 300 });
    }, fakeMeasure);
  });

  test("a supplied header paints its text through the shared paragraph builder", () => {
    withFakeTextMeasure(() => {
      const built = buildLayout([para("a", "Body")], {
        sectionHeaderFooterRefs: SECTION_REFS,
      });
      const list = buildDisplayList({
        ...built,
        headerContentByRId: new Map([["rIdH", storyContent("h", "Header")]]),
        footerContentByRId: new Map([["rIdF", storyContent("f", "Footer")]]),
      });
      const runs = glyphRuns(list);
      const header = runs.find((run) => run.text === "Header");
      const footer = runs.find((run) => run.text === "Footer");
      const body = runs.find((run) => run.text === "Body");

      expect(header).toBeDefined();
      expect(footer).toBeDefined();
      // Same builder as the body: same left edge, same per-code-point advances.
      expect(header?.xPx).toBe(MARGINS.left);
      expect(header?.advancesPx).toEqual(
        Array.from<number>({ length: 6 }).fill(CHAR_WIDTH_PX),
      );
      expect(header?.font).toBe(body?.font);
      // The header sits above the body, the footer below it.
      expect(header?.baselineYPx ?? 0).toBeLessThan(body?.baselineYPx ?? 0);
      expect(footer?.baselineYPx ?? 0).toBeGreaterThan(body?.baselineYPx ?? 0);
      expect(footer?.baselineYPx ?? 0).toBeGreaterThan(
        PAGE_SIZE.h - MARGINS.bottom,
      );
      expect(constructsOf(list)).not.toContain(
        UNSUPPORTED_CONSTRUCT.headerFooterContent,
      );
    }, fakeMeasure);
  });

  test("a header run carries no model range: a header is its own story", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Body")], {
          sectionHeaderFooterRefs: SECTION_REFS,
        }),
        headerContentByRId: new Map([["rIdH", storyContent("h", "Header")]]),
      });
      expect(
        glyphRuns(list).find((run) => run.text === "Header")?.pmRange,
      ).toBeUndefined();
    }, fakeMeasure);
  });

  test("header images and text boxes identify their blocks inside the header story", () => {
    withFakeTextMeasure(() => {
      const image: ImageBlock = {
        kind: "image",
        id: "header-image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 20,
        height: 10,
      };
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "header-box",
        width: 100,
        height: 30,
        content: [para("header-box-paragraph", "Inside")],
      };
      const list = buildDisplayList({
        ...buildLayout([para("a", "Body")], {
          sectionHeaderFooterRefs: SECTION_REFS,
        }),
        headerContentByRId: new Map([["rIdH", storyBlocks([image, textBox])]]),
      });
      const regions = flattenRegions(list.pages.at(0)?.regions ?? []);

      expect(
        regions
          .filter(
            (region) => region.kind === "image" || region.kind === "textBox",
          )
          .map((region) => [region.kind, region.model?.blockId]),
      ).toEqual([
        ["image", "header-image"],
        ["textBox", "header-box"],
      ]);
      const box = regions.find(
        (region) => region.model?.blockId === "header-box",
      );
      expect(
        flattenRegions(box?.children ?? []).some(
          (region) => region.kind === "paragraph",
        ),
      ).toBe(true);
    }, fakeMeasure);
  });

  test("positions floating images from their own header and footer paragraph anchors", () => {
    withFakeTextMeasure(() => {
      const floatingStory = (id: string): HeaderFooterContent => {
        const blocks: FlowBlock[] = [
          {
            kind: "paragraph",
            id,
            runs: [
              {
                kind: "image",
                src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
                width: 120,
                height: 20,
                wrapType: "square",
                position: {
                  horizontal: { relativeTo: "column", posOffset: 0 },
                  vertical: { relativeTo: "paragraph", posOffset: 91_440 },
                },
              },
            ],
          },
        ];
        return storyBlocks(blocks);
      };
      const header = floatingStory("header-float");
      const footer = floatingStory("footer-float");
      const list = buildDisplayList({
        ...buildLayout([para("body", "Body")], {
          sectionHeaderFooterRefs: SECTION_REFS,
        }),
        headerContentByRId: new Map([["rIdH", header]]),
        footerContentByRId: new Map([["rIdF", footer]]),
      });
      const images = (list.pages.at(0)?.primitives ?? []).filter(
        (primitive) => primitive.kind === "image",
      );

      expect(images).toHaveLength(2);
      expect(images.at(0)?.kind).toBe("image");
      expect(images.at(1)?.kind).toBe("image");
      if (images.at(0)?.kind !== "image" || images.at(1)?.kind !== "image") {
        return;
      }
      expect(images.at(0)?.rect).toEqual({
        xPx: MARGINS.left,
        yPx: (MARGINS.header ?? 48) + 10,
        widthPx: 120,
        heightPx: 20,
      });
      expect(images.at(1)?.rect).toEqual({
        xPx: MARGINS.left,
        yPx: PAGE_SIZE.h - (MARGINS.footer ?? 48) - footer.height + 10,
        widthPx: 120,
        heightPx: 20,
      });
      expect(constructsOf(list)).not.toContain(
        UNSUPPORTED_CONSTRUCT.headerFooterContent,
      );
    }, fakeMeasure);
  });

  const PIXEL_PNG =
    "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

  /** A story paragraph of text that anchors one picture reaching into the body. */
  const anchoringStory = (
    id: string,
    text: string,
    wrapType: "behind" | "inFront",
  ): HeaderFooterContent =>
    storyBlocks([
      {
        kind: "paragraph",
        id,
        runs: [
          { kind: "text", text },
          {
            kind: "image",
            src: PIXEL_PNG,
            width: 400,
            height: 300,
            wrapType,
            position: {
              horizontal: { relativeTo: "column", posOffset: 0 },
              vertical: { relativeTo: "paragraph", posOffset: 0 },
            },
          },
        ],
      },
    ]);

  const paintIndex = (
    list: DisplayList,
    match: (primitive: DisplayPrimitive) => boolean,
  ): number => flatten(list.pages.at(0)?.primitives ?? []).findIndex(match);

  const glyphIndex = (list: DisplayList, text: string): number =>
    paintIndex(
      list,
      (primitive) => primitive.kind === "glyphRun" && primitive.text === text,
    );

  test("header and footer stories, in-front pictures included, paint under the body", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...footnoteBearingLayout(),
        pageBorders: { ...BORDERS, zOrder: "front" },
        headerContent: anchoringStory("h", "Header", "inFront"),
        footerContent: storyContent("f", "Footer"),
        footnoteContentById: new Map([
          [FOOTNOTE_ID, footnoteContent(FOOTNOTE_ID, "Note")],
        ]),
      });
      const headerPicture = paintIndex(
        list,
        (primitive) => primitive.kind === "image",
      );
      const body = glyphIndex(list, "Body");

      expect(headerPicture).toBeGreaterThan(glyphIndex(list, "Header"));
      expect(headerPicture).toBeLessThan(body);
      expect(glyphIndex(list, "Footer")).toBeLessThan(body);
      // The note band belongs to the main document and stays over the layer,
      // and a front page border still paints over everything.
      expect(glyphIndex(list, "Note")).toBeGreaterThan(body);
      expect(
        paintIndex(list, (primitive) => primitive.kind === "line"),
      ).toBeGreaterThan(glyphIndex(list, "Note"));
    }, fakeMeasure);
  });

  test("a behind-text story picture paints under its story's text and is not reported", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("body", "Body")]),
        documentFeatures: { pageBorders: false, watermark: false },
        headerContent: storyContent("h", "Header"),
        footerContent: anchoringStory("f", "Footer", "behind"),
      });
      const footerPicture = paintIndex(
        list,
        (primitive) => primitive.kind === "image",
      );

      expect(footerPicture).toBeGreaterThanOrEqual(0);
      // Behind-text ink of both stories goes under the text of either.
      expect(footerPicture).toBeLessThan(glyphIndex(list, "Header"));
      expect(footerPicture).toBeLessThan(glyphIndex(list, "Footer"));
      expect(glyphIndex(list, "Footer")).toBeLessThan(glyphIndex(list, "Body"));
      expect(constructsOf(list)).not.toContain(
        UNSUPPORTED_CONSTRUCT.headerFooterContent,
      );
    }, fakeMeasure);
  });

  test("a header picture anchored to the page edge paints in the layer under the body", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("body", "Body")]),
        documentFeatures: { pageBorders: false, watermark: false },
        headerContent: storyBlocks([
          {
            kind: "paragraph",
            id: "h",
            runs: [
              { kind: "text", text: "Header" },
              {
                kind: "image",
                src: PIXEL_PNG,
                width: 816,
                height: 1056,
                wrapType: "inFront",
                position: {
                  horizontal: { relativeTo: "page", posOffset: 0 },
                  vertical: { relativeTo: "page", posOffset: 0 },
                },
              },
            ],
          },
        ]),
        footerContent: storyContent("f", "Footer"),
      });
      const picture = paintIndex(
        list,
        (primitive) => primitive.kind === "image",
      );

      expect(picture).toBeGreaterThan(glyphIndex(list, "Header"));
      expect(picture).toBeLessThan(glyphIndex(list, "Footer"));
      expect(picture).toBeLessThan(glyphIndex(list, "Body"));
    }, fakeMeasure);
  });

  const EMU_PER_PX = 9525;
  const BOX = { width: 100, height: 30 };

  /** One story holding a line of text, then whatever `blocks` adds to it. */
  const placedStory = (
    section: "header" | "footer",
    blocks: FlowBlock[],
  ): { list: DisplayList; flowTopPx: number; lineHeightPx: number } => {
    const content = storyBlocks([para("line", "Line"), ...blocks]);
    const line = content.measures.at(0);
    const lineHeightPx = line?.kind === "paragraph" ? line.totalHeight : 0;
    // Nothing here is in the flow but the line.
    const story = { ...content, height: lineHeightPx };
    const list = buildDisplayList({
      ...buildLayout([para("body", "Body")]),
      documentFeatures: { pageBorders: false, watermark: false },
      ...(section === "header"
        ? { headerContent: story }
        : { footerContent: story }),
    });
    return {
      list,
      lineHeightPx,
      flowTopPx:
        section === "header"
          ? (MARGINS.header ?? 0)
          : PAGE_SIZE.h - (MARGINS.footer ?? 0) - lineHeightPx,
    };
  };

  const regionRect = (
    list: DisplayList,
    blockId: string,
  ): { xPx: number; yPx: number } | undefined => {
    const rect = flattenRegions(list.pages.at(0)?.regions ?? []).find(
      (region) => region.model?.blockId === blockId,
    )?.rect;
    return rect && { xPx: rect.xPx, yPx: rect.yPx };
  };

  const positionedBox = (
    position: NonNullable<TextBoxBlock["position"]>,
    wrapType: TextBoxBlock["wrapType"] = "inFront",
  ): TextBoxBlock => ({
    kind: "textBox",
    id: "box",
    ...BOX,
    displayMode: "float",
    wrapType,
    position,
    content: [para("box-text", "Box")],
  });

  describe.each(["header", "footer"] as const)("a %s", (section) => {
    test.each([
      {
        name: "page offsets",
        position: {
          horizontal: { relativeTo: "page", posOffset: 20 * EMU_PER_PX },
          vertical: { relativeTo: "page", posOffset: 30 * EMU_PER_PX },
        },
        expected: () => ({ xPx: 20, yPx: 30 }),
      },
      {
        name: "page alignment",
        position: {
          horizontal: { relativeTo: "page", align: "right" },
          vertical: { relativeTo: "page", align: "bottom" },
        },
        expected: () => ({
          xPx: PAGE_SIZE.w - BOX.width,
          yPx: PAGE_SIZE.h - BOX.height,
        }),
      },
      {
        name: "margin alignment",
        position: {
          horizontal: { relativeTo: "margin", align: "center" },
          vertical: { relativeTo: "margin", align: "top" },
        },
        expected: () => ({
          xPx: MARGINS.left + (CONTENT_WIDTH - BOX.width) / 2,
          yPx: MARGINS.top,
        }),
      },
      {
        name: "an offset from the flow",
        position: {
          horizontal: { relativeTo: "column", posOffset: 12 * EMU_PER_PX },
          vertical: { relativeTo: "paragraph", posOffset: -8 * EMU_PER_PX },
        },
        expected: (flowPx: number) => ({
          xPx: MARGINS.left + 12,
          yPx: flowPx - 8,
        }),
      },
    ] as const)("places a text box by $name", ({ position, expected }) => {
      withFakeTextMeasure(() => {
        const { list, flowTopPx, lineHeightPx } = placedStory(section, [
          positionedBox(position),
        ]);
        expect(regionRect(list, "box")).toEqual(
          expected(flowTopPx + lineHeightPx),
        );
        expect(glyphIndex(list, "Box")).toBeGreaterThan(
          glyphIndex(list, "Line"),
        );
        expect(constructsOf(list)).toEqual([]);
      }, fakeMeasure);
    });

    test("measures a paragraph offset from the paragraph holding the anchor", () => {
      withFakeTextMeasure(() => {
        const box = positionedBox({
          horizontal: { relativeTo: "column", posOffset: 0 },
          vertical: { relativeTo: "paragraph", posOffset: 5 * EMU_PER_PX },
        });
        recordTextBoxAnchorBlockId(box, "line");
        const { list, flowTopPx } = placedStory(section, [box]);
        expect(regionRect(list, "box")).toEqual({
          xPx: MARGINS.left,
          yPx: flowTopPx + 5,
        });
      }, fakeMeasure);
    });

    test("paints a behind-text box once, under the story's text", () => {
      withFakeTextMeasure(() => {
        const { list } = placedStory(section, [
          positionedBox(
            {
              horizontal: { relativeTo: "page", posOffset: 0 },
              vertical: { relativeTo: "page", posOffset: 0 },
            },
            "behind",
          ),
        ]);
        const boxes = flatten(list.pages.at(0)?.primitives ?? []).filter(
          (primitive) =>
            primitive.kind === "glyphRun" && primitive.text === "Box",
        );
        expect(boxes).toHaveLength(1);
        expect(glyphIndex(list, "Box")).toBeLessThan(glyphIndex(list, "Line"));
      }, fakeMeasure);
    });

    test("names its story on the regions of what it paints behind its text, without model positions", () => {
      withFakeTextMeasure(() => {
        const anchoring = anchoringStory("anchor", "Anchor", "behind").blocks;
        const { list } = placedStory(section, [
          ...anchoring,
          positionedBox(
            {
              horizontal: { relativeTo: "page", posOffset: 0 },
              vertical: { relativeTo: "page", posOffset: 0 },
            },
            "behind",
          ),
        ]);
        const storyOf = (kind: DisplayHitRegion["kind"], blockId: string) =>
          flattenRegions(list.pages.at(0)?.regions ?? []).find(
            (region) =>
              region.kind === kind && region.model?.blockId === blockId,
          )?.model?.story;
        const story = { kind: section, rId: null };
        expect(storyOf(HIT_REGION_KINDS.textBox, "box")).toEqual(story);
        expect(storyOf(HIT_REGION_KINDS.image, "anchor")).toEqual(story);
      }, fakeMeasure);
    });

    test.each([
      {
        name: "offsets",
        floating: {
          horzAnchor: "page",
          vertAnchor: "page",
          tblpX: 40,
          tblpY: 50,
        },
        expected: () => ({ xPx: 40, yPx: 50 }),
      },
      {
        name: "alignment",
        floating: {
          horzAnchor: "margin",
          vertAnchor: "page",
          tblpXSpec: "right",
          tblpYSpec: "top",
        },
        expected: (widthPx: number) => ({
          xPx: PAGE_SIZE.w - MARGINS.right - widthPx,
          yPx: 0,
        }),
      },
      {
        name: "an offset from its own text",
        floating: {
          horzAnchor: "margin",
          vertAnchor: "text",
          tblpX: 0,
          tblpY: 7,
        },
        expected: (_widthPx: number, flowPx: number) => ({
          xPx: MARGINS.left,
          yPx: flowPx + 7,
        }),
      },
      {
        name: "alignment to its own text",
        floating: {
          horzAnchor: "text",
          vertAnchor: "text",
          tblpX: 9,
          tblpYSpec: "bottom",
        },
        expected: (_widthPx: number, flowPx: number) => ({
          xPx: MARGINS.left + 9,
          yPx: flowPx,
        }),
      },
    ] as const)(
      "places a floating table by $name, out of the flow",
      ({ floating, expected }) => {
        withFakeTextMeasure(() => {
          const table: TableBlock = {
            kind: "table",
            id: "table",
            columnWidths: [120],
            floating,
            rows: [
              {
                id: "row",
                cells: [{ id: "cell", blocks: [para("cell-text", "Cell")] }],
              },
            ],
          };
          const { list, flowTopPx, lineHeightPx } = placedStory(section, [
            table,
            para("after", "After"),
          ]);
          const widthPx =
            flattenRegions(list.pages.at(0)?.regions ?? []).find(
              (region) => region.model?.blockId === "table",
            )?.rect.widthPx ?? 0;
          expect(widthPx).toBeGreaterThan(0);
          expect(regionRect(list, "table")).toEqual(
            expected(widthPx, flowTopPx + lineHeightPx),
          );
          expect(glyphIndex(list, "Cell")).toBeGreaterThanOrEqual(0);
          expect(regionRect(list, "after")?.yPx).toBe(flowTopPx + lineHeightPx);
          expect(constructsOf(list)).toEqual([]);
        }, fakeMeasure);
      },
    );
  });

  test("a part read as empty is not missing, and its neighbour still is", () => {
    withFakeTextMeasure(() => {
      const reportsWhen = (...empty: string[]) =>
        buildDisplayList({
          ...buildLayout([para("a", "Body")], {
            sectionHeaderFooterRefs: SECTION_REFS,
          }),
          headerContentByRId: new Map(),
          emptyHeaderFooterRIds: new Set(empty),
        })
          .unsupported.filter(
            ({ construct }) =>
              construct === UNSUPPORTED_CONSTRUCT.headerFooterContent,
          )
          .map(({ detail }) => detail);

      expect(reportsWhen()).toEqual([
        expect.stringContaining("header part"),
        expect.stringContaining("footer part"),
      ]);
      expect(reportsWhen("rIdH")).toEqual([
        expect.stringContaining("footer part"),
      ]);
      expect(reportsWhen("rIdH", "rIdF")).toEqual([]);
    }, fakeMeasure);
  });

  test("a page that names header parts nobody supplied reports them", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList(
        buildLayout([para("a", "Body")], {
          sectionHeaderFooterRefs: SECTION_REFS,
        }),
      );
      expect(constructsOf(list)).toContain(
        UNSUPPORTED_CONSTRUCT.headerFooterContent,
      );
      expect(glyphRuns(list).map((run) => run.text)).toEqual(["Body"]);
    }, fakeMeasure);
  });

  test("a supplied map that lacks the part this page selects reports that page", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Body")], {
          sectionHeaderFooterRefs: SECTION_REFS,
        }),
        headerContentByRId: new Map([["rIdH", storyContent("h", "Header")]]),
      });
      const footerGaps = list.unsupported.filter((entry) =>
        entry.detail.includes("footer"),
      );
      expect(footerGaps).toHaveLength(1);
    }, fakeMeasure);
  });
});

describe("a document with none of the four", () => {
  test("paints no furniture and reports none", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Body")]),
        documentFeatures: { pageBorders: false, watermark: false },
      });

      expect(list.unsupported).toEqual([]);
      // Background rect, then the one body run: nothing else.
      expect(
        (list.pages.at(0)?.primitives ?? []).map((primitive) => primitive.kind),
      ).toEqual(["rect", "glyphRun"]);
    }, fakeMeasure);
  });
});

describe("determinism", () => {
  test("two builds of one layout and one set of furniture are deeply equal", () => {
    withFakeTextMeasure(() => {
      const built = footnoteBearingLayout();
      const options = {
        ...built,
        pageBorders: BORDERS,
        watermark: { kind: "text", text: "DRAFT" },
        headerContentByRId: new Map([["rIdH", storyContent("h", "Header")]]),
        footnoteContentById: new Map([
          [FOOTNOTE_ID, footnoteContent(FOOTNOTE_ID, "Note")],
        ]),
      } as const satisfies BuildDisplayListOptions;

      expect(buildDisplayList(options)).toEqual(buildDisplayList(options));
    }, fakeMeasure);
  });
});

describe("embedded faces", () => {
  const face = (family: string, bytes: Uint8Array): EmbeddedFont => ({
    family: `folio-embedded-test-${family}`,
    originalFamily: family,
    style: "normal",
    weight: 400,
    bytes: bytes as Uint8Array<ArrayBuffer>,
    subsetted: false,
  });

  test("interleaved documents preserve scoped family names including commas", () => {
    withFakeTextMeasure(() => {
      // The old font-table oracle exercised unquoted family names only.
      // Use resolver output containing a quoted comma to cover the parser too.
      const originalFamily = "Brand, Serif";
      const families = [
        "folio-embedded-first-Brand, Serif",
        "folio-embedded-second-Brand, Serif",
      ];
      for (const family of [...families, ...families]) {
        const embeddedFontFamilyMap = new Map([[originalFamily, family]]);
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "p",
          runs: [
            {
              kind: "text",
              text: "same text",
              fontFamily: originalFamily,
              embeddedFontFamilyMap,
            },
          ],
          attrs: { embeddedFontFamilyMap },
        };
        const list = buildDisplayList(buildLayout([block]));
        expect(list.fonts.at(0)?.family).toBe(family);
      }
    }, fakeMeasure);
  });

  test("font-table families preserve resolver quoting across authored names", () => {
    withFakeTextMeasure(() => {
      // The font-table oracle previously covered only unquoted family names.
      for (const family of [
        "Brand Serif",
        "Brand, Serif",
        'Brand "Serif"',
        "Brand; Serif",
      ]) {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "p",
          runs: [{ kind: "text", text: "same text", fontFamily: family }],
        };
        expect(buildDisplayList(buildLayout([block])).fonts.at(0)?.family).toBe(
          family,
        );
      }
    }, fakeMeasure);
  });

  test("a face the measurer used carries its bytes once", () => {
    withFakeTextMeasure(() => {
      const bytes = new Uint8Array([0x00, 0x01, 0x00, 0x00]);
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [
          { kind: "text", text: "one", fontFamily: "Embedded Face" },
          { kind: "text", text: "two", fontFamily: "Embedded Face" },
        ],
      };
      const list = buildDisplayList({
        ...buildLayout([block]),
        embeddedFonts: [face("Embedded Face", bytes)],
      });

      const embedded = list.fonts.flatMap((entry) =>
        entry.embedded === undefined ? [] : [entry.embedded],
      );
      expect(embedded).toHaveLength(1);
      expect(embedded.at(0)?.bytes).toBe(bytes);
      expect(new Set(embedded.map((entry) => entry.id)).size).toBe(1);
    }, fakeMeasure);
  });

  test("a face the document never uses contributes nothing", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Body")]),
        embeddedFonts: [face("Unused Face", new Uint8Array([0x00]))],
      });
      expect(list.fonts.every((entry) => entry.embedded === undefined)).toBe(
        true,
      );
    }, fakeMeasure);
  });
});

describe("model ranges", () => {
  test("a body run carries the range its text occupies, a list marker carries none", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [{ kind: "text", text: "Item", pmStart: 3, pmEnd: 7 }],
        attrs: { listMarker: "1.", indent: { left: 48, hanging: 48 } },
      };
      const runs = glyphRuns(buildDisplayList(buildLayout([block])));

      const marker = runs.find((run) => run.text === "1.");
      const body = runs.find((run) => run.text === "Item");
      expect(marker?.pmRange).toBeUndefined();
      expect(body?.pmRange).toEqual({
        start: 3,
        end: 7,
        story: { kind: "body" },
      });
    }, fakeMeasure);
  });

  test("a wrapped paragraph gives each line the range of the characters on it", () => {
    withFakeTextMeasure(() => {
      const text = "word ".repeat(40).trim();
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [{ kind: "text", text, pmStart: 1, pmEnd: 1 + text.length }],
      };
      const runs = glyphRuns(buildDisplayList(buildLayout([block])));
      expect(runs.length).toBeGreaterThan(1);

      // Every line's range is the slice of the paragraph on that line, in
      // order: a later line never starts before an earlier one.
      let previousStart = 0;
      for (const run of runs) {
        expect(run.pmRange).toBeDefined();
        if (!run.pmRange) {
          continue;
        }
        expect(run.pmRange.start).toBeGreaterThanOrEqual(previousStart);
        expect(run.pmRange.end).toBeGreaterThan(run.pmRange.start);
        expect(run.pmRange.end).toBeLessThanOrEqual(1 + text.length);
        previousStart = run.pmRange.start;
      }
      expect(runs.at(0)?.pmRange?.start).toBe(1);
      expect(runs.at(-1)?.pmRange?.end).toBe(1 + text.length);
    }, fakeMeasure);
  });

  test.each([false, true])(
    "cached field glyphs preserve decoration coordinates with small caps %s",
    (smallCaps) => {
      withFakeTextMeasure(() => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "p",
          runs: [
            {
              kind: "field",
              fieldType: "OTHER",
              instruction: "DOCVARIABLE label",
              fallback: "Alert",
              pmStart: 2,
              pmEnd: 3,
              smallCaps,
            },
          ],
        };
        const runs = glyphRuns(buildDisplayList(buildLayout([block])));
        expect(runs.map((run) => run.text)).toEqual(
          smallCaps ? ["A", "LERT"] : ["Alert"],
        );
        expect(runs.map((run) => run.decorationRange)).toEqual(
          (smallCaps ? [0, 1] : [0]).map((textOffset) => ({
            start: 2,
            end: 3,
            story: { kind: "body" },
            textOffset,
          })),
        );
        expect(runs.every((run) => run.pmRange === undefined)).toBe(true);
      }, fakeMeasure);
    },
  );

  test("an = formula over page fields paints this page's value", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [
          {
            kind: "field",
            fieldType: "OTHER",
            instruction: " = NUMPAGES + PAGE ",
            fallback: "9",
            formula: [
              { kind: "text", text: " = " },
              { kind: "field", instruction: " NUMPAGES " },
              { kind: "text", text: " + " },
              { kind: "field", instruction: " PAGE " },
            ],
            pmStart: 2,
            pmEnd: 3,
          },
        ],
      };
      // A page formula paints its own page's value, whatever it measured at.
      const runs = glyphRuns(
        buildDisplayList(
          buildLayout(
            [block],
            {},
            new Map([[2, { type: "perPage", measureText: "99" }]]),
          ),
        ),
      );
      expect(runs.at(0)?.text).toBe("2");
    }, fakeMeasure);
  });

  test("a substituted field value carries none: the model holds the field, not the digits", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [
          {
            kind: "field",
            fieldType: "PAGE",
            instruction: "PAGE",
            pmStart: 2,
            pmEnd: 3,
          },
        ],
      };
      const runs = glyphRuns(
        buildDisplayList(
          buildLayout(
            [block],
            {},
            new Map([[2, { type: "perPage", measureText: "9" }]]),
          ),
        ),
      );
      expect(runs.at(0)?.text).toBe("1");
      expect(runs.at(0)?.pmRange).toBeUndefined();
      expect(runs.at(0)?.decorationRange).toBeUndefined();
    }, fakeMeasure);
  });
});
