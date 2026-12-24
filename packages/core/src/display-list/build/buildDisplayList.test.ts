import { describe, expect, test } from "bun:test";

import {
  BODY_TEXT_OUTLINE_LEVEL,
  type TextDirection,
} from "@stll/docx-core/model";

import { selectionToRects } from "../../layout-bridge/engine/selectionRects";
import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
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
import { applyMatrix, transformMatrix } from "../../pdf/pageSpace";
import { writePdf } from "../../pdf/writePdf";
import type {
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayList,
  DisplayPrimitive,
} from "../types";
import {
  UNSUPPORTED_CONSTRUCT,
  UNSUPPORTED_ITEM_PARTS,
} from "../unsupportedConstructs";
import { buildDisplayList } from "./buildDisplayList";

const CHAR_WIDTH_PX = 5;
const fakeMeasure = { charWidth: fixedCharWidth(CHAR_WIDTH_PX) };

const PAGE_SIZE = { w: 816, h: 1056 };
const MARGINS: PageMargins = { top: 96, right: 96, bottom: 96, left: 96 };
const CONTENT_WIDTH = PAGE_SIZE.w - MARGINS.left - MARGINS.right;

const LAYOUT_OPTIONS: LayoutOptions = { pageSize: PAGE_SIZE, margins: MARGINS };

type Built = { layout: Layout; blockLookup: BlockLookup };

const buildLayout = (blocks: FlowBlock[]): Built => {
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  const blockLookup: BlockLookup = new Map();
  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure) {
      blockLookup.set(String(block.id), { block, measure });
    }
  }
  return {
    layout: layoutDocument(blocks, measures, LAYOUT_OPTIONS),
    blockLookup,
  };
};

const buildFrom = (blocks: FlowBlock[]) =>
  buildDisplayList(buildLayout(blocks));

const pagePrimitives = (blocks: FlowBlock[]): readonly DisplayPrimitive[] => {
  const list = buildFrom(blocks);
  const page = list.pages.at(0);
  expect(page).toBeDefined();
  // Index 0 is always the page background rect; the body starts after it.
  return page?.primitives.slice(1) ?? [];
};

const buildOversizedInlinePicture = (
  width: number,
  alignment: "left" | "center" | "right" = "center",
  indentLeft = 0,
) => {
  const image: ImageRun = {
    kind: "image",
    src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    width,
    height: 30,
  };
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: "oversized-inline-picture",
    runs: [image],
    attrs: {
      alignment,
      ...(indentLeft === 0 ? {} : { indent: { left: indentLeft } }),
    },
  };
  return buildLayout([block]);
};

describe("inline picture paper clipping", () => {
  test("moves a positioned picture on an exact line without moving the text baseline", () => {
    withFakeTextMeasure(() => {
      const geometryFor = (baselineOffsetPx: number) => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "fixed-picture-baseline",
          attrs: { spacing: { line: 48, lineUnit: "px", lineRule: "exact" } },
          runs: [
            { kind: "text", text: "Label" },
            {
              kind: "image",
              src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
              width: 24,
              height: 20,
              baselineOffsetPx,
            },
          ],
        };
        const primitives = pagePrimitives([block]);
        const glyph = primitives.find(({ kind }) => kind === "glyphRun");
        const clip = primitives.find(({ kind }) => kind === "clipGroup");
        const image = clip?.children.find(({ kind }) => kind === "image");
        if (!glyph || !image) {
          throw new Error(
            "Expected a mixed line containing text and a picture",
          );
        }
        return { baseline: glyph.baselineYPx, pictureTop: image.rect.yPx };
      };

      const unshifted = geometryFor(0);
      expect(geometryFor(8)).toEqual({
        baseline: unshifted.baseline,
        pictureTop: unshifted.pictureTop - 8,
      });
      expect(geometryFor(-8)).toEqual({
        baseline: unshifted.baseline,
        pictureTop: unshifted.pictureTop + 8,
      });
    }, fakeMeasure);
  });

  test("keeps authored advance while clipping body paint at the paper edge", () => {
    withFakeTextMeasure(() => {
      const built = buildOversizedInlinePicture(800);
      const fragment = built.layout.pages[0]?.fragments[0];
      if (fragment?.kind !== "paragraph") {
        throw new Error("Expected a paragraph fragment");
      }

      const page = buildDisplayList(built).pages[0];
      const clip = page?.primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );
      if (clip?.kind !== "clipGroup") {
        throw new Error("Expected inline image clip group");
      }
      const image = clip.children.find(
        (primitive) => primitive.kind === "image",
      );

      expect(clip.rect).toEqual({
        xPx: MARGINS.left,
        yPx: clip.rect.yPx,
        widthPx: PAGE_SIZE.w - MARGINS.left,
        heightPx: 30,
      });
      expect(image?.kind === "image" ? image.rect.widthPx : undefined).toBe(
        800,
      );
      expect(fragment.width).toBe(CONTENT_WIDTH);
    }, fakeMeasure);
  });

  test("allows a negative paragraph indent to extend picture paint to paper", () => {
    withFakeTextMeasure(() => {
      const built = buildOversizedInlinePicture(800, "left", -120);
      const clip = buildDisplayList(built).pages[0]?.primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );
      if (clip?.kind !== "clipGroup") {
        throw new Error("Expected inline image clip group");
      }

      expect(clip.rect).toMatchObject({ xPx: 0, widthPx: PAGE_SIZE.w - 40 });
      expect(
        clip.children.find((primitive) => primitive.kind === "image"),
      ).toMatchObject({
        kind: "image",
        rect: { xPx: MARGINS.left - 120, widthPx: 800 },
      });
    }, fakeMeasure);
  });

  test("anchors overwide center and right image-only lines at the leading edge", () => {
    withFakeTextMeasure(() => {
      for (const alignment of ["center", "right"] as const) {
        const built = buildOversizedInlinePicture(800, alignment);
        const picture = buildDisplayList(built).pages[0]?.primitives.find(
          (primitive) => primitive.kind === "clipGroup",
        );
        if (picture?.kind !== "clipGroup") {
          throw new Error("Expected inline image clip group");
        }
        const image = picture.children.find(
          (primitive) => primitive.kind === "image",
        );

        expect(image).toMatchObject({
          kind: "image",
          rect: { xPx: MARGINS.left, widthPx: 800 },
        });
      }
    }, fakeMeasure);
  });

  test("stops first-column inline picture paint at the middle of the gap", () => {
    withFakeTextMeasure(() => {
      const built = buildOversizedInlinePicture(800);
      const page = built.layout.pages[0];
      const fragment = page?.fragments[0];
      if (page === undefined || fragment?.kind !== "paragraph") {
        throw new Error("Expected a paragraph fragment");
      }
      page.columns = { count: 2, gap: 40 };
      fragment.width = (CONTENT_WIDTH - 40) / 2;
      fragment.inlinePictureViewport = {
        left: MARGINS.left,
        right: MARGINS.left + fragment.width + 20,
      };

      const clip = buildDisplayList(built).pages[0]?.primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );
      if (clip?.kind !== "clipGroup") {
        throw new Error("Expected inline image clip group");
      }

      expect(clip.rect.xPx).toBe(MARGINS.left);
      expect(clip.rect.widthPx).toBe((CONTENT_WIDTH - 40) / 2 + 20);
      expect(
        clip.children.find((primitive) => primitive.kind === "image"),
      ).toMatchObject({
        kind: "image",
        rect: { xPx: MARGINS.left, widthPx: 800 },
      });
    }, fakeMeasure);
  });

  test("clips ordinary cell pictures at the cell box, not its text column", () => {
    withFakeTextMeasure(() => {
      const picture: ImageRun = {
        kind: "image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 300,
        height: 30,
      };
      const paragraph: ParagraphBlock = {
        kind: "paragraph",
        id: "cell-picture-paragraph",
        runs: [picture],
      };
      const table: TableBlock = {
        kind: "table",
        id: "cell-picture-table",
        columnWidths: [200],
        rows: [
          {
            id: "cell-picture-row",
            cells: [
              {
                id: "cell-picture-cell",
                blocks: [paragraph],
                padding: { top: 0, right: 36, bottom: 0, left: 36 },
              },
            ],
          },
        ],
      };
      const primitives = pagePrimitives([table]);
      const clip = primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );
      if (clip?.kind !== "clipGroup") {
        throw new Error("Expected cell content clip group");
      }
      const image = clip.children.find(
        (primitive) => primitive.kind === "image",
      );

      expect(clip.rect.xPx).toBe(MARGINS.left + 36);
      expect(clip.rect.widthPx).toBe(200 - 36);
      expect(image).toMatchObject({
        kind: "image",
        rect: { xPx: MARGINS.left + 36, widthPx: 300 },
      });
    }, fakeMeasure);
  });

  test("clips nested table pictures at both cell boxes", () => {
    withFakeTextMeasure(() => {
      const picture: ImageRun = {
        kind: "image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 300,
        height: 30,
      };
      const innerTable: TableBlock = {
        kind: "table",
        id: "nested-picture-table",
        columnWidths: [100],
        rows: [
          {
            id: "nested-picture-row",
            cells: [
              {
                id: "nested-picture-cell",
                blocks: [
                  {
                    kind: "paragraph",
                    id: "nested-picture-paragraph",
                    runs: [picture],
                  },
                ],
              },
            ],
          },
        ],
      };
      const outerTable: TableBlock = {
        kind: "table",
        id: "outer-picture-table",
        columnWidths: [200],
        rows: [
          {
            id: "outer-picture-row",
            cells: [
              {
                id: "outer-picture-cell",
                blocks: [innerTable],
              },
            ],
          },
        ],
      };
      const collectClips = (
        primitives: readonly DisplayPrimitive[],
      ): DisplayPrimitive[] =>
        primitives.flatMap((primitive) => {
          if (primitive.kind === "clipGroup") {
            return [primitive, ...collectClips(primitive.children)];
          }
          if (
            primitive.kind === "rotateGroup" ||
            primitive.kind === "opacityGroup"
          ) {
            return collectClips(primitive.children);
          }
          return [];
        });
      const clips = collectClips(pagePrimitives([outerTable])).filter(
        (
          primitive,
        ): primitive is Extract<DisplayPrimitive, { kind: "clipGroup" }> =>
          primitive.kind === "clipGroup",
      );

      expect(clips.map((clip) => clip.rect.widthPx)).toEqual([93]);
      expect(clips[0]?.rect.xPx).toBe(MARGINS.left + 14);
      expect(
        clips.at(0)?.children.find((primitive) => primitive.kind === "image"),
      ).toMatchObject({ kind: "image", rect: { widthPx: 300 } });
    }, fakeMeasure);
  });

  test("keeps an earlier full-width section's paper viewport on a shared page", () => {
    withFakeTextMeasure(() => {
      const built = buildOversizedInlinePicture(800);
      const page = built.layout.pages[0];
      if (page === undefined) {
        throw new Error("Expected a laid out page");
      }
      page.columns = { count: 2, gap: 40 };

      const clip = buildDisplayList(built).pages[0]?.primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );
      if (clip?.kind !== "clipGroup") {
        throw new Error("Expected inline image clip group");
      }

      expect(clip.rect).toMatchObject({
        xPx: MARGINS.left,
        widthPx: PAGE_SIZE.w - MARGINS.left,
      });
    }, fakeMeasure);
  });
});

const glyphRuns = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.filter(
    (primitive): primitive is DisplayGlyphRun => primitive.kind === "glyphRun",
  );

const flattenRegions = (
  regions: readonly DisplayHitRegion[],
): DisplayHitRegion[] =>
  regions.flatMap((region) => [region, ...flattenRegions(region.children)]);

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

describe("buildDisplayList: paragraph geometry", () => {
  test("a left-aligned line starts at the content-left edge, on the measured baseline", () => {
    withFakeTextMeasure(() => {
      const primitives = pagePrimitives([para("p", "Hello")]);
      const runs = glyphRuns(primitives);

      expect(runs).toHaveLength(1);
      const run = runs[0];
      expect(run?.text).toBe("Hello");
      expect(run?.xPx).toBe(MARGINS.left);
      expect(run?.advancesPx).toEqual([5, 5, 5, 5, 5]);

      // The line's own metrics decide the baseline: CSS centres the inline box
      // in the line box, so half the leading sits above the ascent.
      const { layout } = buildLayout([para("p", "Hello")]);
      const fragment = layout.pages[0]?.fragments[0];
      const line = measureBlocks(
        resolveEffectiveParagraphSpacingTree([para("p", "Hello")]),
        CONTENT_WIDTH,
        NO_FIELD_VALUES,
      )[0];
      expect(fragment?.kind).toBe("paragraph");
      if (fragment?.kind === "paragraph" && line?.kind === "paragraph") {
        const measured = line.lines[0];
        expect(measured).toBeDefined();
        if (measured) {
          const expected =
            fragment.y +
            (measured.lineHeight - (measured.ascent + measured.descent)) / 2 +
            measured.ascent;
          expect(run?.baselineYPx).toBeCloseTo(expected, 6);
        }
      }
    }, fakeMeasure);
  });

  test("right and centre alignment place the line by its measured width", () => {
    withFakeTextMeasure(() => {
      const text = "Hello";
      const widthPx = text.length * CHAR_WIDTH_PX;

      const right = glyphRuns(
        pagePrimitives([para("r", text, { alignment: "right" })]),
      );
      expect(right[0]?.xPx).toBeCloseTo(
        MARGINS.left + CONTENT_WIDTH - widthPx,
        6,
      );

      const centre = glyphRuns(
        pagePrimitives([para("c", text, { alignment: "center" })]),
      );
      expect(centre[0]?.xPx).toBeCloseTo(
        MARGINS.left + (CONTENT_WIDTH - widthPx) / 2,
        6,
      );
    }, fakeMeasure);
  });

  test("paints a review bar outside a changed paragraph without shifting text", () => {
    withFakeTextMeasure(() => {
      const blocks: ParagraphBlock[] = [
        {
          kind: "paragraph",
          id: "changed-run",
          runs: [{ kind: "text", text: "Revised", isInsertion: true }],
        },
        {
          kind: "paragraph",
          id: "changed-marker",
          runs: [{ kind: "text", text: "Marker revised" }],
          attrs: { listMarkerRevision: { kind: "ins" } },
        },
      ];

      for (const block of blocks) {
        const primitives = pagePrimitives([block]);
        const reviewBar = primitives.find(
          (primitive) =>
            primitive.kind === "line" &&
            primitive.stroke.thicknessPx === 2 &&
            primitive.x1Px === MARGINS.left - 24,
        );

        expect(glyphRuns(primitives).at(0)?.xPx).toBe(MARGINS.left);
        expect(reviewBar).toMatchObject({
          kind: "line",
          x1Px: MARGINS.left - 24,
          x2Px: MARGINS.left - 24,
          stroke: {
            color: { r: 0, g: 0, b: 0, a: 1 },
            thicknessPx: 2,
            pattern: "solid",
          },
        });
      }
    }, fakeMeasure);
  });

  test("a hanging-indent list line places the marker before the body text", () => {
    withFakeTextMeasure(() => {
      const block = para("list", "Item text", {
        listMarker: "1.",
        listIsBullet: false,
        indent: { left: 48, hanging: 48 },
      });
      const runs = glyphRuns(pagePrimitives([block]));

      expect(runs).toHaveLength(2);
      const [marker, body] = runs;
      expect(marker?.text).toBe("1.");
      expect(body?.text).toBe("Item text");

      // Marker sits at `left - hanging`; the body picks up at the left indent
      // because a fitting marker's tab lands exactly there.
      expect(marker?.xPx).toBeCloseTo(MARGINS.left, 6);
      expect(body?.xPx).toBeCloseTo(MARGINS.left + 48, 6);
      expect(body?.xPx).toBeGreaterThan(marker?.xPx ?? 0);
    }, fakeMeasure);
  });
});

describe("buildDisplayList: tabs and justification", () => {
  test("a tab advances the cursor to its stop, measured from the fragment edge", () => {
    withFakeTextMeasure(() => {
      // 1440 twips = 96px from the fragment's own left edge, which is NOT the
      // page's: feeding the page-absolute x here would miss the stop entirely
      // and fall back to the default grid.
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "tab",
        runs: [
          { kind: "text", text: "A" },
          { kind: "tab" },
          { kind: "text", text: "B" },
        ],
        attrs: { tabs: [{ val: "start", pos: 1440 }] },
      };
      const runs = glyphRuns(pagePrimitives([block]));

      expect(runs.map((run) => run.text)).toEqual(["A", "B"]);
      expect(runs[0]?.xPx).toBe(MARGINS.left);
      expect(runs[1]?.xPx).toBeCloseTo(MARGINS.left + 96, 6);
    }, fakeMeasure);
  });

  test("a decimal stop ends text without a decimal separator at the stop", () => {
    withFakeTextMeasure(() => {
      const block = (id: string, text: string): ParagraphBlock => ({
        kind: "paragraph",
        id,
        runs: [
          { kind: "text", text: "A" },
          { kind: "tab" },
          { kind: "text", text },
        ],
        attrs: { tabs: [{ val: "decimal", pos: 2880 }] },
      });
      const stopPx = MARGINS.left + 192;
      const runs = glyphRuns(
        pagePrimitives([block("whole", "1250"), block("point", "12.5")]),
      );
      const whole = runs.find((run) => run.text === "1250");
      const point = runs.find((run) => run.text === "12.5");

      // "1250" ends at the stop; "12.5" puts its separator there.
      expect(whole?.xPx).toBeCloseTo(stopPx - 4 * CHAR_WIDTH_PX, 6);
      expect(point?.xPx).toBeCloseTo(stopPx - 2 * CHAR_WIDTH_PX, 6);
    }, fakeMeasure);
  });

  test("tab and empty-line regions carry the positions a caret resolves", () => {
    withFakeTextMeasure(() => {
      const tabbed: ParagraphBlock = {
        kind: "paragraph",
        id: "tabbed",
        pmStart: 10,
        pmEnd: 14,
        runs: [
          { kind: "text", text: "A", pmStart: 11, pmEnd: 12 },
          { kind: "tab", pmStart: 12, pmEnd: 13 },
          { kind: "text", text: "B", pmStart: 13, pmEnd: 14 },
        ],
      };
      const blank: ParagraphBlock = {
        kind: "paragraph",
        id: "blank",
        pmStart: 20,
        pmEnd: 21,
        runs: [],
      };
      const regions = flattenRegions(
        buildFrom([tabbed, blank]).pages.at(0)?.regions ?? [],
      );
      const tab = regions.find((region) => region.kind === "tab");
      const empty = regions.find(
        (region) =>
          region.kind === "emptyRun" && region.model?.blockId === "blank",
      );

      expect(tab?.model?.pmRange).toMatchObject({ start: 12, end: 13 });
      expect(tab?.rect.widthPx).toBeGreaterThan(0);
      expect(empty?.model?.pmRange).toMatchObject({ start: 21, end: 21 });
    }, fakeMeasure);
  });

  test("a leader tab paints its fill characters inside a clip of the tab's box", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "toc",
        runs: [
          { kind: "text", text: "Chapter" },
          { kind: "tab" },
          { kind: "text", text: "7" },
        ],
        attrs: { tabs: [{ val: "start", pos: 1440, leader: "dot" }] },
      };
      const primitives = pagePrimitives([block]);
      const clip = primitives.find(
        (primitive) => primitive.kind === "clipGroup",
      );

      expect(clip?.kind).toBe("clipGroup");
      if (clip?.kind === "clipGroup") {
        const tabStartPx = MARGINS.left + "Chapter".length * CHAR_WIDTH_PX;
        expect(clip.rect.xPx).toBeCloseTo(tabStartPx, 6);
        expect(clip.rect.widthPx).toBeCloseTo(
          96 - "Chapter".length * CHAR_WIDTH_PX,
          6,
        );
        const leader = glyphRuns(clip.children).at(0);
        expect(leader?.text.startsWith(".")).toBe(true);
        expect(new Set(leader?.text ?? "")).toEqual(new Set("."));
      }
    }, fakeMeasure);
  });

  test("a justified non-final line spends its slack on the spaces, not on a backend", () => {
    withFakeTextMeasure(() => {
      // Eleven-character words leave slack the spaces cannot give back by
      // contracting, so the first line stretches.
      const block = para("j", `${"elevenchars ".repeat(40).trim()}`, {
        alignment: "justify",
      });
      const { layout, blockLookup } = buildLayout([block]);
      const measure = blockLookup.get("j")?.measure;
      expect(measure?.kind).toBe("paragraph");
      if (measure?.kind !== "paragraph" || measure.lines.length < 2) {
        throw new Error("test needs a paragraph that wraps");
      }

      const list = buildDisplayList({ layout, blockLookup });
      const runs = glyphRuns(list.pages[0]?.primitives ?? []);
      const first = runs.at(0);
      expect(first).toBeDefined();
      if (!first) {
        return;
      }

      const paintedWidth = first.advancesPx.reduce(
        (sum, advance) => sum + advance,
        0,
      );
      // The first line now fills the column exactly; every space carries an
      // equal share of the slack the measurer left.
      expect(paintedWidth).toBeCloseTo(CONTENT_WIDTH, 6);
      expect(first.xPx + paintedWidth).toBeCloseTo(
        MARGINS.left + CONTENT_WIDTH,
        6,
      );

      // A collapsed trailing space carries no advance, which is why the sum
      // above lands on the column width rather than one space past it.
      const characters = [...first.text];
      const interiorSpaces = characters.flatMap((char, index) =>
        char === " " && index < characters.length - 1
          ? [first.advancesPx[index] ?? 0]
          : [],
      );
      expect(interiorSpaces.length).toBeGreaterThan(0);
      for (const advance of interiorSpaces) {
        expect(advance).toBeGreaterThan(CHAR_WIDTH_PX);
        expect(advance).toBeCloseTo(interiorSpaces[0] ?? 0, 6);
      }
      if (characters.at(-1) === " ") {
        expect(first.advancesPx.at(-1)).toBe(0);
      }
    }, fakeMeasure);
  });

  test("every non-final justified line ends at the right indent, whatever starts the first line", () => {
    withFakeTextMeasure(() => {
      // Each case moves where the first line's text starts: a marker filling
      // its hanging slot, one overflowing it to the next tab stop, a marker
      // after a first-line indent, a marker hung into the page margin, and
      // the same indents without markers.
      const cases: Record<string, ParagraphBlock["attrs"]> = {
        hangingList: { listMarker: "[1.]", indent: { left: 48, hanging: 48 } },
        overflowingMarker: {
          listMarker: "[10.]",
          indent: { left: 48, hanging: 20 },
        },
        firstLineList: { listMarker: "a)", indent: { firstLine: 24 } },
        spaceSuffixList: {
          listMarker: "(i)",
          listMarkerSuffix: "space",
          indent: { left: 60, hanging: 30 },
        },
        marginHungList: { listMarker: "1.", indent: { left: 0, hanging: 24 } },
        rightIndentList: {
          listMarker: "[2.]",
          indent: { left: 48, hanging: 48, right: 30 },
        },
        hanging: { indent: { left: 48, hanging: 48 } },
        firstLine: { indent: { firstLine: 36 } },
      };

      for (const [id, attrs] of Object.entries(cases)) {
        const block = para(id, "elevenchars ".repeat(40).trim(), {
          ...attrs,
          alignment: "justify",
        });
        const runs = glyphRuns(pagePrimitives([block]));
        const lineEnds = new Map<number, number>();
        for (const run of runs) {
          const end =
            run.xPx + run.advancesPx.reduce((sum, advance) => sum + advance, 0);
          lineEnds.set(
            run.baselineYPx,
            Math.max(lineEnds.get(run.baselineYPx) ?? -Infinity, end),
          );
        }
        const baselines = [...lineEnds.keys()].sort((a, b) => a - b);
        expect(baselines.length).toBeGreaterThan(2);
        const rightEdge =
          MARGINS.left + CONTENT_WIDTH - (attrs?.indent?.right ?? 0);
        for (const baseline of baselines.slice(0, -1)) {
          expect({ id, end: lineEnds.get(baseline) ?? 0 }).toEqual({
            id,
            end: expect.closeTo(rightEdge, 6),
          });
        }
      }
    }, fakeMeasure);
  });

  /** Each line's glyph runs, top to bottom, keyed by baseline. */
  const runsByLine = (
    runs: readonly DisplayGlyphRun[],
  ): DisplayGlyphRun[][] => {
    const lines = new Map<number, DisplayGlyphRun[]>();
    for (const run of runs) {
      lines.set(run.baselineYPx, [...(lines.get(run.baselineYPx) ?? []), run]);
    }
    return [...lines.entries()]
      .sort(([a], [b]) => a - b)
      .map(([, line]) => line);
  };

  const spaceAdvances = (run: DisplayGlyphRun | undefined): number[] =>
    [...(run?.text ?? "")].flatMap((char, index) =>
      char === " " ? [run?.advancesPx[index] ?? 0] : [],
    );

  const endOf = (run: DisplayGlyphRun | undefined): number =>
    (run?.xPx ?? 0) +
    (run?.advancesPx ?? []).reduce((sum, advance) => sum + advance, 0);

  test("a justified line with a tab adjusts only the spaces after its last tab", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "tabbed-justified",
        runs: [
          { kind: "text", text: "Term one" },
          { kind: "tab" },
          { kind: "text", text: "elevenchars ".repeat(30).trim() },
        ],
        attrs: { alignment: "justify", tabs: [{ val: "start", pos: 1440 }] },
      };
      const [first] = runsByLine(glyphRuns(pagePrimitives([block])));
      const [before, after] = first ?? [];

      expect(before?.text).toBe("Term one");
      expect(spaceAdvances(before)).toEqual([CHAR_WIDTH_PX]);
      // The tab still reaches its stop, and the text after it fills the line.
      expect(after?.xPx).toBeCloseTo(MARGINS.left + 96, 6);
      expect(endOf(after)).toBeCloseTo(MARGINS.left + CONTENT_WIDTH, 6);
      // The spaces after the tab share the whole slack equally.
      const adjusted = spaceAdvances(after).slice(0, -1);
      expect(adjusted.length).toBeGreaterThan(0);
      for (const advance of adjusted) {
        expect(advance).not.toBeCloseTo(CHAR_WIDTH_PX, 6);
        expect(advance).toBeCloseTo(adjusted[0] ?? 0, 6);
      }
    }, fakeMeasure);
  });

  test("spaces between the last tab and its text keep their natural advance", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "tabbed-leading-spaces",
        runs: [
          { kind: "text", text: "Term one" },
          { kind: "tab" },
          { kind: "text", text: `  ${"elevenchars ".repeat(30).trim()}` },
        ],
        attrs: { alignment: "justify", tabs: [{ val: "start", pos: 1440 }] },
      };
      const [first] = runsByLine(glyphRuns(pagePrimitives([block])));
      const [before, atStop, after] = first ?? [];

      expect(spaceAdvances(before)).toEqual([CHAR_WIDTH_PX]);
      // The spaces at the stop are their own run and keep their width.
      expect(atStop?.text).toBe("  ");
      expect(spaceAdvances(atStop)).toEqual([CHAR_WIDTH_PX, CHAR_WIDTH_PX]);
      expect(after?.xPx).toBeCloseTo(MARGINS.left + 96 + 2 * CHAR_WIDTH_PX, 6);
      expect(endOf(after)).toBeCloseTo(MARGINS.left + CONTENT_WIDTH, 6);
      const adjusted = spaceAdvances(after).slice(0, -1);
      expect(adjusted.length).toBeGreaterThan(0);
      for (const advance of adjusted) {
        expect(advance).not.toBeCloseTo(CHAR_WIDTH_PX, 6);
        expect(advance).toBeCloseTo(adjusted[0] ?? 0, 6);
      }
    }, fakeMeasure);
  });

  test("text an end stop places on a line a break closes keeps its spacing", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "end-stop-justified",
        runs: [
          { kind: "text", text: "Left side" },
          { kind: "tab" },
          { kind: "text", text: "right part" },
          { kind: "lineBreak" },
          { kind: "text", text: "next line" },
        ],
        attrs: { alignment: "justify", tabs: [{ val: "end", pos: 5760 }] },
      };
      const [first] = runsByLine(glyphRuns(pagePrimitives([block])));
      const [before, after] = first ?? [];

      expect(after?.text).toBe("right part");
      expect(spaceAdvances(before)).toEqual([CHAR_WIDTH_PX]);
      expect(spaceAdvances(after)).toEqual([CHAR_WIDTH_PX]);
      expect(endOf(after)).toBeCloseTo(MARGINS.left + 384, 6);
    }, fakeMeasure);
  });
});

describe("buildDisplayList: paint order", () => {
  test("a highlighted run emits its background rect before its glyphs", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "hl",
        runs: [{ kind: "text", text: "Marked", highlight: "#FFFF00" }],
      };
      const primitives = pagePrimitives([block]);

      const rectIndex = primitives.findIndex(
        (primitive) => primitive.kind === "rect",
      );
      const glyphIndex = primitives.findIndex(
        (primitive) => primitive.kind === "glyphRun",
      );
      expect(rectIndex).toBeGreaterThanOrEqual(0);
      expect(glyphIndex).toBeGreaterThan(rectIndex);

      const rect = primitives[rectIndex];
      expect(rect?.kind).toBe("rect");
      if (rect?.kind === "rect") {
        expect(rect.fill).toEqual({ r: 255, g: 255, b: 0, a: 1 });
        expect(rect.rect.widthPx).toBeCloseTo(
          "Marked".length * CHAR_WIDTH_PX,
          6,
        );
      }
    }, fakeMeasure);
  });

  const tallInlinePicture = {
    kind: "image",
    src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    width: 32,
    height: 48,
  } as const;
  const singleSpacing = {
    line: 1,
    lineUnit: "multiplier",
    lineRule: "auto",
  } as const;
  const sharedFillBandCases = [
    {
      name: "an exact-height line",
      spacing: { line: 48, lineUnit: "px", lineRule: "exact" },
      gap: { kind: "text", text: "gap" },
      gridPitchPx: undefined,
    },
    {
      name: "a single-spaced line with a tall inline picture",
      spacing: singleSpacing,
      gap: tallInlinePicture,
      gridPitchPx: undefined,
    },
    {
      name: "a tall inline picture on a line grid",
      spacing: singleSpacing,
      gap: tallInlinePicture,
      gridPitchPx: 60,
    },
  ] as const;

  for (const { name, spacing, gap, gridPitchPx } of sharedFillBandCases) {
    test(`character fills share a band under the marked runs on ${name}`, () => {
      withFakeTextMeasure(() => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "character-fill-band",
          attrs: { spacing },
          runs: [
            { kind: "text", text: "Left", fontSize: 8, highlight: "#FFFF00" },
            gap,
            { kind: "text", text: "Right", fontSize: 16, shading: "#00FF00" },
          ],
        };
        const naturalMeasure = measureBlocks(
          resolveEffectiveParagraphSpacingTree([block]),
          CONTENT_WIDTH,
          NO_FIELD_VALUES,
        ).at(0);
        const naturalLine =
          naturalMeasure?.kind === "paragraph"
            ? naturalMeasure.lines.at(0)
            : undefined;
        if (!naturalLine) {
          throw new Error("Expected a measured paragraph line");
        }
        const placedBlock =
          gridPitchPx === undefined
            ? block
            : {
                ...block,
                attrs: { spacing, documentGridLinePitch: gridPitchPx },
              };
        const page = buildFrom([placedBlock]).pages.at(0);
        const line = page
          ? flattenRegions(page.regions).find(({ kind }) => kind === "line")
          : undefined;
        if (!page || !line) {
          throw new Error("Expected a painted paragraph line");
        }

        const leftWidthPx = "Left".length * CHAR_WIDTH_PX;
        const rightWidthPx = "Right".length * CHAR_WIDTH_PX;
        const gapWidthPx =
          gap.kind === "image" ? gap.width : gap.text.length * CHAR_WIDTH_PX;
        const rightXPx = line.rect.xPx + leftWidthPx + gapWidthPx;
        expect(naturalLine.lineHeight).toBeGreaterThanOrEqual(48);
        const leadingPx = line.rect.heightPx - naturalLine.lineHeight;
        if (gridPitchPx !== undefined) expect(leadingPx).toBeGreaterThan(0);
        const topPx = line.rect.yPx + leadingPx / 2;

        const fills = page.primitives
          .slice(line.from, line.to)
          .filter((primitive) => primitive.kind === "rect");
        expect(fills).toEqual([
          {
            kind: "rect",
            fill: { r: 255, g: 255, b: 0, a: 1 },
            rect: {
              xPx: line.rect.xPx,
              yPx: topPx,
              widthPx: leftWidthPx,
              heightPx: naturalLine.lineHeight,
            },
          },
          {
            kind: "rect",
            fill: { r: 0, g: 255, b: 0, a: 1 },
            rect: {
              xPx: rightXPx,
              yPx: topPx,
              widthPx: rightWidthPx,
              heightPx: naturalLine.lineHeight,
            },
          },
        ]);
      }, fakeMeasure);
    });
  }

  test("a table cell emits background, then borders, then its inner text", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [200],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                background: "#EEEEEE",
                borders: {
                  top: { width: 1, style: "solid", color: "#333333" },
                  bottom: { width: 1, style: "solid", color: "#333333" },
                  left: { width: 1, style: "solid", color: "#333333" },
                  right: { width: 1, style: "solid", color: "#333333" },
                },
                blocks: [para("cp", "Cell")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      };

      const primitives = pagePrimitives([table]);
      const kinds = primitives.map((primitive) => primitive.kind);

      const backgroundIndex = kinds.indexOf("rect");
      const firstLineIndex = kinds.indexOf("line");
      const glyphIndex = kinds.indexOf("glyphRun");

      expect(backgroundIndex).toBe(0);
      expect(firstLineIndex).toBeGreaterThan(backgroundIndex);
      expect(glyphIndex).toBeGreaterThan(firstLineIndex);
      // All four authored edges are painted on a single-cell table.
      expect(kinds.filter((kind) => kind === "line")).toHaveLength(4);
      expect(glyphRuns(primitives)[0]?.text).toBe("Cell");
    }, fakeMeasure);
  });

  test("spaced table cells paint separate boxes with all four edges", () => {
    withFakeTextMeasure(() => {
      const border = { width: 1, style: "solid", color: "#333333" } as const;
      const spacedCell = (id: string) => ({
        id,
        background: "#EEEEEE",
        borders: { top: border, bottom: border, left: border, right: border },
        blocks: [para(`${id}-p`, "Cell")],
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
      });
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [200],
        cellSpacing: 2,
        rows: [
          { id: "r0", height: 30, cells: [spacedCell("c0")] },
          { id: "r1", height: 30, cells: [spacedCell("c1")] },
        ],
      };

      const primitives = pagePrimitives([table]);
      const backgrounds = primitives.filter(
        (primitive) => primitive.kind === "rect",
      );

      expect(backgrounds).toHaveLength(2);
      const [upper, lower] = backgrounds;
      if (upper?.kind !== "rect" || lower?.kind !== "rect") {
        throw new Error("expected two cell backgrounds");
      }
      // Two units from the table edge, then two units (one per cell) between rows.
      expect(upper.rect.xPx).toBeCloseTo(MARGINS.left + 4, 6);
      expect(upper.rect.widthPx).toBeCloseTo(192, 6);
      expect(upper.rect.yPx).toBeCloseTo(MARGINS.top + 4, 6);
      expect(
        lower.rect.yPx - (upper.rect.yPx + upper.rect.heightPx),
      ).toBeCloseTo(4, 6);
      // No shared edges: each spaced cell paints its own four.
      expect(
        primitives.filter((primitive) => primitive.kind === "line"),
      ).toHaveLength(8);
    }, fakeMeasure);
  });

  test("image and text-box cell blocks keep nested hit regions", () => {
    withFakeTextMeasure(() => {
      const image: ImageBlock = {
        kind: "image",
        id: "cell-image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 20,
        height: 10,
      };
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "cell-box",
        width: 100,
        height: 30,
        content: [para("box-paragraph", "Inside")],
      };
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [200],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                blocks: [image, textBox],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      };

      const regions = flattenRegions(
        buildFrom([table]).pages.at(0)?.regions ?? [],
      );
      expect(
        regions
          .filter(
            (region) => region.kind === "image" || region.kind === "textBox",
          )
          .map((region) => [region.kind, region.model?.blockId]),
      ).toEqual([
        ["image", "cell-image"],
        ["textBox", "cell-box"],
      ]);
      const box = regions.find(
        (region) => region.model?.blockId === "cell-box",
      );
      expect(
        flattenRegions(box?.children ?? []).some(
          (region) => region.kind === "paragraph",
        ),
      ).toBe(true);
    }, fakeMeasure);
  });

  test.each(["center", "bottom"] as const)(
    "paints a %s-aligned cell's line where the editor selects it",
    (verticalAlign) => {
      withFakeTextMeasure(() => {
        const cellTable = (align: "top" | "center" | "bottom"): TableBlock => ({
          kind: "table",
          id: `aligned-${align}`,
          columnWidths: [200],
          rows: [
            {
              id: "r0",
              height: 120,
              heightRule: "exact",
              cells: [
                {
                  id: "c0",
                  verticalAlign: align,
                  blocks: [
                    {
                      kind: "paragraph",
                      id: "cp",
                      pmStart: 2,
                      pmEnd: 8,
                      runs: [
                        { kind: "text", text: "Middle", pmStart: 3, pmEnd: 9 },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        });
        // How far the painted baseline sits below the top of the line's
        // selection: the same wherever the cell's alignment puts the line.
        const baselineBelowSelection = (table: TableBlock): number => {
          const blocks: FlowBlock[] = [table];
          const measures = measureBlocks(
            resolveEffectiveParagraphSpacingTree(blocks),
            CONTENT_WIDTH,
            NO_FIELD_VALUES,
          );
          const layout = layoutDocument(blocks, measures, LAYOUT_OPTIONS);
          const blockLookup: BlockLookup = new Map();
          const measure = measures[0];
          if (measure)
            blockLookup.set(String(table.id), { block: table, measure });
          const selected = selectionToRects(layout, blocks, measures, 3, 9).at(
            0,
          );
          const run = glyphRuns(
            buildDisplayList({ layout, blockLookup }).pages.at(0)?.primitives ??
              [],
          ).find(({ text }) => text === "Middle");
          if (selected === undefined || run === undefined) {
            throw new Error("Expected a selected and a painted line");
          }
          return run.baselineYPx - selected.y;
        };
        expect(baselineBelowSelection(cellTable(verticalAlign))).toBeCloseTo(
          baselineBelowSelection(cellTable("top")),
          6,
        );
      }, fakeMeasure);
    },
  );

  const rotatedCellTable = (
    textDirection: TextDirection,
    blocks: ParagraphBlock[],
  ): TableBlock => {
    const border = { width: 1, style: "solid", color: "#333333" } as const;
    return {
      kind: "table",
      id: `rotated-${textDirection}`,
      columnWidths: [40],
      rows: [
        {
          id: "r0",
          height: 120,
          heightRule: "exact",
          cells: [
            {
              id: "c0",
              background: "#EEEEEE",
              borders: {
                top: border,
                bottom: border,
                left: border,
                right: border,
              },
              padding: { top: 6, right: 4, bottom: 6, left: 4 },
              textDirection,
              blocks,
            },
          ],
        },
      ],
    };
  };

  test.each([
    ["btLr", -90],
    ["lr", -90],
    ["tbRl", 90],
    ["rl", 90],
  ] as const)(
    "rotates %s table cell text in a rotateGroup while keeping background and borders fixed",
    (textDirection, expectedDegrees) => {
      withFakeTextMeasure(() => {
        // A single unbreakable word widens the column to its minimum content
        // width. Use breakable words so only a quarter turn fits one line.
        const text = "Turn cell text";
        const runWidthPx = text.length * CHAR_WIDTH_PX;
        const list = buildDisplayList({
          cellTextMode: "print",
          ...buildLayout([rotatedCellTable(textDirection, [para("cp", text)])]),
          documentFeatures: { pageBorders: false, watermark: false },
        });
        const primitives = list.pages.at(0)?.primitives.slice(1) ?? [];

        const backgroundIndex = primitives.findIndex(
          ({ kind }) => kind === "rect",
        );
        const firstBorderIndex = primitives.findIndex(
          ({ kind }) => kind === "line",
        );
        const rotateIndex = primitives.findIndex(
          ({ kind }) => kind === "rotateGroup",
        );

        expect(backgroundIndex).toBe(0);
        expect(firstBorderIndex).toBeGreaterThan(backgroundIndex);
        expect(rotateIndex).toBeGreaterThan(firstBorderIndex);
        expect(primitives.filter(({ kind }) => kind === "line")).toHaveLength(
          4,
        );
        expect(glyphRuns(primitives)).toHaveLength(0);
        expect(list.unsupported).toEqual([]);

        const background = primitives.at(backgroundIndex);
        const rotated = primitives.at(rotateIndex);
        if (background?.kind !== "rect" || rotated?.kind !== "rotateGroup") {
          throw new Error("Expected unrotated cell chrome and a rotateGroup");
        }

        const cellRect = background.rect;
        expect(cellRect).toMatchObject({
          xPx: MARGINS.left,
          yPx: MARGINS.top,
        });
        expect(cellRect.widthPx).toBeLessThan(runWidthPx);
        expect(cellRect.heightPx - 12).toBeGreaterThan(runWidthPx);
        expect(rotated.degrees).toBe(expectedDegrees);
        expect(rotated.originXPx).toBeCloseTo(
          cellRect.xPx + cellRect.widthPx / 2,
          6,
        );
        expect(rotated.originYPx).toBeCloseTo(
          cellRect.yPx + cellRect.heightPx / 2,
          6,
        );

        const runs = glyphRuns(rotated.children);
        expect(runs).toHaveLength(1);
        const run = runs.at(0);
        if (run === undefined) {
          throw new Error("Expected rotated glyph run");
        }
        expect(run.text).toBe(text);

        const matrix = transformMatrix(rotated);
        const start = applyMatrix(matrix, run.xPx, run.baselineYPx);
        const end = applyMatrix(matrix, run.xPx + runWidthPx, run.baselineYPx);

        expect(start.x).toBeCloseTo(end.x, 6);
        expect(start.x).toBeGreaterThan(cellRect.xPx);
        expect(start.x).toBeLessThan(cellRect.xPx + cellRect.widthPx);
        if (expectedDegrees === -90) {
          expect(start.y).toBeCloseTo(cellRect.yPx + cellRect.heightPx - 6, 6);
          expect(end.y).toBeCloseTo(start.y - runWidthPx, 6);
        } else {
          expect(start.y).toBeCloseTo(cellRect.yPx + 6, 6);
          expect(end.y).toBeCloseTo(start.y + runWidthPx, 6);
        }
      }, fakeMeasure);
    },
  );

  test("retains interactive glyphs when a cell requests a quarter turn", () => {
    withFakeTextMeasure(() => {
      const list = buildFrom([rotatedCellTable("btLr", [para("cp", "Cell")])]);
      expect(glyphRuns(list.pages.at(0)?.primitives ?? []).at(0)?.text).toBe(
        "Cell",
      );
      expect(
        list.unsupported.some(
          (entry) => entry.construct === UNSUPPORTED_CONSTRUCT.verticalCellText,
        ),
      ).toBe(true);
    }, fakeMeasure);
  });

  test("advances rotated cell lines left-to-right for btLr and right-to-left for tbRl", () => {
    withFakeTextMeasure(() => {
      const lineXs = (textDirection: "btLr" | "tbRl"): readonly number[] => {
        const list = buildDisplayList({
          ...buildLayout([
            rotatedCellTable(textDirection, [
              para("p0", "First"),
              para("p1", "Second"),
            ]),
          ]),
          cellTextMode: "print",
        });
        const primitives = list.pages.at(0)?.primitives ?? [];
        const rotated = primitives.find(({ kind }) => kind === "rotateGroup");
        if (rotated?.kind !== "rotateGroup") {
          throw new Error(`Expected rotateGroup for ${textDirection}`);
        }
        const matrix = transformMatrix(rotated);
        return glyphRuns(rotated.children).map(
          (run) => applyMatrix(matrix, run.xPx, run.baselineYPx).x,
        );
      };

      const [btLrFirst, btLrSecond] = lineXs("btLr");
      const [tbRlFirst, tbRlSecond] = lineXs("tbRl");
      if (
        btLrFirst === undefined ||
        btLrSecond === undefined ||
        tbRlFirst === undefined ||
        tbRlSecond === undefined
      ) {
        throw new Error("Expected two lines in each rotated cell");
      }

      expect(btLrSecond).toBeGreaterThan(btLrFirst);
      expect(tbRlSecond).toBeLessThan(tbRlFirst);
    }, fakeMeasure);
  });

  test("clips turned cell lines that run past the cell's width", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([
          rotatedCellTable(
            "btLr",
            ["p0", "p1", "p2", "p3", "p4", "p5"].map((id) => para(id, "Line")),
          ),
        ]),
        cellTextMode: "print",
      });
      // The first primitive is the page background.
      const primitives = list.pages.at(0)?.primitives.slice(1) ?? [];
      const background = primitives.find(({ kind }) => kind === "rect");
      const clip = primitives.find(({ kind }) => kind === "clipGroup");
      if (background?.kind !== "rect" || clip?.kind !== "clipGroup") {
        throw new Error("Expected the cell background and a clipGroup");
      }
      // The clip spans the cell's width, inside its 1px top and bottom
      // border bands.
      expect(clip.rect).toEqual({
        ...background.rect,
        yPx: background.rect.yPx + 1,
        heightPx: background.rect.heightPx - 2,
      });
      expect(clip.children.map(({ kind }) => kind)).toEqual(["rotateGroup"]);
      expect(primitives.some(({ kind }) => kind === "rotateGroup")).toBe(false);
    }, fakeMeasure);
  });

  test.each(["tbRlV", "rlV", "tbLrV", "lrV"] as const)(
    "preserves unsupported verticalCellText reporting for %s",
    (textDirection) => {
      withFakeTextMeasure(() => {
        const list = buildDisplayList({
          cellTextMode: "print",
          ...buildLayout([
            rotatedCellTable(textDirection, [para("cp", "Cell")]),
          ]),
          documentFeatures: { pageBorders: false, watermark: false },
        });
        const primitives = list.pages.at(0)?.primitives.slice(1) ?? [];

        expect(primitives.some(({ kind }) => kind === "rotateGroup")).toBe(
          false,
        );
        expect(glyphRuns(primitives).at(0)?.text).toBe("Cell");
        expect(list.unsupported).toEqual([
          {
            construct: UNSUPPORTED_CONSTRUCT.verticalCellText,
            pageIndex: 0,
            detail: `w:textDirection ${textDirection} paints horizontally`,
          },
        ]);
      }, fakeMeasure);
    },
  );

  test.each([
    ["sysDash", "dashed"],
    ["lgDashDot", "dashed"],
    ["dot", "dotted"],
    ["sysDot", "dotted"],
  ] as const)(
    "strokes a %s text-box outline as %s",
    (outlineStyle, pattern) => {
      withFakeTextMeasure(() => {
        // The outline speaks DrawingML, so a table keyed by CSS `border-style`
        // had no entry for any of these and every one of them painted solid.
        const textBox: TextBoxBlock = {
          kind: "textBox",
          id: "dashed-box",
          width: 120,
          height: 40,
          outlineWidth: 2,
          outlineColor: "#000000",
          outlineStyle,
          content: [para("dashed-box-paragraph", "Outlined")],
        };

        const outline = pagePrimitives([textBox]).find(
          ({ kind }) => kind === "rect",
        );
        expect(
          outline?.kind === "rect" ? outline.stroke?.pattern : undefined,
        ).toBe(pattern);
      }, fakeMeasure);
    },
  );

  test("applies DrawingML rotation and flips about its authored text-box frame centre", () => {
    withFakeTextMeasure(() => {
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "rotated-box",
        width: 120,
        height: 40,
        transform: "rotate(270deg) scaleX(-1) scaleY(-1)",
        content: [para("rotated-box-paragraph", "Likelihood")],
      };

      const primitive = pagePrimitives([textBox]).at(0);
      expect(primitive?.kind).toBe("rotateGroup");
      if (primitive?.kind !== "rotateGroup") {
        return;
      }
      expect(primitive.degrees).toBe(270);
      expect(primitive.originXPx).toBe(MARGINS.left + 60);
      expect(primitive.originYPx).toBe(MARGINS.top + 20);
      expect(primitive.scaleX).toBe(-1);
      expect(primitive.scaleY).toBe(-1);
      expect(primitive.children.some(({ kind }) => kind === "glyphRun")).toBe(
        true,
      );
    }, fakeMeasure);
  });

  const buildAlignedTextBox = (
    verticalAlign: TextBoxBlock["verticalAlign"],
    options: {
      readonly height: number;
      readonly content: TextBoxBlock["content"];
    },
  ) => {
    const textBox: TextBoxBlock = {
      kind: "textBox",
      id: `vertical-align-box-${verticalAlign ?? "default"}`,
      width: 140,
      height: options.height,
      outlineWidth: 2,
      outlineColor: "#000000",
      margins: { top: 6, right: 7, bottom: 10, left: 7 },
      ...(verticalAlign === undefined ? {} : { verticalAlign }),
      content: options.content,
    };
    const list = buildDisplayList({
      ...buildLayout([textBox]),
      documentFeatures: { pageBorders: false, watermark: false },
    });
    const page = list.pages.at(0);
    if (page === undefined) {
      throw new Error("Expected a built page");
    }
    const run = glyphRuns(page.primitives).at(0);
    const paragraphRegion = flattenRegions(page.regions).find(
      (region) => region.kind === "paragraph",
    );
    if (run === undefined || paragraphRegion === undefined) {
      throw new Error("Expected a painted paragraph inside the text box");
    }
    return { list, run, paragraphRegion };
  };

  test("aligns measured text-box content to top, middle, and bottom inside outline and margin insets", () => {
    withFakeTextMeasure(() => {
      const content = [
        para("aligned-box-p", "Aligned", {
          spacing: { line: 20, lineUnit: "px", lineRule: "exact" },
        }),
      ];
      // Box height 120 minus 2px top+bottom outline (4px) and 6px+10px margins
      // leaves 100px inner height; a 20px line leaves 80px vertical slack.
      const top = buildAlignedTextBox("top", { height: 120, content });
      const middle = buildAlignedTextBox("middle", { height: 120, content });
      const bottom = buildAlignedTextBox("bottom", { height: 120, content });

      const innerTopPx = MARGINS.top + 2 + 6;
      expect(top.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx, 6);
      expect(top.paragraphRegion.rect.heightPx).toBeCloseTo(20, 6);
      expect(top.list.unsupported).toEqual([]);

      expect(middle.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx + 40, 6);
      expect(middle.run.baselineYPx).toBeCloseTo(top.run.baselineYPx + 40, 6);
      expect(middle.list.unsupported).toEqual([]);

      expect(bottom.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx + 80, 6);
      expect(
        bottom.paragraphRegion.rect.yPx + bottom.paragraphRegion.rect.heightPx,
      ).toBeCloseTo(MARGINS.top + 120 - 2 - 10, 6);
      expect(bottom.run.baselineYPx).toBeCloseTo(top.run.baselineYPx + 80, 6);
      expect(bottom.list.unsupported).toEqual([]);
    }, fakeMeasure);
  });

  test("clamps overflowing middle and bottom text boxes to the top inset without negative offset", () => {
    withFakeTextMeasure(() => {
      const content = [
        para("overflow-box-p1", "First", {
          spacing: { line: 20, lineUnit: "px", lineRule: "exact" },
        }),
        para("overflow-box-p2", "Second", {
          spacing: { line: 20, lineUnit: "px", lineRule: "exact" },
        }),
      ];
      // Inner height is 36 - 4 - 6 - 10 = 16px, smaller than 40px content.
      const top = buildAlignedTextBox("top", { height: 36, content });
      const middle = buildAlignedTextBox("middle", { height: 36, content });
      const bottom = buildAlignedTextBox("bottom", { height: 36, content });

      const innerTopPx = MARGINS.top + 2 + 6;
      expect(top.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx, 6);
      expect(middle.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx, 6);
      expect(bottom.paragraphRegion.rect.yPx).toBeCloseTo(innerTopPx, 6);
      expect(middle.run.baselineYPx).toBeCloseTo(top.run.baselineYPx, 6);
      expect(bottom.run.baselineYPx).toBeCloseTo(top.run.baselineYPx, 6);
      expect(middle.list.unsupported).toEqual([]);
      expect(bottom.list.unsupported).toEqual([]);
    }, fakeMeasure);
  });

  test.each(["distributed", "justified"] as const)(
    "reports unsupported text-box vertical anchor %s and paints from the top",
    (verticalAlign) => {
      withFakeTextMeasure(() => {
        const content = [
          para("unsupported-anchor-p", "Anchored", {
            spacing: { line: 20, lineUnit: "px", lineRule: "exact" },
          }),
        ];
        const top = buildAlignedTextBox("top", { height: 120, content });
        const unsupported = buildAlignedTextBox(verticalAlign, {
          height: 120,
          content,
        });

        expect(unsupported.paragraphRegion.rect.yPx).toBeCloseTo(
          top.paragraphRegion.rect.yPx,
          6,
        );
        expect(unsupported.run.baselineYPx).toBeCloseTo(top.run.baselineYPx, 6);
        expect(unsupported.list.unsupported).toEqual([
          {
            construct: UNSUPPORTED_CONSTRUCT.textBoxVerticalAlign,
            pageIndex: 0,
            detail: `text box anchor ${verticalAlign} paints from the top`,
          },
        ]);
      }, fakeMeasure);
    },
  );

  test("names which of a text box's paints a colour report is about", () => {
    withFakeTextMeasure(() => {
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "unresolved-box",
        width: 120,
        height: 40,
        fillColor: "not-a-colour",
        outlineWidth: 2,
        outlineColor: "not-a-colour-either",
        content: [para("unresolved-box-paragraph", "Boxed")],
      };
      expect(
        buildDisplayList({
          ...buildLayout([textBox]),
          documentFeatures: { pageBorders: false, watermark: false },
        }).unsupported.map(({ construct, item }) => [
          construct,
          item?.blockId,
          item?.part,
        ]),
      ).toEqual([
        [
          UNSUPPORTED_CONSTRUCT.unresolvedColor,
          "unresolved-box",
          UNSUPPORTED_ITEM_PARTS.textBoxFill,
        ],
        [
          UNSUPPORTED_CONSTRUCT.unresolvedColor,
          "unresolved-box",
          UNSUPPORTED_ITEM_PARTS.textBoxOutline,
        ],
      ]);
    }, fakeMeasure);
  });

  test.each([
    { name: "a filled box", paint: { fillColor: "#FFEEDD" }, reported: true },
    {
      name: "an outlined box",
      paint: { outlineWidth: 2, outlineColor: "#112233" },
      reported: true,
    },
    { name: "a box without paint", paint: {}, reported: false },
    {
      name: "a transparent box",
      paint: { fillColor: "transparent" },
      reported: false,
    },
  ])("reports square corners only where they show: $name", (example) => {
    withFakeTextMeasure(() => {
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "rounded-box",
        width: 120,
        height: 40,
        shapeType: "roundRect",
        ...example.paint,
        content: [para("rounded-box-paragraph", "Boxed")],
      };
      const { unsupported } = buildDisplayList({
        ...buildLayout([textBox]),
        documentFeatures: { pageBorders: false, watermark: false },
      });
      expect(unsupported.map(({ construct }) => construct)).toEqual(
        example.reported ? [UNSUPPORTED_CONSTRUCT.textBoxRoundedCorners] : [],
      );
    }, fakeMeasure);
  });

  test("a floating picture paints in an image region of its paragraph and run", () => {
    withFakeTextMeasure(() => {
      const picture: ImageRun = {
        kind: "image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 40,
        height: 30,
        wrapType: "square",
        pmStart: 3,
        pmEnd: 4,
      };
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "float-host",
        runs: [{ kind: "text", text: "Beside" }, picture],
      };
      const page = buildFrom([block]).pages.at(0);
      const image = page?.primitives.findIndex(({ kind }) => kind === "image");
      const region = flattenRegions(page?.regions ?? []).find(
        ({ kind }) => kind === "image",
      );
      expect(region?.model).toEqual({
        blockId: "float-host",
        pmRange: { start: 3, end: 4, story: { kind: "body" } },
      });
      expect(region?.from).toBe(image);
      expect(region?.to).toBe((image ?? 0) + 1);
    }, fakeMeasure);
  });
});

describe("buildDisplayList: contract obligations", () => {
  test("paints comment ranges and collects one exact annotation rectangle", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "commented",
        runs: [{ kind: "text", text: "Review", commentIds: [7, 7] }],
      };
      const list = buildDisplayList({
        ...buildLayout([block]),
        comments: [
          {
            id: 7,
            author: "Åsa",
            contents: "Besøk ✓",
          },
        ],
      });
      const page = list.pages[0];
      const annotation = page?.comments[0];
      const highlight = page?.primitives.find(
        (primitive) => primitive.kind === "rect" && primitive.fill?.a === 0.08,
      );
      const border = page?.primitives.find(
        (primitive) =>
          primitive.kind === "line" && primitive.stroke.color.a === 0.24,
      );

      expect(annotation).toMatchObject({
        commentId: 7,
        contents: "Besøk ✓",
        author: "Åsa",
      });
      expect(annotation?.rects).toHaveLength(1);
      expect(highlight).toMatchObject({
        kind: "rect",
        rect: annotation?.rects[0],
      });
      expect(border).toMatchObject({
        kind: "line",
        stroke: {
          color: { r: 180, g: 130, b: 0, a: 0.24 },
          thicknessPx: 1,
          pattern: "solid",
        },
      });
    }, fakeMeasure);
  });

  test("two builds of the same layout are deeply equal", () => {
    withFakeTextMeasure(() => {
      const blocks = (): FlowBlock[] => [
        para("a", "Alpha", { alignment: "center" }),
        para("b", "Beta", {
          listMarker: "•",
          indent: { left: 36, hanging: 36 },
        }),
      ];
      const built = buildLayout(blocks());
      expect(buildDisplayList(built)).toEqual(buildDisplayList(built));
    }, fakeMeasure);
  });

  test("a hidden run is reported as unsupported and paints nothing", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "h",
        runs: [{ kind: "text", text: "Secret", hidden: true }],
      };
      const list = buildFrom([block]);
      const page = list.pages.at(0);

      expect(glyphRuns(page?.primitives ?? [])).toHaveLength(0);
      const reported = list.unsupported.filter(
        (entry) => entry.construct === UNSUPPORTED_CONSTRUCT.hiddenRun,
      );
      expect(reported).toHaveLength(1);
      expect(reported[0]?.pageIndex).toBe(0);
      expect(reported[0]?.detail).toContain("w:vanish");
    }, fakeMeasure);
  });

  test("black run colour is re-materialized, because the DOM painter drops it", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "k",
        runs: [{ kind: "text", text: "Ink", color: "#000000" }],
      };
      const runs = glyphRuns(pagePrimitives([block]));
      expect(runs[0]?.color).toEqual({ r: 0, g: 0, b: 0, a: 1 });
    }, fakeMeasure);
  });

  test("a cell block with no measure is named rather than dropped", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [200],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                blocks: [para("cp", "Cell")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      };
      const built = buildLayout([table]);
      const measure = built.blockLookup.get("t")?.measure;
      expect(measure?.kind).toBe("table");
      if (measure?.kind === "table") {
        // The pair the builder walks: one block, no measure beside it.
        measure.rows[0]?.cells[0]?.blocks.pop();
      }

      const list = buildDisplayList(built);
      expect(glyphRuns(list.pages[0]?.primitives ?? [])).toHaveLength(0);
      const reported = list.unsupported.filter(
        (entry) => entry.construct === UNSUPPORTED_CONSTRUCT.missingBlock,
      );
      expect(reported).toHaveLength(1);
      expect(reported[0]?.detail).toContain("cp");
      expect(reported[0]?.detail).toContain("measure");
    }, fakeMeasure);
  });

  test("the font table interns one face per distinct family/weight/slant", () => {
    withFakeTextMeasure(() => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "f",
        runs: [
          { kind: "text", text: "plain " },
          { kind: "text", text: "bold ", bold: true },
          { kind: "text", text: "plain again" },
        ],
      };
      const list = buildFrom([block]);
      expect(list.fonts).toHaveLength(2);
      expect(list.fonts.map((face) => face.weight)).toEqual([400, 700]);
      expect(
        glyphRuns(list.pages[0]?.primitives ?? []).map((run) => run.font),
      ).toEqual([0, 1, 0]);
    }, fakeMeasure);
  });
});

describe("buildDisplayList: table cell floating pictures", () => {
  test("names the paragraph and run of a cell's floating picture it cannot draw", () => {
    withFakeTextMeasure(() => {
      const anchor: ParagraphBlock = {
        kind: "paragraph",
        id: "cell-anchor",
        pmStart: 3,
        pmEnd: 6,
        runs: [
          {
            kind: "image",
            src: "missing-picture.png",
            width: 40,
            height: 20,
            displayMode: "float",
            wrapType: "inFront",
            pmStart: 4,
            pmEnd: 5,
          },
        ],
      };
      const table: TableBlock = {
        kind: "table",
        id: "floats",
        columnWidths: [200],
        rows: [{ id: "r0", cells: [{ id: "c0", blocks: [anchor] }] }],
      };
      const list = buildDisplayList(buildLayout([table]));
      expect(
        list.unsupported.find(({ detail }) =>
          detail.startsWith("table cell floating image"),
        )?.item,
      ).toEqual({
        story: { kind: "body" },
        blockId: "cell-anchor",
        run: { type: "range", pmStart: 4, pmEnd: 5 },
      });
    }, fakeMeasure);
  });
});

describe("buildDisplayList: layout-invisible features", () => {
  const constructsOf = (list: DisplayList): string[] =>
    list.unsupported.map((entry) => entry.construct);

  test("a document with neither page borders nor a watermark reports neither", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Alpha")]),
        documentFeatures: { pageBorders: false, watermark: false },
      });
      expect(list.unsupported).toEqual([]);
    }, fakeMeasure);
  });

  test("only the feature the document has is reported", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList({
        ...buildLayout([para("a", "Alpha")]),
        documentFeatures: { pageBorders: true, watermark: false },
      });
      expect(constructsOf(list)).toEqual([UNSUPPORTED_CONSTRUCT.pageBorders]);
      expect(list.unsupported.at(0)?.pageIndex).toBe(0);
    }, fakeMeasure);
  });

  test("an unstated document reports both, because unknown is not absent", () => {
    withFakeTextMeasure(() => {
      const list = buildDisplayList(buildLayout([para("a", "Alpha")]));
      expect(constructsOf(list)).toEqual([
        UNSUPPORTED_CONSTRUCT.pageBorders,
        UNSUPPORTED_CONSTRUCT.watermark,
      ]);
    }, fakeMeasure);
  });

  test("a layout with no page reports no gap, because there is no page to name", () => {
    const list = buildDisplayList({
      layout: { pageSize: PAGE_SIZE, pages: [] },
      blockLookup: new Map(),
    });
    expect(list.pages).toEqual([]);
    expect(list.unsupported).toEqual([]);
  });
});

describe("buildDisplayList: outline", () => {
  // `w:outlineLvl` 9 is the reserved "body text" value, which is how a
  // `TOC Heading` style keeps itself out of the outline it generates. Only
  // 0..8 name a heading level.
  const OUTLINED_BLOCKS = [
    para("toc", "Table of Contents", { outlineLevel: BODY_TEXT_OUTLINE_LEVEL }),
    para("h1", "Chapter One", { outlineLevel: { kind: "heading", level: 0 } }),
    para("h2", "Section One.a", {
      outlineLevel: { kind: "heading", level: 1 },
    }),
  ];

  test("body text is not an outline entry", () => {
    withFakeTextMeasure(() => {
      const { outline } = buildFrom(OUTLINED_BLOCKS);

      expect(outline.map(({ level, title }) => ({ level, title }))).toEqual([
        { level: 0, title: "Chapter One" },
        { level: 1, title: "Section One.a" },
      ]);
    }, fakeMeasure);
  });

  test("the written PDF bookmarks exactly the two headings", async () => {
    let list: DisplayList | undefined;
    withFakeTextMeasure(() => {
      list = buildFrom(OUTLINED_BLOCKS);
    }, fakeMeasure);
    if (!list) {
      throw new Error("The outline fixture produced no display list");
    }
    const written = await writePdf(list, {
      fonts: { load: () => [] },
      timestamp: "2026-01-02T03:04:05Z",
    });
    if (written.isErr()) {
      throw written.error;
    }
    const pdf = new TextDecoder("latin1").decode(written.value.bytes);

    // A bookmark title is written as UTF-16BE hex, so the tree is counted
    // rather than read: one root, one child, and no third node.
    expect(pdf).toMatch(/\/Type \/Outlines[^>]*\/Count 2/u);
    expect(pdf.match(/\/Title </gu)).toHaveLength(2);
  });
});

describe("buildDisplayList: split table row visibility", () => {
  const collectGlyphRuns = (
    primitives: readonly DisplayPrimitive[],
  ): DisplayGlyphRun[] =>
    primitives.flatMap((primitive) => {
      if (primitive.kind === "glyphRun") {
        return [primitive];
      }
      if (
        primitive.kind === "clipGroup" ||
        primitive.kind === "rotateGroup" ||
        primitive.kind === "opacityGroup"
      ) {
        return collectGlyphRuns(primitive.children);
      }
      return [];
    });

  const buildShortPageLayout = (blocks: FlowBlock[]): Built => {
    const shortPage = { w: 400, h: 240 };
    const margins: PageMargins = { top: 40, right: 40, bottom: 40, left: 40 };
    const contentWidth = shortPage.w - margins.left - margins.right;
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      contentWidth,
      NO_FIELD_VALUES,
    );
    const blockLookup: BlockLookup = new Map();
    for (const [index, block] of blocks.entries()) {
      const measure = measures[index];
      if (measure) {
        blockLookup.set(String(block.id), { block, measure });
      }
    }
    return {
      layout: layoutDocument(blocks, measures, {
        pageSize: shortPage,
        margins,
      }),
      blockLookup,
    };
  };

  const lineBreakRuns = (lines: readonly string[]): ParagraphBlock["runs"] =>
    lines.flatMap((text, index) =>
      index === 0
        ? [{ kind: "text" as const, text }]
        : [{ kind: "lineBreak" as const }, { kind: "text" as const, text }],
    );

  test("omits wholly clipped lines across split table row pages without duplicating glyph runs", () => {
    withFakeTextMeasure(() => {
      const bodyLines = Array.from(
        { length: 10 },
        (_, index) => `Line ${String(index + 1).padStart(2, "0")}`,
      );
      const tailLines = ["Tail 01", "Tail 02"];
      const spacing = {
        line: 24,
        lineUnit: "px" as const,
        lineRule: "exact" as const,
      };
      const table: TableBlock = {
        kind: "table",
        id: "split-row-table",
        columnWidths: [320],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  {
                    kind: "paragraph",
                    id: "p-body",
                    attrs: { spacing },
                    runs: lineBreakRuns(bodyLines),
                  },
                  {
                    kind: "paragraph",
                    id: "p-tail",
                    attrs: { spacing },
                    runs: lineBreakRuns(tailLines),
                  },
                ],
              },
            ],
          },
        ],
      };

      const list = buildDisplayList({
        ...buildShortPageLayout([table]),
        splitRowText: "visible",
      });
      expect(list.pages.length).toBeGreaterThanOrEqual(2);

      const perPageTexts = list.pages.map((page) =>
        collectGlyphRuns(page.primitives).map((run) => run.text),
      );
      for (const texts of perPageTexts) {
        expect(texts.length).toBeGreaterThan(0);
      }
      const allTexts = perPageTexts.flat();
      expect(allTexts.join("")).toBe([...bodyLines, ...tailLines].join(""));
    }, fakeMeasure);
  });

  test("keeps partial lines and overhanging inline pictures inside a split-row clip band", () => {
    withFakeTextMeasure(() => {
      const image: ImageRun = {
        kind: "image",
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        width: 16,
        height: 16,
        baselineOffsetPx: 20,
      };
      const table: TableBlock = {
        kind: "table",
        id: "partial-band-table",
        columnWidths: [320],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  {
                    kind: "paragraph",
                    id: "p-overhang",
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
                ],
              },
            ],
          },
        ],
      };

      const built = buildLayout([table]);
      const fragment = built.layout.pages[0]?.fragments[0];
      if (fragment?.kind !== "table") {
        throw new TypeError("Expected a table fragment");
      }
      fragment.topClip = 25;
      fragment.bottomClip = 35;
      fragment.height = 10;

      const list = buildDisplayList({ ...built, splitRowText: "visible" });
      const texts = collectGlyphRuns(list.pages[0]?.primitives ?? []).map(
        (run) => run.text,
      );
      expect(texts).toEqual(["Partial"]);
      const clip = list.pages
        .at(0)
        ?.primitives.find((item) => item.kind === "clipGroup");
      const picture = clip?.children
        .flatMap((item) => (item.kind === "clipGroup" ? item.children : [item]))
        .find((item) => item.kind === "image");
      if (!clip || !picture)
        throw new TypeError("Expected clipped inline image");
      expect(picture.rect.yPx).toBeLessThan(clip.rect.yPx + clip.rect.heightPx);
      expect(picture.rect.yPx + picture.rect.heightPx).toBeGreaterThan(
        clip.rect.yPx,
      );
    }, fakeMeasure);
  });
});

describe("overflowing default tab before preserved leading spaces", () => {
  test("starts the continuation line at the left indent with all leading spaces preserved", () => {
    withFakeTextMeasure(() => {
      const leftIndent = 20;
      const rightIndent = 10;
      const leadingSpaces = 106;
      const continuationText = `${" ".repeat(leadingSpaces)}alpha beta`;
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "overflowing-default-tab-spaces-paint",
        runs: [
          ...Array.from({ length: 13 }, () => ({ kind: "tab" as const })),
          { kind: "text", text: continuationText },
        ],
        attrs: {
          defaultTabStopTwips: 720,
          indent: { left: leftIndent, right: rightIndent },
        },
      };

      const list = buildFrom([block]);
      const page = list.pages.at(0);
      expect(page).toBeDefined();
      const painted = glyphRuns(page?.primitives ?? []);
      expect(painted).toHaveLength(1);
      const continuationRun = painted.at(0);
      expect(continuationRun?.text).toBe(continuationText);
      expect(continuationRun?.xPx).toBe(MARGINS.left + leftIndent);
      expect(continuationRun?.advancesPx.slice(0, leadingSpaces)).toEqual(
        Array.from({ length: leadingSpaces }, () => CHAR_WIDTH_PX),
      );
      const tabRegions = flattenRegions(page?.regions ?? []).filter(
        (region) => region.kind === "tab",
      );
      expect(tabRegions).toHaveLength(13);
      expect(tabRegions.at(-1)?.rect.widthPx).toBe(0);
      for (const region of tabRegions) {
        expect(region.rect.xPx + region.rect.widthPx).toBeLessThanOrEqual(
          MARGINS.left + CONTENT_WIDTH - rightIndent,
        );
      }
    }, fakeMeasure);
  });
});
