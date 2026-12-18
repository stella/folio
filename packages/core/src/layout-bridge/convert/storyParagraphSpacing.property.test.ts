import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import fc from "fast-check";

import type { Paragraph } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { footnoteBreakOffsets } from "../../layout-engine/footnoteContinuation";
import { installFixedWidthProvider } from "../../layout-engine/measure/__tests__/fixedWidthProvider";
import { headerFooterSpaceBefore } from "../../layout-engine/measure/headerFooterPlacement";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import {
  getMeasureProvider,
  type MeasureProvider,
  setMeasureProvider,
} from "../../layout-engine/measure/measureProvider";
import { noteSpaceBefore } from "../../layout-engine/measure/storyParagraphSpacing";
import {
  type Measure,
  NOTE_SEPARATOR_RULE_THICKNESS,
} from "../../layout-engine/types";
import { twipsToPixels } from "../../utils/units";
import {
  buildFootnoteContentMap,
  measureFootnoteSeparatorBand,
} from "./footnoteLayout";
import { convertHeaderFooterToContent } from "./headerFooterLayout";

const CONTENT_WIDTH = 600;
const TWIPS = [0, 60, 100, 120, 240] as const;
const STYLE_IDS = ["Plain", "Other"] as const;

type Spaced = {
  /** Blank, with its spacing from the style: an authored spacer. */
  readonly spacer: boolean;
  readonly before: number;
  readonly after: number;
  readonly styleId: (typeof STYLE_IDS)[number];
  readonly contextualSpacing: boolean;
};

const paragraphOf = (
  { before, after, styleId, contextualSpacing, spacer }: Spaced,
  index: number,
): Paragraph => ({
  type: "paragraph",
  formatting: {
    spaceBefore: before,
    spaceAfter: after,
    ...(spacer ? {} : { spacingExplicit: { before: true, after: true } }),
    styleId,
    ...(contextualSpacing ? { contextualSpacing } : {}),
  },
  content: spacer
    ? []
    : [{ type: "run", content: [{ type: "text", text: `Line ${index}` }] }],
});

const styles = {
  styles: STYLE_IDS.map((styleId) => ({
    styleId,
    type: "paragraph" as const,
    name: styleId,
  })),
};

const stackedHeight = (measures: readonly Measure[]): number =>
  measures.reduce(
    (total, measure) =>
      total + (measure.kind === "paragraph" ? measure.totalHeight : Number.NaN),
    0,
  );

const lineHeights = (measures: readonly Measure[]): number =>
  measures.reduce(
    (total, measure) =>
      total +
      (measure.kind === "paragraph"
        ? measure.lines.reduce((sum, line) => sum + line.lineHeight, 0)
        : Number.NaN),
    0,
  );

/**
 * The space above the lines of paragraph `index`, between every pair before
 * it; past the last paragraph, all the space the story holds.
 */
const spaceAboveLines = (
  paragraphs: readonly Spaced[],
  index: number,
): number => {
  const joined = (left: Spaced | undefined, right: Spaced | undefined) =>
    left !== undefined && left.styleId === right?.styleId;
  let total = 0;
  for (let gap = 0; gap <= index; gap += 1) {
    const above = paragraphs[gap - 1];
    const below = paragraphs[gap];
    const sameStyle = joined(above, below);
    const after = above?.contextualSpacing && sameStyle ? 0 : above?.after;
    const before = below?.contextualSpacing && sameStyle ? 0 : below?.before;
    total += Math.max(after ?? 0, before ?? 0);
  }
  return twipsToPixels(total);
};

let previousProvider: MeasureProvider | null = null;
beforeAll(() => {
  previousProvider = getMeasureProvider();
  installFixedWidthProvider();
});
afterAll(() => {
  if (previousProvider) setMeasureProvider(previousProvider);
});

const metrics = {
  pageSize: { w: 800, h: 4000 },
  margins: { top: 96, right: 96, bottom: 96, left: 96, header: 48, footer: 48 },
};

const storyMeasures = {
  header: (content: Paragraph[]) =>
    convertHeaderFooterToContent(
      { type: "header", hdrFtrType: "default", content },
      CONTENT_WIDTH,
      { ...metrics, section: "header" },
      {
        measureBlocks: (blocks, width) =>
          measureBlocks(blocks, width, NO_FIELD_VALUES),
        styles,
      },
    ),
  footer: (content: Paragraph[]) =>
    convertHeaderFooterToContent(
      { type: "footer", hdrFtrType: "default", content },
      CONTENT_WIDTH,
      { ...metrics, section: "footer" },
      {
        measureBlocks: (blocks, width) =>
          measureBlocks(blocks, width, NO_FIELD_VALUES),
        styles,
      },
    ),
};

// A story's last blank paragraph after another takes no height at all, so
// every story here ends in a line of text.
const spacedParagraphs = fc
  .array(
    fc.record({
      before: fc.constantFrom(...TWIPS),
      after: fc.constantFrom(...TWIPS),
      styleId: fc.constantFrom(...STYLE_IDS),
      contextualSpacing: fc.boolean(),
      spacer: fc.boolean(),
    }),
    { minLength: 1, maxLength: 6 },
  )
  .map((paragraphs) =>
    paragraphs.map((paragraph, index) =>
      index === paragraphs.length - 1
        ? { ...paragraph, spacer: false }
        : paragraph,
    ),
  );

describe("paragraphs stacked in a header, a footer, a footnote or a note separator", () => {
  test(
    "share the larger space between them in a header or footer",
    () => {
      const stories = fc.constantFrom("header" as const, "footer" as const);
      assertProperty(
        fc.property(stories, spacedParagraphs, (story, paragraphs) => {
          const content = storyMeasures[story](paragraphs.map(paragraphOf));
          const measures = content?.measures ?? [];
          expect(measures).toHaveLength(paragraphs.length);
          expect(content?.height).toBeCloseTo(stackedHeight(measures), 3);
          // Every paragraph's lines start below the ones before it and the
          // space between them, not only the story as a whole.
          for (const [index, block] of (content?.blocks ?? []).entries()) {
            const above = measures.slice(0, index);
            const measure = measures[index];
            const before =
              block.kind === "paragraph" && measure?.kind === "paragraph"
                ? headerFooterSpaceBefore(block, measure)
                : Number.NaN;
            expect(
              stackedHeight(above) + before - lineHeights(above),
            ).toBeCloseTo(spaceAboveLines(paragraphs, index), 3);
          }
          expect(stackedHeight(measures) - lineHeights(measures)).toBeCloseTo(
            spaceAboveLines(paragraphs, paragraphs.length),
            3,
          );
        }),
        {
          id: "paragraphs in a header or footer share the larger space between them",
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "share the larger space between them in a note separator",
    () => {
      assertProperty(
        fc.property(spacedParagraphs, (paragraphs) => {
          let lines = 0;
          let firstLine = Number.NaN;
          const band = measureFootnoteSeparatorBand(
            {
              type: "footnote",
              id: -1,
              noteType: "separator",
              content: paragraphs.map(paragraphOf),
            },
            CONTENT_WIDTH,
            {
              styles,
              measureBlocks: (blocks, width) => {
                const measures = measureBlocks(blocks, width, NO_FIELD_VALUES);
                lines = lineHeights(measures);
                firstLine = lineHeights(measures.slice(0, 1));
                return measures;
              },
            },
          );
          // The rule crosses the middle of the first line.
          expect(band?.ruleTop).toBeCloseTo(
            spaceAboveLines(paragraphs, 0) +
              (firstLine - NOTE_SEPARATOR_RULE_THICKNESS) / 2,
            3,
          );
          expect((band?.height ?? Number.NaN) - lines).toBeCloseTo(
            spaceAboveLines(paragraphs, paragraphs.length),
            3,
          );
        }),
        {
          id: "paragraphs in a note separator share the larger space between them",
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "share the larger space between them in a footnote",
    () => {
      assertProperty(
        fc.property(spacedParagraphs, (paragraphs) => {
          const note = buildFootnoteContentMap(
            [
              {
                type: "footnote",
                id: 1,
                noteType: "normal",
                content: paragraphs.map(paragraphOf),
              },
            ],
            [{ footnoteId: 1 }],
            CONTENT_WIDTH,
            {
              styles,
              measureBlocks: (blocks, width) =>
                measureBlocks(blocks, width, NO_FIELD_VALUES),
            },
          ).get(1);
          const measures = note?.measures ?? [];
          expect(measures).toHaveLength(paragraphs.length);
          expect(note?.height).toBeCloseTo(stackedHeight(measures), 3);
          for (const [index, measure] of measures.entries()) {
            const above = measures.slice(0, index);
            expect(
              stackedHeight(above) +
                noteSpaceBefore(note?.blocks[index], measure) -
                lineHeights(above),
            ).toBeCloseTo(spaceAboveLines(paragraphs, index), 3);
          }
          expect(stackedHeight(measures) - lineHeights(measures)).toBeCloseTo(
            spaceAboveLines(paragraphs, paragraphs.length),
            3,
          );
        }),
        { id: "paragraphs in a footnote share the larger space between them" },
      );
    },
    propertyTestTimeout(60_000),
  );

  test("a footnote is cut below a line, not inside the space above it", () => {
    const LINE_HEIGHT = 10;
    const SPACE = 30;
    const line = {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 0,
      ascent: 8,
      descent: 2,
      lineHeight: LINE_HEIGHT,
    };
    const height = SPACE + 2 * LINE_HEIGHT;
    expect(
      footnoteBreakOffsets({
        blocks: [
          {
            kind: "paragraph",
            id: "note",
            runs: [],
            attrs: { spacing: { before: SPACE }, widowControl: false },
          },
        ],
        measures: [
          { kind: "paragraph", lines: [line, line], totalHeight: height },
        ],
        height,
      }),
    ).toEqual([SPACE + LINE_HEIGHT, height]);
  });

  test("a blank paragraph measured to no height starts where it stands", () => {
    const spacer = {
      styleId: "Plain",
      contextualSpacing: false,
      spacer: true,
    } as const;
    const content = storyMeasures.header(
      [
        { ...spacer, before: 0, after: 0 },
        { ...spacer, before: 240, after: 0 },
      ].map(paragraphOf),
    );
    const last = content?.blocks.at(-1);
    const measure = content?.measures.at(-1);
    if (last?.kind !== "paragraph" || measure?.kind !== "paragraph") {
      throw new TypeError("expected two paragraphs");
    }
    const suppressed = { ...measure, totalHeight: 0 };
    expect(headerFooterSpaceBefore(last, measure)).toBe(twipsToPixels(240));
    expect(headerFooterSpaceBefore(last, suppressed)).toBe(0);
  });

  test("a measure that holds no space below its lines gives none up", () => {
    const LINE_HEIGHT = 14;
    const content = convertHeaderFooterToContent(
      {
        type: "header",
        hdrFtrType: "default",
        content: [240, 240].map((space, index) =>
          paragraphOf(
            {
              before: space,
              after: space,
              styleId: "Plain",
              contextualSpacing: false,
              spacer: false,
            },
            index,
          ),
        ),
      },
      CONTENT_WIDTH,
      { ...metrics, section: "header" },
      {
        styles,
        measureBlocks: (blocks, width) =>
          measureBlocks(blocks, width, NO_FIELD_VALUES).map((measure) =>
            measure.kind === "paragraph"
              ? {
                  kind: "paragraph",
                  lines: measure.lines.map((line) => ({
                    ...line,
                    lineHeight: LINE_HEIGHT,
                  })),
                  totalHeight: twipsToPixels(240) + LINE_HEIGHT,
                }
              : measure,
          ),
      },
    );
    expect(content?.height).toBeCloseTo(
      2 * (twipsToPixels(240) + LINE_HEIGHT),
      3,
    );
  });
});
