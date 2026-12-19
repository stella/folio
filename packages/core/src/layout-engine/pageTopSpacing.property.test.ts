import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type { FlowBlock, Measure, ParagraphBlock } from "./types";

setDefaultTimeout(propertyTestTimeout(30_000));

const TOP = 10;
const LINE = 10;

type Draw =
  | {
      kind: "paragraph";
      lines: number;
      before: number;
      after: number;
      keepNext: boolean;
      pageBreakBefore: boolean;
    }
  | { kind: "pageBreak"; startsParagraph: boolean };

const paragraphDraw = (pageBreakBefore: boolean): fc.Arbitrary<Draw> =>
  fc.record({
    kind: fc.constant("paragraph" as const),
    lines: fc.integer({ min: 1, max: 5 }),
    before: fc.integer({ min: 0, max: 30 }),
    after: fc.integer({ min: 0, max: 20 }),
    keepNext: fc.boolean(),
    pageBreakBefore: fc.constant(pageBreakBefore),
  });

const pageBreakDraw: fc.Arbitrary<Draw> = fc.record({
  kind: fc.constant("pageBreak" as const),
  startsParagraph: fc.boolean(),
});

const draws = fc.array(
  fc.oneof(
    { weight: 12, arbitrary: paragraphDraw(false) },
    { weight: 1, arbitrary: pageBreakDraw },
    { weight: 1, arbitrary: paragraphDraw(true) },
  ),
  { minLength: 1, maxLength: 40 },
);

function build(items: readonly Draw[]): {
  blocks: FlowBlock[];
  measures: Measure[];
} {
  const blocks: FlowBlock[] = [];
  const measures: Measure[] = [];
  items.forEach((item, id) => {
    if (item.kind === "pageBreak") {
      blocks.push({
        kind: "pageBreak",
        id,
        ...(item.startsParagraph ? { startsParagraph: true } : {}),
      });
      measures.push({ kind: "pageBreak" });
      return;
    }
    const text = `Lorem ipsum ${id}`;
    blocks.push({
      kind: "paragraph",
      id,
      runs: [{ kind: "text", text, pmStart: 1, pmEnd: 1 + text.length }],
      attrs: {
        spacing: { before: item.before, after: item.after },
        ...(item.keepNext ? { keepNext: true } : {}),
        ...(item.pageBreakBefore ? { pageBreakBefore: true } : {}),
      },
      pmStart: 1,
      pmEnd: 2 + text.length,
    });
    const lines = Array.from({ length: item.lines }, () => ({
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 100,
      ascent: LINE * 0.8,
      descent: LINE * 0.2,
      lineHeight: LINE,
    }));
    measures.push({
      kind: "paragraph",
      lines,
      totalHeight: LINE * item.lines,
    });
  });
  return { blocks, measures };
}

/** Whether a page break that starts this paragraph opened its page. */
const startedByParagraphBreak = (
  blocks: readonly FlowBlock[],
  index: number,
): boolean => {
  const block = blocks[index];
  const previous = blocks[index - 1];
  return (
    (block?.kind === "paragraph" && block.attrs?.pageBreakBefore === true) ||
    (previous?.kind === "pageBreak" && previous.startsParagraph === true)
  );
};

describe("page-top paragraph spacing (properties)", () => {
  test("a paragraph starting a later page sits at the top margin unless a paragraph-start break keeps its spacing", () => {
    fc.assert(
      fc.property(draws, fc.constantFrom("keep", "drop"), (items, mode) => {
        const { blocks, measures } = build(items);
        const layout = layoutDocument(
          resolveEffectiveParagraphSpacingTree(blocks),
          measures,
          {
            pageSize: { w: 200, h: 100 + 2 * TOP },
            margins: { top: TOP, right: 10, bottom: TOP, left: 10 },
            pageGap: 0,
            paragraphStartBreakSpacing: mode,
          },
        );
        for (const page of layout.pages.slice(1)) {
          const first = page.fragments.find(
            (fragment) => fragment.kind === "paragraph",
          );
          if (first?.kind !== "paragraph" || first.continuesFromPrev) {
            continue;
          }
          const index = first.blockId as number;
          const block = blocks[index] as ParagraphBlock;
          if (mode === "keep" && startedByParagraphBreak(blocks, index)) {
            expect(first.y).toBe(TOP + (block.attrs?.spacing?.before ?? 0));
          } else {
            expect(first.y).toBe(TOP);
          }
        }
      }),
      propertyConfig({ numRuns: 300 }),
    );
  });
});
