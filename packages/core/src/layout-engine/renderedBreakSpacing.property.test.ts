import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
} from "./types";

setDefaultTimeout(propertyTestTimeout(30_000));

const LINE_HEIGHT = 10;

type Item =
  | { kind: "plain"; before: number }
  | { kind: "inline"; before: number; lines: number; markerLine: number }
  | { kind: "marker"; before: number };

const before = fc.constantFrom(0, 8);
const item: fc.Arbitrary<Item> = fc.oneof(
  fc.record({ kind: fc.constant("plain" as const), before }),
  fc.integer({ min: 2, max: 5 }).chain((lineCount) =>
    fc.record({
      kind: fc.constant("inline" as const),
      before,
      lines: fc.constant(lineCount),
      markerLine: fc.integer({ min: 1, max: lineCount - 1 }),
    }),
  ),
  fc.record({ kind: fc.constant("marker" as const), before }),
);

/**
 * A block-level cached marker right after a split paragraph may legitimately
 * shed its spacing (the split continues on its page), so a single-line
 * paragraph always separates a multi-line paragraph from a following marker.
 */
const separated = (items: readonly Item[]): Item[] =>
  items.flatMap((entry, index) =>
    entry.kind === "marker" && items[index - 1]?.kind === "inline"
      ? [{ kind: "plain", before: 0 } as const, entry]
      : [entry],
  );

const lines = (count: number, markerLine?: number): ParagraphMeasure => ({
  kind: "paragraph",
  lines: Array.from({ length: count }, (_, index) => ({
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 0,
    width: 100,
    ascent: LINE_HEIGHT * 0.8,
    descent: LINE_HEIGHT * 0.2,
    lineHeight: LINE_HEIGHT,
    ...(index === markerLine ? { renderedPageBreakBefore: true } : {}),
  })),
  totalHeight: count * LINE_HEIGHT,
});

const build = (
  items: readonly Item[],
): { blocks: FlowBlock[]; measures: Measure[] } => {
  const blocks: ParagraphBlock[] = [];
  const measures: ParagraphMeasure[] = [];
  for (const [id, entry] of items.entries()) {
    const spacing = { before: entry.before, after: 0 };
    if (entry.kind === "inline") {
      blocks.push({
        kind: "paragraph",
        id,
        runs: [
          { kind: "text", text: "Lorem ipsum" },
          { kind: "renderedPageBreak" },
          { kind: "text", text: "dolor sit amet" },
        ],
        attrs: { spacing },
      });
      measures.push(lines(entry.lines, entry.markerLine));
      continue;
    }
    blocks.push({
      kind: "paragraph",
      id,
      runs: [{ kind: "text", text: "Para A" }],
      attrs: {
        spacing,
        ...(entry.kind === "marker" ? { renderedPageBreakBefore: true } : {}),
      },
    });
    measures.push(lines(1));
  }
  return { blocks, measures };
};

test("a cached block marker that does not start a page keeps its spacing before", () => {
  assertProperty(
    fc.property(
      fc.array(item, { minLength: 2, maxLength: 16 }),
      fc.integer({ min: 4, max: 9 }),
      (generated, pageLines) => {
        const items = separated(generated);
        const { blocks, measures } = build(items);
        const layout = layoutDocument(
          resolveEffectiveParagraphSpacingTree(blocks),
          measures,
          {
            pageSize: { w: 600, h: pageLines * LINE_HEIGHT },
            margins: { top: 0, right: 0, bottom: 0, left: 0 },
            pageGap: 0,
          },
        );
        for (const page of layout.pages) {
          const fragments = page.fragments.filter(
            (fragment): fragment is ParagraphFragment =>
              fragment.kind === "paragraph",
          );
          for (const [index, fragment] of fragments.entries()) {
            const entry = items[Number(fragment.blockId)];
            const previous = fragments[index - 1];
            if (
              entry?.kind !== "marker" ||
              previous === undefined ||
              fragment.continuesFromPrev === true
            ) {
              continue;
            }
            expect(
              fragment.y - (previous.y + previous.height),
              `gap above cached marker paragraph ${String(fragment.blockId)}`,
            ).toBeGreaterThanOrEqual(entry.before - 1e-6);
          }
        }
      },
    ),
    {
      numRuns: 300,
      id: "a cached block marker that does not start a page keeps its spacing before",
    },
  );
});
