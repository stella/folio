/**
 * Property-based tests for incremental paragraph measurement: re-measuring only
 * the blocks a dirty range touches yields the measures a full pass would.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
} from "../layout-engine/types";
import {
  findDirtyBlockIndexes,
  tryBuildIncrementalMeasures,
} from "./incrementalMeasure";
import type { DirtyRange } from "./incrementalMeasure";

setDefaultTimeout(propertyTestTimeout(30_000));

type ParagraphSpec = {
  text: string;
};

const paragraphSpec = fc.record({
  text: fc.string({ minLength: 0, maxLength: 120 }),
});

describe("incremental paragraph measurement", () => {
  test("remeasures only blocks touched by arbitrary edit ranges", async () => {
    await fc.assert(
      fc.property(
        fc.array(paragraphSpec, { minLength: 1, maxLength: 200 }),
        fc.integer({ min: 0, max: 20_000 }),
        fc.integer({ min: 0, max: 20_000 }),
        (paragraphs, firstPosition, secondPosition) => {
          const previousBlocks = makeParagraphBlocks(paragraphs);
          const nextBlocks = previousBlocks.map((block) => ({ ...block }));
          const previousMeasures = previousBlocks.map(fakeMeasureBlock);
          const fullNextMeasures = nextBlocks.map(fakeMeasureBlock);
          const widths = Array.from({ length: nextBlocks.length }, () => 624);
          const dirtyRange = normalizeDirtyRange({
            from: firstPosition,
            to: secondPosition,
          });
          const expectedDirtyIndexes = findDirtyBlockIndexes(
            nextBlocks,
            dirtyRange,
          );

          const result = tryBuildIncrementalMeasures({
            previousBlocks:
              resolveEffectiveParagraphSpacingTree(previousBlocks),
            previousMeasures,
            previousBlockWidths: widths,
            nextBlocks: resolveEffectiveParagraphSpacingTree(nextBlocks),
            nextBlockWidths: widths,
            dirtyRange,
            measureBlock: fakeMeasureBlock,
          });

          if (expectedDirtyIndexes.length === 0) {
            expect(result).toBeNull();
            return;
          }

          expect(result?.measuredBlockIndexes).toEqual(expectedDirtyIndexes);
          expect(result?.measures).toEqual(fullNextMeasures);
        },
      ),
      propertyConfig({ numRuns: 1000 }),
    );
  });

  test("matches full measurement after a localized paragraph edit shifts later positions", async () => {
    await fc.assert(
      fc.property(
        fc.array(paragraphSpec, { minLength: 2, maxLength: 200 }),
        fc.integer({ min: 0, max: 20_000 }),
        fc.string({ minLength: 0, maxLength: 160 }),
        (paragraphs, dirtyIndexSeed, replacementText) => {
          const previousBlocks = makeParagraphBlocks(paragraphs);
          const dirtyIndex = dirtyIndexSeed % paragraphs.length;
          const nextParagraphs = paragraphs.map((paragraph, index) =>
            index === dirtyIndex ? { text: replacementText } : paragraph,
          );
          const nextBlocks = makeParagraphBlocks(nextParagraphs);
          const previousMeasures = previousBlocks.map(fakeMeasureBlock);
          const fullNextMeasures = nextBlocks.map(fakeMeasureBlock);
          const widths = Array.from({ length: nextBlocks.length }, () => 624);
          const dirtyBlock = nextBlocks[dirtyIndex];
          if (!dirtyBlock) {
            return;
          }

          const result = tryBuildIncrementalMeasures({
            previousBlocks:
              resolveEffectiveParagraphSpacingTree(previousBlocks),
            previousMeasures,
            previousBlockWidths: widths,
            nextBlocks: resolveEffectiveParagraphSpacingTree(nextBlocks),
            nextBlockWidths: widths,
            dirtyRange: {
              from: dirtyBlock.pmStart,
              to: dirtyBlock.pmEnd,
            },
            measureBlock: fakeMeasureBlock,
          });

          expect(result?.measuredBlockIndexes).toEqual([dirtyIndex]);
          expect(result?.measures).toEqual(fullNextMeasures);
        },
      ),
      propertyConfig({ numRuns: 1000 }),
    );
  });
});

type SpacedParagraphSpec = {
  styleId: "A" | "B";
  contextualSpacing: boolean;
  before: number;
  after: number;
};

const spacedParagraphSpec = fc.record({
  styleId: fc.constantFrom("A" as const, "B" as const),
  contextualSpacing: fc.boolean(),
  before: fc.constantFrom(0, 6, 12),
  after: fc.constantFrom(0, 6, 12),
});

describe("incremental measurement of resolved spacing", () => {
  test(
    "an edit that changes a neighbour's resolved spacing measures as a full pass",
    async () => {
      await assertProperty(
        fc.property(
          fc.array(spacedParagraphSpec, { minLength: 2, maxLength: 40 }),
          fc.nat(),
          spacedParagraphSpec,
          (specs, editSeed, edited) => {
            const editIndex = editSeed % specs.length;
            const previousBlocks = resolveEffectiveParagraphSpacingTree(
              makeSpacedBlocks(specs),
            );
            const nextBlocks = resolveEffectiveParagraphSpacingTree(
              makeSpacedBlocks(
                specs.map((spec, index) =>
                  index === editIndex ? edited : spec,
                ),
              ),
            );
            const editedBlock = nextBlocks[editIndex];
            if (
              editedBlock?.kind !== "paragraph" ||
              editedBlock.pmStart === undefined ||
              editedBlock.pmEnd === undefined
            ) {
              throw new TypeError("the edited block is a placed paragraph");
            }
            const widths = nextBlocks.map(() => 624);
            const result = tryBuildIncrementalMeasures({
              previousBlocks,
              previousMeasures: previousBlocks.map(fakeMeasureBlock),
              previousBlockWidths: widths,
              nextBlocks,
              nextBlockWidths: widths,
              dirtyRange: { from: editedBlock.pmStart, to: editedBlock.pmEnd },
              measureBlock: fakeMeasureBlock,
            });
            expect(result?.measures).toEqual(nextBlocks.map(fakeMeasureBlock));
          },
        ),
        { numRuns: 500, id: "incremental measure follows respaced neighbours" },
      );
    },
    propertyTestTimeout(10_000),
  );
});

function makeSpacedBlocks(specs: SpacedParagraphSpec[]): ParagraphBlock[] {
  const blocks = makeParagraphBlocks(specs.map(() => ({ text: "text" })));
  for (const [index, block] of blocks.entries()) {
    const spec = specs[index]!; // SAFETY: one block per spec
    block.attrs = {
      styleId: spec.styleId,
      contextualSpacing: spec.contextualSpacing,
      spacing: { before: spec.before, after: spec.after },
    };
  }
  return blocks;
}

function normalizeDirtyRange(dirtyRange: DirtyRange): DirtyRange {
  return {
    from: Math.min(dirtyRange.from, dirtyRange.to),
    to: Math.max(dirtyRange.from, dirtyRange.to),
  };
}

function makeParagraphBlocks(specs: ParagraphSpec[]): ParagraphBlock[] {
  const blocks: ParagraphBlock[] = [];
  let pmStart = 0;

  for (let i = 0; i < specs.length; i += 1) {
    const text = specs[i]?.text ?? "";
    const pmEnd = pmStart + text.length + 2;
    blocks.push({
      kind: "paragraph",
      id: `block-${i}`,
      runs: [
        {
          kind: "text",
          text,
          pmStart: pmStart + 1,
          pmEnd: pmStart + 1 + text.length,
        },
      ],
      pmStart,
      pmEnd,
    });
    pmStart = pmEnd + 1;
  }

  return blocks;
}

function fakeMeasureBlock(block: FlowBlock): Measure {
  if (block.kind !== "paragraph") {
    throw new Error("Expected paragraph block");
  }

  const textLength = block.runs.reduce(
    (sum, run) => sum + (run.kind === "text" ? run.text.length : 1),
    0,
  );
  const lineCount = Math.max(1, Math.ceil(textLength / 60));
  const spacing = block.attrs?.spacing;

  return {
    kind: "paragraph",
    lines: Array.from({ length: lineCount }, (_, index) => ({
      ascent: 12,
      descent: 4,
      fromChar: index * 60,
      fromRun: 0,
      lineHeight: 16,
      toChar: Math.min((index + 1) * 60, textLength),
      toRun: 0,
      width: Math.min(624, textLength * 7),
    })),
    totalHeight:
      lineCount * 16 + (spacing?.before ?? 0) + (spacing?.after ?? 0),
  };
}
