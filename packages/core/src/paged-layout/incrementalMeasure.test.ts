import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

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

type ParagraphSpec = {
  text: string;
};

describe("incremental paragraph measurement", () => {
  test("visits both sides of hidden gaps once and discards a partial result on missing positions", () => {
    const blocks = [0, 10, 20].map((pmStart): ParagraphBlock => ({
      kind: "paragraph",
      id: pmStart,
      runs: [],
      pmStart,
      pmEnd: pmStart + 5,
    }));
    expect(findDirtyBlockIndexes(blocks, { from: 18, to: 7 })).toEqual([
      0, 1, 2,
    ]);
    expect(findDirtyBlockIndexes(blocks, { from: 5, to: 5 })).toEqual([0]);
    expect(findDirtyBlockIndexes(blocks, { from: 7, to: 7 })).toEqual([0, 1]);
    expect(
      findDirtyBlockIndexes(
        [...blocks, { kind: "paragraph", id: 40, runs: [] }],
        {
          from: 7,
          to: 7,
        },
      ),
    ).toEqual([]);
  });

  test("preserves physical indexes across section markers and declines boundary edits", () => {
    for (let mask = 1; mask < 16; mask++) {
      const blocks: FlowBlock[] = [];
      const indexes: number[] = [];
      const ends: number[] = [];
      for (let pos = 0; pos < 5; pos++) {
        indexes.push(blocks.length);
        blocks.push({
          kind: "paragraph",
          id: blocks.length,
          pmStart: pos * 10,
          pmEnd: pos * 10 + 10,
          runs: [],
        });
        if (mask & (1 << pos)) {
          ends.push(pos * 10 + 10);
          blocks.push({ kind: "sectionBreak", id: blocks.length });
        }
      }
      indexes.forEach((index, pos) => {
        const from = pos * 10 + 1;
        expect(findDirtyBlockIndexes(blocks, { from, to: from + 1 })).toEqual([
          index,
        ]);
      });
      for (const from of ends) {
        for (const to of [from, from - 1, from + 1]) {
          expect(findDirtyBlockIndexes(blocks, { from, to })).toEqual([]);
        }
      }
    }
  });

  test("bails out for unsupported layout features", () => {
    const previousBlocks = makeParagraphBlocks([{ text: "a" }, { text: "b" }]);
    const nextBlocks: FlowBlock[] = [
      previousBlocks[0]!,
      {
        ...previousBlocks[1]!,
        attrs: {
          listMarker: "1.",
        },
      },
    ];
    const widths = [624, 624];

    const result = tryBuildIncrementalMeasures({
      previousBlocks: resolveEffectiveParagraphSpacingTree(previousBlocks),
      previousMeasures: previousBlocks.map(fakeMeasureBlock),
      previousBlockWidths: widths,
      nextBlocks: resolveEffectiveParagraphSpacingTree(nextBlocks),
      nextBlockWidths: widths,
      dirtyRange: { from: 0, to: 10 },
      measureBlock: fakeMeasureBlock,
    });

    expect(result).toBeNull();
  });

  test("bails out when a paragraph contains live fields", () => {
    const previousBlocks = makeParagraphBlocks([{ text: "See page " }]);
    const nextBlock = previousBlocks[0];
    if (!nextBlock) {
      throw new Error("Expected test block");
    }
    const pmEnd = nextBlock.pmEnd ?? panic("The fixture block has an end.");
    const nextBlocks: FlowBlock[] = [
      {
        ...nextBlock,
        runs: [
          ...nextBlock.runs,
          {
            kind: "field",
            fieldType: "OTHER",
            instruction: "PAGEREF _target",
            fallback: "1",
            pmStart: pmEnd - 1,
            pmEnd,
          },
        ],
      },
    ];
    const widths = [624];

    const result = tryBuildIncrementalMeasures({
      previousBlocks: resolveEffectiveParagraphSpacingTree(previousBlocks),
      previousMeasures: previousBlocks.map(fakeMeasureBlock),
      previousBlockWidths: widths,
      nextBlocks: resolveEffectiveParagraphSpacingTree(nextBlocks),
      nextBlockWidths: widths,
      dirtyRange: { from: 0, to: 10 },
      measureBlock: fakeMeasureBlock,
    });

    expect(result).toBeNull();
  });

  test("re-measures a block whose hidden content before it an edit reaches", () => {
    // A review view starts the second block after content it hides, such as
    // a paragraph it joins on: emptying that paragraph changes the second
    // block's runs though the edit falls outside its range.
    const [first, second] = makeParagraphBlocks([
      { text: "Opening." },
      { text: "Earlier words and the tail." },
    ]);
    if (!first || !second) throw new Error("Expected test blocks");
    const firstEnd = first.pmEnd ?? 0;
    const shift = (block: ParagraphBlock, by: number): ParagraphBlock => ({
      ...block,
      pmStart: (block.pmStart ?? 0) + by,
      pmEnd: (block.pmEnd ?? 0) + by,
      runs: block.runs.map((run) => ({
        ...run,
        pmStart: (run.pmStart ?? 0) + by,
        pmEnd: (run.pmEnd ?? 0) + by,
      })),
    });
    const previousBlocks = [first, shift(second, 20)];
    const nextBlocks: FlowBlock[] = [
      first,
      {
        ...shift(second, 20),
        runs: [{ kind: "text", text: "The tail.", pmStart: 32, pmEnd: 41 }],
      },
    ];
    const widths = [624, 624];

    const result = tryBuildIncrementalMeasures({
      previousBlocks: resolveEffectiveParagraphSpacingTree(previousBlocks),
      previousMeasures: previousBlocks.map(fakeMeasureBlock),
      previousBlockWidths: widths,
      nextBlocks: resolveEffectiveParagraphSpacingTree(nextBlocks),
      nextBlockWidths: widths,
      dirtyRange: { from: firstEnd - 1, to: firstEnd + 5 },
      measureBlock: fakeMeasureBlock,
    });

    expect(result?.measuredBlockIndexes).toEqual([0, 1]);
    expect(result?.measures).toEqual(nextBlocks.map(fakeMeasureBlock));
  });
});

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
    totalHeight: lineCount * 16,
  };
}

test("replacing a nonlocal block cannot reuse its neighbour's previous measure", () => {
  const plain = makeParagraphBlocks([{ text: "a" }, { text: "b" }]);
  const [first, second] = plain;
  if (!first || !second) return panic("Missing paragraph");
  const records: FlowBlock[] = [
    { ...first, attrs: { listMarker: "1." } },
    { ...first, runs: [{ kind: "field", fieldType: "PAGE", fallback: "1" }] },
    { ...first, runs: [{ kind: "text", text: "1", footnoteRefId: 1 }] },
    { kind: "table", id: first.id, rows: [], pmStart: 0, pmEnd: 3 },
  ];
  for (const record of records) {
    const prior: Measure =
      record.kind === "table"
        ? {
            kind: "table",
            columnWidths: [],
            rows: [],
            totalWidth: 0,
            totalHeight: 0,
          }
        : fakeMeasureBlock(record);
    expect(
      tryBuildIncrementalMeasures({
        previousBlocks: resolveEffectiveParagraphSpacingTree([record, second]),
        previousMeasures: [prior, fakeMeasureBlock(second)],
        previousBlockWidths: [624, 624],
        nextBlocks: resolveEffectiveParagraphSpacingTree(plain),
        nextBlockWidths: [624, 624],
        dirtyRange: { from: 1, to: 2 },
        measureBlock: fakeMeasureBlock,
      }),
    ).toBeNull();
  }
});
