import type { ResolvedFlowBlock } from "../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
  Measure,
  ParagraphBlock,
} from "../layout-engine/types";

export type DirtyRange = {
  from: number;
  to: number;
};

export type IncrementalMeasureInput = {
  previousBlocks: ResolvedFlowBlock[];
  previousMeasures: Measure[];
  previousBlockWidths: number[];
  nextBlocks: ResolvedFlowBlock[];
  nextBlockWidths: number[];
  dirtyRange: DirtyRange;
  measureBlock: (
    block: ResolvedFlowBlock,
    blockWidth: number,
    blockIndex: number,
  ) => Measure;
};

export type IncrementalMeasureResult = {
  measures: Measure[];
  measuredBlockIndexes: number[];
};

export function findDirtyBlockIndexes(
  blocks: FlowBlock[],
  dirtyRange: DirtyRange,
): number[] {
  const indexes: number[] = [];
  const dirtyFrom = Math.min(dirtyRange.from, dirtyRange.to);
  const dirtyTo = Math.max(dirtyRange.from, dirtyRange.to);
  let previousEnd: number | undefined;
  let index = 0;
  for (const block of blocks) {
    // A section marker sets geometry but occupies no text. Keep its array
    // slot and decline edits touching the end of its carrier paragraph.
    if (block.kind === "sectionBreak") {
      if (
        previousEnd === undefined ||
        (dirtyFrom <= previousEnd && previousEnd <= dirtyTo)
      )
        return [];
      index += 1;
      continue;
    }
    const start = "pmStart" in block ? block.pmStart : undefined;
    const end = "pmEnd" in block ? block.pmEnd : undefined;
    if (start === undefined || end === undefined) return [];

    // A review view may hide a joined paragraph between visible blocks.
    // An edit inside that open gap affects both neighbors, but a block
    // touching two dirty gaps must still be measured only once.
    const gap =
      previousEnd !== undefined && dirtyFrom < start && dirtyTo > previousEnd;
    if (gap && indexes.at(-1) !== index - 1) indexes.push(index - 1);
    if (gap || rangesTouch(start, end, dirtyFrom, dirtyTo)) indexes.push(index);
    previousEnd = end;
    index += 1;
  }
  return indexes;
}

export function tryBuildIncrementalMeasures({
  previousBlocks,
  previousMeasures,
  previousBlockWidths,
  nextBlocks,
  nextBlockWidths,
  dirtyRange,
  measureBlock,
}: IncrementalMeasureInput): IncrementalMeasureResult | null {
  if (
    previousBlocks.length !== nextBlocks.length ||
    previousMeasures.length !== nextBlocks.length ||
    previousBlockWidths.length !== nextBlockWidths.length
  ) {
    return null;
  }

  for (let i = 0; i < nextBlockWidths.length; i += 1) {
    if (previousBlockWidths[i] !== nextBlockWidths[i]) {
      return null;
    }
  }

  // A removed float can still shape the cached lines of its neighbours.
  if (
    !nextBlocks.every(isIncrementalMeasureEligibleBlock) ||
    !previousBlocks.every(isIncrementalMeasureEligibleBlock)
  ) {
    return null;
  }

  const editedBlockIndexes = findDirtyBlockIndexes(nextBlocks, dirtyRange);
  if (editedBlockIndexes.length === 0) {
    return null;
  }
  const dirtyBlockIndexes = withRespacedNeighbours({
    edited: editedBlockIndexes,
    previousBlocks,
    nextBlocks,
  });

  const measures = previousMeasures.slice();
  for (const blockIndex of dirtyBlockIndexes) {
    const block = nextBlocks[blockIndex];
    const blockWidth = nextBlockWidths[blockIndex];
    if (!block || blockWidth === undefined) {
      return null;
    }
    measures[blockIndex] = measureBlock(block, blockWidth, blockIndex);
  }

  return {
    measures,
    measuredBlockIndexes: dirtyBlockIndexes,
  };
}

type RespacedNeighboursInput = {
  edited: number[];
  previousBlocks: readonly ResolvedFlowBlock[];
  nextBlocks: readonly ResolvedFlowBlock[];
};

/**
 * The edited blocks and each neighbour whose resolved spacing the edit
 * changed. A block's spacing resolves against the blocks either side of it
 * alone, so only the neighbours of an edited block can change unedited.
 */
function withRespacedNeighbours({
  edited,
  previousBlocks,
  nextBlocks,
}: RespacedNeighboursInput): number[] {
  const dirty = new Set(edited);
  for (const index of edited) {
    for (const neighbour of [index - 1, index + 1]) {
      if (
        !dirty.has(neighbour) &&
        spacingDiffers(previousBlocks[neighbour], nextBlocks[neighbour])
      ) {
        dirty.add(neighbour);
      }
    }
  }
  return [...dirty].sort((left, right) => left - right);
}

const spacingDiffers = (
  previous: FlowBlock | undefined,
  next: FlowBlock | undefined,
): boolean => {
  if (previous?.kind !== "paragraph" || next?.kind !== "paragraph") {
    return previous?.kind !== next?.kind;
  }
  const before = previous.attrs?.spacing;
  const after = next.attrs?.spacing;
  return before?.before !== after?.before || before?.after !== after?.after;
};

function rangesTouch(
  blockStart: number,
  blockEnd: number,
  dirtyFrom: number,
  dirtyTo: number,
): boolean {
  if (dirtyFrom === dirtyTo) {
    return dirtyFrom >= blockStart && dirtyFrom <= blockEnd;
  }
  return dirtyFrom <= blockEnd && dirtyTo >= blockStart;
}

function isIncrementalMeasureEligibleBlock(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }

  const paragraph: ParagraphBlock = block;
  // A list marker's text depends on the items before it, which an edit
  // anywhere above can renumber.
  if (paragraph.attrs?.listMarker || paragraph.attrs?.borders) {
    return false;
  }

  return paragraph.runs.every((run) => {
    if (run.kind === "field" || run.kind === "image") {
      return false;
    }
    return !(
      "footnoteRefId" in run ||
      "endnoteRefId" in run ||
      "isInsertion" in run ||
      "isDeletion" in run ||
      "changeRevisionId" in run
    );
  });
}
