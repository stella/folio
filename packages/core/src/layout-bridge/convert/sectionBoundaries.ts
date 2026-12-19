/**
 * Section boundary handling for the flow block list: section start types,
 * trailing page breaks before continuous sections, and section document grids.
 */

import type { Node as PMNode } from "prosemirror-model";

import type { FlowBlock, SectionBreakBlock } from "../../layout-engine/types";
import { parseSectionBreakType } from "../../prosemirror/sectionCarrier";
import { twipsToPixels } from "./flowConversionShared";

export type SectionMark = {
  projection: "omitted" | "visible";
  after: number;
};

export function getLastMapKey<K, V>(map: ReadonlyMap<K, V>): K | undefined {
  let lastKey: K | undefined;
  for (const key of map.keys()) {
    lastKey = key;
  }
  return lastKey;
}

/**
 * Translate section-owned start modes into the boundary-owned values consumed
 * by the paginator. Each flow section break carries the properties for the
 * section it ends, so its start mode belongs on the preceding boundary.
 */
export function applySectionStartsToBoundaries(
  blocks: readonly FlowBlock[],
  finalSectionStart: NonNullable<SectionBreakBlock["type"]> | undefined,
  marks: ReadonlyMap<SectionBreakBlock["id"], SectionMark>,
): FlowBlock[] {
  const breakIndexes: number[] = [];
  for (let index = 0; index < blocks.length; index += 1) {
    if (blocks[index]?.kind === "sectionBreak") {
      breakIndexes.push(index);
    }
  }
  if (breakIndexes.length === 0) {
    return [...blocks];
  }

  const result = [...blocks];
  for (let index = 0; index < breakIndexes.length; index += 1) {
    const boundaryIndex = breakIndexes[index];
    if (boundaryIndex === undefined) {
      continue;
    }
    const boundary = blocks[boundaryIndex];
    if (boundary?.kind !== "sectionBreak") {
      continue;
    }
    const nextBoundaryIndex = breakIndexes[index + 1];
    const nextBoundary =
      nextBoundaryIndex === undefined ? undefined : blocks[nextBoundaryIndex];
    const nextStart =
      nextBoundary?.kind === "sectionBreak"
        ? nextBoundary.type
        : finalSectionStart;
    const translated = { ...boundary };
    if (nextStart === undefined) {
      delete translated.type;
    } else {
      translated.type = nextStart;
    }
    result[boundaryIndex] = translated;
    if (nextStart === "continuous" || nextStart === "nextColumn") continue;

    // The gap collapses across a page-starting section. The outgoing
    // paragraph pays its share on the old page, even for an omitted mark.
    const after = marks.get(boundary.id)?.after ?? 0;
    const opening = blocks[boundaryIndex + 1];
    if (after <= 0 || opening?.kind !== "paragraph") continue;
    const before = opening.attrs?.spacing?.before;
    if (before === undefined || before <= 0) continue;
    result[boundaryIndex + 1] = {
      ...opening,
      attrs: {
        ...opening.attrs,
        spacing: {
          ...opening.attrs?.spacing,
          before: Math.max(0, before - after),
        },
      },
    };
  }
  return result;
}

/**
 * A trailing page break belongs to its section-ending paragraph. When the
 * paragraph mark stays on the current page, an immediately following
 * continuous section resumes there too. Accept both the legacy generated
 * carrier and the inline atom's one-token paragraph-mark fragment; neither is
 * a physical layout boundary.
 *
 * A break with an omitted mark ends at an empty w:sectPr paragraph
 * that projected no block, so a page break just before it ends an earlier
 * paragraph and still starts the next page.
 */
export function coalesceTrailingPageBreakBeforeContinuousSection(
  blocks: readonly FlowBlock[],
  splitPageBreakAndParagraphMark: boolean,
  marks: ReadonlyMap<SectionBreakBlock["id"], SectionMark>,
): FlowBlock[] {
  if (splitPageBreakAndParagraphMark) {
    return [...blocks];
  }

  const result: FlowBlock[] = [];
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];
    const carrier = blocks[index + 1];
    const section = blocks[index + 2];
    const isLegacyGeneratedCarrier =
      block?.kind === "pageBreak" &&
      carrier?.kind === "paragraph" &&
      carrier.runs.length === 0 &&
      block.pmStart !== undefined &&
      block.pmStart === carrier.pmStart &&
      carrier.pmStart === carrier.pmEnd;
    const isInlineParagraphMarkCarrier =
      block?.kind === "pageBreak" &&
      carrier?.kind === "paragraph" &&
      carrier.runs.length === 0 &&
      block.pmEnd !== undefined &&
      carrier.pmStart === block.pmEnd &&
      carrier.pmEnd === block.pmEnd + 1;
    const isUnresolvedInsertion =
      block?.kind === "pageBreak" && block.isInsertion === true;
    if (
      block?.kind === "pageBreak" &&
      !isUnresolvedInsertion &&
      carrier?.kind === "sectionBreak" &&
      carrier.type === "continuous" &&
      marks.get(carrier.id)?.projection !== "omitted"
    ) {
      continue;
    }
    if (
      block?.kind === "pageBreak" &&
      !isUnresolvedInsertion &&
      (isLegacyGeneratedCarrier || isInlineParagraphMarkCarrier) &&
      section?.kind === "sectionBreak" &&
      section.type === "continuous" &&
      marks.get(section.id)?.projection !== "omitted"
    ) {
      index += 1;
      continue;
    }
    if (block) {
      result.push(block);
    }
  }
  return result;
}

/**
 * The last section's start mode, off a document attribute the schema types as
 * `any`. `parseSectionBreakType` owns the enumeration, so a member added to
 * `ST_SectionMark` reaches the paginator instead of being dropped here.
 */
export function readFinalSectionStart(
  doc: PMNode,
): NonNullable<SectionBreakBlock["type"]> | undefined {
  return parseSectionBreakType(doc.attrs["_finalSectionStart"]) ?? undefined;
}

type SectionDocumentGridOptions = {
  finalLinePitchTwips: number | undefined;
  tableCellLinePitch: "sectionGrid" | undefined;
};

type GriddedBlock = {
  readonly linePitch: number;
  readonly tableCellLinePitch: "sectionGrid" | undefined;
  readonly block: FlowBlock;
};

/**
 * Each block as last stamped with a line pitch. A block kept from an earlier
 * conversion is never written, so stamping it again gives the same block.
 */
const griddedBlocks = new WeakMap<FlowBlock, GriddedBlock>();

export function applySectionDocumentGrid(
  blocks: FlowBlock[],
  { finalLinePitchTwips, tableCellLinePitch }: SectionDocumentGridOptions,
): FlowBlock[] {
  const result = [...blocks];
  let sectionStart = 0;

  const stampSection = (
    end: number,
    linePitchTwips: number | undefined,
  ): void => {
    if (linePitchTwips === undefined || linePitchTwips <= 0) {
      return;
    }
    const linePitch = twipsToPixels(linePitchTwips);
    const stampBlock = (block: FlowBlock): FlowBlock => {
      const stamped = griddedBlocks.get(block);
      if (
        stamped !== undefined &&
        stamped.linePitch === linePitch &&
        stamped.tableCellLinePitch === tableCellLinePitch
      ) {
        return stamped.block;
      }
      const gridded = stampBlockWithoutMemo(block);
      griddedBlocks.set(block, {
        linePitch,
        tableCellLinePitch,
        block: gridded,
      });
      return gridded;
    };
    const stampBlockWithoutMemo = (block: FlowBlock): FlowBlock => {
      if (block.kind === "paragraph") {
        return {
          ...block,
          attrs: { ...block.attrs, documentGridLinePitch: linePitch },
        };
      }
      if (block.kind !== "table" || tableCellLinePitch !== "sectionGrid") {
        return block;
      }
      return {
        ...block,
        rows: block.rows.map((row) => ({
          ...row,
          cells: row.cells.map((cell) => ({
            ...cell,
            blocks: cell.blocks.map(stampBlock),
          })),
        })),
      };
    };
    for (let index = sectionStart; index < end; index += 1) {
      const block = result[index];
      if (!block) {
        continue;
      }
      result[index] = stampBlock(block);
    }
  };

  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];
    if (block?.kind !== "sectionBreak") {
      continue;
    }
    stampSection(index, block.documentGridLinePitchTwips);
    sectionStart = index + 1;
  }
  stampSection(blocks.length, finalLinePitchTwips);
  return result;
}
