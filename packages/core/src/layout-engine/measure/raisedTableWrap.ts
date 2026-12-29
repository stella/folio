import { measuredLineRangeHeight } from "../lineFlow";
import type { FlowBlock, Layout, Measure, ParagraphMeasure } from "../types";
import {
  type FacingTableOffsets,
  hasRaisedTableWrap,
  isFacingTable,
  resolveFloatingTableWrapMargins,
} from "./floatingTablePosition";
import {
  isUndecoratedParagraphMark,
  type MeasureBlocksOptions,
} from "./measureBlocks";
import { MIN_WRAP_SEGMENT_WIDTH } from "./measureParagraph";
import type { FloatingImageZone } from "./measureParagraph";
import {
  collectTablePlacements,
  isPageAnchoredTable,
  sameTablePlacements,
  tableAnchorsAgree,
  type TablePlacements,
} from "./pageAnchoredTable";
import { settleTablePageEnds } from "./tablePageEnds";
import { settleTextBoxClearance } from "./textBoxClearancePages";

export type RaisedTableWrapInputs = ReadonlyMap<
  FlowBlock["id"],
  readonly FloatingImageZone[]
>;

const MAX_PLACEMENT_PASSES = 4;
const MAX_PAGE_OVERLAP_COMPARISONS = 16_384;
const settledParagraphs = new WeakSet<ParagraphMeasure>();

export const hasSettledRaisedTableWrap = (measure: ParagraphMeasure): boolean =>
  settledParagraphs.has(measure);

const collectInputs = (
  layout: Layout,
  entries: ReadonlyMap<FlowBlock["id"], { block: FlowBlock; measure: Measure }>,
): RaisedTableWrapInputs | undefined => {
  const inputs = new Map<FlowBlock["id"], FloatingImageZone[]>();
  for (const page of layout.pages) {
    const earlierParagraphs = [];
    let remainingComparisons = MAX_PAGE_OVERLAP_COMPARISONS;
    for (const fragment of page.fragments) {
      if (fragment.kind === "paragraph") {
        const entry = entries.get(fragment.blockId);
        if (
          fragment.height > 0 &&
          entry?.measure.kind === "paragraph" &&
          !isUndecoratedParagraphMark(entry.block)
        ) {
          earlierParagraphs.push({
            paragraph: fragment,
            measure: entry.measure,
          });
        }
        continue;
      }
      if (fragment.kind !== "table" || !fragment.isFloating) continue;
      const source = entries.get(fragment.blockId)?.block;
      if (source?.kind !== "table" || !hasRaisedTableWrap(source)) continue;
      const floating = source.floating;
      const left = fragment.x - (floating?.leftFromText ?? 12);
      const right =
        fragment.x + fragment.width + (floating?.rightFromText ?? 12);
      const top = fragment.y - (floating?.topFromText ?? 0);
      const bottom =
        fragment.y + fragment.height + (floating?.bottomFromText ?? 0);
      remainingComparisons -= earlierParagraphs.length;
      if (remainingComparisons < 0) return undefined;
      for (const { paragraph, measure } of earlierParagraphs) {
        const paragraphBottom = paragraph.y + paragraph.height;
        const paragraphRight = paragraph.x + paragraph.width;
        if (
          paragraphBottom <= top ||
          paragraph.y >= bottom ||
          paragraphRight <= left ||
          paragraph.x >= right
        ) {
          continue;
        }
        const { leftMargin, rightMargin } = resolveFloatingTableWrapMargins({
          exclusionLeft: left - paragraph.x,
          exclusionRight: right - paragraph.x,
          frameWidth: paragraph.width,
        });
        if (
          paragraph.width - leftMargin - rightMargin <
          MIN_WRAP_SEGMENT_WIDTH
        ) {
          continue;
        }
        const paragraphStart =
          paragraph.y -
          measuredLineRangeHeight(measure.lines, 0, paragraph.fromLine);
        const zones = inputs.get(paragraph.blockId) ?? [];
        zones.push({
          source: "floatingTable",
          leftMargin,
          rightMargin,
          topY: Math.max(top, paragraph.y) - paragraphStart,
          bottomY: Math.min(bottom, paragraphBottom) - paragraphStart,
        });
        inputs.set(paragraph.blockId, zones);
      }
    }
  }
  return inputs;
};

const sameInputs = (
  before: RaisedTableWrapInputs,
  after: RaisedTableWrapInputs,
) =>
  before.size === after.size &&
  [...before].every(([id, zones]) => {
    const next = after.get(id);
    return (
      next !== undefined &&
      zones.length === next.length &&
      zones.every((zone, index) => {
        const candidate = next[index];
        return (
          candidate !== undefined &&
          zone.topY === candidate.topY &&
          zone.bottomY === candidate.bottomY &&
          zone.leftMargin === candidate.leftMargin &&
          zone.rightMargin === candidate.rightMargin
        );
      })
    );
  });

const sameNumbers = (
  before: ReadonlyMap<FlowBlock["id"], number>,
  after: ReadonlyMap<FlowBlock["id"], number>,
): boolean =>
  before.size === after.size &&
  [...before].every(([id, value]) => after.get(id) === value);

type TableWrapInputs = {
  raisedTableWrap: RaisedTableWrapInputs;
  tablePlacements: TablePlacements;
  facingTableOffsets: FacingTableOffsets;
};

type SettleTableWrapOptions = {
  blocks: readonly FlowBlock[];
  measures: Measure[];
  layout: (measures: Measure[]) => Layout;
  measure: (inputs: TableWrapInputs) => Measure[];
};

const collectFacingTableOffsets = (
  layout: Layout,
  facingTableIds: ReadonlySet<FlowBlock["id"]>,
): FacingTableOffsets => {
  const offsets = new Map<FlowBlock["id"], number>();
  for (const page of layout.pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind === "table" && facingTableIds.has(fragment.blockId)) {
        // Measurement uses authored margins. The offset from the physical
        // margin keeps wrapping aligned when the margins swap.
        offsets.set(fragment.blockId, fragment.x - page.margins.left);
      }
    }
  }
  return offsets;
};

function settleTableWrap({
  blocks,
  measures,
  layout,
  measure,
}: SettleTableWrapOptions) {
  const original = { measures, layout: layout(measures) };
  const raised = blocks.some(hasRaisedTableWrap);
  const facingTableIds = new Set(
    blocks.filter(isFacingTable).map(({ id }) => id),
  );
  const pageAnchored = blocks.some(isPageAnchoredTable);
  if (!raised && !pageAnchored && facingTableIds.size === 0) return original;

  const collect = (current: typeof original): TableWrapInputs | undefined => {
    const facingTableOffsets =
      facingTableIds.size > 0
        ? collectFacingTableOffsets(current.layout, facingTableIds)
        : new Map<FlowBlock["id"], number>();
    const tablePlacements: TablePlacements = pageAnchored
      ? collectTablePlacements(current.layout)
      : new Map();
    if (!raised) {
      return {
        facingTableOffsets,
        tablePlacements,
        raisedTableWrap: new Map(),
      };
    }
    const entries = new Map<
      FlowBlock["id"],
      { block: FlowBlock; measure: Measure }
    >();
    blocks.forEach((block, index) => {
      const blockMeasure = current.measures[index];
      if (blockMeasure !== undefined) {
        entries.set(block.id, { block, measure: blockMeasure });
      }
    });
    const raisedTableWrap = collectInputs(current.layout, entries);
    return raisedTableWrap === undefined
      ? undefined
      : { raisedTableWrap, facingTableOffsets, tablePlacements };
  };

  const anchorsAgree = (
    { measures: measured }: typeof original,
    { tablePlacements }: TableWrapInputs,
  ): boolean =>
    tableAnchorsAgree({
      blocks,
      measures: measured,
      placements: tablePlacements,
    });

  let inputs = collect(original);
  const onlyAnchors = !raised && facingTableIds.size === 0;
  if (onlyAnchors && inputs !== undefined && anchorsAgree(original, inputs)) {
    return original;
  }
  let latest = original;
  for (
    let pass = 0;
    pass < MAX_PLACEMENT_PASSES &&
    inputs !== undefined &&
    (inputs.raisedTableWrap.size > 0 ||
      inputs.facingTableOffsets.size > 0 ||
      inputs.tablePlacements.size > 0);
    pass += 1
  ) {
    const measured = measure(inputs);
    const current = { measures: measured, layout: layout(measured) };
    const nextInputs = collect(current);
    if (nextInputs === undefined) return original;
    if (
      sameInputs(inputs.raisedTableWrap, nextInputs.raisedTableWrap) &&
      sameNumbers(inputs.facingTableOffsets, nextInputs.facingTableOffsets) &&
      sameTablePlacements(inputs.tablePlacements, nextInputs.tablePlacements) &&
      anchorsAgree(current, nextInputs)
    ) {
      for (const [index, block] of blocks.entries()) {
        const paragraph = measured[index];
        if (
          inputs.raisedTableWrap.has(block.id) &&
          paragraph?.kind === "paragraph"
        ) {
          settledParagraphs.add(paragraph);
        }
      }
      return current;
    }
    inputs = nextInputs;
    latest = current;
  }
  // Each pass settles the held tables of at least one more page, and every pass
  // is a matched pair: the last one is right for more tables than the first.
  if (onlyAnchors) return latest;

  // An exclusion can move its own anchor to a different page. If no stable
  // arrangement is found, keep the original matched layout and measures.
  return original;
}

export type FloatingWrapInputs = Pick<
  MeasureBlocksOptions,
  | "raisedTableWrap"
  | "textBoxClearancePageStarts"
  | "facingTableOffsets"
  | "tablePlacements"
  | "tablePageEnds"
>;

type SettleBodyFloatingWrapOptions = Omit<SettleTableWrapOptions, "measure"> & {
  measure: (inputs: FloatingWrapInputs) => Measure[];
};

export function settleBodyFloatingWrap({
  blocks,
  measures,
  layout,
  measure,
}: SettleBodyFloatingWrapOptions) {
  return settleTextBoxClearance({
    blocks,
    settle: (pageStarts) => {
      return settleTablePageEnds({
        blocks,
        settle: (tablePageEnds) => {
          const inputs = {
            ...(pageStarts === undefined
              ? {}
              : { textBoxClearancePageStarts: pageStarts }),
            ...(tablePageEnds === undefined ? {} : { tablePageEnds }),
          };
          return settleTableWrap({
            blocks,
            measures:
              pageStarts === undefined && tablePageEnds === undefined
                ? measures
                : measure(inputs),
            layout,
            measure: (wrap) => measure({ ...inputs, ...wrap }),
          });
        },
      });
    },
  });
}
