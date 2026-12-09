import type { FlowBlock, Layout, Measure, ParagraphMeasure } from "../types";

type BlockId = FlowBlock["id"];
export type TextBoxClearancePageStarts = ReadonlyMap<
  BlockId,
  readonly BlockId[]
>;

const clearanceSources = new WeakMap<ParagraphMeasure, readonly BlockId[]>();
const pageStartSources = new WeakMap<ParagraphMeasure, readonly BlockId[]>();

export function recordTextBoxClearance(
  measure: ParagraphMeasure,
  textBoxIds: readonly BlockId[],
): void {
  clearanceSources.set(measure, textBoxIds);
}

export function markTextBoxClearancePageStart(
  measure: ParagraphMeasure,
  sources: readonly BlockId[],
): ParagraphMeasure {
  const pageStart = { ...measure };
  pageStartSources.set(pageStart, sources);
  return pageStart;
}

export const textBoxClearancePageSources = (measure: Measure) =>
  measure.kind === "paragraph" ? pageStartSources.get(measure) : undefined;

type FloatingWrapResult = { measures: Measure[]; layout: Layout };

type SettleTextBoxClearanceOptions = {
  blocks: readonly FlowBlock[];
  settle: (pageStarts?: TextBoxClearancePageStarts) => FloatingWrapResult;
};

/** Re-measure page openings without clearance from a box on a previous page. */
export function settleTextBoxClearance({
  blocks,
  settle,
}: SettleTextBoxClearanceOptions): FloatingWrapResult {
  const original = settle();
  const sourcesByParagraph = new Map<BlockId, readonly BlockId[]>();
  for (const [index, measure] of original.measures.entries()) {
    if (measure.kind !== "paragraph") continue;
    const sources = clearanceSources.get(measure);
    const block = blocks.at(index);
    if (sources && block) sourcesByParagraph.set(block.id, sources);
  }
  if (sourcesByParagraph.size === 0) return original;

  const boxPages = new Map<BlockId, number>();
  const clearedPageStarts = new Map<BlockId, readonly BlockId[]>();
  for (const page of original.layout.pages) {
    const opening = page.fragments.find(
      (fragment) =>
        fragment.kind !== "paragraph" ||
        fragment.paginationRole !== "empty-carrier",
    );
    if (opening?.kind === "paragraph" && opening.fromLine === 0) {
      const sources = sourcesByParagraph.get(opening.blockId);
      if (
        sources?.every((id) => {
          const boxPage = boxPages.get(id);
          return boxPage !== undefined && boxPage < page.number;
        })
      ) {
        clearedPageStarts.set(opening.blockId, sources);
        for (const id of sources) boxPages.delete(id);
      }
    }
    for (const fragment of page.fragments) {
      if (fragment.kind === "textBox") {
        boxPages.set(fragment.blockId, page.number);
      }
    }
  }
  return clearedPageStarts.size === 0 ? original : settle(clearedPageStarts);
}
