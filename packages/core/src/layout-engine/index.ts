/**
 * Layout Engine - Main Entry Point
 *
 * Converts blocks + measures into positioned fragments on pages.
 */

import { layoutResolvedDocument } from "./layoutResolvedDocument";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type { FlowBlock, Layout, LayoutOptions, Measure } from "./types";

export * from "./types";
export { createPaginator } from "./paginator";
export type { PageState, PaginatorOptions, Paginator } from "./paginator";
export {
  computeKeepNextChains,
  planKeepNextGroup,
  hasKeepLines,
  hasPageBreakBefore,
} from "./keep-together";
export type {
  KeepNextChain,
  KeepNextGroupInput,
  KeepNextGroupPlan,
} from "./keep-together";
export { resolveSectionHeaderFooterRefs } from "./headerFooterRefs";
export {
  scheduleSectionBreak,
  applyPendingToActive,
  createInitialSectionState,
  getEffectiveMargins,
  getEffectivePageSize,
  getEffectiveColumns,
} from "./section-breaks";
export type { SectionState, BreakDecision } from "./section-breaks";
export {
  assertExhaustiveFlowBlock,
  findPageIndexContainingPmPos,
} from "./pmPageIndex";
export { collectSectionConfigs } from "./sectionLayout";
export type { SectionLayoutConfig } from "./sectionLayout";
export { getHeaderRowsHeight } from "./tableLayout";

/**
 * Layout a document: convert blocks + measures into pages with positioned
 * fragments. The blocks' paragraph spacing is resolved here, once, as the
 * measures must have measured it.
 */
export function layoutDocument(
  blocks: FlowBlock[],
  measures: Measure[],
  options: LayoutOptions,
): Layout {
  return layoutResolvedDocument(
    resolveEffectiveParagraphSpacingTree(blocks),
    measures,
    options,
  );
}
