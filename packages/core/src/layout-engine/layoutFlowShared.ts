/**
 * Shared by the document, paragraph, and table layout passes: the rendered-break
 * reflow tolerance and footnote reserve growth on the current page.
 */

import type { FootnoteReserve } from "./paginator";

export const RENDERED_BREAK_REFLOW_TOLERANCE_LINES = 3;

/**
 * How much the page's note area grows when `additionalDemandHeight` of notes
 * joins it. The page's first note opens the area with its separator band
 * (§17.11.23), as `addFootnoteHeight` reserves it, so a body line priced here
 * keeps its whole box above the separator too.
 */
export function projectedFootnoteReserveGrowth(
  state: FootnoteReserve,
  additionalDemandHeight: number,
  separatorHeight: number,
): number {
  const separator =
    additionalDemandHeight > 0 && state.footnoteDemandHeight === 0
      ? separatorHeight
      : 0;
  const projectedDemand =
    state.footnoteDemandHeight + additionalDemandHeight + separator;
  return (
    Math.max(state.footnoteHeightFloor, projectedDemand) - state.footnoteHeight
  );
}
