/**
 * Where the flow stood when a page-anchored floating table was placed.
 *
 * Measuring runs before pagination and cannot see a page filling up, so its own
 * page cursor is only right until the first page the text overflows. A table
 * held to the page needs the real cursor: without it the blocks below cannot
 * tell whether they reach the table.
 */

import type { FlowBlock, Layout, Measure, TableFragment } from "../types";

/** Page Y of the flow cursor at each page-anchored table. */
export type TableAnchorPageYs = ReadonlyMap<FlowBlock["id"], number>;

const anchorPageYs = new WeakMap<TableFragment, number>();
const assumedAnchorPageYs = new WeakMap<Measure, number>();

/** Measured line heights and placed ones differ by rounding only. */
const ANCHOR_TOLERANCE_PX = 0.5;

export const isPageAnchoredTable = (block: FlowBlock): boolean =>
  block.kind === "table" &&
  block.floating !== undefined &&
  block.floating.vertAnchor !== "text" &&
  (block.floating.tblpY !== undefined ||
    block.floating.tblpYSpec !== undefined);

export const recordTableAnchorPageY = (
  fragment: TableFragment,
  pageY: number,
): void => {
  anchorPageYs.set(fragment, pageY);
};

/** The page Y a table was measured at, before any page was laid out. */
export const recordAssumedTableAnchorPageY = (
  measure: Measure,
  pageY: number,
): void => {
  assumedAnchorPageYs.set(measure, pageY);
};

type TableAnchorsAgreeOptions = {
  blocks: readonly FlowBlock[];
  measures: readonly Measure[];
  anchorPageYs: TableAnchorPageYs;
};

/** Whether every table was placed where the blocks below it were measured for. */
export const tableAnchorsAgree = ({
  blocks,
  measures,
  anchorPageYs: placed,
}: TableAnchorsAgreeOptions): boolean =>
  blocks.every((block, index) => {
    const pageY = placed.get(block.id);
    if (pageY === undefined) return true;
    const measure = measures[index];
    const assumed =
      measure === undefined ? undefined : assumedAnchorPageYs.get(measure);
    return (
      assumed !== undefined && Math.abs(assumed - pageY) <= ANCHOR_TOLERANCE_PX
    );
  });

export const collectTableAnchorPageYs = (layout: Layout): TableAnchorPageYs => {
  const found = new Map<FlowBlock["id"], number>();
  for (const page of layout.pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "table") continue;
      const pageY = anchorPageYs.get(fragment);
      if (pageY !== undefined) found.set(fragment.blockId, pageY);
    }
  }
  return found;
};
