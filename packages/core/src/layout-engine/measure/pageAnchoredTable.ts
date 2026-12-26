/**
 * Where a provisional layout placed each floating table.
 *
 * Measuring runs before pagination and cannot see a page filling up, so its own
 * page cursor is only right until the first page the text overflows. A table
 * held to the page needs the real cursor: without it the blocks below cannot
 * tell whether they reach the table, or which earlier tables share its page.
 */

import type { FlowBlock, Layout, Measure, TableFragment } from "../types";

type RecordedPlacement = {
  column: number;
  /** Page Y of the flow cursor at a table held to its page. */
  flowPageY: number | undefined;
};

type TablePlacement = RecordedPlacement & {
  page: number;
  /** Page Y of the table's own top. */
  pageY: number;
};

export type TablePlacements = ReadonlyMap<FlowBlock["id"], TablePlacement>;

const recordedPlacements = new WeakMap<TableFragment, RecordedPlacement>();
const assumedAnchorPageYs = new WeakMap<Measure, number>();

/** Measured line heights and placed ones differ by rounding only. */
const ANCHOR_TOLERANCE_PX = 0.5;

export const isPageAnchoredTable = (block: FlowBlock): boolean =>
  block.kind === "table" &&
  block.floating !== undefined &&
  block.floating.vertAnchor !== "text" &&
  (block.floating.tblpY !== undefined ||
    block.floating.tblpYSpec !== undefined);

export const recordTablePlacement = (
  fragment: TableFragment,
  placement: RecordedPlacement,
): void => {
  recordedPlacements.set(fragment, placement);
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
  placements: TablePlacements;
};

/** Whether every table was placed where the blocks below it were measured for. */
export const tableAnchorsAgree = ({
  blocks,
  measures,
  placements,
}: TableAnchorsAgreeOptions): boolean =>
  blocks.every((block, index) => {
    const pageY = placements.get(block.id)?.flowPageY;
    if (pageY === undefined) return true;
    const measure = measures[index];
    const assumed =
      measure === undefined ? undefined : assumedAnchorPageYs.get(measure);
    return (
      assumed !== undefined && Math.abs(assumed - pageY) <= ANCHOR_TOLERANCE_PX
    );
  });

/** Whether two layouts put every floating table in the same place. */
export const sameTablePlacements = (
  before: TablePlacements,
  after: TablePlacements,
): boolean =>
  before.size === after.size &&
  [...before].every(([id, { page, column, pageY }]) => {
    const next = after.get(id);
    return (
      next?.page === page &&
      next.column === column &&
      Math.abs(next.pageY - pageY) <= ANCHOR_TOLERANCE_PX
    );
  });

export const collectTablePlacements = (layout: Layout): TablePlacements => {
  const found = new Map<FlowBlock["id"], TablePlacement>();
  for (const [page, { fragments }] of layout.pages.entries()) {
    for (const fragment of fragments) {
      if (fragment.kind !== "table") continue;
      const recorded = recordedPlacements.get(fragment);
      if (recorded !== undefined) {
        found.set(fragment.blockId, { ...recorded, page, pageY: fragment.y });
      }
    }
  }
  return found;
};
