/**
 * Where the flow stood when a page-anchored floating table was placed.
 *
 * Measuring runs before pagination and cannot see a page filling up, so its own
 * page cursor is only right until the first page the text overflows. A table
 * held to the page needs the real cursor: without it the blocks below cannot
 * tell whether they reach the table.
 */

import type { FlowBlock, Layout, TableFragment } from "../types";

/** Page Y of the flow cursor at each page-anchored table. */
export type TableAnchorPageYs = ReadonlyMap<FlowBlock["id"], number>;

const anchorPageYs = new WeakMap<TableFragment, number>();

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
