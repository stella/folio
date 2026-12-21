import type { Node as PMNode } from "prosemirror-model";

import {
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
} from "@stll/docx-core/model";

import {
  expectTableCellAttrs,
  expectTableRowAttrs,
} from "../../prosemirror/attrs";
import { rowGridOmissions } from "../../prosemirror/rowGridOmissions";

/**
 * Resolve absolute cell preferences for an unbounded fixed-layout grid (§17.4.53).
 *
 * A cell that continues a vertical merge from the row above states no
 * preference: its w:tcW is often left from before the merge. A w:vMerge
 * continuation with no merge above it is a cell of its own.
 */
export const fixedTableColumnWidths = (
  table: PMNode,
  grid: readonly number[],
): readonly number[] => {
  const preferred = new Map<number, number>();
  // Per column, the row its vertical merge has reached (exclusive).
  const mergedUntil = new Map<number, number>();
  for (let rowIndex = 0; rowIndex < table.childCount; rowIndex++) {
    const row = table.child(rowIndex);
    const rowAttrs = expectTableRowAttrs(row);
    // A structural revision may supply grid columns absent from a reviewed view.
    if (rowAttrs.trIns || rowAttrs.trDel || rowAttrs.hidden) {
      return grid;
    }
    let column = rowGridOmissions(row, 0).gridBefore;
    for (let cellIndex = 0; cellIndex < row.childCount; cellIndex++) {
      const attrs = expectTableCellAttrs(row.child(cellIndex));
      if (attrs._omittedGridSlot) {
        continue;
      }
      if (attrs.colspan !== 1) {
        return grid;
      }
      // A cell spanning rows leaves no node in the rows it covers.
      while ((mergedUntil.get(column) ?? 0) > rowIndex) {
        column++;
      }
      const merge = tableCellVerticalMerge(attrs._originalFormatting?.vMerge);
      const continues =
        merge === TABLE_CELL_VERTICAL_MERGES.CONTINUE &&
        mergedUntil.get(column) === rowIndex;
      if (!continues) {
        const width = attrs._authoredWidth;
        if (
          !width ||
          width.type !== "dxa" ||
          !Number.isFinite(width.value) ||
          width.value <= 0
        ) {
          return grid;
        }
        if (column < grid.length) {
          preferred.set(
            column,
            Math.max(preferred.get(column) ?? 0, width.value),
          );
        }
      }
      if (merge !== TABLE_CELL_VERTICAL_MERGES.NONE || attrs.rowspan > 1) {
        mergedUntil.set(column, rowIndex + attrs.rowspan);
      }
      column++;
    }
  }
  return grid.map((width, column) => preferred.get(column) ?? width);
};
