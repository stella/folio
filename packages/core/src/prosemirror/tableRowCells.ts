import type { Node as PMNode } from "prosemirror-model";

/** A cell merged down over the rows below it. */
export type VerticalMerge = {
  node: PMNode;
  colspan: number;
  /** How many rows below the cell's own the merge covers. */
  rows: number;
};

/**
 * One position of a table row. A row node leaves out the cells that continue
 * a vertical merge from a row above, and holds a filler for the grid columns
 * the source row omits.
 */
export type TableRowCell =
  | { type: "own"; node: PMNode }
  /** `index` counts the merge's continuations in the rows above. */
  | { type: "continued"; merge: VerticalMerge; index: number }
  | { type: "omitted"; node: PMNode };

const spanOf = (node: PMNode, attr: "colspan" | "rowspan"): number => {
  const span: unknown = node.attrs[attr];
  return typeof span === "number" && Number.isSafeInteger(span) && span > 1
    ? span
    : 1;
};

const rowCellsCache = new WeakMap<
  PMNode,
  readonly (readonly TableRowCell[])[]
>();

/**
 * The cells of each row of `table`, in order, the continued ones included.
 * Every index among a row's cells (a bookmark's, a move or comment range's)
 * counts the `own` and `continued` ones. Nodes are immutable, so a table is
 * walked once.
 */
export const tableRowCells = (
  table: PMNode,
): readonly (readonly TableRowCell[])[] => {
  const cached = rowCellsCache.get(table);
  if (cached) return cached;
  const openMerges = new Map<number, { merge: VerticalMerge; next: number }>();
  const rows = table.children.map((row) => {
    const cells: TableRowCell[] = [];
    let column = 0;
    const continueMerges = (): void => {
      let open = openMerges.get(column);
      while (open) {
        const { merge, next } = open;
        cells.push({ type: "continued", merge, index: next });
        open.next += 1;
        if (open.next >= merge.rows) openMerges.delete(column);
        column += merge.colspan;
        open = openMerges.get(column);
      }
    };
    for (const node of row.children) {
      const colspan = spanOf(node, "colspan");
      continueMerges();
      const omittedSlot: unknown = node.attrs["_omittedGridSlot"];
      if (omittedSlot === "before" || omittedSlot === "after") {
        cells.push({ type: "omitted", node });
      } else {
        cells.push({ type: "own", node });
        const below = spanOf(node, "rowspan") - 1;
        if (below > 0)
          openMerges.set(column, {
            merge: { node, colspan, rows: below },
            next: 0,
          });
      }
      column += colspan;
    }
    continueMerges();
    return cells;
  });
  rowCellsCache.set(table, rows);
  return rows;
};
