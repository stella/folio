import type { Node as PMNode } from "prosemirror-model";
import { TableMap } from "prosemirror-tables";

export type TableRectangle = {
  left: number;
  top: number;
  right: number;
  bottom: number;
};

export const tableRectanglesEqual = (
  left: TableRectangle,
  right: TableRectangle,
): boolean =>
  left.left === right.left &&
  left.top === right.top &&
  left.right === right.right &&
  left.bottom === right.bottom;

export type TableBoundary = {
  before: number;
  after: number;
};

export type TableRowTarget = {
  table: PMNode;
  tableStart: number;
  tablePosition: number;
  rowIndex: number;
  rowPosition: number;
};

export type TableCellTarget = {
  tablePosition: number;
  cellPosition: number;
  cellEndPosition: number;
  leftColumnIndex: number;
  rightColumnIndex: number;
  topRowIndex: number;
  bottomRowIndex: number;
};

/**
 * The boundary a block-adjacent insertion escapes to: the outermost table the
 * anchor sits in, so the new block lands as a peer of that table at document
 * level.
 *
 * The nearest table is the wrong answer once tables nest. Escaping one level
 * out of a table inside a cell leaves the insertion in the enclosing cell,
 * which is still "inside a table" and is never what a block-level insertion
 * meant.
 */
export const findOutermostTableBoundary = (
  doc: PMNode,
  blockFrom: number,
): TableBoundary | null => {
  const resolved = doc.resolve(blockFrom);
  let boundary: TableBoundary | null = null;
  for (let depth = resolved.depth; depth > 0; depth--) {
    if (resolved.node(depth).type.name === "table") {
      boundary = {
        before: resolved.before(depth),
        after: resolved.after(depth),
      };
    }
  }
  return boundary;
};

export const findEnclosingTableRow = (
  doc: PMNode,
  blockFrom: number,
): TableRowTarget | null => {
  const resolved = doc.resolve(blockFrom);
  for (let rowDepth = resolved.depth; rowDepth > 0; rowDepth--) {
    if (resolved.node(rowDepth).type.spec["tableRole"] !== "row") {
      continue;
    }
    const tableDepth = rowDepth - 1;
    const table = resolved.node(tableDepth);
    if (table.type.spec["tableRole"] !== "table") {
      return null;
    }
    return {
      table,
      tableStart: resolved.start(tableDepth),
      tablePosition: resolved.before(tableDepth),
      rowIndex: resolved.index(tableDepth),
      rowPosition: resolved.before(rowDepth),
    };
  }
  return null;
};

export const findEnclosingTableCell = (
  doc: PMNode,
  blockFrom: number,
): TableCellTarget | null => {
  const resolved = doc.resolve(blockFrom);
  for (let cellDepth = resolved.depth; cellDepth > 0; cellDepth--) {
    const cell = resolved.node(cellDepth);
    const tableRole = cell.type.spec["tableRole"];
    if (tableRole !== "cell" && tableRole !== "header_cell") {
      continue;
    }
    const rowDepth = cellDepth - 1;
    const tableDepth = rowDepth - 1;
    if (tableDepth < 0) {
      return null;
    }
    if (
      resolved.node(rowDepth).type.spec["tableRole"] !== "row" ||
      resolved.node(tableDepth).type.spec["tableRole"] !== "table"
    ) {
      return null;
    }
    const table = resolved.node(tableDepth);
    const tableStart = resolved.start(tableDepth);
    const cellPosition = resolved.before(cellDepth);
    const cellRectangle = TableMap.get(table).findCell(
      cellPosition - tableStart,
    );
    return {
      tablePosition: resolved.before(tableDepth),
      cellPosition,
      cellEndPosition: cellPosition + cell.nodeSize,
      leftColumnIndex: cellRectangle.left,
      rightColumnIndex: cellRectangle.right,
      topRowIndex: cellRectangle.top,
      bottomRowIndex: cellRectangle.bottom,
    };
  }
  return null;
};

/** `TableMap` marks a grid slot no cell covers with zero. */
const NO_CELL = 0;

const someRowHasColumn = (
  { map, width, height }: TableMap,
  column: number,
  matches: (left: number, right: number) => boolean,
): boolean => {
  if (column < 0 || column > width) return false;
  for (let row = 0; row < height; row += 1) {
    const at = row * width + column;
    const left = column === 0 ? NO_CELL : (map[at - 1] ?? NO_CELL);
    const right = column === width ? NO_CELL : (map[at] ?? NO_CELL);
    if (matches(left, right)) return true;
  }
  return false;
};

/** Whether a cell of any row starts at grid column `column`. */
export const someCellStartsAtColumn = (
  map: TableMap,
  column: number,
): boolean =>
  someRowHasColumn(
    map,
    column,
    (left, right) => right !== NO_CELL && right !== left,
  );

/** Whether a cell of any row starts or ends at grid column `column`. */
export const someCellBordersColumn = (map: TableMap, column: number): boolean =>
  someRowHasColumn(map, column, (left, right) => left !== right);

export const tableRectangleCutsMergedCell = (
  map: TableMap,
  rectangle: TableRectangle,
): boolean => {
  if (
    rectangle.left < 0 ||
    rectangle.top < 0 ||
    rectangle.right > map.width ||
    rectangle.bottom > map.height
  ) {
    return false;
  }
  for (let row = rectangle.top; row < rectangle.bottom; row++) {
    const leftIndex = row * map.width + rectangle.left;
    const rightIndex = row * map.width + rectangle.right - 1;
    if (
      (rectangle.left > 0 && map.map[leftIndex] === map.map[leftIndex - 1]) ||
      (rectangle.right < map.width &&
        map.map[rightIndex] === map.map[rightIndex + 1])
    ) {
      return true;
    }
  }
  for (let column = rectangle.left; column < rectangle.right; column++) {
    const topIndex = rectangle.top * map.width + column;
    const bottomIndex = (rectangle.bottom - 1) * map.width + column;
    if (
      (rectangle.top > 0 &&
        map.map[topIndex] === map.map[topIndex - map.width]) ||
      (rectangle.bottom < map.height &&
        map.map[bottomIndex] === map.map[bottomIndex + map.width])
    ) {
      return true;
    }
  }
  return false;
};
