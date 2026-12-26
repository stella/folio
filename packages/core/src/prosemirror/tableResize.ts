/**
 * Table-resize commands and width-read helpers. A resize is a command the
 * adapter runs through the editor, so the canonical session applies it as
 * table edits; `controller/pointerGesture` holds the drag that leads to it.
 *
 * Widths and heights are stored in twips (1/20 of a point) on the PM doc,
 * matching OOXML's `w:tblGrid` and `w:tcW` units.
 */

import { panic } from "better-result";
import type { Node as PMNode } from "prosemirror-model";
import type { Command, EditorState, Transaction } from "prosemirror-state";
import { TableMap } from "prosemirror-tables";

import { clamp, pixelsToTwips, twipsToPixels } from "../utils/units";
import {
  expectTableAttrs,
  expectTableCellAttrs,
  mergeTableAttrs,
  mergeTableCellAttrs,
} from "./attrs";
import { withCanonicalTableAttributeCommand } from "./canonicalTableCommands";

/** Minimum column width (~0.2"). */
export const MIN_CELL_WIDTH_TWIPS = 300;
/** Minimum row height (~0.14"). */
export const MIN_ROW_HEIGHT_TWIPS = 200;

/**
 * Screen pixels, as a pointer event or `getBoundingClientRect` states them, in
 * whole twips of the document. Pages are painted at 100% and scaled by a
 * transform, so a screen pixel is `1 / zoom` page pixels.
 */
export const screenPixelsToTwips = (pixels: number, zoom: number): number =>
  Math.round(pixelsToTwips(pixels / zoom));

/** One pointer move of a dragged table border. */
export type TableDragMove = {
  /** The screen coordinate the last step reached. */
  anchor: number;
  /** The pointer's screen coordinate now. */
  pointer: number;
  /** The scale the page is painted at. */
  zoom: number;
};

type TableDragStepOptions = TableDragMove & {
  /** The furthest the border may move back and forward, in twips. */
  least: number;
  most: number;
};

export type TableDragStep = {
  /** How far the border moves in the document, within its limits. */
  twips: number;
  /** How far the handle moves on its unscaled page, in CSS pixels. */
  offset: number;
  /**
   * The anchor of the next step: the screen coordinate of the moved border,
   * not of the pointer, so what rounding left over is part of the next step
   * and a border held at a limit waits there for the pointer to come back.
   */
  nextAnchor: number;
};

/**
 * The part of a move a border's limits allow. A border outside its limits
 * already (a column narrower than the minimum) stays until the pointer brings
 * it within them, and never moves further than, or against, the pointer.
 */
const allowedMove = (asked: number, least: number, most: number): number => {
  if (least > most) return 0;
  const nearest = clamp(asked, least, most);
  const followsPointer =
    Math.sign(nearest) === Math.sign(asked) &&
    Math.abs(nearest) <= Math.abs(asked);
  return followsPointer ? nearest : 0;
};

/** How far one pointer move takes a border that has limits. */
export const tableDragStep = ({
  anchor,
  pointer,
  zoom,
  least,
  most,
}: TableDragStepOptions): TableDragStep => {
  const twips = allowedMove(
    screenPixelsToTwips(pointer - anchor, zoom),
    least,
    most,
  );
  const offset = twipsToPixels(twips);
  return { twips, offset, nextAnchor: anchor + offset * zoom };
};

type ExtentDragStepOptions = TableDragMove & {
  /** The row's height or the last column's width now, in twips. */
  extent: number;
  minimum: number;
};

type ExtentDragStep = Omit<TableDragStep, "twips"> & { extent: number };

/** One pointer move of a row's bottom border or of the table's right edge. */
export const extentDragStep = ({
  extent,
  minimum,
  ...move
}: ExtentDragStepOptions): ExtentDragStep => {
  const { twips, offset, nextAnchor } = tableDragStep({
    ...move,
    least: minimum - extent,
    most: Infinity,
  });
  return { extent: extent + twips, offset, nextAnchor };
};

export type FoundTable = {
  node: PMNode;
  /** PM doc position of the table node (its `before(d)`) */
  tablePos: number;
};

/** Walk up from `pmStart + 1` to find the enclosing table node. */
export function findTableAt(doc: PMNode, pmStart: number): FoundTable | null {
  try {
    const $pos = doc.resolve(pmStart + 1);
    for (let d = $pos.depth; d >= 0; d--) {
      const node = $pos.node(d);
      if (node.type.name === "table") {
        return { node, tablePos: $pos.before(d) };
      }
    }
  } catch {
    // Resolution failed (stale pos after edit).
  }
  return null;
}

const tablesWhere = (
  doc: PMNode,
  matches: (table: PMNode) => boolean,
): number[] => {
  const places: number[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name === "table" && matches(node)) places.push(pos);
    return !node.isTextblock;
  });
  return places;
};

type FollowTableOptions = {
  table: FoundTable;
  /** The document the table was found in. */
  from: PMNode;
  /** A later document of the same story. */
  to: PMNode;
};

/**
 * Where a table found in one document is in a later one. An edit elsewhere
 * keeps its node, which tells it from every other table. A rebuilt document
 * keeps no node: there the table is the one with the same content, if neither
 * document has a second. Null when the table changed, is gone or is not
 * certain.
 */
export const followTable = ({
  table: { node, tablePos },
  from,
  to,
}: FollowTableOptions): number | null => {
  if (tablePos <= to.content.size && to.nodeAt(tablePos) === node)
    return tablePos;
  const isEqual = (table: PMNode) => table.eq(node);
  let places = tablesWhere(to, (table) => table === node);
  if (places.length === 0 && tablesWhere(from, isEqual).length === 1)
    places = tablesWhere(to, isEqual);
  const [place = null] = places;
  return places.length === 1 ? place : null;
};

/** Read the [left, right] column widths at `colIndex` in the table starting at `pmStart`. */
export function readColumnWidths(
  doc: PMNode,
  pmStart: number,
  colIndex: number,
): { left: number; right: number } | null {
  const found = findTableAt(doc, pmStart);
  if (!found) return null;
  const widths = found.node.attrs["columnWidths"] as number[] | null;
  if (!widths) return null;
  const left = widths[colIndex];
  const right = widths[colIndex + 1];
  if (left === undefined || right === undefined) return null;
  return { left, right };
}

/**
 * Read the row height (in twips) for `rowIndex` in the table starting at
 * `pmStart`. Returns null if the row has no explicit height — the caller
 * can fall back to measuring the rendered DOM cell.
 */
export function readRowHeight(
  doc: PMNode,
  pmStart: number,
  rowIndex: number,
): number | null {
  const found = findTableAt(doc, pmStart);
  if (!found) return null;
  let rowHeight: number | null = null;
  let idx = 0;
  found.node.forEach((child) => {
    if (idx === rowIndex) {
      const h = child.attrs["height"] as number | null;
      if (h) rowHeight = h;
    }
    idx++;
  });
  return rowHeight;
}

/** Read the last-column width (the one being resized from the table's right edge). */
export function readColumnWidthAt(
  doc: PMNode,
  pmStart: number,
  colIndex: number,
): number | null {
  const found = findTableAt(doc, pmStart);
  if (!found) return null;
  const widths = found.node.attrs["columnWidths"] as number[] | null;
  if (!widths) return null;
  const width = widths[colIndex];
  if (width === undefined) return null;
  return width;
}

type GridResizeOptions = {
  state: EditorState;
  table: FoundTable;
  widths: number[];
  firstColumn: number;
  lastColumn: number;
  setTableWidth?: boolean;
};

const gridResize = ({
  state,
  table: { node, tablePos },
  widths,
  firstColumn,
  lastColumn,
  setTableWidth,
}: GridResizeOptions): Transaction => {
  const tr = state.tr;
  tr.setNodeMarkup(
    tablePos,
    undefined,
    mergeTableAttrs(node, {
      columnWidths: widths,
      ...(setTableWidth
        ? {
            width: widths.reduce((total, width) => total + width, 0),
            widthType: "dxa",
          }
        : {}),
      _originalFormatting: {
        ...expectTableAttrs(node)._originalFormatting,
        layout: "fixed",
      },
    }),
  );

  // A vertically merged cell consumes columns in rows where it has no node.
  const grid = TableMap.get(node);
  const columns = new Map<number, number>();
  grid.map.forEach((offset, index) => {
    if (!columns.has(offset)) columns.set(offset, index % grid.width);
  });
  let rowOffset = tablePos + 1;
  node.forEach((row) => {
    let cellOffset = rowOffset + 1;

    row.forEach((cell) => {
      const cellColumn =
        columns.get(cellOffset - tablePos - 1) ?? panic("Missing grid cell.");
      const { colspan } = expectTableCellAttrs(cell);
      if (!Number.isInteger(colspan) || colspan < 1) {
        panic("A resized table cell must span a positive number of columns.");
      }
      const endColumn = cellColumn + colspan;
      if (cellColumn <= lastColumn && endColumn > firstColumn) {
        let width = 0;
        for (let column = cellColumn; column < endColumn; column++) {
          const coveredWidth = widths[column];
          if (
            coveredWidth === undefined ||
            !Number.isFinite(coveredWidth) ||
            coveredWidth <= 0
          ) {
            panic("A resized table cell must cover valid grid columns.");
          }
          width += coveredWidth;
        }
        tr.setNodeMarkup(
          cellOffset,
          undefined,
          mergeTableCellAttrs(cell, {
            width,
            widthType: "dxa",
            colwidth: null,
          }),
        );
      }
      cellOffset += cell.nodeSize;
    });
    rowOffset += row.nodeSize;
  });
  return tr;
};

/**
 * A resize as a command over the table at `pmStart`. It changes only table,
 * row and cell attributes, so the canonical session applies it as the grid
 * and formatting edits it makes.
 */
const resizeCommand = (
  pmStart: number,
  resize: (state: EditorState, table: FoundTable) => Transaction | null,
): Command =>
  withCanonicalTableAttributeCommand((state, dispatch) => {
    const found = findTableAt(state.doc, pmStart);
    if (!found) return false;
    const tr = resize(state, found);
    if (tr === null) return false;
    dispatch?.(tr);
    return true;
  });

/** A column-pair resize, preserving each spanning cell's full grid width. */
export const columnResizeCommand = (opts: {
  pmStart: number;
  colIdx: number;
  newLeft: number;
  newRight: number;
}): Command =>
  resizeCommand(opts.pmStart, (state, table) => {
    const { colIdx, newLeft, newRight } = opts;
    const sourceWidths = expectTableAttrs(table.node).columnWidths;
    if (
      !sourceWidths ||
      sourceWidths[colIdx] === undefined ||
      sourceWidths[colIdx + 1] === undefined
    )
      return null;
    const widths = [...sourceWidths];
    widths[colIdx] = newLeft;
    widths[colIdx + 1] = newRight;
    return gridResize({
      state,
      table,
      widths,
      firstColumn: colIdx,
      lastColumn: colIdx + 1,
    });
  });

function setMinimumHeight(
  tr: Transaction,
  row: PMNode,
  position: number,
  height: number,
) {
  tr.setNodeMarkup(position, undefined, {
    ...row.attrs,
    height,
    heightRule: "atLeast",
  });
}

function validSizes(values: readonly number[], count: number, minimum: number) {
  if (count === 0 || values.length !== count) return false;
  let sum = 0;
  for (const value of values) {
    if (!Number.isSafeInteger(value) || value < minimum) return false;
    sum += value;
  }
  return Number.isSafeInteger(sum);
}

export type TableGridResize = { pmStart: number } & (
  | { columnWidths: readonly number[]; rowHeights?: readonly number[] }
  | { columnWidths?: readonly number[]; rowHeights: readonly number[] }
);

/** Apply whole-table measurements in twips as a single undoable edit. */
export const tableGridResizeCommand = ({
  pmStart,
  columnWidths,
  rowHeights,
}: TableGridResize): Command =>
  resizeCommand(pmStart, (state, table) => {
    if (pmStart !== table.tablePos || (!columnWidths && !rowHeights))
      return null;
    if (
      columnWidths &&
      !validSizes(
        columnWidths,
        TableMap.get(table.node).width,
        MIN_CELL_WIDTH_TWIPS,
      )
    )
      return null;
    if (
      rowHeights &&
      !validSizes(rowHeights, table.node.childCount, MIN_ROW_HEIGHT_TWIPS)
    )
      return null;
    const tr = columnWidths
      ? gridResize({
          state,
          table,
          widths: [...columnWidths],
          firstColumn: 0,
          lastColumn: columnWidths.length - 1,
          setTableWidth: true,
        })
      : state.tr;
    if (rowHeights)
      table.node.forEach((row, offset, index) => {
        setMinimumHeight(
          tr,
          row,
          pmStart + 1 + offset,
          rowHeights[index] ?? panic("Missing row height."),
        );
      });
    return tr;
  });

/** A row resize: the row's `height`, at least that tall. */
export const rowResizeCommand = (opts: {
  pmStart: number;
  rowIdx: number;
  newHeight: number;
}): Command =>
  resizeCommand(opts.pmStart, (state, { node, tablePos }) => {
    const tr = state.tr;
    node.forEach((row, offset, index) => {
      if (index === opts.rowIdx)
        setMinimumHeight(tr, row, tablePos + 1 + offset, opts.newHeight);
    });
    return tr.docChanged ? tr : null;
  });

/** A right-edge resize, including cells that span the resized column. */
export const rightEdgeResizeCommand = (opts: {
  pmStart: number;
  colIdx: number;
  newWidth: number;
}): Command =>
  resizeCommand(opts.pmStart, (state, table) => {
    const { colIdx, newWidth } = opts;
    const sourceWidths = expectTableAttrs(table.node).columnWidths;
    if (!sourceWidths || sourceWidths[colIdx] === undefined) return null;
    const widths = [...sourceWidths];
    widths[colIdx] = newWidth;
    return gridResize({
      state,
      table,
      widths,
      firstColumn: colIdx,
      lastColumn: colIdx,
      setTableWidth: true,
    });
  });
