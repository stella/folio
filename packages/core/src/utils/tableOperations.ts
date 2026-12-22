/**
 * Table model operations — framework-agnostic types and pure functions over the
 * folio document model's `Table`, `TableRow`, and `TableCell` shapes.
 *
 * Extracted from the React `table-types` module (originally the TableToolbar) so
 * the cell-selection manager and any adapter can share one implementation of the
 * add/delete row/column, merge, and split math. Pure data in, pure data out — no
 * ProseMirror, no DOM, no React.
 */

import {
  finalizeParagraphFormatting,
  gridSpanInColumns,
} from "@stll/docx-core/model";

import type {
  BorderStyle,
  Table,
  TableAlignment,
  TableCell,
  TableRow,
  TableWidthType,
} from "../types/document";
import { TABLE_JUSTIFICATION_VALUES } from "../types/documentEnumValues";
import type { DeepReadonly } from "../types/documentModel";

export type TablePropertiesCommand = {
  width?: number | null;
  widthType?: TableWidthType | null;
  justification?: TableAlignment | null;
};

const TABLE_PROPERTY_JUSTIFICATION_ORDER = {
  left: 0,
  center: 1,
  right: 2,
  start: 3,
  end: 4,
} as const satisfies Record<TableAlignment, number>;

// Keep the public declaration on the named domain type. Inferred inline unions
// can be emitted in a different member order across otherwise identical builds.
export const TABLE_PROPERTY_JUSTIFICATIONS: readonly TableAlignment[] =
  Object.freeze(
    TABLE_JUSTIFICATION_VALUES.toSorted(
      (left, right) =>
        TABLE_PROPERTY_JUSTIFICATION_ORDER[left] -
        TABLE_PROPERTY_JUSTIFICATION_ORDER[right],
    ),
  );

export const toTablePropertyJustification = (
  value: string | null | undefined,
): NonNullable<TablePropertiesCommand["justification"]> => {
  for (const justification of TABLE_PROPERTY_JUSTIFICATIONS) {
    if (value === justification) {
      return justification;
    }
  }
  return "left";
};

export type TableAction =
  | "addRowAbove"
  | "addRowBelow"
  | "addColumnLeft"
  | "addColumnRight"
  | "deleteRow"
  | "deleteColumn"
  | "mergeCells"
  | "splitCell"
  | "deleteTable"
  | "selectTable"
  | "selectRow"
  | "selectColumn"
  | "borderAll"
  | "borderOutside"
  | "borderInside"
  | "borderNone"
  | "borderTop"
  | "borderBottom"
  | "borderLeft"
  | "borderRight"
  | { type: "cellFillColor"; color: string | null }
  | { type: "borderColor"; color: string }
  | { type: "borderWidth"; size: number }
  | {
      type: "cellBorder";
      side: "top" | "bottom" | "left" | "right" | "all";
      style: BorderStyle;
      size: number;
      color: string;
    }
  | { type: "cellVerticalAlign"; align: "top" | "center" | "bottom" }
  | {
      type: "cellMargins";
      margins: {
        top?: number;
        bottom?: number;
        left?: number;
        right?: number;
      };
    }
  | { type: "cellTextDirection"; direction: string | null }
  | { type: "toggleNoWrap" }
  | {
      type: "rowHeight";
      height: number | null;
      rule?: "auto" | "atLeast" | "exact";
    }
  | { type: "toggleHeaderRow" }
  | { type: "distributeColumns" }
  | { type: "autoFitContents" }
  | {
      type: "tableProperties";
      props: TablePropertiesCommand;
    }
  | { type: "openTableProperties" }
  | { type: "applyTableStyle"; styleId: string };

export type TableSelection = {
  tableIndex: number;
  rowIndex: number;
  columnIndex: number;
  selectedCells?: {
    startRow: number;
    startCol: number;
    endRow: number;
    endCol: number;
  };
};

export type TableContext = {
  /** The selected table as the document holds it: read it, never write it. */
  table: DeepReadonly<Table>;
  selection: TableSelection;
  hasMultiCellSelection: boolean;
  canSplitCell: boolean;
  rowCount: number;
  columnCount: number;
};

// ---------------------------------------------------------------------------
// Table manipulation utilities
// ---------------------------------------------------------------------------

export const getColumnCount = (table: DeepReadonly<Table>): number => {
  let maxCols = 0;
  for (const row of table.rows) {
    let colCount = 0;
    for (const cell of row.cells) {
      colCount += gridSpanInColumns(cell.formatting?.gridSpan);
    }
    maxCols = Math.max(maxCols, colCount);
  }
  return maxCols;
};

/** The cell at a grid position: a writable table gives a writable cell. */
export const getCellAt = <Cell extends DeepReadonly<TableCell>>(
  table: { readonly rows: readonly { readonly cells: readonly Cell[] }[] },
  rowIndex: number,
  columnIndex: number,
): Cell | null => {
  const row = table.rows[rowIndex];
  if (!row) {
    return null;
  }
  let currentCol = 0;
  for (const cell of row.cells) {
    const colspan = gridSpanInColumns(cell.formatting?.gridSpan);
    if (columnIndex >= currentCol && columnIndex < currentCol + colspan) {
      return cell;
    }
    currentCol += colspan;
  }
  return null;
};

export const createTableContext = (
  table: DeepReadonly<Table>,
  selection: TableSelection,
): TableContext => {
  const rowCount = table.rows.length;
  const columnCount = getColumnCount(table);
  const hasMultiCellSelection = !!(
    selection.selectedCells &&
    (selection.selectedCells.startRow !== selection.selectedCells.endRow ||
      selection.selectedCells.startCol !== selection.selectedCells.endCol)
  );
  const currentCell = getCellAt(
    table,
    selection.rowIndex,
    selection.columnIndex,
  );
  const canSplitCell = !!(
    currentCell &&
    (gridSpanInColumns(currentCell.formatting?.gridSpan) > 1 ||
      currentCell.formatting?.vMerge === "restart")
  );
  return {
    table,
    selection,
    hasMultiCellSelection,
    canSplitCell,
    rowCount,
    columnCount,
  };
};

const emptyCellParagraph = (): TableCell["content"][number] => {
  const formatting = finalizeParagraphFormatting({});
  return {
    type: "paragraph",
    content: [],
    ...(formatting === undefined ? {} : { formatting }),
  };
};

const createEmptyCell = (): TableCell => ({
  type: "tableCell",
  content: [emptyCellParagraph()],
  formatting: {},
});

const createEmptyRow = (
  templateRow: TableRow,
  columnCount: number,
): TableRow => {
  const cells: TableCell[] = [];
  let colIndex = 0;
  for (const templateCell of templateRow.cells) {
    cells.push({
      type: "tableCell",
      content: [emptyCellParagraph()],
      formatting: (() => {
        if (!templateCell.formatting) {
          return {};
        }
        const { vMerge: _vm, ...rest } = templateCell.formatting;
        return rest;
      })(),
    });
    colIndex += gridSpanInColumns(templateCell.formatting?.gridSpan);
  }
  while (colIndex < columnCount) {
    cells.push(createEmptyCell());
    colIndex++;
  }
  return {
    type: "tableRow",
    cells,
    formatting: { ...templateRow.formatting, header: false },
  };
};

export const addRow = (
  table: Table,
  atIndex: number,
  position: "before" | "after" = "after",
): Table => {
  const newRows = [...table.rows];
  const insertIndex = position === "before" ? atIndex : atIndex + 1;
  const templateRow = table.rows[atIndex] ?? table.rows[0];
  if (!templateRow) {
    return table;
  }
  newRows.splice(
    insertIndex,
    0,
    createEmptyRow(templateRow, getColumnCount(table)),
  );
  return { ...table, rows: newRows };
};

export const deleteRow = (table: Table, rowIndex: number): Table => {
  if (table.rows.length <= 1) {
    return table;
  }
  return { ...table, rows: table.rows.filter((_, i) => i !== rowIndex) };
};

export const addColumn = (
  table: Table,
  atIndex: number,
  position: "before" | "after" = "after",
): Table => {
  const insertIndex = position === "before" ? atIndex : atIndex + 1;
  const newRows = table.rows.map((row) => {
    const newCells = [...row.cells];
    let currentCol = 0;
    let insertCellIndex = 0;
    for (let i = 0; i < row.cells.length; i++) {
      const colspan = gridSpanInColumns(row.cells[i]?.formatting?.gridSpan);
      if (insertIndex <= currentCol + colspan) {
        insertCellIndex = position === "before" ? i : i + 1;
        break;
      }
      currentCol += colspan;
      insertCellIndex = i + 1;
    }
    newCells.splice(insertCellIndex, 0, createEmptyCell());
    return { ...row, cells: newCells };
  });
  let newColumnWidths = table.columnWidths;
  if (table.columnWidths && table.columnWidths.length > 0) {
    newColumnWidths = [...table.columnWidths];
    const templateWidth =
      table.columnWidths[atIndex] ?? table.columnWidths[0] ?? 1440;
    newColumnWidths.splice(insertIndex, 0, templateWidth);
  }
  return {
    ...table,
    rows: newRows,
    ...(newColumnWidths !== undefined ? { columnWidths: newColumnWidths } : {}),
  };
};

export const deleteColumn = (table: Table, columnIndex: number): Table => {
  if (getColumnCount(table) <= 1) {
    return table;
  }
  const newRows = table.rows.map((row) => {
    let currentCol = 0;
    const newCells: TableCell[] = [];
    for (const cell of row.cells) {
      const colspan = gridSpanInColumns(cell.formatting?.gridSpan);
      if (columnIndex >= currentCol && columnIndex < currentCol + colspan) {
        if (colspan > 1) {
          newCells.push({
            ...cell,
            formatting: { ...cell.formatting, gridSpan: colspan - 1 },
          });
        }
      } else {
        newCells.push(cell);
      }
      currentCol += colspan;
    }
    return { ...row, cells: newCells };
  });
  let newColumnWidths = table.columnWidths;
  if (table.columnWidths && table.columnWidths.length > columnIndex) {
    newColumnWidths = table.columnWidths.filter((_, i) => i !== columnIndex);
  }
  return {
    ...table,
    rows: newRows,
    ...(newColumnWidths !== undefined ? { columnWidths: newColumnWidths } : {}),
  };
};

export const mergeCells = (table: Table, selection: TableSelection): Table => {
  if (!selection.selectedCells) {
    return table;
  }
  const { startRow, startCol, endRow, endCol } = selection.selectedCells;
  const rowSpan = endRow - startRow + 1;
  const colSpan = endCol - startCol + 1;
  const newRows = table.rows.map((row, rowIndex) => {
    if (rowIndex < startRow || rowIndex > endRow) {
      return row;
    }
    const newCells: TableCell[] = [];
    let currentCol = 0;
    for (const cell of row.cells) {
      const cellColSpan = gridSpanInColumns(cell.formatting?.gridSpan);
      const cellEndCol = currentCol + cellColSpan - 1;
      const inSelection = currentCol <= endCol && cellEndCol >= startCol;
      if (!inSelection) {
        newCells.push(cell);
      } else if (rowIndex === startRow && currentCol === startCol) {
        newCells.push({
          ...cell,
          formatting: {
            ...cell.formatting,
            gridSpan: colSpan,
            ...(rowSpan > 1 ? { vMerge: "restart" as const } : {}),
          },
        });
      } else if (rowIndex > startRow && currentCol === startCol) {
        newCells.push({
          ...cell,
          formatting: {
            ...cell.formatting,
            gridSpan: colSpan,
            vMerge: "continue" as const,
          },
        });
      }
      currentCol += cellColSpan;
    }
    return { ...row, cells: newCells };
  });
  return { ...table, rows: newRows };
};

export const splitCell = (
  table: Table,
  rowIndex: number,
  columnIndex: number,
): Table => {
  const cell = getCellAt(table, rowIndex, columnIndex);
  if (!cell) {
    return table;
  }
  const gridSpan = gridSpanInColumns(cell.formatting?.gridSpan);
  const isVMergeStart = cell.formatting?.vMerge === "restart";
  if (gridSpan <= 1 && !isVMergeStart) {
    return table;
  }
  const newRows = table.rows.map((row, rIndex) => {
    if (rIndex !== rowIndex && !isVMergeStart) {
      return row;
    }
    const newCells: TableCell[] = [];
    let currentCol = 0;
    for (const rowCell of row.cells) {
      const cellColSpan = gridSpanInColumns(rowCell.formatting?.gridSpan);
      if (
        currentCol === columnIndex ||
        (currentCol <= columnIndex && columnIndex < currentCol + cellColSpan)
      ) {
        if (gridSpan > 1) {
          for (let i = 0; i < gridSpan; i++) {
            newCells.push({
              type: "tableCell",
              content: i === 0 ? rowCell.content : [emptyCellParagraph()],
              formatting: (() => {
                if (!rowCell.formatting) {
                  return {};
                }
                const {
                  gridSpan: _gs,
                  vMerge: _vm,
                  ...rest
                } = rowCell.formatting;
                return rest;
              })(),
            });
          }
        } else if (isVMergeStart && rIndex === rowIndex) {
          newCells.push({
            ...rowCell,
            formatting: (() => {
              if (!rowCell.formatting) {
                return {};
              }
              const { vMerge: _vm, ...rest } = rowCell.formatting;
              return rest;
            })(),
          });
        } else if (rowCell.formatting?.vMerge === "continue") {
          const { vMerge: _vm, ...restFormatting } = rowCell.formatting;
          newCells.push({
            type: "tableCell",
            content: [emptyCellParagraph()],
            formatting: restFormatting,
          });
        } else {
          newCells.push(rowCell);
        }
      } else {
        newCells.push(rowCell);
      }
      currentCol += cellColSpan;
    }
    return { ...row, cells: newCells };
  });
  return { ...table, rows: newRows };
};
