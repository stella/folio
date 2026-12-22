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
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
  tableFormattingForNewRecord,
} from "@stll/docx-core/model";

import type {
  BorderStyle,
  Table,
  TableAlignment,
  TableCell,
  TableCellFormatting,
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

type GridRow<Cell extends DeepReadonly<TableCell>> = {
  readonly cells: readonly Cell[];
  readonly formatting?: DeepReadonly<TableRow>["formatting"];
};

const rowStart = (row: GridRow<DeepReadonly<TableCell>>) =>
  row.formatting?.gridBefore ?? 0;

/** Half-open intervals keep cell boundaries distinct from slots inside a span. */
function* cellRanges<Cell extends DeepReadonly<TableCell>>(row: GridRow<Cell>) {
  let start = rowStart(row);
  for (const [index, cell] of row.cells.entries()) {
    const end = start + gridSpanInColumns(cell.formatting?.gridSpan);
    yield { cell, index, start, end };
    start = end;
  }
}

export const cellRangeAt = <Cell extends DeepReadonly<TableCell>>(
  row: GridRow<Cell>,
  column: number,
) => {
  for (const range of cellRanges(row)) {
    if (range.start <= column && column < range.end) return range;
  }
  return undefined;
};

export const getColumnCount = (table: DeepReadonly<Table>): number => {
  let widest = Math.max(
    table.columnWidths?.length ?? 0,
    table.unmeasuredColumnCount ?? 0,
  );
  for (const row of table.rows) {
    let width = rowStart(row) + (row.formatting?.gridAfter ?? 0);
    for (const cell of row.cells)
      width += gridSpanInColumns(cell.formatting?.gridSpan);
    widest = Math.max(widest, width);
  }
  return widest;
};

/** The cell at a grid position: a writable table gives a writable cell. */
export const getCellAt = <Cell extends DeepReadonly<TableCell>>(
  table: { readonly rows: readonly { readonly cells: readonly Cell[] }[] },
  rowIndex: number,
  columnIndex: number,
): Cell | null => {
  const row = table.rows[rowIndex];
  return row ? (cellRangeAt(row, columnIndex)?.cell ?? null) : null;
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
  const merge = tableCellVerticalMerge(currentCell?.formatting?.vMerge);
  const canSplitCell = !!(
    currentCell &&
    merge !== TABLE_CELL_VERTICAL_MERGES.CONTINUE &&
    (gridSpanInColumns(currentCell.formatting?.gridSpan) > 1 ||
      merge === TABLE_CELL_VERTICAL_MERGES.RESTART)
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

const mergeColumns = (
  row: TableRow | undefined,
  merge: NonNullable<TableCellFormatting["vMerge"]>,
) => {
  const starts = new Set<number>();
  if (!row) return starts;
  for (const { cell, start } of cellRanges(row)) {
    if (tableCellVerticalMerge(cell.formatting?.vMerge) === merge)
      starts.add(start);
  }
  return starts;
};

type EmptyRowOptions = {
  templateRow: TableRow;
  columnCount: number;
  below: TableRow | undefined;
};

const createEmptyRow = ({
  templateRow,
  columnCount,
  below,
}: EmptyRowOptions): TableRow => {
  const cells: TableCell[] = [];
  const continuing = mergeColumns(below, TABLE_CELL_VERTICAL_MERGES.CONTINUE);
  let colIndex =
    rowStart(templateRow) + (templateRow.formatting?.gridAfter ?? 0);
  for (const { cell, start, end } of cellRanges(templateRow)) {
    const { vMerge: _previous, ...formatting } = tableFormattingForNewRecord(
      cell.formatting ?? {},
    );
    cells.push({
      type: "tableCell",
      content: [emptyCellParagraph()],
      formatting: continuing.has(start)
        ? { ...formatting, vMerge: TABLE_CELL_VERTICAL_MERGES.CONTINUE }
        : formatting,
    });
    colIndex += end - start;
  }
  while (colIndex < columnCount) {
    cells.push(createEmptyCell());
    colIndex++;
  }
  return {
    type: "tableRow",
    cells,
    formatting: {
      ...tableFormattingForNewRecord(templateRow.formatting ?? {}),
      header: false,
    },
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
    createEmptyRow({
      templateRow,
      columnCount: getColumnCount(table),
      below: table.rows[insertIndex],
    }),
  );
  return { ...table, rows: newRows };
};

export const deleteRow = (table: Table, rowIndex: number): Table => {
  if (table.rows.length <= 1) {
    return table;
  }
  const removed = table.rows[rowIndex];
  if (!removed) return table;
  const rows = table.rows.toSpliced(rowIndex, 1);
  const below = rows[rowIndex];
  const owners = mergeColumns(removed, TABLE_CELL_VERTICAL_MERGES.RESTART);
  if (below && owners.size > 0) {
    const continuing = mergeColumns(
      rows[rowIndex + 1],
      TABLE_CELL_VERTICAL_MERGES.CONTINUE,
    );
    const cells = [...below.cells];
    for (const { cell, index, start } of cellRanges(below)) {
      if (
        !owners.has(start) ||
        tableCellVerticalMerge(cell.formatting?.vMerge) !==
          TABLE_CELL_VERTICAL_MERGES.CONTINUE
      )
        continue;
      const { vMerge: _previous, ...formatting } = cell.formatting ?? {};
      cells[index] = {
        ...cell,
        formatting: continuing.has(start)
          ? { ...formatting, vMerge: TABLE_CELL_VERTICAL_MERGES.RESTART }
          : formatting,
      };
    }
    rows[rowIndex] = { ...below, cells };
  }
  return { ...table, rows };
};

/** Only author a horizontal span when an edit joins columns. */
const withSpan = (
  formatting: TableCellFormatting | undefined,
  span: number,
): TableCellFormatting => {
  const result = { ...formatting };
  if (span === 1) delete result.gridSpan;
  else result.gridSpan = span;
  return result;
};

type ColumnEdit =
  | { column: number; delta: 1; template: number }
  | { column: number; delta: -1 };

const editRowColumn = (
  row: TableRow,
  { column, delta }: ColumnEdit,
): TableRow => {
  const before = rowStart(row);
  if (column < before)
    return {
      ...row,
      formatting: { ...row.formatting, gridBefore: before + delta },
    };
  let end = before;
  for (const range of cellRanges(row)) {
    end = range.end;
    if (column >= end) continue;
    const { index, cell, start } = range;
    if (delta === 1 && column === start)
      return {
        ...row,
        cells: row.cells.toSpliced(index, 0, createEmptyCell()),
      };
    const span = end - start + delta;
    const cells = [...row.cells];
    if (span === 0) cells.splice(index, 1);
    else
      cells[index] = {
        ...cell,
        formatting: withSpan(cell.formatting, span),
      };
    return { ...row, cells };
  }
  if (delta === 1 && column === end)
    return { ...row, cells: [...row.cells, createEmptyCell()] };
  const after = row.formatting?.gridAfter ?? 0;
  if (delta === 1 ? column > end + after : column >= end + after) return row;
  return {
    ...row,
    formatting: { ...row.formatting, gridAfter: after + delta },
  };
};

const editColumn = (table: Table, edit: ColumnEdit): Table => {
  const { column, delta } = edit;
  const rows = table.rows.map((row) => editRowColumn(row, edit));
  const result = { ...table, rows };
  if (table.columnWidths && table.columnWidths.length > 0) {
    const widths = table.columnWidths;
    result.columnWidths =
      delta === 1
        ? widths.toSpliced(
            column,
            0,
            widths[edit.template] ?? widths[0] ?? 1440,
          )
        : widths.toSpliced(column, 1);
  }
  if (table.unmeasuredColumnCount !== undefined)
    result.unmeasuredColumnCount = table.unmeasuredColumnCount + delta;
  if (table.omittedColumnWidthIndices) {
    const omitted = table.omittedColumnWidthIndices;
    const indices = omitted
      .filter((i) => delta === 1 || i !== column)
      .map((i) => (i < column ? i : i + delta));
    if (delta === 1 && omitted.includes(edit.template)) indices.push(column);
    if (indices.length === 0) delete result.omittedColumnWidthIndices;
    else result.omittedColumnWidthIndices = indices.sort((a, b) => a - b);
  }
  return result;
};

export const addColumn = (
  table: Table,
  atIndex: number,
  position: "before" | "after" = "after",
): Table =>
  editColumn(table, {
    column: position === "before" ? atIndex : atIndex + 1,
    delta: 1,
    template: atIndex,
  });

export const deleteColumn = (table: Table, columnIndex: number): Table =>
  getColumnCount(table) <= 1
    ? table
    : editColumn(table, {
        column: columnIndex,
        delta: -1,
      });

export const mergeCells = (table: Table, selection: TableSelection): Table => {
  if (!selection.selectedCells) return table;
  const { startRow, startCol, endRow, endCol } = selection.selectedCells;
  const rows = [...table.rows];
  for (let i = startRow; i <= endRow; i++) {
    const row = rows[i];
    if (!row) return table;
    const first = cellRangeAt(row, startCol);
    const last = cellRangeAt(row, endCol);
    // A partial span or omission cannot form a rectangular selection.
    if (
      !first ||
      !last ||
      first.start !== startCol ||
      last.end !== endCol + 1 ||
      first.index > last.index
    )
      return table;
    const selected = row.cells.slice(first.index, last.index + 1);
    if (
      i === startRow &&
      selected.some(
        (cell) =>
          tableCellVerticalMerge(cell.formatting?.vMerge) ===
          TABLE_CELL_VERTICAL_MERGES.CONTINUE,
      )
    )
      return table;
    const below = rows[i + 1];
    if (
      i === endRow &&
      below &&
      [...cellRanges(below)].some(
        ({ start, end, cell }) =>
          start <= endCol &&
          end > startCol &&
          tableCellVerticalMerge(cell.formatting?.vMerge) ===
            TABLE_CELL_VERTICAL_MERGES.CONTINUE,
      )
    )
      return table;
    const { vMerge: _vertical, ...rest } = first.cell.formatting ?? {};
    const merged: TableCell = {
      ...first.cell,
      content: selected.flatMap((cell) => cell.content),
      formatting: {
        ...withSpan(rest, endCol - startCol + 1),
        ...(startRow === endRow
          ? {}
          : {
              vMerge:
                i === startRow
                  ? TABLE_CELL_VERTICAL_MERGES.RESTART
                  : TABLE_CELL_VERTICAL_MERGES.CONTINUE,
            }),
      },
    };
    rows[i] = {
      ...row,
      cells: row.cells.toSpliced(first.index, selected.length, merged),
    };
  }
  return { ...table, rows };
};

export const splitCell = (
  table: Table,
  rowIndex: number,
  columnIndex: number,
): Table => {
  const row = table.rows[rowIndex];
  if (!row) return table;
  const owner = cellRangeAt(row, columnIndex);
  if (!owner) return table;
  const merge = tableCellVerticalMerge(owner.cell.formatting?.vMerge);
  if (merge === TABLE_CELL_VERTICAL_MERGES.CONTINUE) return table;
  const vertical = merge === TABLE_CELL_VERTICAL_MERGES.RESTART;
  const span = owner.end - owner.start;
  if (span === 1 && !vertical) return table;
  const rows = [...table.rows];
  for (let i = rowIndex; i < rows.length; i++) {
    const current = table.rows[i];
    if (!current) break;
    const range = cellRangeAt(current, owner.start);
    if (!range || range.start !== owner.start || range.end !== owner.end) break;
    if (
      i !== rowIndex &&
      tableCellVerticalMerge(range.cell.formatting?.vMerge) !==
        TABLE_CELL_VERTICAL_MERGES.CONTINUE
    )
      break;
    const {
      gridSpan: _span,
      vMerge: _merge,
      ...formatting
    } = range.cell.formatting ?? {};
    const cells = Array.from({ length: span }, (_, index) =>
      index === 0
        ? { ...range.cell, formatting }
        : {
            ...createEmptyCell(),
            formatting: tableFormattingForNewRecord(formatting),
          },
    );
    rows[i] = {
      ...current,
      cells: current.cells.toSpliced(range.index, 1, ...cells),
    };
    if (!vertical) break;
  }
  return { ...table, rows };
};
