import type { Table, TableRow } from "./content";
import type { TableRowFormatting } from "./formatting";

/** The supported width when materializing table grids and their history. */
export const MAX_TABLE_GRID_COLUMNS = 4096;

/** The widest table that can be authored, in columns. */
export const WORD_MAX_TABLE_COLUMNS = 63;

/** Bound span expansion across rows without charging ordinary rows for a wider neighbour or grid snapshot. */
export const MAX_EXCESS_TABLE_GRID_SLOTS = 1_000_000;

/** A zero gridSpan occupies one column (MS-OI29500 §2.1.130). */
export const gridSpanInColumns = (span: number | undefined): number =>
  span === undefined || span === 0 ? 1 : span;

const skippedColumns = (formatting: TableRowFormatting | undefined) =>
  (formatting?.gridBefore ?? 0) + (formatting?.gridAfter ?? 0);

const rowWidth = (row: TableRow, view: "live" | "history"): number => {
  let columns = skippedColumns(row.formatting);
  // Each row revision restores both offsets together. Each cell revision
  // can be resolved independently of the row and its neighbours.
  if (view === "history") {
    for (const change of row.propertyChanges ?? [])
      columns = Math.max(
        columns,
        skippedColumns(change.previousFormatting),
        skippedColumns(change.currentFormatting),
      );
  }
  for (const cell of row.cells) {
    let span = gridSpanInColumns(cell.formatting?.gridSpan);
    if (view === "history") {
      for (const change of cell.propertyChanges ?? [])
        span = Math.max(
          span,
          gridSpanInColumns(change.previousFormatting?.gridSpan),
          gridSpanInColumns(change.currentFormatting?.gridSpan),
        );
    }
    columns += span;
  }
  return columns;
};

/** The widest live row, including the slots it omits on either edge. */
export const gridColumnsInRows = (rows: readonly TableRow[]): number => {
  let widest = 0;
  for (const row of rows) widest = Math.max(widest, rowWidth(row, "live"));
  return widest;
};

/** Bound the live grid and every grid reachable by resolving tracked changes. */
export const tableGridIsOversized = ({
  rows,
  columnWidths,
  unmeasuredColumnCount,
  formatting,
  propertyChanges,
}: Pick<
  Table,
  | "rows"
  | "columnWidths"
  | "unmeasuredColumnCount"
  | "formatting"
  | "propertyChanges"
>): boolean => {
  let width = Math.max(
    columnWidths?.length ?? 0,
    unmeasuredColumnCount ?? 0,
    formatting?.gridChange?.columns.length ?? 0,
  );
  for (const change of propertyChanges ?? [])
    width = Math.max(
      width,
      change.previousFormatting?.gridChange?.columns.length ?? 0,
      change.currentFormatting?.gridChange?.columns.length ?? 0,
    );
  if (width > MAX_TABLE_GRID_COLUMNS) return true;
  let excess = 0;
  for (const row of rows) {
    const columns = rowWidth(row, "history");
    if (columns > MAX_TABLE_GRID_COLUMNS) return true;
    excess += Math.max(0, columns - WORD_MAX_TABLE_COLUMNS);
    if (excess > MAX_EXCESS_TABLE_GRID_SLOTS) return true;
  }
  return false;
};
