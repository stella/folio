import type { Table, TableRow } from "./content";
import type { TableRowFormatting } from "./formatting";

/** The supported width when materializing table grids and their history. */
export const MAX_TABLE_GRID_COLUMNS = 4096;

/** The widest table that can be authored, in columns. */
export const WORD_MAX_TABLE_COLUMNS = 63;

/**
 * The most grid slots (rows times the widest row) a table wider than
 * {@link WORD_MAX_TABLE_COLUMNS} can take. A table map holds one entry per
 * slot, so one wide row sizes every row's share of it. A table within the
 * authoring width has no such limit, however many rows it has.
 */
export const MAX_WIDE_TABLE_GRID_SLOTS = 4_000_000;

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
  let widest = 0;
  for (const row of rows) {
    const columns = rowWidth(row, "history");
    if (columns > MAX_TABLE_GRID_COLUMNS) return true;
    widest = Math.max(widest, columns);
  }
  return (
    widest > WORD_MAX_TABLE_COLUMNS &&
    widest * rows.length > MAX_WIDE_TABLE_GRID_SLOTS
  );
};
