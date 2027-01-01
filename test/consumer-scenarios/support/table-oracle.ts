/** A small table-grid oracle built from the reader's pre-operation snapshot. */

import type { BlockContent, TableCell } from "@stll/docx-core/model";
import {
  documentStories,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";
import type { FolioDocumentOperationType } from "@stll/folio-core/server";

import type { Operation } from "./operations.ts";
import type { Row } from "./oracle.ts";

/** The scenarios run as a consumer of the published packages, so no extra dependencies. */
function panic(message: string): never {
  throw new Error(message);
}

type Location = NonNullable<Row["table"]>;
type Cell = {
  row: number;
  column: number;
  columnSpan: number;
  rowSpan: number;
  vMerge?: "restart" | "continue";
  occupied?: boolean;
  /** Only new cells have known text; pre-existing text may be edited elsewhere in a batch. */
  paragraphs?: string[];
};
type CellGeometry = Readonly<
  Pick<Cell, "row" | "column" | "columnSpan" | "rowSpan">
>;
type Table = {
  cells: Cell[];
  height: number;
  width: number;
  /** The source grid is immutable while `cells` composes this batch. */
  sourceCells: readonly CellGeometry[];
  sourceWidth: number;
  /** Original columns; null marks one added during this batch. */
  sourceColumns: (number | null)[];
  /** For a table the batch inserted: the block it was inserted next to. */
  insertedBeside?: string;
  /** For a table the batch inserted: which side of that block it went. */
  insertedSide?: "before" | "after";
  /** For a table the batch inserted: the id of the operation inserting it. */
  insertedBy?: string;
};
type Source = { table: Table; cell: Cell; row: number };

export type TableModel = {
  tables: Table[];
  sources: Map<string, Source>;
  /** Pre-state rows locate an inserted table among prose and existing tables. */
  rows: readonly Row[];
  /** Live pre-state rows identify continuation cells covered by a pending vertical merge. */
  liveRows?: readonly Row[];
  /**
   * Text box paragraphs the batch removes with the paragraph their box is
   * drawn in: a table inserted next to one is in that box and goes with it.
   */
  removedTextBoxBlocks: Set<string>;
  /** Paragraphs in a text box, which a reader lists after the one it is drawn in. */
  inTextBox?: ReadonlySet<string>;
};

/**
 * Remove the tables a removed text box held: those the batch inserted next
 * to one of its paragraphs, and those an earlier batch put there, whose cell
 * paragraphs are all the box's. A box drawn in a table's cell gives its own
 * paragraphs that table's location, but the table holds paragraphs outside
 * the box too, so it stays.
 */
export const removeTextBoxTables = (
  model: TableModel,
  blockIds: readonly string[],
): void => {
  for (const id of blockIds) model.removedTextBoxBlocks.add(id);
  const outsideBox = new Set(
    [...model.sources].flatMap(([id, { table }]) =>
      model.removedTextBoxBlocks.has(id) ? [] : [table],
    ),
  );
  const held = new Set(
    [...model.sources].flatMap(([, { table }]) =>
      outsideBox.has(table) ? [] : [table],
    ),
  );
  model.tables = model.tables.filter(
    (table) =>
      !held.has(table) &&
      (table.insertedBeside === undefined ||
        !model.removedTextBoxBlocks.has(table.insertedBeside)),
  );
};

export class UnsupportedTableExpectation extends Error {}

const unsupported = (reason: string): never => {
  throw new UnsupportedTableExpectation(reason);
};

const lines = (text: string): string[] => text.split(/\r\n|\r|\n/u);

const cellKey = ({ tableIndex, rowIndex, cellIndex }: Location): string =>
  `${tableIndex}:${rowIndex}:${cellIndex}`;

/** Snapshot locations are repeated on each paragraph of a cell, including blanks. */
export const modelFromRows = (
  rows: readonly Row[],
  liveRows?: readonly Row[],
): TableModel => {
  const liveVMerge = new Map<string, "restart" | "continue">();
  for (const row of liveRows ?? []) {
    if (row.table === undefined || row.cellVMerge === undefined) continue;
    liveVMerge.set(
      `${row.table.tableIndex}:${row.table.rowIndex}:${row.table.gridColumnIndex}`,
      row.cellVMerge.kind,
    );
  }
  const tables: Table[] = [];
  const sources = new Map<string, Source>();
  const cells = new Map<string, Cell>();
  for (const row of rows) {
    const location = row.table;
    if (!location) continue;
    const table = (tables[location.tableIndex] ??= {
      cells: [],
      height: 0,
      width: 0,
      sourceCells: [],
      sourceWidth: 0,
      sourceColumns: [],
    });
    const key = cellKey(location);
    let cell = cells.get(key);
    if (!cell) {
      const vMerge =
        row.cellVMerge?.kind ??
        liveVMerge.get(
          `${location.tableIndex}:${location.rowIndex}:${location.gridColumnIndex}`,
        );
      cell = {
        row: location.rowIndex,
        column: location.gridColumnIndex,
        columnSpan: location.columnSpan,
        rowSpan: location.rowSpan,
        ...(vMerge === undefined
          ? {}
          : {
              vMerge,
              occupied: row.cellVMerge?.occupied ?? row.text !== "",
            }),
      };
      cells.set(key, cell);
      table.cells.push(cell);
    } else if (cell.vMerge !== undefined && row.text !== "") {
      cell.occupied = true;
    }
    table.height = Math.max(table.height, cell.row + cell.rowSpan);
    table.width = Math.max(table.width, cell.column + cell.columnSpan);
    while (table.sourceColumns.length < table.width) {
      table.sourceColumns.push(table.sourceColumns.length);
    }
    sources.set(row.id, { table, cell, row: location.rowIndex });
  }
  if (tables.some((table) => !table))
    unsupported("a table has no readable cells");
  for (const table of tables) {
    if (!table) unsupported("a table has no readable cells");
    table.sourceWidth = table.width;
    table.sourceCells = table.cells.map(
      ({ row, column, columnSpan, rowSpan }) => ({
        row,
        column,
        columnSpan,
        rowSpan,
      }),
    );
  }
  return { tables, sources, rows, removedTextBoxBlocks: new Set() };
};

const sourceOf = (model: TableModel, blockId: unknown): Source => {
  const source = model.sources.get(String(blockId));
  if (
    !source ||
    !model.tables.includes(source.table) ||
    !source.table.cells.includes(source.cell)
  ) {
    return unsupported(
      `the table anchor ${String(blockId)} no longer names a cell`,
    );
  }
  if (
    source.table.sourceColumns.length !== source.table.width ||
    source.table.sourceWidth < 1 ||
    source.table.sourceCells.length === 0
  ) {
    panic(
      `Table oracle source coordinates diverged: width ${source.table.width}, source columns ${source.table.sourceColumns.length}, source width ${source.table.sourceWidth}, source cells ${source.table.sourceCells.length}`,
    );
  }
  return source;
};

const sourceColumnAt = (table: Table, column: number): number | null => {
  const sourceColumn = table.sourceColumns.at(column);
  if (sourceColumn === undefined) {
    panic(`Table oracle has no source coordinate for column ${column}.`);
  }
  return sourceColumn;
};

const tableInsertIndex = (
  model: TableModel,
  blockId: unknown,
  position: "before" | "after",
) => {
  const rowIndex = model.rows.findIndex((row) => row.id === blockId);
  if (rowIndex < 0)
    return unsupported(`the insertion anchor ${String(blockId)} is absent`);
  const anchor = model.rows[rowIndex];
  if (!anchor) return unsupported("the insertion anchor is absent");
  if (anchor.table) {
    // A table insertion anchored in a nested cell is adjacent to its outermost table.
    const outerRow = model.rows.find(
      (row) => row.table?.tableIndex === anchor.table?.outerTableIndex,
    );
    if (!outerRow) return unsupported("the outer table is absent");
    const outerRows = model.rows.filter(
      (row) => row.table?.outerTableIndex === anchor.table?.outerTableIndex,
    );
    // Tables nested in the outer one are listed after it, and go with it.
    const lastOwnedTable = Math.max(
      ...outerRows.map((row) =>
        model.tables.indexOf(sourceOf(model, row.id).table),
      ),
    );
    return position === "after"
      ? lastOwnedTable + 1
      : model.tables.indexOf(sourceOf(model, outerRow.id).table);
  }
  // What a text box holds belongs to the paragraph it is drawn in, so a table
  // after that paragraph follows it, a table the box holds included.
  let lastOwned = rowIndex;
  if (position === "after" && !model.inTextBox?.has(anchor.id)) {
    while (model.inTextBox?.has(model.rows[lastOwned + 1]?.id ?? "")) {
      lastOwned += 1;
    }
  }
  const priorOuter = model.rows
    .slice(0, lastOwned + 1)
    .findLast(
      (row) =>
        row.table !== undefined &&
        row.table.tableIndex === row.table.outerTableIndex,
    );
  let index = priorOuter
    ? model.tables.indexOf(sourceOf(model, priorOuter.id).table) + 1
    : 0;
  // Pre-state rows do not hold a table this batch already put in that box.
  const owned = new Set(
    model.rows.slice(rowIndex + 1, lastOwned + 1).map((row) => row.id),
  );
  while (owned.has(model.tables[index]?.insertedBeside ?? "")) index += 1;
  return index;
};

/** Where a table put beside `blockId` stands: by its outermost table, for a cell's block. */
const anchorPlace = (model: TableModel, blockId: string): string => {
  const table = model.rows.find((row) => row.id === blockId)?.table;
  return table === undefined ? blockId : `table ${table.outerTableIndex}`;
};

/**
 * Where a table put beside `blockId` goes: past the ones the batch already
 * put on that side of the same place, which stay nearer, and, after it, past
 * the ones put before it too.
 */
const besideEarlierOnes = (
  model: TableModel,
  blockId: string,
  position: "before" | "after",
): number => {
  const place = anchorPlace(model, blockId);
  let index = tableInsertIndex(model, blockId, position);
  for (
    let table = model.tables[index];
    table?.insertedBeside !== undefined &&
    anchorPlace(model, table.insertedBeside) === place &&
    (position === "after" || table.insertedSide === "before");
    table = model.tables[index]
  )
    index += 1;
  return index;
};

const rectangularTable = (rows: readonly (readonly string[])[]): Table => {
  const width = rows[0]?.length ?? 0;
  if (width === 0 || rows.some((row) => row.length !== width)) {
    unsupported("the inserted table is not a nonempty rectangle");
  }
  const cells = rows.flatMap((row, rowIndex) =>
    row.map((text, column) => ({
      row: rowIndex,
      column,
      columnSpan: 1,
      rowSpan: 1,
      paragraphs: lines(text),
    })),
  );
  return {
    width,
    height: rows.length,
    sourceWidth: width,
    sourceCells: cells.map(({ row, column, columnSpan, rowSpan }) => ({
      row,
      column,
      columnSpan,
      rowSpan,
    })),
    sourceColumns: Array.from({ length: width }, (_, column) => column),
    cells,
  };
};

const sorted = (table: Table): Cell[] =>
  [...table.cells].sort(
    (left, right) => left.row - right.row || left.column - right.column,
  );

type MergeRectangleOptions = {
  start: CellGeometry;
  end: CellGeometry | undefined;
  rowCount: unknown;
};
const mergeRectangle = ({ start, end, rowCount }: MergeRectangleOptions) => ({
  top: end ? Math.min(start.row, end.row) : start.row,
  left: end ? Math.min(start.column, end.column) : start.column,
  bottom: end
    ? Math.max(start.row + start.rowSpan, end.row + end.rowSpan)
    : start.row + Number(rowCount),
  right: end
    ? Math.max(start.column + start.columnSpan, end.column + end.columnSpan)
    : start.column + start.columnSpan,
});

const merge = (model: TableModel, operation: Operation): void => {
  const start = sourceOf(model, operation["blockId"]);
  const end =
    operation["endBlockId"] === undefined
      ? undefined
      : sourceOf(model, operation["endBlockId"]);
  if (end && end.table !== start.table)
    unsupported("the merge spans two tables");
  const { top, left, bottom, right } = mergeRectangle({
    start: start.cell,
    end: end?.cell,
    rowCount: operation["rowCount"],
  });
  if (
    bottom > start.table.height ||
    right > start.table.width ||
    bottom <= top ||
    right <= left
  ) {
    unsupported("the merge rectangle is outside the table");
  }
  const covered = sorted(start.table).filter(
    (cell) =>
      cell.row < bottom &&
      cell.row + cell.rowSpan > top &&
      cell.column < right &&
      cell.column + cell.columnSpan > left,
  );
  if (
    covered.some(
      (cell) =>
        cell.row < top ||
        cell.column < left ||
        cell.row + cell.rowSpan > bottom ||
        cell.column + cell.columnSpan > right,
    )
  )
    unsupported("the merge cuts an existing merged cell");
  const origin = covered[0];
  if (
    !origin ||
    origin.row !== top ||
    origin.column !== left ||
    covered.length < 2
  ) {
    return unsupported("the merge has no distinct top-left cell");
  }
  // The direct mutator drops a row when the merge consumes every cell in it.
  // Such a row changes row numbering and needs a larger model.
  for (let row = top + 1; row < bottom; row++) {
    if (
      !start.table.cells.some(
        (cell) => cell.row === row && !covered.includes(cell),
      )
    ) {
      unsupported("the merge removes an entire row");
    }
  }
  origin.columnSpan = right - left;
  origin.rowSpan = bottom - top;
  const known = covered.every((cell) => cell.paragraphs !== undefined);
  if (known) {
    const first = origin.paragraphs ?? [""];
    const appended = covered
      .slice(1)
      .flatMap((cell) =>
        cell.paragraphs?.some((text) => text.length > 0)
          ? (cell.paragraphs ?? [])
          : [],
      );
    if (appended.length === 0) origin.paragraphs = first;
    else if (first.some((text) => text.length > 0))
      origin.paragraphs = first.concat(appended);
    else origin.paragraphs = appended;
  } else {
    delete origin.paragraphs;
  }
  start.table.cells = start.table.cells.filter(
    (cell) => cell === origin || !covered.includes(cell),
  );
};

/**
 * A signature cell's paragraph texts, restated from the contract: the party
 * name once, then per signatory (one blank one when none is listed) the
 * signing space, the rule, the name and the title.
 */
export const signatureCellTexts = ({
  name,
  signatories,
}: {
  name: string;
  signatories: { name?: string; title?: string }[];
}): string[] => {
  const texts = [name];
  const signingLines: { name?: string; title?: string }[] =
    signatories.length > 0 ? signatories : [{}];
  for (const signatory of signingLines) {
    texts.push("", "", "_".repeat(28));
    if (signatory.name) texts.push(signatory.name);
    if (signatory.title) texts.push(signatory.title);
  }
  return texts;
};

const split = (model: TableModel, operation: Operation): void => {
  const { table, cell } = sourceOf(model, operation["blockId"]);
  if (cell.rowSpan === 1 && cell.columnSpan === 1)
    unsupported("a 1x1 cell cannot split");
  const { row, column, rowSpan, columnSpan } = cell;
  cell.rowSpan = 1;
  cell.columnSpan = 1;
  for (let r = row; r < row + rowSpan; r++) {
    for (let c = column; c < column + columnSpan; c++) {
      if (r === row && c === column) continue;
      table.cells.push({
        row: r,
        column: c,
        rowSpan: 1,
        columnSpan: 1,
        paragraphs: [""],
      });
    }
  }
};

/** Apply a receipt-confirmed table operation. Returns false for other operation types. */
export const applyTableOperation = (
  model: TableModel,
  operation: Operation,
): boolean => {
  switch (operation.type) {
    case "insertTable": {
      const position = operation["position"] === "before" ? "before" : "after";
      const blockId = String(operation["blockId"]);
      if (model.removedTextBoxBlocks.has(blockId)) return true;
      model.tables.splice(besideEarlierOnes(model, blockId, position), 0, {
        ...rectangularTable(operation["rows"] as string[][]),
        insertedBeside: blockId,
        insertedSide: position,
        ...(operation.id !== undefined && { insertedBy: operation.id }),
      });
      return true;
    }
    case "insertSignatureTable": {
      const parties = operation["parties"] as {
        name: string;
        signatories: { name?: string; title?: string }[];
      }[];
      const cells = parties.map((party, column) => ({
        row: 0,
        column,
        columnSpan: 1,
        rowSpan: 1,
        paragraphs: signatureCellTexts(party),
      }));
      if (cells.length === 0) unsupported("the signature table has no parties");
      const position = operation["position"] === "before" ? "before" : "after";
      const blockId = String(operation["blockId"]);
      model.tables.splice(besideEarlierOnes(model, blockId, position), 0, {
        insertedBeside: blockId,
        insertedSide: position,
        ...(operation.id !== undefined && { insertedBy: operation.id }),
        cells,
        height: 1,
        width: cells.length,
        sourceWidth: cells.length,
        sourceCells: cells.map(({ row, column, columnSpan, rowSpan }) => ({
          row,
          column,
          columnSpan,
          rowSpan,
        })),
        sourceColumns: cells.map((_, column) => column),
      });
      return true;
    }
    case "deleteTable": {
      const { table } = sourceOf(model, operation["blockId"]);
      model.tables.splice(model.tables.indexOf(table), 1);
      return true;
    }
    case "insertTableRow": {
      const {
        table,
        cell,
        row: sourceRow,
      } = sourceOf(model, operation["blockId"]);
      const boundary = cell.row + (operation["position"] === "before" ? 0 : 1);
      const crossing = table.cells.filter(
        (candidate) =>
          candidate.row < boundary &&
          candidate.row + candidate.rowSpan > boundary,
      );
      for (const candidate of table.cells) {
        if (crossing.includes(candidate)) candidate.rowSpan++;
        else if (candidate.row >= boundary) candidate.row++;
      }
      const free = Array.from(
        { length: table.width },
        (_, column) => column,
      ).filter(
        (column) =>
          !crossing.some(
            (candidate) =>
              candidate.column <= column &&
              candidate.column + candidate.columnSpan > column,
          ),
      );
      const texts = (operation["cellTexts"] as string[] | undefined) ?? [];
      const sourceBoundary =
        sourceRow + (operation["position"] === "before" ? 0 : 1);
      const sourceCrossing = table.sourceCells.filter(
        (candidate) =>
          candidate.row < sourceBoundary &&
          candidate.row + candidate.rowSpan > sourceBoundary,
      );
      const sourceFree = Array.from(
        { length: table.sourceWidth },
        (_, column) => column,
      ).filter(
        (column) =>
          !sourceCrossing.some(
            (candidate) =>
              candidate.column <= column &&
              candidate.column + candidate.columnSpan > column,
          ),
      );
      if (texts.length > sourceFree.length)
        unsupported("more row texts than new cells");
      const textBySourceColumn = new Map(
        sourceFree.map((column, index) => [column, texts[index] ?? ""]),
      );
      free.forEach((column) => {
        const sourceColumn = sourceColumnAt(table, column);
        let text = "";
        if (sourceColumn !== null) {
          const sourceText = textBySourceColumn.get(sourceColumn);
          if (sourceText === undefined) {
            panic(
              `Table oracle source column ${sourceColumn} has no row payload slot.`,
            );
          }
          text = sourceText;
        }
        table.cells.push({
          row: boundary,
          column,
          rowSpan: 1,
          columnSpan: 1,
          paragraphs: lines(text),
        });
      });
      table.height++;
      return true;
    }
    case "deleteTableRow": {
      const { table, cell } = sourceOf(model, operation["blockId"]);
      if (table.height <= 1) unsupported("deleting the last row");
      const removed = cell.row;
      const anchorRow = model.rows.find(
        (candidate) => candidate.id === operation["blockId"],
      )?.table;
      const nestedTables = new Set<Table>();
      if (anchorRow !== undefined) {
        for (const candidate of model.rows) {
          if (
            isNestedInTableRow(
              candidate,
              anchorRow.tableIndex,
              anchorRow.rowIndex,
            )
          ) {
            nestedTables.add(sourceOf(model, candidate.id).table);
          }
        }
      }
      // A span crossing the removed row shortens. If it started there,
      // the next row becomes its owner at the same resulting row index.
      table.cells = table.cells.filter(
        (candidate) => candidate.row !== removed || candidate.rowSpan > 1,
      );
      for (const candidate of table.cells) {
        if (candidate.row > removed) candidate.row--;
        else if (candidate.row + candidate.rowSpan > removed)
          candidate.rowSpan--;
      }
      table.height--;
      remergeVerticalContinuations(table);
      if (nestedTables.size > 0) {
        model.tables = model.tables.filter(
          (candidate) => !nestedTables.has(candidate),
        );
      }
      return true;
    }
    case "insertTableColumn": {
      const { table, cell } = sourceOf(model, operation["blockId"]);
      const boundary =
        operation["position"] === "before"
          ? cell.column
          : cell.column + cell.columnSpan;
      // A ragged row whose cells start after the boundary or end before it
      // keeps its empty grid there: a row has no gap between its cells, so
      // it takes no cell at the new column.
      const reaches = (row: number) => {
        const covering = table.cells.filter(
          (candidate) =>
            candidate.row <= row && candidate.row + candidate.rowSpan > row,
        );
        if (covering.length === 0) return false;
        const start = Math.min(...covering.map(({ column }) => column));
        const end = Math.max(
          ...covering.map(({ column, columnSpan }) => column + columnSpan),
        );
        return start <= boundary && boundary <= end;
      };
      const reaching = new Set(
        Array.from({ length: table.height }, (_, row) => row).filter(reaches),
      );
      const crossing = table.cells.filter(
        (candidate) =>
          candidate.column < boundary &&
          candidate.column + candidate.columnSpan > boundary,
      );
      for (const candidate of table.cells) {
        if (crossing.includes(candidate)) candidate.columnSpan++;
        else if (candidate.column >= boundary) candidate.column++;
      }
      const free = Array.from({ length: table.height }, (_, row) => row).filter(
        (row) =>
          reaching.has(row) &&
          !crossing.some(
            (candidate) =>
              candidate.row <= row && candidate.row + candidate.rowSpan > row,
          ),
      );
      const texts = (operation["cellTexts"] as string[] | undefined) ?? [];
      if (texts.length > free.length)
        unsupported("more column texts than new cells");
      free.forEach((row, index) =>
        table.cells.push({
          row,
          column: boundary,
          rowSpan: 1,
          columnSpan: 1,
          paragraphs: lines(texts[index] ?? ""),
        }),
      );
      table.sourceColumns.splice(boundary, 0, null);
      table.width++;
      return true;
    }
    case "deleteTableColumn": {
      const { table, cell } = sourceOf(model, operation["blockId"]);
      if (table.width <= 1) unsupported("deleting the last column");
      const column = cell.column;
      table.cells = table.cells.filter((candidate) => {
        if (candidate.column > column) candidate.column--;
        else if (candidate.column + candidate.columnSpan > column) {
          if (candidate.columnSpan === 1) return false;
          candidate.columnSpan--;
        }
        return true;
      });
      table.sourceColumns.splice(column, 1);
      table.width--;
      return true;
    }
    case "mergeTableCells":
      merge(model, operation);
      return true;
    case "splitTableCell":
      split(model, operation);
      return true;
    default: {
      // Inserting content into a covered continuation cell of a pending vertical
      // merge keeps the merged cells separate on accept (#5162).
      if (
        (operation.type === "insertAfterBlock" ||
          operation.type === "insertBeforeBlock" ||
          operation.type === "replaceBlock" ||
          operation.type === "replaceInBlock") &&
        typeof operation["blockId"] === "string" &&
        !model.rows.some((row) => row.id === operation["blockId"])
      ) {
        const addedText =
          operation.type === "replaceInBlock"
            ? String(operation["replace"] ?? "")
            : String(operation["text"] ?? "");
        const liveCell = model.liveRows?.find(
          (row) => row.id === operation["blockId"],
        )?.table;
        if (addedText !== "" && liveCell !== undefined) {
          const table = model.tables[liveCell.tableIndex];
          const owner = table?.cells.find(
            (candidate) =>
              candidate.rowSpan > 1 &&
              candidate.row < liveCell.rowIndex &&
              liveCell.rowIndex < candidate.row + candidate.rowSpan &&
              candidate.column <= liveCell.gridColumnIndex &&
              liveCell.gridColumnIndex <
                candidate.column + candidate.columnSpan,
          );
          if (table !== undefined && owner !== undefined) {
            const span = owner.rowSpan;
            owner.rowSpan = 1;
            for (let offset = 1; offset < span; offset += 1) {
              table.cells.push({
                row: owner.row + offset,
                column: owner.column,
                rowSpan: 1,
                columnSpan: owner.columnSpan,
              });
            }
          }
        }
      }
      return false;
    }
  }
};

const geometry = (table: Table) =>
  sorted(table).map((cell) => ({
    row: cell.row,
    column: cell.column,
    columnSpan: cell.columnSpan,
    rowSpan: cell.rowSpan,
  }));

/**
 * A table as a document can hold it: every row has a cell (a prediction that
 * leaves a row with none means the row is gone, and the rows after it move
 * up) and the width is what its cells reach (a grid column no cell uses is
 * invisible, and a writer may drop it).
 */
const holdable = (table: Table): Table => {
  const rows = [
    ...new Set(
      table.cells.flatMap(({ row, rowSpan }) =>
        Array.from({ length: rowSpan }, (_, offset) => row + offset),
      ),
    ),
  ].toSorted((left, right) => left - right);
  const rowAt = new Map(rows.map((row, index) => [row, index]));
  const cells = table.cells.map((cell) => ({
    ...cell,
    row: rowAt.get(cell.row) ?? cell.row,
  }));
  return {
    ...table,
    cells,
    height: rows.length,
    width: Math.max(
      0,
      ...cells.map(({ column, columnSpan }) => column + columnSpan),
    ),
  };
};

/** Compare every physical cell; blanks count even though the text oracle hides them. */
export const compareTableGeometry = (
  model: TableModel,
  actual: readonly Row[],
): string[] => {
  const got = modelFromRows(actual).tables.map(holdable);
  const expected = model.tables.map(holdable);
  const problems: string[] = [];
  if (got.length !== expected.length) {
    problems.push(`table count is ${got.length}, expected ${expected.length}`);
    return problems;
  }
  expected.forEach((table, index) => {
    const actualTable = got[index];
    if (!actualTable) return;
    if (
      table.height !== actualTable.height ||
      table.width !== actualTable.width ||
      JSON.stringify(geometry(table)) !== JSON.stringify(geometry(actualTable))
    ) {
      problems.push(
        `table ${index} geometry is ${JSON.stringify({ height: actualTable.height, width: actualTable.width, cells: geometry(actualTable) })}, expected ${JSON.stringify({ height: table.height, width: table.width, cells: geometry(table) })}`,
      );
      return;
    }
    const actualCells = new Map<string, string[]>();
    for (const row of actual) {
      if (row.table?.tableIndex !== index) continue;
      const key = cellKey(row.table);
      const texts = actualCells.get(key) ?? [];
      texts.push(row.text);
      actualCells.set(key, texts);
    }
    for (const cell of table.cells) {
      if (!cell.paragraphs) continue;
      const matching = actualTable.cells.find(
        (candidate) =>
          candidate.row === cell.row && candidate.column === cell.column,
      );
      if (!matching) continue;
      const location = actual.find(
        (row) =>
          row.table?.tableIndex === index &&
          row.table.rowIndex === cell.row &&
          row.table.gridColumnIndex === cell.column,
      )?.table;
      const texts = location ? actualCells.get(cellKey(location)) : undefined;
      if (JSON.stringify(texts) !== JSON.stringify(cell.paragraphs)) {
        problems.push(
          `table ${index} cell ${cell.row}:${cell.column} paragraphs are ${JSON.stringify(texts)}, expected ${JSON.stringify(cell.paragraphs)}`,
        );
      }
    }
  });
  return problems;
};

type SourceCellOwner = {
  table: SourceTableOwner;
  descendants: Set<string>;
  geometry?: CellGeometry;
};
type SourceTableOwner = { cells: SourceCellOwner[] };
type SourceParagraphOwner = {
  ancestors: readonly SourceCellOwner[];
  siblings: Map<number, SourceParagraphOwner>;
  index: number;
  id: string;
};
// Capture-only facts never enter snapshots or serialized flow fixtures.
const SOURCE_OWNERS = new WeakMap<Row, SourceParagraphOwner>();

type CaptureSourceOwnersOptions = {
  document: Parameters<typeof documentStories>[0];
  rows: readonly Row[];
};
/** Bind public live rows to the kernel's source block-list/cell paths, never inferred table ordinals. */
export const captureSourceOwners = ({
  document,
  rows,
}: CaptureSourceOwnersOptions): void => {
  const paragraphs = new Map<string, SourceParagraphOwner>();
  for (const story of documentStories(document)) {
    const tables = new Map<string, SourceTableOwner>();
    const cells = new Map<string, SourceCellOwner>();
    const lists = new Map<string, Map<number, SourceParagraphOwner>>();
    for (const { paragraph, list, index } of storyParagraphs(
      storyBody(document, story),
    )) {
      if (paragraph.paraId === undefined) continue;
      const ancestors: SourceCellOwner[] = [];
      for (const [depth, step] of list.entries()) {
        if (step.kind !== "tableCell") continue;
        const tableKey = JSON.stringify([list.slice(0, depth), step.block]);
        let table = tables.get(tableKey);
        if (table === undefined) {
          table = { cells: [] };
          tables.set(tableKey, table);
        }
        const sourceCellKey = JSON.stringify([tableKey, step.row, step.cell]);
        let cell = cells.get(sourceCellKey);
        if (cell === undefined) {
          cell = { table, descendants: new Set() };
          cells.set(sourceCellKey, cell);
          table.cells.push(cell);
        }
        cell.descendants.add(paragraph.paraId);
        ancestors.push(cell);
      }
      const listKey = JSON.stringify(list);
      let siblings = lists.get(listKey);
      if (siblings === undefined) {
        siblings = new Map();
        lists.set(listKey, siblings);
      }
      const owner = { ancestors, siblings, index, id: paragraph.paraId };
      siblings.set(index, owner);
      paragraphs.set(paragraph.paraId, owner);
    }
  }
  captureCellVMerge(document, rows);
  for (const row of rows) {
    const owner = paragraphs.get(row.id);
    if (owner === undefined) continue;
    SOURCE_OWNERS.set(row, owner);
    const cell = owner.ancestors.at(-1);
    if (cell !== undefined && row.table !== undefined) {
      const sourceGeometry = {
        row: row.table.rowIndex,
        column: row.table.gridColumnIndex,
        rowSpan: row.table.rowSpan,
        columnSpan: row.table.columnSpan,
      };
      if (
        cell.geometry !== undefined &&
        JSON.stringify(cell.geometry) !== JSON.stringify(sourceGeometry)
      )
        panic(`Source cell geometry disagrees at ${row.id}.`);
      cell.geometry = sourceGeometry;
    }
  }
};

const FOOTPRINT_KINDS = {
  replaceInBlock: "addressed",
  replaceRange: "addressed",
  formatRange: "addressed",
  commentOnRange: "addressed",
  commentOnBlock: "addressed",
  insertAfterBlock: "addressed",
  insertBeforeBlock: "addressed",
  replaceBlock: "addressed",
  deleteBlock: "addressed",
  splitBlock: "addressed",
  mergeBlockWithNext: "paragraph-join",
  setBlockParagraphProperties: "addressed",
  insertTable: "addressed",
  insertSignatureTable: "addressed",
  insertTableRow: "none",
  insertTableColumn: "none",
  deleteTable: "table",
  deleteTableRow: "row",
  deleteTableColumn: "column",
  mergeTableCells: "merge-cells",
  splitTableCell: "cell",
  deleteNote: "addressed",
} as const satisfies Record<FolioDocumentOperationType, string>;

const isFootprintOperation = (
  type: string,
): type is keyof typeof FOOTPRINT_KINDS => Object.hasOwn(FOOTPRINT_KINDS, type);

type SourceOperationFootprintOptions = {
  rows: readonly Row[];
  operation: Operation;
  /** A destination proof cannot classify a source group whose ancestry was not captured. */
  requiredParagraphIds?: readonly string[];
};
/** Source IDs whose destination/quote can change, including nested cell descendants. */
export const sourceOperationFootprint = ({
  rows,
  operation,
  requiredParagraphIds = [],
}: SourceOperationFootprintOptions):
  | { type: "known"; ids: ReadonlySet<string> }
  | { type: "unsupported"; reason: string } => {
  if (!isFootprintOperation(operation.type))
    return {
      type: "unsupported",
      reason: `Unclassified operation ${operation.type}`,
    };
  const kind = FOOTPRINT_KINDS[operation.type];
  const range = operation["range"];
  const blockId =
    typeof range === "object" && range !== null && "blockId" in range
      ? range.blockId
      : operation["blockId"];
  const ids = new Set<string>();
  if (typeof blockId === "string") ids.add(blockId);
  if (kind === "none") return { type: "known", ids: new Set() };
  if (kind === "addressed") return { type: "known", ids };
  const rowsById = new Map(rows.map((row) => [row.id, row]));
  if (rowsById.size !== rows.length)
    return {
      type: "unsupported",
      reason: "Source rows repeat a paragraph identity",
    };
  for (const id of requiredParagraphIds) {
    const row = rowsById.get(id);
    if (row === undefined || !SOURCE_OWNERS.has(row))
      return {
        type: "unsupported",
        reason: `No captured ancestry for joined paragraph ${id}`,
      };
  }
  const anchor =
    typeof blockId === "string" ? rowsById.get(blockId) : undefined;
  const owner = anchor === undefined ? undefined : SOURCE_OWNERS.get(anchor);
  if (owner === undefined)
    return {
      type: "unsupported",
      reason: `No captured source ownership for ${String(blockId)}`,
    };
  if (kind === "paragraph-join") {
    const next = owner.siblings.get(owner.index + 1);
    if (next === undefined)
      return {
        type: "unsupported",
        reason: `No adjacent source paragraph after ${owner.id}`,
      };
    ids.add(next.id);
    return { type: "known", ids };
  }
  const cell = owner.ancestors.at(-1);
  if (cell === undefined || cell.geometry === undefined)
    return {
      type: "unsupported",
      reason: `No captured cell geometry for ${owner.id}`,
    };
  if (kind === "cell") return { type: "known", ids: cell.descendants };
  if (kind === "table")
    return {
      type: "known",
      ids: new Set(
        cell.table.cells.flatMap((source) => [...source.descendants]),
      ),
    };
  if (kind !== "row" && kind !== "column" && kind !== "merge-cells") {
    const unhandled: never = kind;
    return panic(`Unknown source footprint ${String(unhandled)}`);
  }
  let rectangle = {
    top: cell.geometry.row,
    bottom: cell.geometry.row + 1,
    left: cell.geometry.column,
    right: cell.geometry.column + 1,
  };
  if (kind === "merge-cells") {
    const endId = operation["endBlockId"];
    const endRow = typeof endId === "string" ? rowsById.get(endId) : undefined;
    const endCell =
      endRow === undefined
        ? undefined
        : SOURCE_OWNERS.get(endRow)?.ancestors.at(-1);
    if (
      endId !== undefined &&
      (endCell === undefined ||
        endCell.table !== cell.table ||
        endCell.geometry === undefined)
    )
      return {
        type: "unsupported",
        reason: `No matching source end cell ${String(endId)}`,
      };
    rectangle = mergeRectangle({
      start: cell.geometry,
      end: endCell?.geometry,
      rowCount: operation["rowCount"],
    });
  }
  for (const candidate of cell.table.cells) {
    if (candidate.geometry === undefined) {
      if ([...candidate.descendants].some((id) => rowsById.has(id)))
        return {
          type: "unsupported",
          reason: "A readable source cell has no direct geometry anchor",
        };
      continue;
    }
    const candidateGeometry = candidate.geometry;
    const rowOverlap =
      candidateGeometry.row < rectangle.bottom &&
      candidateGeometry.row + candidateGeometry.rowSpan > rectangle.top;
    const columnOverlap =
      candidateGeometry.column < rectangle.right &&
      candidateGeometry.column + candidateGeometry.columnSpan > rectangle.left;
    if (
      (kind === "row" && rowOverlap) ||
      (kind === "column" && columnOverlap) ||
      (kind === "merge-cells" && rowOverlap && columnOverlap)
    )
      for (const id of candidate.descendants) ids.add(id);
  }
  return { type: "known", ids };
};

/** Whether `row` lives inside a nested table hosted by `(tableIndex, rowIndex)`. */
export const isNestedInTableRow = (
  row: Row,
  tableIndex: number,
  rowIndex: number,
): boolean =>
  row.tableAncestors?.some(
    (ancestor) =>
      ancestor.tableIndex === tableIndex && ancestor.rowIndex === rowIndex,
  ) === true;

const cellHasNestedBlock = (blocks: readonly BlockContent[]): boolean =>
  blocks.some((block) => {
    if (block.type === "table") return true;
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      return cellHasNestedBlock(block.content);
    }
    return false;
  });

const cellVMergeKind = (tc: TableCell): "restart" | "continue" | undefined => {
  if (tc.structuralChange?.type === "tableCellMerge") {
    if (tc.structuralChange.verticalMerge === "rest") return "restart";
    if (tc.structuralChange.verticalMerge === "continue") return "continue";
    return undefined;
  }
  const vMerge = tc.formatting?.vMerge;
  return vMerge === "restart" || vMerge === "continue" ? vMerge : undefined;
};

const captureCellVMerge = (
  document: Parameters<typeof documentStories>[0],
  rows: readonly Row[],
): void => {
  const byCell = new Map<string, Row[]>();
  for (const row of rows) {
    if (row.table === undefined) continue;
    const key = cellKey(row.table);
    const list = byCell.get(key) ?? [];
    list.push(row);
    byCell.set(key, list);
  }
  if (byCell.size === 0) return;
  let nextTableIndex = 0;
  const walkBlocks = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (block.type === "table") {
        const tableIndex = nextTableIndex;
        nextTableIndex += 1;
        for (const [rowIndex, tr] of block.rows.entries()) {
          for (const [cellIndex, tc] of tr.cells.entries()) {
            const vMerge = cellVMergeKind(tc);
            if (vMerge !== undefined) {
              const cellRows =
                byCell.get(`${tableIndex}:${rowIndex}:${cellIndex}`) ?? [];
              const occupied =
                cellRows.some((row) => row.text !== "") ||
                cellHasNestedBlock(tc.content);
              for (const row of cellRows) {
                row.cellVMerge = { kind: vMerge, occupied };
              }
            }
            walkBlocks(tc.content);
          }
        }
      } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
        walkBlocks(block.content);
      }
    }
  };
  walkBlocks(document.package.document.content);
};

/**
 * After removing a row that held an occupied `w:vMerge` continuation cell,
 * an adjacent `restart` and empty `continue` cell in the same column merge
 * back on accept, while any remaining occupied continuation cell stays split.
 */
const remergeVerticalContinuations = (table: Table): void => {
  if (!table.cells.some((cell) => cell.vMerge === "continue")) return;
  const byColumn = new Map<number, Cell[]>();
  for (const cell of table.cells) {
    const list = byColumn.get(cell.column) ?? [];
    list.push(cell);
    byColumn.set(cell.column, list);
  }
  const absorbed = new Set<Cell>();
  for (const columnCells of byColumn.values()) {
    columnCells.sort((left, right) => left.row - right.row);
    let activeRestart: Cell | undefined;
    for (const cell of columnCells) {
      if (cell.vMerge === "restart") {
        activeRestart = cell;
      } else if (cell.vMerge === "continue" && activeRestart !== undefined) {
        if (
          cell.occupied !== true &&
          cell.columnSpan === activeRestart.columnSpan &&
          cell.row === activeRestart.row + activeRestart.rowSpan
        ) {
          activeRestart.rowSpan += cell.rowSpan;
          absorbed.add(cell);
        } else {
          activeRestart = undefined;
        }
      } else {
        activeRestart = undefined;
      }
    }
  }
  if (absorbed.size > 0) {
    table.cells = table.cells.filter((cell) => !absorbed.has(cell));
  }
};
