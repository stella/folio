import type { Mark, Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";
import {
  columnIsHeader,
  removeColumn,
  rowIsHeader,
  TableMap,
  tableNodeTypes,
} from "prosemirror-tables";

import { addTrackedDeletionMark } from "../prosemirror/addTrackedDeletionMark";
import { markStructuralChange } from "../prosemirror/paragraphChangeTrackerMeta";
import {
  markRowsEmptiedInBatch,
  omittedSlotTakingColumn,
  reconcileTableGridAfterColumnInsertion,
  reconcileTableGridAfterColumnRemoval,
  removeRowsWithoutCells,
  removeTableRow,
  type RowsEmptiedInBatch,
} from "../prosemirror/tableGridMutation";
import { sliceText } from "../utils/sliceText";
import { stripBlockIdentityAttrs } from "./block-identity";
import {
  findEnclosingTableCell,
  findEnclosingTableRow,
  type TableRowTarget,
} from "./table-targets";
import {
  tableCellShapeFrom,
  tableRowFromTemplate,
  type TableStructureRevision,
} from "./table-template";

export type TableRowInsertion = {
  tableStart: number;
  rowPosition: number;
  rowType: PMNode["type"];
  cells: readonly PMNode[];
  /**
   * The character formatting each cell's text takes, by cell: the first run
   * of the neighbouring row's cell in that column, empty without one.
   */
  runMarks: readonly (readonly Mark[])[];
  rowspanUpdates: readonly number[];
  /**
   * The table's column count, which is not `cells.length`: a column can have
   * no cell in this row at all, when a `rowspan` from a row above reaches down
   * through it. A template row has to span all of it.
   *
   * `cellTexts` is sized against `cells.length` instead, because the nth text
   * fills the nth cell the row has: a text past the last one has nowhere to
   * go, and is refused rather than dropped.
   */
  columnCount: number;
};

export type TableRowDeletion = Omit<TableRowTarget, "table">;

export type TableColumnInsertion = {
  tablePosition: number;
  columnIndex: number;
};

export type TableColumnDeletion = TableColumnInsertion;

type TableRowColumnMutationResult =
  | {
      type: "applied";
      transaction: Transaction;
      revisionId: number | null;
      /** Every revision written: a column change writes one per cell. */
      revisionIds: readonly number[];
    }
  | { type: "unsupported" };

/**
 * The revision of the `index`th cell a column change marks. The save writes
 * each cell's marker as a revision of its own, and each is accepted or
 * rejected on its own; the reviewer's revisions are those from the start.
 */
const cellRevision = (
  revision: TableStructureRevision,
  index: number,
): TableStructureRevision => ({
  ...revision,
  revisionId: revision.revisionId + index,
});

type TableColumnInsertionResult =
  TableRowColumnMutationResult | { type: "payloadDoesNotFit"; message: string };

const UNPLACED_TEXT_PREVIEW_LENGTH = 40;

const previewCellText = (text: string): string =>
  JSON.stringify(
    text.length > UNPLACED_TEXT_PREVIEW_LENGTH
      ? `${sliceText({ text, units: "codeUnits", end: UNPLACED_TEXT_PREVIEW_LENGTH })}…`
      : text,
  );

type DescribeUnplacedCellTextsOptions = {
  cellTexts: readonly string[] | undefined;
  /** Cells the new row or column actually has. */
  capacity: number;
  target: "row" | "column";
};

/**
 * Name the `cellTexts` a new row or column has no cell for, or `null` when
 * every one of them has a place.
 *
 * A row is narrower than the table where a vertical merge from above reaches
 * through it, and a column is shorter than the table where a horizontal merge
 * spans across it; the merged cell takes that slot, so the texts are counted
 * against the cells that are really built. Anything past the last one would
 * be dropped by an operation reported as applied.
 */
export const describeUnplacedCellTexts = ({
  cellTexts,
  capacity,
  target,
}: DescribeUnplacedCellTextsOptions): string | null => {
  if (cellTexts === undefined || cellTexts.length <= capacity) {
    return null;
  }
  const unplaced = cellTexts
    .slice(capacity)
    .map(
      (text, offset) =>
        `cellTexts[${capacity + offset}] ${previewCellText(text)}`,
    );
  const cause =
    target === "row"
      ? "a merged cell from the row above reaches through the rest"
      : "a merged cell spans across the rest";
  return `the new ${target} has ${capacity} cell${capacity === 1 ? "" : "s"} (${cause}), so ${unplaced.join(", ")} would not be placed`;
};

export const getTableColumnCoordinateKey = ({
  tablePosition,
  columnIndex,
}: TableColumnInsertion): string => `${tablePosition}:${columnIndex}`;

type FindTableColumnInsertionOptions = {
  doc: PMNode;
  blockFrom: number;
  position: "after" | "before";
};

export const findTableColumnInsertion = ({
  doc,
  blockFrom,
  position,
}: FindTableColumnInsertionOptions):
  | (TableColumnInsertion & {
      boundaryPosition: number;
    })
  | null => {
  const target = findEnclosingTableCell(doc, blockFrom);
  if (!target) {
    return null;
  }
  return {
    tablePosition: target.tablePosition,
    columnIndex:
      position === "before" ? target.leftColumnIndex : target.rightColumnIndex,
    boundaryPosition:
      position === "before" ? target.cellPosition : target.cellEndPosition,
  };
};

type FindTableRowInsertionOptions = FindTableColumnInsertionOptions;

export const findTableRowInsertion = ({
  doc,
  blockFrom,
  position,
}: FindTableRowInsertionOptions): TableRowInsertion | null => {
  const target = findEnclosingTableRow(doc, blockFrom);
  if (!target) {
    return null;
  }
  const map = TableMap.get(target.table);
  const rowIndex =
    position === "before" ? target.rowIndex : target.rowIndex + 1;
  return buildTableRowInsertion({
    map,
    table: target.table,
    tableStart: target.tableStart,
    rowIndex,
  });
};

type ApplyTableRowInsertionOptions = {
  tr: Transaction;
  insertion: TableRowInsertion;
  cellTexts: readonly string[] | undefined;
  revision: TableStructureRevision | null;
  /**
   * The row to place, when the caller has one — a comparison adding a row the
   * target document already holds. Its `w:trPr` and per-cell `w:tcPr` travel
   * with it; `cellTexts` builds the row from the neighbouring one when it is
   * absent or does not fit this table's grid.
   */
  template?: PMNode;
};

export const applyTableRowInsertion = ({
  tr,
  insertion,
  cellTexts,
  revision,
  template,
}: ApplyTableRowInsertionOptions): TableRowColumnMutationResult => {
  // A vertical merge crossing the insertion point grows by the new row in
  // both modes. Tracked, that needs no record of its own: the merge reaches
  // the new row through a continuation cell inside the inserted `w:tr`, so a
  // reject that removes the row shortens the merge with it, exactly as
  // `removeTableRow` does here.
  const liveRowspanUpdates: {
    position: number;
    cell: PMNode;
    rowspan: number;
  }[] = [];
  for (const updatePosition of insertion.rowspanUpdates) {
    const cellPosition = insertion.tableStart + updatePosition;
    const liveCell = tr.doc.nodeAt(cellPosition);
    const rowspan: unknown = liveCell?.attrs["rowspan"];
    if (!liveCell || typeof rowspan !== "number") {
      return { type: "unsupported" };
    }
    liveRowspanUpdates.push({
      position: cellPosition,
      cell: liveCell,
      rowspan,
    });
  }

  for (const update of liveRowspanUpdates) {
    tr.setNodeMarkup(update.position, undefined, {
      ...update.cell.attrs,
      rowspan: update.rowspan + 1,
    });
  }

  const rowAttrs = revision
    ? {
        trIns: revision,
      }
    : null;
  // A template spans the whole grid, so it only fits a row no merge crosses:
  // under one it would put a cell in a column the merge already occupies.
  const templated =
    template === undefined || insertion.rowspanUpdates.length > 0
      ? null
      : tableRowFromTemplate({ template, columnCount: insertion.columnCount });
  const row = templated
    ? templated.type.create(
        { ...templated.attrs, ...rowAttrs },
        templated.content,
      )
    : populateTableRow(
        insertion.rowType.create(rowAttrs, insertion.cells),
        cellTexts,
        insertion.runMarks,
      );
  tr.insert(insertion.rowPosition, row);
  if (revision) {
    markTableRowContent({
      tr,
      rowPosition: insertion.rowPosition,
      kind: "insertion",
      revision,
    });
  }
  return applied(tr, revision);
};

export type MarkTableRowContentOptions = {
  tr: Transaction;
  rowPosition: number;
  kind: "insertion" | "deletion";
  revision: TableStructureRevision;
};

/**
 * Mark the runs inside a row whose structural revision was just written.
 *
 * Word records a tracked row insertion or deletion twice: on the row
 * (`w:trPr/w:ins` | `w:trPr/w:del`) AND around every run in its cells
 * (`w:ins` | `w:del`, the latter with `w:delText`). A consumer that reads only
 * run-level revisions — which is most of them — keeps a deleted row's text on
 * accept and an inserted row's text on reject when the row marker stands
 * alone, so the two must always be written together.
 *
 * Two kinds of run stay unmarked. A run that already carries a revision of the
 * same kind keeps it, because overwriting would drop the earlier revision; a
 * pending insertion inside a deleted row is marked deleted as well (`w:ins >
 * w:del`), as `deleteBlock` marks one inside a deleted paragraph, so every
 * reader leaves it out with the rest of the row. A cell that spans into the
 * row below survives the deletion — `removeTableRow` moves it down and
 * shortens its span — so marking its text would delete content the accepted
 * document must still hold.
 */
export const markTableRowContent = ({
  tr,
  rowPosition,
  kind,
  revision,
}: MarkTableRowContentOptions): void => {
  const row = tr.doc.nodeAt(rowPosition);
  const markType = tr.doc.type.schema.marks[kind];
  if (!row || row.type.spec["tableRole"] !== "row" || !markType) {
    return;
  }
  const mark = markType.create({
    revisionId: revision.revisionId,
    author: revision.author,
    date: revision.date,
    ...(revision.initials != null && { initials: revision.initials }),
    ...(revision.provenance != null && { provenance: revision.provenance }),
    ...(revision.suggestionId != null && {
      suggestionId: revision.suggestionId,
    }),
  });
  const contentFrom = rowPosition + 1;
  const markable: { from: number; to: number }[] = [];
  let wholeRowMarkable = true;
  row.descendants((node, offset) => {
    if (isRowSpanningCell(node)) {
      wholeRowMarkable = false;
      return false;
    }
    if (!node.isInline) {
      return true;
    }
    if (node.marks.some(isTrackedChangeMark)) {
      wholeRowMarkable = false;
      if (kind === "insertion") {
        return false;
      }
    }
    const from = contentFrom + offset;
    markable.push({ from, to: from + node.nodeSize });
    return false;
  });
  if (wholeRowMarkable) {
    if (kind === "deletion") {
      addTrackedDeletionMark({
        insertionPolicy: "preserve-pending",
        tr,
        from: contentFrom,
        to: rowPosition + row.nodeSize - 1,
        mark,
      });
    } else {
      tr.addMark(contentFrom, rowPosition + row.nodeSize - 1, mark);
    }
    return;
  }
  for (const range of markable) {
    if (kind === "deletion")
      addTrackedDeletionMark({
        insertionPolicy: "preserve-pending",
        tr,
        ...range,
        mark,
      });
    else tr.addMark(range.from, range.to, mark);
  }
};

const isTrackedChangeMark = (mark: Mark): boolean =>
  mark.type.name === "insertion" || mark.type.name === "deletion";

const isRowSpanningCell = (node: PMNode): boolean => {
  const role = node.type.spec["tableRole"];
  return (
    (role === "cell" || role === "header_cell") &&
    Number(node.attrs["rowspan"]) > 1
  );
};

type ApplyTableColumnInsertionOptions = {
  tr: Transaction;
  insertion: TableColumnInsertion;
  cellTexts: readonly string[] | undefined;
  revision: TableStructureRevision | null;
};

export const applyTableColumnInsertion = ({
  tr,
  insertion,
  cellTexts,
  revision,
}: ApplyTableColumnInsertionOptions): TableColumnInsertionResult => {
  const tablePosition = tr.mapping.map(insertion.tablePosition, 1);
  const table = tr.doc.nodeAt(tablePosition);
  if (!table || table.type.spec["tableRole"] !== "table") {
    return { type: "unsupported" };
  }

  const map = TableMap.get(table);
  if (insertion.columnIndex >= 0 && insertion.columnIndex <= map.width) {
    const overflow = describeUnplacedCellTexts({
      cellTexts,
      capacity: getInsertedPhysicalColumnRows(map, table, insertion.columnIndex)
        .length,
      target: "column",
    });
    if (overflow !== null) {
      return { type: "payloadDoesNotFit", message: overflow };
    }
  }
  const actions = buildTableColumnInsertionActions({
    map,
    table,
    columnIndex: insertion.columnIndex,
    cellTexts,
  });
  if (
    !actions ||
    (revision && actions.some(({ type }) => type === "setColspan"))
  ) {
    return { type: "unsupported" };
  }

  const mapFrom = tr.mapping.maps.length;
  let markedCells = 0;
  for (const action of actions) {
    const position = tr.mapping
      .slice(mapFrom)
      .map(tablePosition + 1 + action.position);
    if (action.type === "setColspan") {
      tr.setNodeMarkup(position, undefined, action.attrs);
      continue;
    }
    if (action.type === "growOmittedSlot") {
      tr.setNodeAttribute(position, "colspan", action.colspan);
      continue;
    }

    const cell = revision
      ? action.cell.type.create(
          {
            ...action.cell.attrs,
            cellMarker: {
              kind: "ins",
              info: cellRevision(revision, markedCells++),
            },
          },
          action.cell.content,
        )
      : action.cell;
    tr.insert(position, cell);
  }
  reconcileTableGridAfterColumnInsertion({
    tr,
    tablePosition,
    previousTable: table,
    insertedColumn: insertion.columnIndex,
  });
  return applied(tr, revision, markedCells);
};

type ApplyTableColumnInsertionsOptions = ApplyTableColumnInsertionOptions & {
  /** How many adjacent columns go in at the insertion, left to right. */
  columnCount: number;
};

/**
 * `columnCount` adjacent columns at `insertion`, each inserted right of the
 * one before it, with revision ids of its own. `cellTexts` are in reading
 * order: row by row, left to right within a row.
 */
export const applyTableColumnInsertions = ({
  tr,
  insertion,
  columnCount,
  cellTexts,
  revision,
}: ApplyTableColumnInsertionsOptions): TableColumnInsertionResult => {
  if (columnCount === 1)
    return applyTableColumnInsertion({ tr, insertion, cellTexts, revision });
  const table = tr.doc.nodeAt(tr.mapping.map(insertion.tablePosition, 1));
  if (!table || table.type.spec["tableRole"] !== "table") {
    return { type: "unsupported" };
  }
  const map = TableMap.get(table);
  if (insertion.columnIndex < 0 || insertion.columnIndex > map.width) {
    return { type: "unsupported" };
  }
  const rows = getInsertedPhysicalColumnRows(
    map,
    table,
    insertion.columnIndex,
  ).length;
  const overflow = describeUnplacedCellTexts({
    cellTexts,
    capacity: rows * columnCount,
    target: "column",
  });
  if (overflow !== null) {
    return { type: "payloadDoesNotFit", message: overflow };
  }
  const textsOf = (column: number) => {
    if (cellTexts === undefined) return undefined;
    const texts: string[] = [];
    for (let row = 0; row < rows; row++) {
      const text = cellTexts[row * columnCount + column];
      if (text === undefined) break;
      texts.push(text);
    }
    return texts;
  };
  let transaction = tr;
  const revisionIds: number[] = [];
  for (let column = 0; column < columnCount; column++) {
    const result = applyTableColumnInsertion({
      tr: transaction,
      insertion: { ...insertion, columnIndex: insertion.columnIndex + column },
      cellTexts: textsOf(column),
      revision:
        revision === null ? null : cellRevision(revision, revisionIds.length),
    });
    if (result.type !== "applied") return result;
    transaction = result.transaction;
    revisionIds.push(...result.revisionIds);
  }
  return {
    type: "applied",
    transaction,
    revisionId: revisionIds.at(0) ?? null,
    revisionIds,
  };
};

type ApplyTableColumnDeletionOptions = {
  tr: Transaction;
  deletion: TableColumnDeletion;
  insertedColumnCount: number;
  revision: TableStructureRevision | null;
  /** Where to defer closing rows the deletion leaves without cells, when it runs in a batch. */
  emptiedRows?: RowsEmptiedInBatch;
};

export const applyTableColumnDeletion = ({
  tr,
  deletion,
  insertedColumnCount,
  revision,
  emptiedRows,
}: ApplyTableColumnDeletionOptions):
  TableRowColumnMutationResult | PendingTableChange => {
  const tablePosition = tr.mapping.map(deletion.tablePosition, 1);
  const table = tr.doc.nodeAt(tablePosition);
  if (!table || table.type.spec["tableRole"] !== "table") {
    return { type: "unsupported" };
  }

  const map = TableMap.get(table);
  const columnIndex = deletion.columnIndex + insertedColumnCount;
  if (columnIndex < 0 || columnIndex >= map.width) {
    return { type: "unsupported" };
  }

  if (revision) {
    const cells = getTableColumnDeletionCellPositions({
      map,
      table,
      columnIndex,
    });
    switch (cells.type) {
      case "unsupported":
        return cells;
      case "pendingTableChange":
        return {
          type: "pendingTableChange",
          message:
            "A cell of the column already carries a structural revision.",
        };
      case "cells":
        break;
      default: {
        const unreachable: never = cells;
        return unreachable;
      }
    }
    const cellPositions = cells.positions;
    for (const [index, cellPosition] of cellPositions.entries()) {
      tr.setNodeAttribute(tablePosition + 1 + cellPosition, "cellMarker", {
        kind: "del",
        info: cellRevision(revision, index),
      });
    }
    markStructuralChange(tr);
    return applied(tr, revision, cellPositions.length);
  }

  if (map.width === 1) {
    const transaction = deleteTableNode({ tr, tablePosition, table });
    return transaction ? applied(transaction, null) : { type: "unsupported" };
  }
  removeColumn(
    tr,
    {
      map,
      table,
      tableStart: tablePosition + 1,
      left: columnIndex,
      top: 0,
      right: columnIndex + 1,
      bottom: map.height,
    },
    columnIndex,
  );
  reconcileTableGridAfterColumnRemoval({
    tr,
    tablePosition,
    previousTable: table,
    removedColumn: columnIndex,
  });
  if (emptiedRows) {
    markRowsEmptiedInBatch({
      tr,
      tablePosition,
      previousTable: table,
      emptied: emptiedRows,
    });
  } else {
    removeRowsWithoutCells(tr, tablePosition, table);
  }
  return applied(tr, null);
};

type ApplyTableRowDeletionOptions = {
  tr: Transaction;
  deletion: TableRowDeletion;
  revision: TableStructureRevision | null;
};

/**
 * A tracked row or column deletion over a row or cell already pending
 * insertion or deletion reports that pending change: each holds one such
 * record.
 */
type PendingTableChange = { type: "pendingTableChange"; message: string };

type TableRowDeletionResult = TableRowColumnMutationResult | PendingTableChange;

export const applyTableRowDeletion = ({
  tr,
  deletion,
  revision,
}: ApplyTableRowDeletionOptions): TableRowDeletionResult => {
  if (revision) {
    const rowPosition = tr.mapping.map(deletion.rowPosition);
    const row = tr.doc.nodeAt(rowPosition);
    if (!row || row.type.spec["tableRole"] !== "row") {
      return { type: "unsupported" };
    }
    if (row.attrs["trIns"] != null || row.attrs["trDel"] != null) {
      return {
        type: "pendingTableChange",
        message: "A row already carries a structural revision.",
      };
    }
    tr.setNodeAttribute(rowPosition, "trDel", revision);
    markTableRowContent({ tr, rowPosition, kind: "deletion", revision });
    markStructuralChange(tr);
    return applied(tr, revision);
  }

  // Located through what the batch has applied, as the tracked path is: a row
  // another operation inserted at this row's boundary lands before it and
  // takes its index, and deleting by the index read before the batch would
  // delete that new row instead.
  const at = tr.doc.resolve(tr.mapping.map(deletion.rowPosition));
  const table = at.parent;
  if (
    table.type.spec["tableRole"] !== "table" ||
    at.nodeAfter?.type.spec["tableRole"] !== "row"
  ) {
    return { type: "unsupported" };
  }
  const tablePosition = at.before();
  if (table.childCount === 1) {
    const transaction = deleteTableNode({ tr, tablePosition, table });
    return transaction ? applied(transaction, null) : { type: "unsupported" };
  }

  removeTableRow(
    tr,
    { map: TableMap.get(table), table, tableStart: at.start() },
    at.index(),
  );
  return applied(tr, null);
};

const applied = (
  transaction: Transaction,
  revision: TableStructureRevision | null,
  revisionCount = 1,
): TableRowColumnMutationResult => ({
  type: "applied",
  transaction,
  revisionId: revision?.revisionId ?? null,
  revisionIds: revision
    ? Array.from(
        { length: revisionCount },
        (_, index) => revision.revisionId + index,
      )
    : [],
});

type DeleteTableNodeOptions = {
  tr: Transaction;
  tablePosition: number;
  table: PMNode;
};

const deleteTableNode = ({
  tr,
  tablePosition,
  table,
}: DeleteTableNodeOptions): Transaction | null => {
  const tableEnd = tablePosition + table.nodeSize;
  const resolved = tr.doc.resolve(tablePosition);
  const parent = resolved.parent;
  const tableIndex = resolved.index();
  if (parent.canReplace(tableIndex, tableIndex + 1)) {
    return tr.delete(tablePosition, tableEnd);
  }
  const emptyParagraph = tr.doc.type.schema.nodes["paragraph"]?.createAndFill();
  if (
    !emptyParagraph ||
    !parent.canReplaceWith(
      tableIndex,
      tableIndex + 1,
      emptyParagraph.type,
      emptyParagraph.marks,
    )
  ) {
    return null;
  }
  return tr.replaceWith(tablePosition, tableEnd, emptyParagraph);
};

type BuildTableRowInsertionOptions = {
  map: TableMap;
  table: PMNode;
  tableStart: number;
  rowIndex: number;
};

const buildTableRowInsertion = ({
  map,
  table,
  tableStart,
  rowIndex,
}: BuildTableRowInsertionOptions): TableRowInsertion | null => {
  const cells: PMNode[] = [];
  const runMarks: (readonly Mark[])[] = [];
  const rowspanUpdates: number[] = [];
  let referenceRow: number | null = rowIndex > 0 ? -1 : 0;
  if (rowIsHeader(map, table, rowIndex + referenceRow)) {
    referenceRow = rowIndex === 0 || rowIndex === map.height ? null : 0;
  }
  for (
    let col = 0, index = map.width * rowIndex;
    col < map.width;
    col++, index++
  ) {
    if (
      rowIndex > 0 &&
      rowIndex < map.height &&
      map.map[index] === map.map[index - map.width]
    ) {
      const cellPosition = map.map[index];
      if (cellPosition === undefined) {
        return null;
      }
      const cell = table.nodeAt(cellPosition);
      if (!cell) {
        return null;
      }
      const colspan: unknown = cell.attrs["colspan"];
      if (typeof colspan !== "number" || colspan < 1) {
        return null;
      }
      rowspanUpdates.push(cellPosition);
      col += colspan - 1;
      index += colspan - 1;
      continue;
    }
    const referencePosition =
      referenceRow === null
        ? undefined
        : map.map[index + referenceRow * map.width];
    const reference =
      referencePosition === undefined ? null : table.nodeAt(referencePosition);
    // The new cell looks like the one beside it: a cell from nothing shows in
    // the document defaults, beside cells in the table's own widths, style
    // and run formatting.
    const shape =
      reference === null || referencePosition === undefined
        ? null
        : tableCellShapeFrom({
            neighbour: reference,
            columnOffset: col - map.colCount(referencePosition),
          });
    const cell =
      shape?.cell ??
      reference?.type.createAndFill() ??
      tableNodeTypes(table.type.schema).cell.createAndFill();
    if (!cell) {
      return null;
    }
    cells.push(cell);
    runMarks.push(shape?.runMarks ?? []);
  }
  if (cells.length === 0) {
    return null;
  }
  let rowPosition = tableStart;
  for (let index = 0; index < rowIndex; index++) {
    rowPosition += table.child(index).nodeSize;
  }
  return {
    tableStart,
    rowPosition,
    rowType: tableNodeTypes(table.type.schema).row,
    cells,
    runMarks,
    rowspanUpdates,
    columnCount: map.width,
  };
};

const CELL_LINE_BREAK_PATTERN = /\r\n|\r|\n/;

/**
 * Split one cell's text into the paragraphs it describes, one string each.
 *
 * A cell holds paragraphs, not lines: a line break starts a new one, and a
 * blank line is a blank paragraph, exactly as `text: ""` is for an insertion.
 *
 * This is deliberately not the prose rule `insertAfterBlock` follows, where a
 * blank line between two model-written clauses is formatting noise and is
 * dropped. A cell's text is read off a cell that HAS those paragraphs, so
 * dropping one would lose a block that was there.
 */
export const splitCellParagraphTexts = (text: string): string[] =>
  text.split(CELL_LINE_BREAK_PATTERN);

/**
 * Fill the new row's cells from `cellTexts`, in order: the nth text goes in
 * the nth cell the row actually has, which is how a caller reading the row
 * through the block snapshot counts them (`table.cellIndex`). Cells the caller
 * did not name stay empty. The resolver has already refused more texts than
 * cells ({@link describeUnplacedCellTexts}).
 */
const populateTableRow = (
  row: PMNode,
  cellTexts: readonly string[] | undefined,
  runMarks: readonly (readonly Mark[])[],
): PMNode => {
  if (cellTexts === undefined) {
    return row;
  }
  const cells: PMNode[] = [];
  row.forEach((cell, _offset, index) => {
    const text = cellTexts[index] ?? "";
    const paragraph = cell.firstChild;
    if (!paragraph?.isTextblock) {
      cells.push(cell);
      return;
    }
    const attrs = stripBlockIdentityAttrs(paragraph.attrs);
    const marks = runMarks[index] ?? [];
    const paragraphs = splitCellParagraphTexts(text).map((line) =>
      paragraph.type.create(
        attrs,
        line.length > 0 ? row.type.schema.text(line, marks) : null,
      ),
    );
    cells.push(cell.type.create(cell.attrs, paragraphs));
  });
  return row.type.create(row.attrs, cells);
};

/** The rows a column inserted at `columnIndex` gives a cell of its own, in order. */
export const getInsertedPhysicalColumnRows = (
  map: TableMap,
  table: PMNode,
  columnIndex: number,
): number[] => {
  const rows: number[] = [];
  for (let row = 0; row < map.height; row++) {
    const index = row * map.width + columnIndex;
    const crossesColspan =
      columnIndex > 0 &&
      columnIndex < map.width &&
      map.map[index - 1] === map.map[index];
    if (
      !crossesColspan &&
      omittedSlotTakingColumn(map, table, row, columnIndex) === null
    ) {
      rows.push(row);
    }
  }
  return rows;
};

type TableColumnInsertionAction =
  | { type: "insertCell"; position: number; cell: PMNode }
  | { type: "setColspan"; position: number; attrs: Record<string, unknown> }
  | { type: "growOmittedSlot"; position: number; colspan: number };

type BuildTableColumnInsertionActionsOptions = {
  map: TableMap;
  table: PMNode;
  columnIndex: number;
  cellTexts: readonly string[] | undefined;
};

const expandTableCellColspan = (
  cell: PMNode,
  colspanOffset: number,
): Record<string, unknown> | null => {
  const colspan: unknown = cell.attrs["colspan"];
  const rowspan: unknown = cell.attrs["rowspan"];
  const colwidth: unknown = cell.attrs["colwidth"];
  if (
    typeof colspan !== "number" ||
    !Number.isInteger(colspan) ||
    colspan < 1 ||
    typeof rowspan !== "number" ||
    !Number.isInteger(rowspan) ||
    rowspan < 1 ||
    !Number.isInteger(colspanOffset) ||
    colspanOffset < 0 ||
    colspanOffset > colspan
  ) {
    return null;
  }
  if (colwidth !== null && !Array.isArray(colwidth)) {
    return null;
  }
  if (
    Array.isArray(colwidth) &&
    !colwidth.every((width) => typeof width === "number")
  ) {
    return null;
  }
  const nextColwidth = Array.isArray(colwidth) ? [...colwidth] : null;
  nextColwidth?.splice(colspanOffset, 0, 0);
  return {
    ...cell.attrs,
    colspan: colspan + 1,
    colwidth: nextColwidth,
  };
};

/** A new cell holding the text; a line break starts a new paragraph, as in a new row. */
const populateTableCell = (cell: PMNode, text: string): PMNode | null => {
  const paragraph = cell.firstChild;
  if (!paragraph?.isTextblock) {
    return null;
  }
  const attrs = stripBlockIdentityAttrs(paragraph.attrs);
  const paragraphs = splitCellParagraphTexts(text).map((line) =>
    paragraph.type.create(
      attrs,
      line.length > 0 ? cell.type.schema.text(line) : null,
    ),
  );
  return cell.type.create(cell.attrs, paragraphs);
};

const buildTableColumnInsertionActions = ({
  map,
  table,
  columnIndex,
  cellTexts,
}: BuildTableColumnInsertionActionsOptions):
  TableColumnInsertionAction[] | null => {
  if (columnIndex < 0 || columnIndex > map.width) {
    return null;
  }
  const physicalRows = getInsertedPhysicalColumnRows(map, table, columnIndex);
  if ((cellTexts?.length ?? 0) > physicalRows.length) {
    return null;
  }
  let referenceColumn: number | null = columnIndex > 0 ? -1 : 0;
  if (columnIsHeader(map, table, columnIndex + referenceColumn)) {
    referenceColumn = columnIndex === 0 || columnIndex === map.width ? null : 0;
  }
  const actions: TableColumnInsertionAction[] = [];
  let physicalCellIndex = 0;
  for (let row = 0; row < map.height; row++) {
    const index = row * map.width + columnIndex;
    const omitted = omittedSlotTakingColumn(map, table, row, columnIndex);
    if (omitted !== null) {
      actions.push({
        type: "growOmittedSlot",
        position: omitted,
        colspan: (Number(table.nodeAt(omitted)?.attrs["colspan"]) || 1) + 1,
      });
      continue;
    }
    if (
      columnIndex > 0 &&
      columnIndex < map.width &&
      map.map[index - 1] === map.map[index]
    ) {
      const position = map.map[index];
      if (position === undefined) {
        return null;
      }
      const cell = table.nodeAt(position);
      if (!cell) {
        return null;
      }
      const colspanOffset = columnIndex - map.colCount(position);
      const attrs = expandTableCellColspan(cell, colspanOffset);
      if (!attrs) {
        return null;
      }
      actions.push({ type: "setColspan", position, attrs });
      row += Number(cell.attrs["rowspan"]) - 1;
      continue;
    }
    const referencePosition =
      referenceColumn === null ? undefined : map.map[index + referenceColumn];
    const cellType =
      referencePosition === undefined
        ? tableNodeTypes(table.type.schema).cell
        : table.nodeAt(referencePosition)?.type;
    const cell = cellType?.createAndFill();
    if (!cell) {
      return null;
    }
    const populatedCell = populateTableCell(
      cell,
      cellTexts?.[physicalCellIndex] ?? "",
    );
    if (!populatedCell) {
      return null;
    }
    actions.push({
      type: "insertCell",
      position: map.positionAt(row, columnIndex, table),
      cell: populatedCell,
    });
    physicalCellIndex++;
  }
  return actions;
};

type GetTableColumnDeletionCellPositionsOptions = {
  map: TableMap;
  table: PMNode;
  columnIndex: number;
};

/**
 * The cells a tracked column deletion marks; a shape it cannot mark is
 * unsupported, and a cell already pending insertion or deletion is a pending
 * table change.
 */
type ColumnDeletionCells =
  | { type: "cells"; positions: number[] }
  | { type: "pendingTableChange" }
  | { type: "unsupported" };

const getTableColumnDeletionCellPositions = ({
  map,
  table,
  columnIndex,
}: GetTableColumnDeletionCellPositionsOptions): ColumnDeletionCells => {
  if (columnIndex < 0 || columnIndex >= map.width) {
    return { type: "unsupported" };
  }
  const positions = new Set<number>();
  let pendingCellChange = false;
  for (let row = 0; row < map.height; row++) {
    const position = map.map[row * map.width + columnIndex];
    if (position === undefined) {
      return { type: "unsupported" };
    }
    const cell = table.nodeAt(position);
    // A row that omits the column has nothing to mark: accepting takes the
    // column out of what it omits.
    if (cell?.attrs["_omittedGridSlot"]) continue;
    const tableRole = cell?.type.spec["tableRole"];
    if (
      !cell ||
      (tableRole !== "cell" && tableRole !== "header_cell") ||
      cell.attrs["colspan"] !== 1
    ) {
      return { type: "unsupported" };
    }
    pendingCellChange ||= cell.attrs["cellMarker"] != null;
    positions.add(position);
  }
  return pendingCellChange
    ? { type: "pendingTableChange" }
    : { type: "cells", positions: [...positions] };
};
