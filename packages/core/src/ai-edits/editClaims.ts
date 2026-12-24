import { panic } from "better-result";
import type { Node as PMNode } from "prosemirror-model";
import { TableMap } from "prosemirror-tables";

import { anchoredTextBoxId } from "../prosemirror/anchoredTextBoxes";
import { paragraphEndsItsContainer } from "../prosemirror/containerFinalParagraph";
import { holdsOnlyDeletedContent } from "./pendingJoin";
import { isEmptyTableCell } from "./table-cell-mutations";
import type {
  TableColumnDeletion,
  TableRowDeletion,
} from "./table-row-column-mutations";
import type { TableRectangle } from "./table-targets";

type PositionRange = { from: number; to: number };

/**
 * What one operation changes of the document it resolved against, for the
 * checks that ask whether it touches something it may not: another author's
 * pending revision, a locked content control. A block is named by the position
 * before its node.
 */
export type EditClaim =
  /** The text it rewrites (`text`), only marks (`annotation`), or breaks (`split`). */
  | {
      type: "text" | "annotation" | "split";
      block: number;
      from: number;
      to: number;
    }
  /** Every character of the block: `replaceBlock` changing its text. */
  | { type: "rewriteBlock"; block: number }
  /** The block's paragraph properties, and nothing of its text. */
  | { type: "paragraphProperties"; block: number }
  | {
      type: "deleteBlock";
      block: number;
      /** Where the node ends. */
      end: number;
      endsContainer: boolean;
    }
  /** Joins `block` with the block starting at `next`, where `block` ends. */
  | {
      type: "merge";
      block: number;
      next: number;
      /** Applied directly; tracked, both paragraphs stay until accepted. */
      joinsNow: boolean;
      setsProperties: boolean;
    }
  /** A new block between two others, at `at`. */
  | { type: "insertion"; at: number }
  /** A table, a row or a column's cells, removed. */
  | { type: "tableRemoval"; ranges: readonly PositionRange[] }
  /**
   * Any other change to a table's grid: rows or columns added, cells merged or
   * split. A merge also names the blank cells it folds into its first one.
   */
  | {
      type: "tableStructure";
      table: number;
      folded: readonly PositionRange[];
    }
  | { type: "unclaimed" };

/** An operation as its engine resolved it, before its claim is worked out. */
export type ClaimedEdit =
  | Exclude<
      EditClaim,
      { type: "deleteBlock" | "tableRemoval" | "tableStructure" | "unclaimed" }
    >
  | { type: "deleteBlock"; block: number; end: number; node: PMNode }
  | { type: "deleteTable"; position: number; node: PMNode }
  | {
      type: "deleteTableRow";
      deletion: TableRowDeletion;
      row: PMNode;
      table: PMNode;
    }
  | { type: "deleteTableColumn"; deletion: TableColumnDeletion }
  | { type: "tableStructure"; tablePosition: number; merge?: TableRectangle };

/** A paragraph mark that is a pending insertion (not a relocation's end). */
export const isInsertedPPrMark = (value: unknown): boolean =>
  typeof value === "object" &&
  value !== null &&
  "kind" in value &&
  value.kind === "ins";

/** A paragraph mark that is a plain pending deletion (not a relocation's source). */
export const isPlainDeletedPPrMark = (value: unknown): boolean =>
  typeof value === "object" &&
  value !== null &&
  "kind" in value &&
  value.kind === "del";

/**
 * Whether everything after `position` in its container is paragraphs pending
 * deletion: a join there, once accepted, has no words after it, so a merge's
 * separator would separate nothing.
 */
export const followedOnlyByDeletedParagraphs = (
  doc: PMNode,
  position: number,
): boolean => {
  const at = doc.resolve(position);
  let deletes = false;
  for (let index = at.index(); index < at.parent.childCount; index++) {
    const node = at.parent.child(index);
    if (anchoredTextBoxId(node) !== undefined) continue;
    if (node.type.name !== "paragraph") return false;
    if (!holdsOnlyDeletedContent(node)) return false;
    deletes ||=
      node.content.size > 0 || isPlainDeletedPPrMark(node.attrs["pPrMark"]);
  }
  return deletes;
};

/** The cells a column deletion removes: those standing in that column alone. */
const deletedColumnCells = (
  doc: PMNode,
  { tablePosition, columnIndex }: TableColumnDeletion,
): PositionRange[] => {
  const ranges: PositionRange[] = [];
  const table = doc.nodeAt(tablePosition);
  if (!table || table.type.spec["tableRole"] !== "table") return ranges;
  const map = TableMap.get(table);
  const tableStart = tablePosition + 1;
  const seen = new Set<number>();
  for (let row = 0; row < map.height; row++) {
    const relative = map.map[row * map.width + columnIndex];
    if (relative === undefined || seen.has(relative)) continue;
    seen.add(relative);
    const { left, right } = map.findCell(relative);
    const cell = table.nodeAt(relative);
    if (cell && left === columnIndex && right === columnIndex + 1)
      ranges.push({
        from: tableStart + relative,
        to: tableStart + relative + cell.nodeSize,
      });
  }
  return ranges;
};

type DeletedRowAffectedRangesOptions = {
  doc: PMNode;
  deletion: TableRowDeletion;
  row: PMNode;
};

/** A row deletion also changes cells whose vertical merge began above it. */
const deletedRowAffectedRanges = ({
  doc,
  deletion,
  row,
}: DeletedRowAffectedRangesOptions): { from: number; to: number }[] => {
  const ranges = [
    { from: deletion.rowPosition, to: deletion.rowPosition + row.nodeSize },
  ];
  const table = doc.nodeAt(deletion.tablePosition);
  if (table?.type.spec["tableRole"] !== "table") {
    return panic("A resolved row deletion lost its table", {
      position: deletion.tablePosition,
    });
  }
  const map = TableMap.get(table);
  const seen = new Set<number>();
  for (let column = 0; column < map.width; column++) {
    const relative = map.map[deletion.rowIndex * map.width + column];
    if (relative === undefined || seen.has(relative)) continue;
    seen.add(relative);
    const position = deletion.tableStart + relative;
    if (position >= deletion.rowPosition) continue;
    const cell = table.nodeAt(relative);
    if (cell) ranges.push({ from: position, to: position + cell.nodeSize });
  }
  return ranges;
};

/**
 * The blank cells a merge folds into the first cell of its rectangle. Only a
 * blank cell can fold away tracked; a cell with content is refused there.
 */
const foldedBlankCellRanges = (
  doc: PMNode,
  {
    tablePosition,
    rectangle,
  }: { tablePosition: number; rectangle: TableRectangle },
): { from: number; to: number }[] => {
  const table = doc.nodeAt(tablePosition);
  if (table?.type.spec["tableRole"] !== "table") {
    return panic("A resolved cell merge lost its table", {
      position: tablePosition,
    });
  }
  const map = TableMap.get(table);
  const tableStart = tablePosition + 1;
  const kept = map.map[rectangle.top * map.width + rectangle.left];
  return map.cellsInRect(rectangle).flatMap((relative) => {
    const cell = relative === kept ? null : table.nodeAt(relative);
    return cell && isEmptyTableCell(cell)
      ? [
          {
            from: tableStart + relative,
            to: tableStart + relative + cell.nodeSize,
          },
        ]
      : [];
  });
};

type EditClaimOptions = { item: ClaimedEdit; doc: PMNode };

/** What `item` claims of `doc`, the document it resolved against. */
export const editClaim = ({
  item,
  doc,
}: EditClaimOptions): Exclude<EditClaim, { type: "unclaimed" }> => {
  switch (item.type) {
    case "text":
    case "annotation":
    case "split":
    case "rewriteBlock":
    case "paragraphProperties":
    case "merge":
    case "insertion":
      return item;
    case "deleteBlock":
      return {
        type: "deleteBlock",
        block: item.block,
        end: item.end,
        endsContainer: paragraphEndsItsContainer(
          doc.resolve(item.block),
          item.node.type.name,
        ),
      };
    case "deleteTable":
      return {
        type: "tableRemoval",
        ranges: [
          { from: item.position, to: item.position + item.node.nodeSize },
        ],
      };
    case "deleteTableRow": {
      const { tablePosition } = item.deletion;
      return {
        type: "tableRemoval",
        ranges:
          item.table.childCount === 1
            ? [{ from: tablePosition, to: tablePosition + item.table.nodeSize }]
            : deletedRowAffectedRanges({
                doc,
                deletion: item.deletion,
                row: item.row,
              }),
      };
    }
    case "deleteTableColumn":
      return {
        type: "tableRemoval",
        ranges: deletedColumnCells(doc, item.deletion),
      };
    case "tableStructure": {
      const { tablePosition, merge } = item;
      return {
        type: "tableStructure",
        table: tablePosition,
        folded:
          merge === undefined
            ? []
            : foldedBlankCellRanges(doc, { tablePosition, rectangle: merge }),
      };
    }
    default: {
      const unreachable: never = item;
      return unreachable;
    }
  }
};
