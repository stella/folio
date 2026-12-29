/** Table-level review after inline changes, before paragraph-mark joins. */
import { Result } from "better-result";

import type {
  BlockContent,
  Document,
  Table,
  TableCell,
  TableCellPropertyChange,
  TableRow,
  TableStructuralChangeInfo,
} from "../model/document";
import { maxOf } from "../model/extremes";
import {
  gridColumnWidth,
  type TableGeometryNativeMove,
} from "../model/formatting";
import { activeNestedTableRevisionHandoffs } from "../model/nestedTableRevisionHandoffs";
import { tableCellHasMeaningfulContent } from "../model/tableCellContent";
import { TABLE_CELL_VERTICAL_MERGES } from "../model/tableCellVerticalMerge";
import {
  declaredUnmeasuredColumnCount,
  statedTableColumnWidths,
  withTableColumnWidths,
} from "../model/tableColumnWidths";
import { gridSpanInColumns } from "../model/tableGridLimits";
import type { BatchRecord } from "./apply";
import { sameChange } from "./blockInsertion";
import { storyBody, storyParagraphs } from "./blocks";
import { combineEditEffects, type DocumentEdit } from "./edits";
import { IDENTITY_SPACES, identityKeysIn, slotKey } from "./ids";
import {
  holdsPositionedRowMarkup,
  pendingMergedOwner,
  relocatePositionedMarkers,
} from "./positionedMarkers";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import type { ApplyOps } from "./resolve";
import { reviewFieldsOf } from "./review";
import {
  nestedNativeMovePairs,
  resolveTableMoves,
  tableBlockControlHandoffs,
  type TableMoveHandoffs,
  tableMoveOwnershipMatches,
  tableMoveRevisionIds,
} from "./tableCellMove";
import {
  activeReplacementMoves,
  repairSharedReplacementRange,
  sharedReplacementDecision,
} from "./tableCellReplacement";
import { editRemovesRow, type TableGrid, tableGrid } from "./tableGrid";
import {
  locateTableRow,
  tableBlockLocation,
  tableContainerEdit,
  tableRowAnchor,
} from "./tableLocation";
import { selectedNativeTableMoves } from "./tableNativeMoves";
import { CELL_GRID_FIELDS, restatedCell } from "./tablePropertyGeometry";
import {
  selectRestatedCellRecords,
  separatesEarlierCellRecord,
  tableRevisionIds,
  withCellRecordsSettled,
  withMergeDecided,
  withMergeStatedInSnapshots,
} from "./tableRevisionRecords";
import {
  mergesRejoinAbove,
  pendingMergeOwner,
  removalOrphansAMerge,
  rowsWithoutInsertedRow,
  rowsWithoutRow,
  STRANDED_MERGE_MESSAGE,
  strandsAPendingMerge,
  withVerticalMerge,
} from "./tableRowRemoval";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type OpStory,
  type ResolveRevisionOp,
  REVISION_DECISIONS,
} from "./types";

const collectTables = (blocks: readonly BlockContent[], out: Table[]): void => {
  for (const block of blocks) {
    switch (block.type) {
      case "table":
        for (const row of block.rows) {
          for (const cell of row.cells) collectTables(cell.content, out);
        }
        out.push(block);
        break;
      case "blockSdt":
      case "blockCustomXml":
        collectTables(block.content, out);
        break;
      case "paragraph":
      case "preservedBlock":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        break;
      default: {
        const unreachable: never = block;
        return unreachable;
      }
    }
  }
};
/** Every table of a story, nested ones included. */
export const tablesIn = (document: Document, story: OpStory): Table[] => {
  const out: Table[] = [];
  collectTables(storyBody(document, story).content, out);
  return out;
};

type TableReviewSelection = {
  op: ResolveRevisionOp;
  nativeMoves: readonly TableGeometryNativeMove[];
  sharedRangeEdits: DocumentOp[];
};

/** A geometry decision removes or retains the cells and the grid together. */
export const withBelongingTableGeometry = (
  document: Document,
  op: ResolveRevisionOp,
): Result<TableReviewSelection, DocumentOpRefusal> => {
  const ids = new Set(op.revisionIds);
  const sharedRangeEdits: DocumentOp[] = [];
  const uniqueCount = ids.size;
  const tables = tablesIn(document, op.story);
  for (const table of tables) selectRestatedCellRecords(table, ids);
  const nativeMoves = selectedNativeTableMoves(tables, ids);
  const addNative = (moves: readonly TableGeometryNativeMove[]) => {
    const revisions = moves.flatMap(({ fromRevision, toRevision }) => [
      fromRevision,
      toRevision,
    ]);
    if (!revisions.some((id) => ids.has(id))) return;
    for (const id of revisions) ids.add(id);
    nativeMoves.push(...moves);
  };
  for (const table of tables) {
    const grid = table.formatting?.gridChange;
    const geometry = grid?.geometryChange;
    if (
      geometry?.type === "mergeCells" &&
      geometry.replacement?.sharedMoves !== undefined
    ) {
      const shared = sharedReplacementDecision({
        table,
        record: geometry.replacement,
        group: geometry.revisionIds,
        selected: ids,
        story: op.story,
      });
      if (shared?.type === "stale")
        return Result.err(
          new DocumentOpRefusal({
            opType: op.type,
            reason: DOCUMENT_OP_REFUSAL_REASONS.STALE,
            message:
              "The tracked table merge no longer matches its shared native move range.",
          }),
        );
      if (shared?.type === "ready") {
        for (const id of shared.ids) ids.add(id);
        sharedRangeEdits.push(...shared.edits);
      }
    }
    if (
      geometry?.type === "mergeCells" &&
      geometry.replacement?.moves !== undefined
    ) {
      const active = activeReplacementMoves(
        table,
        geometry.replacement,
        geometry.revisionIds,
      );
      for (const pair of active ?? []) addNative(pair);
    }
    if (
      geometry?.type === "mergeCells" &&
      Array.isArray(geometry.nestedMoves)
    ) {
      for (const move of geometry.nestedMoves) {
        const handoffs = activeNestedTableRevisionHandoffs(table, move);
        let selected = false;
        for (const [source, temporary] of handoffs) {
          if (!ids.has(source) && !ids.has(temporary)) continue;
          selected = true;
          ids.add(source);
          ids.add(temporary);
        }
        if (!selected || move.moveRanges === undefined) continue;
        for (const pair of nestedNativeMovePairs({
          table,
          move,
          handoffs: new Map(handoffs),
        }))
          addNative(pair);
      }
    }
  }
  for (const table of tables) {
    const grid = table.formatting?.gridChange;
    const geometry = grid?.geometryChange;
    const members = geometry?.revisionIds;
    if (grid === undefined || !Array.isArray(members)) continue;
    const local = tableRevisionIds(table);
    let identities: Set<string> | undefined;
    const hasRevision = (id: number): boolean =>
      (identities ??= new Set(identityKeysIn(table))).has(
        slotKey({ space: IDENTITY_SPACES.REVISION, id }),
      );
    const moves =
      geometry?.type === "mergeCells"
        ? [
            ...(Array.isArray(geometry.moves)
              ? tableMoveRevisionIds(geometry.moves)
              : []),
            ...(Array.isArray(geometry.nestedMoves)
              ? geometry.nestedMoves.flatMap((move) => [
                  ...move.rows,
                  ...(move.omittedTable?.filter(hasRevision) ?? []),
                ])
              : []),
          ]
        : [];
    const selectsGeometry =
      ids.has(grid.id) || members.some((id) => local.has(id) && ids.has(id));
    if (!selectsGeometry && !moves.some((id) => ids.has(id))) continue;
    if (
      geometry?.type === "mergeCells" &&
      !tableMoveOwnershipMatches(table, geometry)
    ) {
      if (!selectsGeometry) {
        if (!moves.some((id) => ids.has(id) && hasRevision(id))) continue;
      }
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STALE,
          message:
            "The tracked table merge no longer matches its native move records.",
        }),
      );
    }
    ids.add(grid.id);
    for (const id of members) if (local.has(id)) ids.add(id);
    // The topology decision unwraps these paragraphs and hands back their
    // source ids. An independent inline decision would lose the handoff.
    for (const id of moves) ids.delete(id);
  }
  const reject = op.decision === REVISION_DECISIONS.REJECT;
  for (const table of tables) {
    selectRestatedCellRecords(table, ids);
    if (separatesEarlierCellRecord(table, { ids, reject }))
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
          message:
            "Resolve the cell's own change together with the earlier one its property change records.",
        }),
      );
  }
  return Result.ok({
    op:
      ids.size === uniqueCount && op.revisionIds.every((id) => ids.has(id))
        ? op
        : { ...op, revisionIds: [...ids] },
    nativeMoves,
    sharedRangeEdits,
  });
};

/** Revision ids the table resolver can reach, including properties and cell marks. */
export const reachableRowIds = (
  document: Document,
  story: OpStory,
): number[] => {
  const ids: number[] = [];
  for (const table of tablesIn(document, story))
    for (const id of tableRevisionIds(table)) ids.push(id);
  return ids;
};

type PropertyChangeLike<Formatting> = {
  info: { id: number };
  previousFormatting?: Formatting;
};
type PropertyResolution<Change, Formatting> = {
  changes: Change[] | undefined;
  formatting: Formatting | undefined;
  restoreFormatting: boolean;
  changed: boolean;
};
type ResolvePropertiesOptions<Change, Formatting> = {
  changes: readonly Change[] | undefined;
  formatting: Formatting | undefined;
  ids: ReadonlySet<number>;
  reject: boolean;
};

/** Removing selected changes rebases the next retained snapshot, or restores the last removed snapshot. */
const resolveProperties = <
  Change extends PropertyChangeLike<Formatting>,
  Formatting,
>({
  changes,
  formatting,
  ids,
  reject,
}: ResolvePropertiesOptions<Change, Formatting>): PropertyResolution<
  Change,
  Formatting
> => {
  if (changes === undefined || !changes.some(({ info }) => ids.has(info.id))) {
    return {
      changes: changes === undefined ? undefined : [...changes],
      formatting,
      restoreFormatting: false,
      changed: false,
    };
  }
  if (!reject) {
    const remaining = changes.filter(({ info }) => !ids.has(info.id));
    return {
      changes: remaining.length === 0 ? undefined : remaining,
      formatting,
      restoreFormatting: false,
      changed: true,
    };
  }
  const remaining: Change[] = [];
  let previous: Formatting | undefined = undefined;
  let removing = false;
  for (const change of changes) {
    if (ids.has(change.info.id)) {
      if (!removing) previous = change.previousFormatting;
      removing = true;
      continue;
    }
    if (!removing) {
      remaining.push(change);
      continue;
    }
    const rebased = { ...change };
    delete rebased.previousFormatting;
    if (previous !== undefined) rebased.previousFormatting = previous;
    remaining.push(rebased);
    previous = undefined;
    removing = false;
  }
  return {
    changes: remaining.length === 0 ? undefined : remaining,
    formatting: removing ? previous : formatting,
    restoreFormatting: removing,
    changed: true,
  };
};

type PropertyTableOptions = {
  table: Table;
  ids: ReadonlySet<number>;
  reject: boolean;
  /** Rows still hold columns a rejected grid change added: its grid stays. */
  keepsGrid?: boolean;
};
/** The grid columns the first row covers, or undefined when the rows differ. */
const coveredBy = (row: TableRow): number =>
  (row.formatting?.gridBefore ?? 0) +
  (row.formatting?.gridAfter ?? 0) +
  row.cells.reduce(
    (sum, cell) => sum + gridSpanInColumns(cell.formatting?.gridSpan),
    0,
  );

const rowCoverage = (table: Table): number | undefined => {
  let coverage: number | undefined;
  for (const row of table.rows) {
    const covered = coveredBy(row);
    if (coverage !== undefined && covered !== coverage) return undefined;
    coverage = covered;
  }
  return coverage;
};

/** Every row covers the same number of grid columns. */
const coversEvenly = (table: Table): boolean =>
  rowCoverage(table) !== undefined;

/**
 * The rows imply a grid this wide: the widest covers it, and a row that ends
 * early leaves the columns after it.
 */
const impliesWidth = (table: Table, width: number): boolean =>
  table.rows.length > 0 &&
  maxOf(table.rows.map((row) => coveredBy(row))) === width;

const propertyTable = ({
  table,
  ids,
  reject,
  keepsGrid = false,
}: PropertyTableOptions): Table => {
  const gridSnapshot = table.formatting?.gridChange;
  const selectedGrid = gridSnapshot !== undefined && ids.has(gridSnapshot.id);
  const tableSnapshot = table.propertyChanges?.at(-1);
  const selectedTableSnapshot =
    selectedGrid &&
    tableSnapshot !== undefined &&
    ids.has(tableSnapshot.info.id)
      ? tableSnapshot
      : undefined;
  let next = selectedGrid ? { ...table } : table;
  const properties = resolveProperties({
    changes: table.propertyChanges,
    formatting: table.formatting,
    ids,
    reject,
  });
  if (properties.changed) {
    next = { ...next };
    if (properties.changes === undefined) delete next.propertyChanges;
    else next.propertyChanges = properties.changes;
    if (properties.restoreFormatting) {
      if (properties.formatting === undefined) delete next.formatting;
      else next.formatting = properties.formatting;
    }
  }
  if (
    reject &&
    selectedTableSnapshot !== undefined &&
    !properties.restoreFormatting
  ) {
    if (selectedTableSnapshot.previousFormatting === undefined)
      delete next.formatting;
    else next.formatting = selectedTableSnapshot.previousFormatting;
  }
  if (gridSnapshot !== undefined && ids.has(gridSnapshot.id)) {
    const formatting = next.formatting;
    if (formatting?.gridChange?.id === gridSnapshot.id) {
      const withoutGrid = { ...formatting };
      delete withoutGrid.gridChange;
      if (
        Object.keys(withoutGrid).length === 0 &&
        (selectedTableSnapshot === undefined ||
          selectedTableSnapshot.previousFormatting === undefined)
      ) {
        delete next.formatting;
      } else {
        next.formatting = withoutGrid;
      }
    }
    // The earlier grid comes back, unless a row keeps a cell in the columns
    // the change added: the columns it holds stay.
    if (reject && !keepsGrid)
      next = withTableColumnWidths(
        next,
        gridSnapshot.columns.map(gridColumnWidth),
      );
  }
  return next;
};

type PropertyRowOptions = {
  row: TableRow;
  ids: ReadonlySet<number>;
  reject: boolean;
};
const propertyRow = ({ row, ids, reject }: PropertyRowOptions): TableRow => {
  let next = row;
  const rowProperties = resolveProperties({
    changes: row.propertyChanges,
    formatting: row.formatting,
    ids,
    reject,
  });
  if (rowProperties.changed) {
    next = { ...next };
    if (rowProperties.changes === undefined) delete next.propertyChanges;
    else next.propertyChanges = rowProperties.changes;
    if (rowProperties.restoreFormatting) {
      if (rowProperties.formatting === undefined) delete next.formatting;
      else next.formatting = rowProperties.formatting;
    }
  }
  const exceptionChanges = resolveProperties({
    changes: row.tablePropertyExceptionChanges,
    formatting: row.tablePropertyExceptions,
    ids,
    reject,
  });
  if (exceptionChanges.changed) {
    next = { ...next };
    if (exceptionChanges.changes === undefined)
      delete next.tablePropertyExceptionChanges;
    else next.tablePropertyExceptionChanges = exceptionChanges.changes;
    if (exceptionChanges.restoreFormatting) {
      if (exceptionChanges.formatting === undefined)
        delete next.tablePropertyExceptions;
      else next.tablePropertyExceptions = exceptionChanges.formatting;
    }
  }
  return next;
};

type PropertyCellOptions = {
  cell: TableCell;
  ids: ReadonlySet<number>;
  reject: boolean;
};
const propertyCell = ({
  cell,
  ids,
  reject,
}: PropertyCellOptions): TableCell => {
  const changes = cell.propertyChanges;
  if (changes === undefined || !changes.some(({ info }) => ids.has(info.id)))
    return cell;
  const next = { ...cell };
  if (!reject) {
    const remaining = changes.filter(({ info }) => !ids.has(info.id));
    if (remaining.length === 0) delete next.propertyChanges;
    else next.propertyChanges = remaining;
    return next;
  }
  const remaining: TableCellPropertyChange[] = [];
  const mergeChange =
    cell.structuralChange?.type === "tableCellMerge"
      ? cell.structuralChange
      : undefined;
  const mergePending =
    mergeChange !== undefined && !ids.has(mergeChange.info.id);
  let priorFormatting: TableCellPropertyChange["previousFormatting"];
  let priorStructuralChange: TableCellPropertyChange["previousStructuralChange"];
  let removing = false;
  for (const change of changes) {
    if (ids.has(change.info.id)) {
      if (!removing) {
        priorFormatting = change.previousFormatting;
        priorStructuralChange = change.previousStructuralChange;
      }
      removing = true;
      continue;
    }
    if (!removing) {
      remaining.push(change);
      continue;
    }
    const rebased = { ...change };
    delete rebased.previousFormatting;
    delete rebased.previousStructuralChange;
    if (priorFormatting !== undefined)
      rebased.previousFormatting = priorFormatting;
    if (priorStructuralChange !== undefined)
      rebased.previousStructuralChange = priorStructuralChange;
    remaining.push(rebased);
    priorFormatting = undefined;
    priorStructuralChange = undefined;
    removing = false;
  }
  if (remaining.length === 0) delete next.propertyChanges;
  else next.propertyChanges = remaining;
  if (removing) {
    if (priorFormatting === undefined) delete next.formatting;
    else next.formatting = priorFormatting;
    // The pending merge record decides the merge, not this change.
    const vMerge = cell.formatting?.vMerge;
    if (mergePending && next.formatting?.vMerge !== vMerge) {
      const { vMerge: _earlier, ...formatting } = next.formatting ?? {};
      if (vMerge !== undefined) next.formatting = { ...formatting, vMerge };
      else if (Object.keys(formatting).length > 0) next.formatting = formatting;
      else delete next.formatting;
    }
    // The snapshot's record stands again unless the cell's own is still
    // pending, or is an insertion this decision rejects with its cell.
    const own = cell.structuralChange;
    if (
      priorStructuralChange !== undefined &&
      (own === undefined ||
        (ids.has(own.info.id) && own.type !== "tableCellInsertion"))
    )
      next.structuralChange = priorStructuralChange;
  }
  return next;
};

type GridCell = { cell: TableCell; start: number; end: number };
/**
 * Columns a row covers as one: those it skips before or after its cells, or a
 * cell it keeps. `releases` counts the ones its restored properties no longer
 * cover; the record does not say where in the stretch they were.
 */
type GridStretch = { start: number; end: number; releases: number };
type GridRow = {
  cells: GridCell[];
  stretches: GridStretch[];
  /** Where the row ends, its skipped columns included. */
  end: number;
  emptied: boolean;
};

type ReleasedColumnsOptions = {
  rows: readonly GridRow[];
  width: number;
  /** Whether a row that ends early keeps the columns after it. */
  endsHoldColumns: boolean;
};
/**
 * The grid columns no row keeps once the selected cells go: in every row the
 * column is a removed cell's, or one a restored skip or span gives back. A
 * stretch that gives back fewer columns than go from it keeps them all, as
 * nothing says which of them are its own.
 */
const releasedColumns = ({
  rows,
  width,
  endsHoldColumns,
}: ReleasedColumnsOptions): Set<number> => {
  const standing = rows.filter(({ emptied }) => !emptied);
  const covers = ({ start, end }: GridStretch, slot: number) =>
    slot >= start && slot < end;
  const released = new Set<number>();
  for (let slot = 0; slot < width; slot++) {
    let removed = false;
    const kept = standing.some(({ stretches, end }) => {
      if (slot >= end) return endsHoldColumns;
      const stretch = stretches.find((candidate) => covers(candidate, slot));
      removed ||= stretch === undefined;
      return stretch?.releases === 0;
    });
    if (!kept && (removed || standing.length === 0)) released.add(slot);
  }
  const releasing = standing.flatMap(({ stretches }) =>
    stretches.filter(({ releases }) => releases > 0),
  );
  let settled = false;
  while (!settled) {
    settled = true;
    for (const stretch of releasing) {
      const within = [...released].filter((slot) => covers(stretch, slot));
      if (within.length <= stretch.releases) continue;
      for (const slot of within) released.delete(slot);
      settled = false;
    }
  }
  return released;
};

const cellRemoval =
  (ids: ReadonlySet<number>, reject: boolean) =>
  ({ structuralChange }: TableCell): boolean =>
    structuralChange !== undefined &&
    ids.has(structuralChange.info.id) &&
    (reject
      ? structuralChange.type === "tableCellInsertion"
      : structuralChange.type === "tableCellDeletion");

type RetainedMergeOwnersOptions = {
  table: Table;
  grid: TableGrid;
  withProperties: Table;
  removes: (cell: TableCell) => boolean;
};
const retainedMergeOwners = ({
  table,
  grid,
  withProperties,
  removes,
}: RetainedMergeOwnersOptions): ReadonlyMap<TableCell, TableCell> => {
  const affected = new Set<TableCell>();
  for (const row of grid.rows) {
    for (const slot of row) {
      if (slot.cell.formatting?.vMerge === undefined || !removes(slot.cell))
        continue;
      const owner = table.rows[slot.ownerRow]?.cells[slot.ownerIndex];
      if (owner !== undefined) affected.add(owner);
    }
  }
  const owners = new Map<TableCell, TableCell>();
  if (affected.size === 0) return owners;
  let continued = false;
  for (const row of grid.rows) {
    for (const slot of row) {
      if (removes(slot.cell)) continue;
      const owner = table.rows[slot.ownerRow]?.cells[slot.ownerIndex];
      if (owner === undefined || !affected.has(owner)) continue;
      const next = withProperties.rows[slot.row]?.cells[slot.index];
      if (next?.formatting?.vMerge === undefined) continue;
      owners.set(next, owner);
      if (next.formatting.vMerge === TABLE_CELL_VERTICAL_MERGES.CONTINUE)
        continued = true;
    }
  }
  if (!continued) owners.clear();
  return owners;
};

type RetainedVerticalSlot = { cell: TableCell; owner: TableCell; end: number };
type CellReviewRefusal = "unsupported" | "earlierGrid";

/** Restart surviving fragments of the same aligned merge after cells go. */
const restoreVerticalFragments = (
  rows: TableRow[],
  owners: ReadonlyMap<TableCell, TableCell>,
): Result<TableRow[], "earlierGrid"> => {
  if (owners.size === 0) return Result.ok(rows);
  const first = new Set<TableCell>();
  const hasContinuation = new Set<TableCell>();
  let previous = new Map<number, RetainedVerticalSlot>();
  for (const row of rows) {
    let end = row.formatting?.gridBefore ?? 0;
    const slots = new Map<number, RetainedVerticalSlot>();
    for (const cell of row.cells) {
      const start = end;
      end += gridSpanInColumns(cell.formatting?.gridSpan);
      const owner = owners.get(cell);
      if (owner === undefined) continue;
      const above = previous.get(start);
      if (above?.owner === owner && above.end === end)
        hasContinuation.add(above.cell);
      else if (cell.formatting?.vMerge === TABLE_CELL_VERTICAL_MERGES.CONTINUE)
        first.add(cell);
      slots.set(start, { cell, owner, end });
    }
    previous = slots;
  }
  const restored: TableRow[] = [];
  for (const row of rows) {
    const cells: TableCell[] = [];
    for (const cell of row.cells) {
      if (!first.has(cell)) {
        cells.push(cell);
        continue;
      }
      const {
        vMerge: _merge,
        sourceXml: _capture,
        ...authored
      } = cell.formatting ?? {};
      const formatting = hasContinuation.has(cell)
        ? { ...authored, vMerge: TABLE_CELL_VERTICAL_MERGES.RESTART }
        : authored;
      const { formatting: _original, ...plain } = cell;
      const next =
        Object.keys(formatting).length > 0 ? { ...plain, formatting } : plain;
      const restated = restatedCell(cell, next, CELL_GRID_FIELDS);
      if (restated.isErr()) return Result.err(restated.error);
      cells.push(restated.value);
    }
    restored.push({ ...row, cells });
  }
  return Result.ok(restored);
};

const holdsCellContentOrReview = (cell: TableCell): boolean => {
  const first = cell.content.at(0);
  return (
    cell.structuralChange !== undefined ||
    (cell.propertyChanges?.length ?? 0) > 0 ||
    (cell.carrierStack?.length ?? 0) > 0 ||
    (cell.contentControls?.length ?? 0) > 0 ||
    cell.id !== undefined ||
    cell.content.length > 1 ||
    (first !== undefined &&
      (first.type !== "paragraph" ||
        first.content.length > 0 ||
        first.pPrMark !== undefined ||
        (first.propertyChanges?.length ?? 0) > 0))
  );
};

type CellReviewRemovesRowOptions = {
  row: TableRow;
  cells: TableCell[];
  /** Row insertions that exist only to carry a nested-table move. */
  moveRows: ReadonlySet<number> | undefined;
};
const cellReviewRemovesRow = ({
  row,
  cells,
  moveRows,
}: CellReviewRemovesRowOptions): boolean => {
  if (cells.length === 0) return row.cells.length > 0;
  return (
    editRemovesRow({ before: row.cells, after: cells }) &&
    (row.structuralChange === undefined ||
      (row.structuralChange.type === "tableRowInsertion" &&
        moveRows?.has(row.structuralChange.info.id) === true)) &&
    (row.propertyChanges?.length ?? 0) === 0 &&
    (row.tablePropertyExceptionChanges?.length ?? 0) === 0 &&
    !holdsPositionedRowMarkup(row) &&
    !cells.some(holdsCellContentOrReview)
  );
};

/**
 * Remove the selected tracked inserted (rejected) or deleted (accepted) cells.
 * A grid column only goes when every row loses what covers it
 * (`releasedColumns`); a row's `gridBefore` and `gridAfter` columns, and those
 * a row that ends early leaves after it, keep theirs, the latter unless the
 * grid itself goes back. Where other rows keep a removed cell's
 * columns, the cell before it in its row (the one after it when it starts the
 * row) widens over them. A row that loses every cell it has, or every cell
 * it starts, goes, and keeps no column.
 */
type ResolveCellColumnsOptions = {
  /** The table as it stands under review: the rows as its grid reads them. */
  pending: Table;
  /** The same rows and cells, the selected property changes resolved. */
  table: Table;
  /** Whether the decision gives back the grid recorded before the change. */
  restoresGrid: boolean;
  ids: ReadonlySet<number>;
  reject: boolean;
  mergeOwners: ReadonlyMap<TableCell, TableCell>;
  moveRows: ReadonlySet<number> | undefined;
};
const resolveCellColumns = ({
  pending,
  table,
  restoresGrid,
  ids,
  reject,
  mergeOwners,
  moveRows,
}: ResolveCellColumnsOptions): Result<
  { table: Table; holdsRemovedColumns: boolean },
  CellReviewRefusal
> => {
  const removes = cellRemoval(ids, reject);
  const columnWidths = statedTableColumnWidths(table);
  const gridRows: GridRow[] = [];
  const ends: number[] = [];
  const losesEveryCell = (row: TableRow) =>
    row.cells.length > 0 && row.cells.every(removes);
  const whole = (least: number, values: readonly number[]) =>
    values.every((value) => Number.isInteger(value) && value >= least);
  // Properties that give a row back more columns than it covers under review
  // claim ones the removed cells stand in: such a table is read as resolved.
  const grows = table.rows.some((row, rowIndex) => {
    const standing = pending.rows[rowIndex];
    return (
      (row.formatting?.gridBefore ?? 0) >
        (standing?.formatting?.gridBefore ?? 0) ||
      (row.formatting?.gridAfter ?? 0) >
        (standing?.formatting?.gridAfter ?? 0) ||
      row.cells.some(
        (cell, index) =>
          gridSpanInColumns(cell.formatting?.gridSpan) >
          gridSpanInColumns(standing?.cells[index]?.formatting?.gridSpan),
      )
    );
  });
  const laidOut = grows ? table : pending;
  for (const [rowIndex, row] of table.rows.entries()) {
    if (losesEveryCell(row)) {
      gridRows.push({ cells: [], stretches: [], end: 0, emptied: true });
      continue;
    }
    const standing = laidOut.rows[rowIndex];
    if (standing === undefined) return Result.err("unsupported");
    const before = standing.formatting?.gridBefore ?? 0;
    const after = standing.formatting?.gridAfter ?? 0;
    const keptBefore = row.formatting?.gridBefore ?? 0;
    const keptAfter = row.formatting?.gridAfter ?? 0;
    if (!whole(0, [before, after, keptBefore, keptAfter]))
      return Result.err("unsupported");
    let cursor = before;
    const cells: GridCell[] = [];
    const stretches: GridStretch[] = [
      { start: 0, end: before, releases: Math.max(0, before - keptBefore) },
    ];
    for (const [index, cell] of row.cells.entries()) {
      const span = gridSpanInColumns(
        standing.cells[index]?.formatting?.gridSpan,
      );
      const keptSpan = gridSpanInColumns(cell.formatting?.gridSpan);
      if (!whole(1, [span, keptSpan])) return Result.err("unsupported");
      const start = cursor;
      cursor += span;
      cells.push({ cell, start, end: cursor });
      if (!removes(cell))
        stretches.push({
          start,
          end: cursor,
          releases: Math.max(0, span - keptSpan),
        });
    }
    const end = cursor + after;
    stretches.push({
      start: cursor,
      end,
      releases: Math.max(0, after - keptAfter),
    });
    gridRows.push({ cells, stretches, end, emptied: false });
    ends.push(end);
  }
  const gridWidth = maxOf(ends, columnWidths?.length ?? 0);
  if (gridWidth === 0) return Result.err("unsupported");

  const removable = releasedColumns({
    rows: gridRows,
    width: gridWidth,
    endsHoldColumns: !restoresGrid,
  });
  const removedIn = (start: number, end: number) =>
    Array.from({ length: end - start }, (_, offset) =>
      removable.has(start + offset),
    ).filter(Boolean).length;

  // Whether a removed cell left columns other rows still hold.
  let holdsRemovedColumns = false;
  const rows: TableRow[] = [];
  const retainedOwners = new Map<TableCell, TableCell>();
  for (const [rowIndex, row] of table.rows.entries()) {
    const layout = gridRows[rowIndex];
    if (layout === undefined) return Result.err("unsupported");
    if (layout.emptied) continue;
    const cells: TableCell[] = [];
    // Columns still occupied in other rows can move to the following cell
    // when the previous cell cannot grow without changing its merge.
    let carried = 0;
    let carriedFrom: TableCell | undefined;
    let insertedPlaceholder = false;
    let holdsRemovedColumnsInRow = false;
    let omittedBefore = 0;
    let omittedAfter = 0;
    const lastKept = layout.cells.findLastIndex(({ cell }) => !removes(cell));
    const widen = (cell: TableCell, extra: number): TableCell | undefined => {
      if (extra === 0) return cell;
      // A widened cell would no longer line up with its vertical merge.
      if (cell.formatting?.vMerge !== undefined) return undefined;
      return {
        ...cell,
        formatting: {
          ...cell.formatting,
          gridSpan: gridSpanInColumns(cell.formatting?.gridSpan) + extra,
        },
      };
    };
    for (const [index, { cell, start, end }] of layout.cells.entries()) {
      if (removes(cell)) {
        const kept = end - start - removedIn(start, end);
        if (kept === 0) continue;
        holdsRemovedColumns = true;
        holdsRemovedColumnsInRow = true;
        const previous = cells.at(-1);
        if (previous === undefined) {
          carried += kept;
          continue;
        }
        const widened = widen(previous, kept);
        if (widened === undefined) {
          if (index < lastKept) {
            carried += kept;
            carriedFrom ??= cell;
          } else omittedAfter += kept;
          continue;
        }
        cells[cells.length - 1] = widened;
        continue;
      }
      let next = cell;
      const change = cell.structuralChange;
      if (
        change !== undefined &&
        ids.has(change.info.id) &&
        change.type !== "tableCellMerge"
      ) {
        next = { ...cell };
        delete next.structuralChange;
      }
      // A kept cell holds no column every row loses.
      const widened = widen(next, carried);
      if (widened === undefined) {
        if (cells.length === 0) {
          omittedBefore = carried;
        } else {
          // An interior slot between vertical merges needs a real cell.
          // Its original paragraph's address remains on an empty terminator.
          const paraId =
            carriedFrom === undefined
              ? undefined
              : tableRowAnchor([{ type: "tableRow", cells: [carriedFrom] }]);
          if (paraId === undefined) return Result.err("unsupported");
          cells.push({
            type: "tableCell",
            content: [{ type: "paragraph", paraId, content: [] }],
            ...(carried === 1 ? {} : { formatting: { gridSpan: carried } }),
          });
          insertedPlaceholder = true;
        }
      }
      carried = 0;
      carriedFrom = undefined;
      const retained = widened ?? next;
      const mergeOwner = mergeOwners.get(cell);
      if (mergeOwner !== undefined) retainedOwners.set(retained, mergeOwner);
      cells.push(retained);
    }
    if (carried > 0) return Result.err("unsupported");
    // Accepting a deletion that leaves the row nothing it starts removes
    // the row, as the direct deletion does.
    if (!reject) {
      const survivors = insertedPlaceholder
        ? row.cells.filter((cell) => !removes(cell))
        : cells;
      // A complete column deletion closes continuation-only rows the same
      // way as its direct edit. Selective review keeps authored survivors
      // when another row still uses the columns the removed cells occupied.
      const closes = holdsRemovedColumnsInRow
        ? cellReviewRemovesRow({ row, cells: survivors, moveRows })
        : editRemovesRow({ before: row.cells, after: survivors });
      if (closes && !cells.some((cell) => retainedOwners.has(cell))) continue;
    }
    // Preserve the occupied columns of a vertical merge. Unoccupied slots
    // at the row edges can be expressed as native gridBefore/gridAfter.
    rows.push({
      ...row,
      cells,
      ...(omittedBefore === 0 && omittedAfter === 0
        ? {}
        : {
            formatting: {
              ...row.formatting,
              ...(omittedBefore === 0
                ? {}
                : {
                    gridBefore:
                      (row.formatting?.gridBefore ?? 0) + omittedBefore,
                  }),
              ...(omittedAfter === 0
                ? {}
                : {
                    gridAfter: (row.formatting?.gridAfter ?? 0) + omittedAfter,
                  }),
            },
          }),
    });
  }
  if (rows.length === 0) return Result.err("unsupported");
  const repaired = restoreVerticalFragments(rows, retainedOwners);
  if (repaired.isErr()) return Result.err(repaired.error);
  let next: Table = { ...table, rows: repaired.value };
  if (columnWidths !== undefined && columnWidths.length > 0) {
    const nextWidths = columnWidths.filter(
      (_width, slot) => !removable.has(slot),
    );
    // A document can extend its declared grid with unmeasured cell spans.
    next = withTableColumnWidths(next, nextWidths);
  }
  return Result.ok({ table: next, holdsRemovedColumns });
};

const selectedMergeMembers = (table: Table, ids: ReadonlySet<number>) => {
  const grid = table.formatting?.gridChange;
  return grid?.geometryChange?.type === "mergeCells" && ids.has(grid.id)
    ? new Set(grid.geometryChange.revisionIds)
    : undefined;
};

const mergeClosesRow = (
  row: TableRow,
  selected: ReadonlySet<number> | undefined,
): boolean => {
  const change = row.structuralChange;
  return (
    change?.type === "tableRowDeletion" &&
    selected?.has(change.info.id) === true
  );
};

type EndAdjacentMergesOptions = {
  before: Table;
  after: Table;
  selected: ReadonlySet<number> | undefined;
};
/** End a neighboring vertical merge that the closed rows alone continued. */
const endAdjacentMerges = ({
  before,
  after,
  selected,
}: EndAdjacentMergesOptions): Table => {
  if (
    selected === undefined ||
    !before.rows.some((row) => mergeClosesRow(row, selected))
  )
    return after;
  const previous = tableGrid(before, DOCUMENT_OP_TYPES.SET_TABLE);
  if (previous.isErr()) return after;
  const candidates = new Set<string>();
  for (const [index, row] of before.rows.entries()) {
    if (!mergeClosesRow(row, selected)) continue;
    for (const slot of previous.value.rows[index] ?? []) {
      if (slot.ownerRow === index) continue;
      const owner = before.rows[slot.ownerRow]?.cells[slot.ownerIndex];
      if (
        owner === undefined ||
        owner.propertyChanges?.some(({ info }) => selected.has(info.id))
      )
        continue;
      const anchor = tableRowAnchor([{ type: "tableRow", cells: [owner] }]);
      if (anchor !== undefined) candidates.add(anchor);
    }
  }
  if (candidates.size === 0) return after;
  // The pending snapshot interprets the original geometry. The surviving rows
  // already hold the newly accepted geometry.
  const { gridChange: _before, ...formatting } = after.formatting ?? {};
  const current = tableGrid(
    { ...after, formatting },
    DOCUMENT_OP_TYPES.SET_TABLE,
  );
  if (current.isErr()) return after;
  const ended = new Set<TableCell>();
  for (const [index, slots] of current.value.rows.entries()) {
    for (const slot of slots) {
      if (slot.cell.formatting?.vMerge !== "restart") continue;
      const anchor = tableRowAnchor([{ type: "tableRow", cells: [slot.cell] }]);
      if (anchor === undefined || !candidates.has(anchor)) continue;
      if (
        !current.value.rows[index + 1]?.some(
          ({ ownerRow, ownerIndex }) =>
            ownerRow === index && ownerIndex === slot.index,
        )
      )
        ended.add(slot.cell);
    }
  }
  if (ended.size === 0) return after;
  return {
    ...after,
    rows: after.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) =>
        ended.has(cell) ? withVerticalMerge(cell, undefined) : cell,
      ),
    })),
  };
};

/**
 * `table` with the merges accepted records gave cells (`recorded`, each with
 * the cell before) kept only where a grid shows them: a start a row below
 * continues, a continuation of a merge above. Elsewhere the cell states no
 * merge, as one the editor ends.
 */
const withRecordedMergesShown = (
  table: Table,
  recorded: ReadonlyMap<TableCell, TableCell>,
): Table => {
  if (recorded.size === 0) return table;
  const spans = (row: TableRow | undefined) => {
    const out = new Map<number, { end: number; cell: TableCell }>();
    let at = row?.formatting?.gridBefore ?? 0;
    for (const cell of row?.cells ?? []) {
      const end = at + gridSpanInColumns(cell.formatting?.gridSpan);
      out.set(at, { end, cell });
      at = end;
    }
    return out;
  };
  // Once a continuation holds content the reader shows it and the
  // continuations below it as separate cells. Only a new start can open
  // another span. Keep authored marks, changing only this decision's records.
  let active = new Map<number, number>();
  let changed = false;
  const rows = table.rows.map((row, rowIndex) => {
    const below = spans(table.rows[rowIndex + 1]);
    const next = new Map<number, number>();
    let at = row.formatting?.gridBefore ?? 0;
    const cells = row.cells.map((cell) => {
      const start = at;
      at += gridSpanInColumns(cell.formatting?.gridSpan);
      const merge = cell.formatting?.vMerge;
      if (merge === undefined) return cell;
      const under = below.get(start);
      const shown =
        merge === TABLE_CELL_VERTICAL_MERGES.RESTART
          ? under?.end === at &&
            under.cell.formatting?.vMerge ===
              TABLE_CELL_VERTICAL_MERGES.CONTINUE &&
            !tableCellHasMeaningfulContent(under.cell)
          : active.get(start) === at && !tableCellHasMeaningfulContent(cell);
      if (shown) next.set(start, at);
      const before = recorded.get(cell);
      if (shown || before === undefined) return cell;
      changed = true;
      return before;
    });
    active = next;
    return { ...row, cells };
  });
  return changed ? { ...table, rows } : table;
};

// A pending merge can state the same span twice, on its records and in
// the displayed grid. Removing just one grid mark would strand the others.
// Keep every undecided record, dropping only copies from the same suggestion.
const coveredCopies = (table: Table, ids: ReadonlySet<number>) => {
  const remove = new Set<TableCell>();
  if (
    !table.rows.some((row) =>
      row.cells.some(
        (cell) =>
          cell.structuralChange?.type === "tableCellMerge" &&
          ids.has(cell.structuralChange.info.id) &&
          cell.formatting?.vMerge !== undefined,
      ),
    )
  )
    return remove;
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.SET_TABLE);
  if (grid.isErr()) return remove;
  const chains = new Map<TableCell, TableCell[]>();
  for (const row of grid.value.rows)
    for (const slot of row) {
      if (slot.cell.formatting?.vMerge !== TABLE_CELL_VERTICAL_MERGES.CONTINUE)
        continue;
      const owner = table.rows[slot.ownerRow]?.cells[slot.ownerIndex];
      if (!owner) continue;
      const chain = chains.get(owner) ?? [owner];
      chain.push(slot.cell);
      chains.set(owner, chain);
    }
  for (const chain of chains.values()) {
    const at = chain.findIndex(
      (cell, i) => i > 0 && tableCellHasMeaningfulContent(cell),
    );
    if (at < 0) continue;
    const affected = chain.slice(at === 1 ? 0 : at);
    const selected = affected.find(
      (cell) =>
        cell.structuralChange?.type === "tableCellMerge" &&
        ids.has(cell.structuralChange.info.id),
    )?.structuralChange;
    if (!selected) continue;
    // A shifted span may share a continuation with the old grid. Removing
    // just its new start would leave that continuation without an owner.
    const allCopies = affected.every((cell) => {
      const record = cell.structuralChange;
      return (
        record?.type === "tableCellMerge" &&
        record.verticalMergeOriginal === undefined &&
        record.verticalMerge === (cell === chain[0] ? "rest" : "continue") &&
        sameChange(record.info, selected.info)
      );
    });
    if (allCopies) for (const cell of affected) remove.add(cell);
  }
  return remove;
};

type ResolveCellChangesOptions = {
  table: Table;
  moveHandoffs?: TableMoveHandoffs | undefined;
  moveRows?: ReadonlySet<number>;
  ids: ReadonlySet<number>;
  reject: boolean;
  selectedGridChange: boolean;
};
const resolveCellChanges = ({
  table,
  moveHandoffs,
  moveRows,
  ids,
  reject,
  selectedGridChange,
}: ResolveCellChangesOptions): Result<
  { table: Table; holdsRemovedColumns: boolean },
  CellReviewRefusal
> => {
  const mergeRows = reject ? undefined : selectedMergeMembers(table, ids);
  const compoundGrid =
    selectedGridChange &&
    table.formatting?.gridChange?.geometryChange !== undefined;
  const properties = (source: Table): Table => ({
    ...source,
    rows: source.rows.map((row) => ({
      ...propertyRow({ row, ids, reject }),
      cells: row.cells.map((cell) => propertyCell({ cell, ids, reject })),
    })),
  });
  // Cells an accepted record merges, each with the cell as it was before.
  const recordedMerges = new Map<TableCell, TableCell>();
  // A row whose every cell goes, goes with them.
  const resolveRows = (source: Table): Table => {
    const copies = coveredCopies(source, ids);
    return {
      ...source,
      rows: source.rows.flatMap((row) => {
        if (mergeClosesRow(row, mergeRows)) return [];
        const cells = row.cells.flatMap((original) => {
          const cell = copies.has(original)
            ? withVerticalMerge(original, undefined)
            : original;
          const change = cell.structuralChange;
          if (change === undefined || !ids.has(change.info.id)) return [cell];
          if (change.type === "tableCellMerge") {
            const { structuralChange: _decided, ...copy } = cell;
            const settled = withMergeDecided({ cell, change, reject });
            if (!reject && settled.formatting !== copy.formatting)
              recordedMerges.set(settled, withMergeStatedInSnapshots(copy));
            return [settled];
          }
          if ((change.type === "tableCellInsertion") === reject) return [];
          const copy = { ...cell };
          if (copy.structuralChange === change) delete copy.structuralChange;
          return [copy];
        });
        // Accepting a deletion that leaves a row nothing it starts removes
        // the row; rejecting gives back the rows the source had.
        return (row.cells.length > 0 && cells.length === 0) ||
          (!reject &&
            (compoundGrid
              ? editRemovesRow({ before: row.cells, after: cells })
              : cellReviewRemovesRow({ row, cells, moveRows })))
          ? []
          : [{ ...row, cells }];
      }),
    };
  };
  const resolveStructure = (source: Table): Table =>
    withRecordedMergesShown(resolveRows(source), recordedMerges);

  const propertiesResolved = properties(table);
  const selectedStructure = resolveStructure(propertiesResolved);
  const geometry = table.formatting?.gridChange?.geometryChange;
  const structureResolved =
    compoundGrid &&
    geometry?.type === "mergeCells" &&
    geometry.replacement !== undefined
      ? repairSharedReplacementRange({
          before: table,
          after: selectedStructure,
          record: geometry.replacement,
          group: geometry.revisionIds,
          reject,
        })
      : selectedStructure;

  const removes = cellRemoval(ids, reject);
  const hasRemovedCells = table.rows.some((row) => row.cells.some(removes));
  if (compoundGrid)
    return Result.ok({
      table: resolveTableMoves({
        table: endAdjacentMerges({
          before: table,
          after: structureResolved,
          selected: mergeRows,
        }),
        reject,
        handoffs: moveHandoffs ?? tableMoveHandoffs(table),
      }),
      holdsRemovedColumns: false,
    });
  if (!hasRemovedCells)
    return Result.ok({ table: structureResolved, holdsRemovedColumns: false });

  // Cell insertions used by horizontal/vertical splits restore the owner's span
  // or merge state. Keep the grid when that restored topology covers it
  // exactly, or when the grid the selection restores will. Removing cells
  // never narrows the grid by itself: a row that then ends early is resolved
  // by the column rule below.
  const restored = tableGrid(structureResolved, DOCUMENT_OP_TYPES.SET_TABLE);
  const previous = tableGrid(table, DOCUMENT_OP_TYPES.SET_TABLE);
  const mergeOwners = previous
    .map((grid) =>
      retainedMergeOwners({
        table,
        withProperties: propertiesResolved,
        grid,
        removes,
      }),
    )
    .unwrapOr(new Map());
  if (
    mergeOwners.size === 0 &&
    ((restored.isOk() &&
      restored.value.stated &&
      restored.value.width ===
        previous.map(({ width }) => width).unwrapOr(restored.value.width)) ||
      (selectedGridChange &&
        (coversEvenly(structureResolved) ||
          impliesWidth(
            structureResolved,
            (reject
              ? table.formatting?.gridChange?.columns.length
              : (table.columnWidths?.length ??
                declaredUnmeasuredColumnCount(table.unmeasuredColumnCount))) ??
              0,
          ))))
  ) {
    return Result.ok({ table: structureResolved, holdsRemovedColumns: false });
  }

  // Historical cell marks without a grid snapshot can represent complete
  // column edits. This fallback removes those slots from the explicit grid.
  const columns = resolveCellColumns({
    moveRows,
    pending: table,
    table: propertiesResolved,
    restoresGrid: reject && selectedGridChange,
    ids,
    reject,
    mergeOwners,
  });
  if (columns.isErr()) return columns;
  return Result.ok({
    table: resolveStructure(columns.value.table),
    holdsRemovedColumns: columns.value.holdsRemovedColumns,
  });
};

type RemovesEveryCellOptions = {
  table: Table;
  ids: ReadonlySet<number>;
  reject: boolean;
};
/** Whether the decision removes every cell of the table: inserted ones rejected, deleted ones accepted. */
const removesEveryCell = ({ table, ids, reject }: RemovesEveryCellOptions) =>
  table.rows.every((row) =>
    row.cells.every((cell) => {
      const change = cell.structuralChange;
      return (
        change !== undefined &&
        ids.has(change.info.id) &&
        ((change.type === "tableCellInsertion" && reject) ||
          (change.type === "tableCellDeletion" && !reject))
      );
    }),
  ) && table.rows.some((row) => row.cells.length > 0);

/**
 * The inserted row as its rejection takes it out: a merge the same decision
 * rejects, stated in its record alone, never joined the row below.
 */
const withoutRejectedMerges = (
  row: TableRow,
  ids: ReadonlySet<number>,
): TableRow => ({
  ...row,
  cells: row.cells.map((cell) => {
    const { structuralChange, ...plain } = cell;
    return structuralChange?.type === "tableCellMerge" &&
      ids.has(structuralChange.info.id) &&
      cell.formatting?.vMerge === undefined
      ? plain
      : cell;
  }),
});

type ResolveTableRowsOptions = {
  document: Document;
  op: ResolveRevisionOp;
  applyOps: ApplyOps;
};
const refusal = (op: ResolveRevisionOp, message: string) =>
  new DocumentOpRefusal({
    opType: op.type,
    reason: DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
    message,
  });

/**
 * The paragraph marks still pending in rows and cells this decision removes,
 * resolved away first: the paragraphs go with their row or cell, so no mark
 * of theirs is left pending in a structure that goes, which the inverse
 * restoring it could not state (a cell's final mark would be pending there).
 */
const marksInRemovedStructure = (
  document: Document,
  op: ResolveRevisionOp,
): DocumentOp[] => {
  const ids = new Set(op.revisionIds);
  const reject = op.decision === REVISION_DECISIONS.REJECT;
  const removes = (change: TableStructuralChangeInfo | undefined): boolean => {
    if (change === undefined || !ids.has(change.info.id)) return false;
    if (reject)
      return (
        change.type === "tableRowInsertion" ||
        change.type === "tableCellInsertion"
      );
    return (
      change.type === "tableRowDeletion" || change.type === "tableCellDeletion"
    );
  };
  // A merged cell whose row goes is handed on to the next row its merge
  // continues in that stays (`rowsWithoutRow`), with its paragraphs, unless
  // the row was inserted inside a merge the rows around it join again
  // (`rowsWithoutInsertedRow`).
  const handedOn = (table: Table): ReadonlySet<TableCell> => {
    const grid = tableGrid(table, DOCUMENT_OP_TYPES.SET_TABLE_ROWS);
    if (grid.isErr()) return new Set();
    const kept = new Set<TableCell>();
    for (const [rowIndex, slots] of grid.value.rows.entries()) {
      if (removes(table.rows[rowIndex]?.structuralChange)) continue;
      for (const slot of slots) {
        const pending = pendingMergeOwner(grid.value.rows, rowIndex, slot);
        if (pending !== undefined) kept.add(pending);
        if (
          slot.ownerRow === rowIndex ||
          (reject && mergesRejoinAbove(table, slot.ownerRow))
        )
          continue;
        const owner = table.rows[slot.ownerRow]?.cells[slot.ownerIndex];
        if (owner !== undefined) kept.add(owner);
      }
    }
    return kept;
  };
  // A nested table's paragraphs are in its own rows and in the outer cell
  // holding it: each paragraph is settled once, whichever removal reaches it.
  const settled = new Map<string, DocumentOp>();
  for (const source of tablesIn(document, op.story)) {
    const table = withCellRecordsSettled(source, { ids, reject });
    const kept = handedOn(table);
    const mergeRows = reject ? undefined : selectedMergeMembers(table, ids);
    for (const row of table.rows)
      for (const cell of row.cells) {
        const goes =
          removes(cell.structuralChange) ||
          mergeClosesRow(row, mergeRows) ||
          (removes(row.structuralChange) && !kept.has(cell));
        if (!goes) continue;
        for (const { paragraph } of storyParagraphs({
          content: cell.content,
        })) {
          const { paraId } = paragraph;
          if (
            paragraph.pPrMark === undefined ||
            paraId === undefined ||
            settled.has(paraId)
          )
            continue;
          const review = reviewFieldsOf(paragraph);
          delete review.pPrMark;
          settled.set(paraId, {
            type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
            story: op.story,
            blockId: paraId,
            expected: reviewFieldsOf(paragraph),
            review,
          });
        }
      }
  }
  return [...settled.values()];
};

type ReplaceUnaddressedTableOptions = {
  document: Document;
  op: ResolveRevisionOp;
  source: Table;
  table: Table | undefined;
};
const replaceUnaddressedTable = ({
  document,
  op,
  source,
  table,
}: ReplaceUnaddressedTableOptions): Result<DocumentOp, DocumentOpRefusal> => {
  const body = storyBody(document, op.story);
  const location = tableBlockLocation(body, source);
  const replacement =
    location === undefined
      ? undefined
      : tableContainerEdit({ body, story: op.story, location, table });
  return replacement === undefined
    ? Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
          message:
            "Review requires a surviving paragraph to address the table.",
        }),
      )
    : Result.ok(replacement);
};

const nestedTableRevisionHandoffs = (
  table: Table,
): ReadonlyMap<number, number> => {
  const geometry = table.formatting?.gridChange?.geometryChange;
  const handoffs = new Map<number, number>();
  if (geometry?.type !== "mergeCells" || !Array.isArray(geometry.nestedMoves))
    return handoffs;
  for (const move of geometry.nestedMoves) {
    for (const [source, temporary] of activeNestedTableRevisionHandoffs(
      table,
      move,
    ))
      handoffs.set(temporary, source);
  }
  return handoffs;
};

const tableMoveHandoffs = (table: Table): TableMoveHandoffs => ({
  revisions: nestedTableRevisionHandoffs(table),
  controls: tableBlockControlHandoffs(table),
});

export const resolveTableRows = ({
  document,
  op,
  applyOps,
}: ResolveTableRowsOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  const ids = new Set(op.revisionIds);
  const reject = op.decision === REVISION_DECISIONS.REJECT;
  let current = document;
  const edits: Pick<BatchRecord, "inverse" | "touched" | "document">[] = [];
  const append = ({ document: next, inverse, touched }: DocumentEdit) => {
    current = next;
    edits.push({ inverse, touched });
  };
  const moveHandoffs = new Map<number, TableMoveHandoffs>();
  const moveRows = new Set<number>();
  const rowsAfterColumns = new Set<number>();

  const settled = marksInRemovedStructure(document, op);
  if (settled.length > 0) {
    const applied = applyOps(document, settled);
    if (applied.isErr()) return Result.err(applied.error);
    append(applied.value);
  }

  // Keep row insertion/deletion on its established primitive, which also
  // removes an emptied table. Table property and cell changes use setTable.
  for (const originalTable of tablesIn(document, op.story)) {
    // Match both copies before row decisions remove one of them.
    const grid = originalTable.formatting?.gridChange;
    const geometry = grid?.geometryChange;
    if (geometry?.type === "mergeCells")
      for (const move of geometry.nestedMoves ?? [])
        for (const id of move.rows) moveRows.add(id);
    if (grid !== undefined && ids.has(grid.id))
      moveHandoffs.set(grid.id, tableMoveHandoffs(originalTable));
    // A merge already records the replacement cell topology. Applying its
    // row deletions separately would carry old merge owners into that topology.
    const mergeRows = reject
      ? undefined
      : selectedMergeMembers(originalTable, ids);
    if (
      !originalTable.rows.some(
        (row) =>
          row.structuralChange !== undefined &&
          ids.has(row.structuralChange.info.id) &&
          !mergeClosesRow(row, mergeRows),
      )
    )
      continue;
    const blockId = tableRowAnchor(originalTable.rows);
    const located =
      blockId === undefined
        ? Result.ok(originalTable)
        : locateTableRow(current, {
            type: DOCUMENT_OP_TYPES.SET_TABLE_ROWS,
            story: op.story,
            blockId,
          }).map(({ table }) => table);
    if (located.isErr()) return Result.err(located.error);
    // A row the decision takes out hands the merges it starts to the next
    // row, as removing it directly does, so a merged cell keeps its content;
    // a rejected insertion inside a merge goes as written, so the merge it
    // split joins again and nothing of the inserted row stays.
    const table = located.value;
    const rows = [...table.rows];
    let rowIndex = 0;
    while (rowIndex < rows.length) {
      const row = rows[rowIndex];
      const change = row?.structuralChange;
      if (
        row === undefined ||
        change === undefined ||
        !ids.has(change.info.id) ||
        mergeClosesRow(row, mergeRows)
      ) {
        rowIndex += 1;
        continue;
      }
      const added = change.type === "tableRowInsertion";
      if (added !== (op.decision === REVISION_DECISIONS.ACCEPT)) {
        const remaining = added
          ? rowsWithoutInsertedRow(
              {
                ...table,
                rows: rows.with(rowIndex, withoutRejectedMerges(row, ids)),
              },
              rowIndex,
            )
          : rowsWithoutRow({ ...table, rows }, rowIndex);
        rows.splice(0, rows.length, ...remaining);
        continue;
      }
      const next = { ...row };
      delete next.structuralChange;
      rows[rowIndex] = next;
      rowIndex += 1;
    }
    // The decision settles the merge records it names once the rows are done.
    const decided = (list: readonly TableRow[]): TableRow[] =>
      list.map((row) => ({
        ...row,
        cells: row.cells.map((cell) =>
          cell.structuralChange?.type === "tableCellMerge" &&
          ids.has(cell.structuralChange.info.id)
            ? withMergeDecided({ cell, change: cell.structuralChange, reject })
            : cell,
        ),
      }));
    if (
      grid === undefined &&
      strandsAPendingMerge(
        { ...table, rows: decided(table.rows) },
        decided(rows),
      )
    )
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
          message: STRANDED_MERGE_MESSAGE,
        }),
      );
    if (removalOrphansAMerge(table, rows)) {
      if (grid?.geometryChange?.type !== "deleteColumn")
        return Result.err(
          refusal(
            op,
            "A removed row hands the merges it starts to the next row with their content.",
          ),
        );
      if (!ids.has(grid.id))
        return Result.err(
          new DocumentOpRefusal({
            opType: op.type,
            reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
            message:
              "Resolve the pending column geometry before this row change.",
          }),
        );
      // A grouped column snapshot can still record continuation of a merge
      // that now starts in a different row. Settle the selected grid first,
      // then apply these row decisions to the resulting topology.
      for (const { structuralChange } of table.rows)
        if (structuralChange !== undefined && ids.has(structuralChange.info.id))
          rowsAfterColumns.add(structuralChange.info.id);
      continue;
    }
    const replacement =
      blockId === undefined
        ? replaceUnaddressedTable({
            document: current,
            op,
            source: table,
            table: rows.length === 0 ? undefined : { ...table, rows },
          })
        : Result.ok({
            type: DOCUMENT_OP_TYPES.SET_TABLE_ROWS,
            story: op.story,
            blockId,
            expected: table.rows,
            rows,
          } as const);
    if (replacement.isErr()) return Result.err(replacement.error);
    const applied = applyOps(current, [replacement.value]);
    if (applied.isErr()) return Result.err(applied.error);
    append(applied.value);
  }

  for (const originalTable of tablesIn(current, op.story)) {
    const originalIds = tableRevisionIds(originalTable);
    if (![...originalIds].some((id) => ids.has(id))) continue;
    const blockId = tableRowAnchor(originalTable.rows);
    const located =
      blockId === undefined
        ? Result.ok(originalTable)
        : locateTableRow(current, {
            type: DOCUMENT_OP_TYPES.SET_TABLE,
            story: op.story,
            blockId,
          }).map(({ table }) => table);
    if (located.isErr()) return Result.err(located.error);
    const source = located.value;
    const table = withCellRecordsSettled(source, { ids, reject });
    // A decision that takes every cell away takes the table with them, as
    // removing its last row does; no grid is left to describe.
    if (blockId !== undefined && removesEveryCell({ table, ids, reject })) {
      const applied = applyOps(current, [
        {
          type: DOCUMENT_OP_TYPES.SET_TABLE_ROWS,
          story: op.story,
          blockId,
          expected: source.rows,
          rows: [],
        },
      ]);
      if (applied.isErr()) return Result.err(applied.error);
      append(applied.value);
      continue;
    }
    const grid = table.formatting?.gridChange;
    const selectedGridChange = grid !== undefined && ids.has(grid.id);
    const cellsResolved = resolveCellChanges({
      table,
      moveRows,
      moveHandoffs: selectedGridChange ? moveHandoffs.get(grid.id) : undefined,
      ids,
      reject,
      selectedGridChange,
    });
    if (cellsResolved.isErr()) {
      if (cellsResolved.error === "earlierGrid")
        return Result.err(
          new DocumentOpRefusal({
            opType: op.type,
            reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
            message:
              "Resolve the earlier cell geometry change before removing its merged neighbor.",
          }),
        );
      return Result.err(
        refusal(
          op,
          "The selected cell revisions do not describe complete grid columns.",
        ),
      );
    }
    const propertiesResolved = propertyTable({
      table: cellsResolved.value.table,
      keepsGrid: cellsResolved.value.holdsRemovedColumns,
      ids,
      reject,
    });
    // Cells the decision removes take no bookmark beside them with them.
    const geometry = grid?.geometryChange;
    const nextTable = relocatePositionedMarkers(table, propertiesResolved, {
      mergedOwner: selectedGridChange ? pendingMergedOwner(table) : undefined,
      ...(!reject && selectedGridChange && geometry?.type === "mergeCells"
        ? { freshCellRevisions: new Set(geometry.revisionIds) }
        : {}),
    });
    const replacement =
      blockId === undefined
        ? replaceUnaddressedTable({
            document: current,
            op,
            source,
            table: nextTable,
          })
        : Result.ok({
            type: DOCUMENT_OP_TYPES.SET_TABLE,
            story: op.story,
            blockId,
            expected: source,
            table: nextTable,
          } as const);
    if (replacement.isErr()) return Result.err(replacement.error);
    const applied = applyOps(current, [replacement.value]);
    if (applied.isErr()) return Result.err(applied.error);
    append(applied.value);
  }
  if (rowsAfterColumns.size > 0) {
    const applied = resolveTableRows({
      document: current,
      op: { ...op, revisionIds: [...rowsAfterColumns] },
      applyOps,
    });
    if (applied.isErr()) return Result.err(applied.error);
    append(applied.value);
  }
  return Result.ok(combineEditEffects(current, edits));
};

/**
 * The table once every pending record of its grid, its properties, its rows'
 * properties and its cells is accepted or rejected, as resolving them does;
 * the rows' own insertions and deletions stay pending. `unsupported` where
 * resolving them refuses.
 */
export const withTableRecordsResolved = (
  source: Table,
  reject: boolean,
): Result<Table, "unsupported"> => {
  const rowIds = new Set(
    source.rows.flatMap(({ structuralChange }) =>
      structuralChange === undefined ? [] : [structuralChange.info.id],
    ),
  );
  const ids = new Set(
    [...tableRevisionIds(source)].filter((id) => !rowIds.has(id)),
  );
  if (ids.size === 0) return Result.ok(source);
  const table = withCellRecordsSettled(source, { ids, reject });
  if (removesEveryCell({ table, ids, reject }))
    return Result.err("unsupported");
  const cells = resolveCellChanges({
    table,
    ids,
    reject,
    selectedGridChange:
      table.formatting?.gridChange !== undefined &&
      ids.has(table.formatting.gridChange.id),
  });
  if (cells.isErr()) return Result.err("unsupported");
  return Result.ok(
    propertyTable({
      table: cells.value.table,
      keepsGrid: cells.value.holdsRemovedColumns,
      ids,
      reject,
    }),
  );
};
