/**
 * Taking a row out of a table, directly or by resolving a suggestion, and
 * putting one in. A row that starts a vertical merge the next row continues
 * does not take the merged cell with it: the merge starts in the next row
 * instead, with the removed cell's properties and content, so the merged
 * cell keeps its words. Every path that removes a row goes through
 * {@link rowsWithoutRow} (a rejected insertion inside a merge through
 * {@link rowsWithoutInsertedRow}, which joins the merge again), and every row
 * insertion through {@link rowsWithRow}.
 */
import type {
  Paragraph,
  Table,
  TableCell,
  TableCellFormatting,
  TableCellStructuralChange,
  TableRow,
} from "../model/document";
import {
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
} from "../model/tableCellVerticalMerge";
import { gridSpanInColumns } from "../model/tableGridLimits";
import { rangeBoundaryDefinitions } from "./rangeBoundaries";
import { type GridCell, tableGrid } from "./tableGrid";
import {
  DOCUMENT_OP_TYPES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "./types";

type SlotSpan = { start: number; end: number };
const inSpan =
  ({ start, end }: SlotSpan) =>
  (slot: GridCell): boolean =>
    slot.start === start && slot.end === end;

/**
 * Every row's cells with the merge each belongs to. A table whose rows do not
 * all cover one grid still states merges between rows that line up: those are
 * read cell by cell, so a row beside the irregular one loses no words.
 */
const mergeSlots = (table: Table): readonly (readonly GridCell[])[] => {
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.DELETE_ROW);
  if (grid.isOk()) return grid.value.rows;
  if (table.formatting?.gridChange !== undefined) return [];
  const rows: GridCell[][] = [];
  for (const [rowIndex, row] of table.rows.entries()) {
    let position = row.formatting?.gridBefore ?? 0;
    rows.push(
      row.cells.map((cell, index) => {
        const start = position;
        position += gridSpanInColumns(cell.formatting?.gridSpan);
        const above =
          tableCellVerticalMerge(cell.formatting?.vMerge) ===
          TABLE_CELL_VERTICAL_MERGES.CONTINUE
            ? rows[rowIndex - 1]?.find(inSpan({ start, end: position }))
            : undefined;
        const continued =
          above !== undefined &&
          tableCellVerticalMerge(above.cell.formatting?.vMerge) !==
            TABLE_CELL_VERTICAL_MERGES.NONE
            ? above
            : undefined;
        return {
          cell,
          row: rowIndex,
          index,
          start,
          end: position,
          ownerRow: continued?.ownerRow ?? rowIndex,
          ownerIndex: continued?.ownerIndex ?? index,
        };
      }),
    );
  }
  return rows;
};

/**
 * The cells of row `rowIndex` that own a vertical merge the next row
 * continues. Removing the row hands each on to the next row, so a suggested
 * removal of the row leaves their content as it is: accepting it keeps that
 * content in the merged cell, as removing the row directly does.
 */
export const mergeOwnersContinuedBelow = (
  table: Table,
  rowIndex: number,
): ReadonlySet<TableCell> => {
  const slots = mergeSlots(table);
  const removed = slots[rowIndex] ?? [];
  const owners = new Set<TableCell>();
  for (const slot of slots[rowIndex + 1] ?? []) {
    const pending = pendingOwnerAbove(slot, removed);
    if (pending !== undefined) owners.add(pending);
    if (slot.ownerRow !== rowIndex) continue;
    const owner = removed.find((entry) => entry.index === slot.ownerIndex);
    if (owner !== undefined) owners.add(owner.cell);
  }
  return owners;
};

type CellMergeRecord = Extract<
  TableCellStructuralChange,
  { type: "tableCellMerge" }
>;
const isMergeRecord = (
  record: TableCellStructuralChange | undefined,
): record is CellMergeRecord => record?.type === "tableCellMerge";

type VerticalMerge = ReturnType<typeof tableCellVerticalMerge>;
const recordedMerge = (
  merge: CellMergeRecord["verticalMerge"],
): VerticalMerge => {
  switch (merge) {
    case "rest":
      return TABLE_CELL_VERTICAL_MERGES.RESTART;
    case "continue":
      return TABLE_CELL_VERTICAL_MERGES.CONTINUE;
    case undefined:
      return TABLE_CELL_VERTICAL_MERGES.NONE;
    default: {
      const unreachable: never = merge;
      return unreachable;
    }
  }
};

/** The cell's vertical merge once its pending merge record is decided. */
const decidedMerge = (
  cell: TableCell,
  view: RevisionDecision,
): VerticalMerge => {
  const record = cell.structuralChange;
  const stated = cell.formatting?.vMerge;
  if (!isMergeRecord(record)) return tableCellVerticalMerge(stated);
  if (view === REVISION_DECISIONS.REJECT)
    return recordedMerge(record.verticalMergeOriginal);
  return stated ?? recordedMerge(record.verticalMerge);
};

/**
 * Whether `cell` merges only once its pending record is accepted. A file can
 * state a suggested merge in the record alone, with no `vMerge` beside it.
 */
const mergesOnAccept = (cell: TableCell): boolean =>
  tableCellVerticalMerge(cell.formatting?.vMerge) ===
    TABLE_CELL_VERTICAL_MERGES.NONE &&
  decidedMerge(cell, REVISION_DECISIONS.ACCEPT) !==
    TABLE_CELL_VERTICAL_MERGES.NONE;

/** Whether the cell continues a merge under either decision. */
const canContinue = (cell: TableCell): boolean =>
  Object.values(REVISION_DECISIONS).some(
    (view) => decidedMerge(cell, view) === TABLE_CELL_VERTICAL_MERGES.CONTINUE,
  );

/** The cell whose pending merge, once accepted, `slot` below continues. */
const pendingOwnerAbove = (
  slot: GridCell,
  above: readonly GridCell[],
): TableCell | undefined => {
  if (
    !mergesOnAccept(slot.cell) ||
    decidedMerge(slot.cell, REVISION_DECISIONS.ACCEPT) !==
      TABLE_CELL_VERTICAL_MERGES.CONTINUE
  )
    return undefined;
  const owner = above.find(inSpan(slot))?.cell;
  return owner !== undefined &&
    decidedMerge(owner, REVISION_DECISIONS.ACCEPT) ===
      TABLE_CELL_VERTICAL_MERGES.RESTART
    ? owner
    : undefined;
};

/**
 * The cell starting the merge that `slot` of row `rowIndex` continues once
 * the pending records are accepted, however many rows above it stands.
 */
export const pendingMergeOwner = (
  rows: readonly (readonly GridCell[])[],
  rowIndex: number,
  slot: GridCell,
): TableCell | undefined => {
  let below = slot;
  for (let index = rowIndex - 1; index >= 0; index -= 1) {
    const above = rows[index] ?? [];
    const owner = pendingOwnerAbove(below, above);
    if (owner !== undefined) return owner;
    const next = above.find(inSpan(below));
    if (next === undefined || !mergesOnAccept(next.cell)) return undefined;
    below = next;
  }
  return undefined;
};

type AnchoredRecordsOptions = {
  cell: TableCell;
  /** The decisions under which the cell now starts the merge it continued. */
  starts: Record<RevisionDecision, boolean>;
  /** Whether the row below continues the cell's merge under the decision. */
  continues: (view: RevisionDecision) => boolean;
};
/**
 * The cell with the merge its records continue started in the cell itself, or
 * no merge where no later row continues it. A record left stating no merge at
 * all goes. The same cell where nothing changes.
 */
const withRecordsAnchored = ({
  cell,
  starts,
  continues,
}: AnchoredRecordsOptions): TableCell => {
  const anchored = (
    record: TableCellStructuralChange | undefined,
  ): TableCellStructuralChange | undefined => {
    if (!isMergeRecord(record)) return record;
    const { verticalMerge, verticalMergeOriginal, ...rest } = record;
    const restarted = (
      merge: CellMergeRecord["verticalMerge"],
      view: RevisionDecision,
    ) => {
      if (merge !== "continue" || !starts[view]) return merge;
      return continues(view) ? "rest" : undefined;
    };
    const next = restarted(verticalMerge, REVISION_DECISIONS.ACCEPT);
    const original = restarted(
      verticalMergeOriginal,
      REVISION_DECISIONS.REJECT,
    );
    if (next === verticalMerge && original === verticalMergeOriginal)
      return record;
    if (starts.accept && next === undefined && original === undefined)
      return undefined;
    return {
      ...rest,
      ...(next === undefined ? {} : { verticalMerge: next }),
      ...(original === undefined ? {} : { verticalMergeOriginal: original }),
    };
  };
  const structuralChange = anchored(cell.structuralChange);
  const propertyChanges = cell.propertyChanges?.map((property) => {
    const { previousStructuralChange, ...plain } = property;
    const previous = anchored(previousStructuralChange);
    if (previous === previousStructuralChange) return property;
    return previous === undefined
      ? plain
      : { ...plain, previousStructuralChange: previous };
  });
  if (
    structuralChange === cell.structuralChange &&
    (propertyChanges ?? []).every(
      (property, index) => property === cell.propertyChanges?.[index],
    )
  )
    return cell;
  const { structuralChange: _record, ...plain } = cell;
  return {
    ...plain,
    ...(structuralChange === undefined ? {} : { structuralChange }),
    ...(propertyChanges === undefined ? {} : { propertyChanges }),
  };
};

/**
 * `owner` as it stands in place of `continuation`, the cell it hands its merge
 * to. Rejecting the merge gives the continuation the merge its own record
 * names, unless that one ran on from the owner's.
 */
const withOwnEarlierMerge = (
  owner: TableCell,
  { structuralChange: record }: TableCell,
): TableCell => {
  const own = owner.structuralChange;
  if (
    !isMergeRecord(own) ||
    !isMergeRecord(record) ||
    recordedMerge(record.verticalMergeOriginal) ===
      TABLE_CELL_VERTICAL_MERGES.CONTINUE ||
    record.verticalMergeOriginal === own.verticalMergeOriginal
  )
    return owner;
  const { verticalMergeOriginal: _owners, ...kept } = own;
  return {
    ...owner,
    structuralChange:
      record.verticalMergeOriginal === undefined
        ? kept
        : { ...kept, verticalMergeOriginal: record.verticalMergeOriginal },
  };
};

/** The blocks a continuation holds besides empty paragraphs. */
const wordsHeld = (cell: TableCell): TableCell["content"] =>
  cell.content.filter(
    (block) => block.type !== "paragraph" || block.content.length > 0,
  );

/**
 * The row after `rowIndex` once that row is removed, when the removed row
 * starts a vertical merge the next row continues: the merge then starts in
 * the next row, with the removed cell's properties and content; it is no
 * merge at all when no later row continues it. Content the continuation held
 * stays after the moved content. A merge that is only suggested, or that a
 * suggestion takes away, moves the same way, in its records. `undefined` when
 * the removed row starts no merge that continues.
 */
const withMergesHandedOn = (
  table: Table,
  rowIndex: number,
): TableRow | undefined => {
  const slots = mergeSlots(table);
  const removed = slots[rowIndex] ?? [];
  const following = slots[rowIndex + 1] ?? [];
  const later = slots[rowIndex + 2] ?? [];
  const nextRow = table.rows[rowIndex + 1];
  if (nextRow === undefined) return undefined;
  let handed = false;
  const cells = nextRow.cells.map((cell, index) => {
    const slot = following.find((entry) => entry.index === index);
    if (slot === undefined) return cell;
    const merge = tableCellVerticalMerge(cell.formatting?.vMerge);
    const pendingOwner = pendingOwnerAbove(slot, removed);
    const reanchored =
      merge === TABLE_CELL_VERTICAL_MERGES.CONTINUE
        ? cell
        : withRecordsAnchored({
            cell,
            starts: {
              accept: pendingOwner !== undefined,
              // Its earlier continuation used the row we just removed as its
              // owner. A later rejection must keep the merge anchored here.
              reject:
                table.formatting?.gridChange?.geometryChange === undefined &&
                removed.some(
                  (entry) =>
                    inSpan(slot)(entry) &&
                    decidedMerge(entry.cell, REVISION_DECISIONS.REJECT) ===
                      TABLE_CELL_VERTICAL_MERGES.RESTART,
                ),
            },
            continues: (view) =>
              later.some(
                (entry) =>
                  inSpan(slot)(entry) &&
                  decidedMerge(entry.cell, view) ===
                    TABLE_CELL_VERTICAL_MERGES.CONTINUE,
              ),
          });
    if (pendingOwner !== undefined) {
      handed = true;
      return {
        ...reanchored,
        content: [...pendingOwner.content, ...wordsHeld(cell)],
      };
    }
    if (reanchored !== cell) {
      handed = true;
      return reanchored;
    }
    if (
      slot.ownerRow !== rowIndex ||
      merge !== TABLE_CELL_VERTICAL_MERGES.CONTINUE
    )
      return cell;
    const owner = removed.find((entry) => entry.index === slot.ownerIndex);
    if (owner === undefined) return cell;
    handed = true;
    // A pending record below may continue the merge under one decision only.
    const continues = later.some(
      (entry) =>
        entry.start === slot.start &&
        (entry.ownerRow === rowIndex ||
          (inSpan(slot)(entry) && canContinue(entry.cell))),
    );
    const { vMerge: _vMerge, ...formatting } = owner.cell.formatting ?? {};
    const moved = {
      ...withOwnEarlierMerge(owner.cell, cell),
      content: [...owner.cell.content, ...wordsHeld(cell)],
    };
    if (continues)
      return {
        ...moved,
        formatting: {
          ...formatting,
          vMerge: TABLE_CELL_VERTICAL_MERGES.RESTART,
        },
      };
    if (Object.keys(formatting).length === 0) {
      const { formatting: _formatting, ...plain } = moved;
      return plain;
    }
    return { ...moved, formatting };
  });
  return handed ? { ...nextRow, cells } : undefined;
};

/**
 * The row before `rowIndex` once that row is removed, when the removed row
 * holds the only continuation of a vertical merge the row before starts: the
 * merge no row continues is no merge, and the cell starting it states none.
 * `undefined` when the removed row ends no such merge.
 */
const withMergesEnded = (
  table: Table,
  rowIndex: number,
): TableRow | undefined => {
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.DELETE_ROW);
  if (grid.isErr()) return undefined;
  const previousRow = table.rows[rowIndex - 1];
  if (previousRow === undefined) return undefined;
  const removed = grid.value.rows[rowIndex] ?? [];
  const following = grid.value.rows[rowIndex + 1] ?? [];
  const ended = new Set(
    removed
      .filter(
        (slot) =>
          slot.ownerRow === rowIndex - 1 &&
          !following.some(
            (entry) =>
              (entry.ownerRow === slot.ownerRow &&
                entry.ownerIndex === slot.ownerIndex) ||
              (inSpan(slot)(entry) && canContinue(entry.cell)),
          ),
      )
      .map((slot) => slot.ownerIndex),
  );
  if (ended.size === 0) return undefined;
  const cells = previousRow.cells.map((cell, index) => {
    if (!ended.has(index)) return cell;
    // The captured properties stated the merge.
    const {
      vMerge: _vMerge,
      sourceXml: _sourceXml,
      ...formatting
    } = cell.formatting ?? {};
    if (Object.keys(formatting).length > 0) return { ...cell, formatting };
    const { formatting: _formatting, ...plain } = cell;
    return plain;
  });
  return { ...previousRow, cells };
};

const BOUNDARIES = rangeBoundaryDefinitions();
type Boundary = Extract<
  Paragraph["content"][number],
  { type: keyof typeof BOUNDARIES | "commentReference" }
>;

/** Every range boundary and comment reference in `value`, at any depth, in source order. */
const boundariesIn = (value: unknown, out: Boundary[] = []): Boundary[] => {
  if (typeof value !== "object" || value === null) return out;
  const type: unknown = Reflect.get(value, "type");
  // SAFETY: a model node whose type names a range boundary or a reference is one.
  if (
    typeof type === "string" &&
    (Object.hasOwn(BOUNDARIES, type) || type === "commentReference")
  )
    out.push(value as Boundary);
  else for (const field of Object.values(value)) boundariesIn(field, out);
  return out;
};

/**
 * The range boundaries in `removed`, other than those `kept` still holds,
 * whose other end stands outside it. Removed content takes its words, not
 * the end of a range reaching past it: these ends stay where it was, and a
 * comment's reference stays beside its range's end. A range wholly inside
 * goes with it.
 */
export const rangeEndsReachingPast = (
  removed: unknown,
  kept?: unknown,
): Boundary[] => {
  const keeps = new Set(boundariesIn(kept));
  const lost = boundariesIn(removed).filter((node) => !keeps.has(node));
  const key = ({ type, id }: Boundary) =>
    type === "commentReference" ? "" : `${BOUNDARIES[type].family}:${id}`;
  const reaching = lost.filter(
    (node) =>
      key(node) !== "" &&
      lost.filter((other) => key(other) === key(node)).length === 1,
  );
  return lost.filter(
    (node) =>
      reaching.includes(node) ||
      (node.type === "commentReference" &&
        reaching.some(
          ({ type, id }) => type === "commentRangeEnd" && id === node.id,
        )),
  );
};

/**
 * `rows` with the ends of ranges reaching past the removed row
 * ({@link rangeEndsReachingPast}) where the row was: at the start of the row
 * after it, else at the end of the row before. With no row left the table
 * goes, and its removal keeps them.
 */
const withRangeEndsKept = (
  removed: TableRow,
  rows: TableRow[],
  rowIndex: number,
): TableRow[] => {
  const ends = rangeEndsReachingPast(removed, rows[rowIndex]);
  const after = rowIndex < rows.length;
  const at = after ? rowIndex : rowIndex - 1;
  const row = rows[at];
  const cellAt = after ? 0 : (row?.cells.length ?? 0) - 1;
  const cell = row?.cells[cellAt];
  if (ends.length === 0 || row === undefined || cell === undefined) return rows;
  const content = [...cell.content];
  const index = after
    ? content.findIndex((block) => block.type === "paragraph")
    : content.findLastIndex((block) => block.type === "paragraph");
  const paragraph = content[index];
  if (paragraph?.type !== "paragraph") return rows;
  content[index] = {
    ...paragraph,
    content: after
      ? [...ends, ...paragraph.content]
      : [...paragraph.content, ...ends],
  };
  const cells = [...row.cells];
  cells[cellAt] = { ...cell, content };
  const out = [...rows];
  out[at] = { ...row, cells };
  return out;
};

/**
 * The table's rows without row `rowIndex`: the merges it starts handed on,
 * those it alone continues ended, and the ends of ranges reaching past it
 * kept.
 */
export const rowsWithoutRow = (
  table: Table,
  rowIndex: number,
  handOn = true,
): TableRow[] => {
  const rows = [...table.rows];
  const ended = withMergesEnded(table, rowIndex);
  if (ended !== undefined) rows[rowIndex - 1] = ended;
  const next = handOn ? withMergesHandedOn(table, rowIndex) : undefined;
  if (next === undefined) rows.splice(rowIndex, 1);
  else rows.splice(rowIndex, 2, next);
  const removed = table.rows[rowIndex];
  return removed === undefined
    ? rows
    : withRangeEndsKept(removed, rows, rowIndex);
};

/**
 * Whether every merge row `rowIndex` starts that the next row continues
 * joins a merge of the same span the row before states, as a row inserted
 * inside a merge splits it: taking the row out joins the merge again.
 */
export const mergesRejoinAbove = (table: Table, rowIndex: number): boolean => {
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.DELETE_ROW);
  if (grid.isErr()) return false;
  const above = grid.value.rows[rowIndex - 1] ?? [];
  return (grid.value.rows[rowIndex + 1] ?? []).every(
    (slot) =>
      slot.ownerRow !== rowIndex ||
      above.some(
        (entry) =>
          entry.start === slot.start &&
          entry.end === slot.end &&
          tableCellVerticalMerge(entry.cell.formatting?.vMerge) !==
            TABLE_CELL_VERTICAL_MERGES.NONE,
      ),
  );
};

/**
 * The table's rows without row `rowIndex` as rejecting its insertion takes
 * it out. Inserted inside a merge, it goes as written: the rows the source
 * had keep the merges they state, so the merge it split joins again and
 * nothing of the inserted row moves into a row that stays. Otherwise it
 * goes as {@link rowsWithoutRow} takes a row out, handing on a merge it
 * starts with the words of the rows that stay.
 */
export const rowsWithoutInsertedRow = (
  table: Table,
  rowIndex: number,
): TableRow[] =>
  rowsWithoutRow(table, rowIndex, !mergesRejoinAbove(table, rowIndex));

const VERTICAL = TABLE_CELL_VERTICAL_MERGES;
const spansOf = (row: TableRow | undefined) => {
  let at = row?.formatting?.gridBefore ?? 0;
  return (row?.cells ?? []).map((cell) => {
    const start = at;
    at += gridSpanInColumns(cell.formatting?.gridSpan);
    return { cell, key: `${start}:${at}` };
  });
};

export const withVerticalMerge = (
  cell: TableCell,
  vMerge: TableCellFormatting["vMerge"],
): TableCell => {
  // The captured properties stated the merge.
  const {
    vMerge: _vMerge,
    sourceXml: _sourceXml,
    ...formatting
  } = cell.formatting ?? {};
  if (vMerge !== undefined)
    return { ...cell, formatting: { ...formatting, vMerge } };
  if (Object.keys(formatting).length > 0) return { ...cell, formatting };
  const { formatting: _formatting, ...plain } = cell;
  return plain;
};

/**
 * The table's rows with `row` put in at `at`, its vertical merges matched to
 * the rows it lands between, which the batch may have changed since the row
 * was built. A cell under a merge the row below continues continues it too; a
 * continuation goes on a merge of its span above, making the cell above start
 * one when the removal of the merge's last row ended it; with no cell of its
 * span above, it is a cell of its own.
 */
export const rowsWithRow = (
  rows: readonly TableRow[],
  at: number,
  row: TableRow,
): TableRow[] => {
  const above = spansOf(rows[at - 1]);
  const below = spansOf(rows[at]);
  const restarted = new Set<TableCell>();
  const cells = spansOf(row).map(({ cell, key }) => {
    const over = above.find((entry) => entry.key === key)?.cell;
    const merge = tableCellVerticalMerge(cell.formatting?.vMerge);
    if (
      over !== undefined &&
      below.some(
        (entry) =>
          entry.key === key &&
          tableCellVerticalMerge(entry.cell.formatting?.vMerge) ===
            VERTICAL.CONTINUE,
      )
    )
      return withVerticalMerge(cell, VERTICAL.CONTINUE);
    if (merge !== VERTICAL.CONTINUE) return cell;
    if (over === undefined) return withVerticalMerge(cell, undefined);
    if (tableCellVerticalMerge(over.formatting?.vMerge) === VERTICAL.NONE)
      restarted.add(over);
    return cell;
  });
  const out = [...rows];
  const previous = rows[at - 1];
  if (previous !== undefined && restarted.size > 0)
    out[at - 1] = {
      ...previous,
      cells: previous.cells.map((cell) =>
        restarted.has(cell) ? withVerticalMerge(cell, VERTICAL.RESTART) : cell,
      ),
    };
  out.splice(at, 0, { ...row, cells });
  return out;
};

/**
 * Whether a row edit left a vertical merge without the cell that starts it:
 * rows that covered one grid before must still cover one after, or a merged
 * cell's content went with a row that only continued elsewhere, or an
 * inserted row continues a merge that is not there.
 */
export const removalOrphansAMerge = (
  before: Table,
  rows: readonly TableRow[],
): boolean =>
  rows.length > 0 &&
  tableGrid(before, DOCUMENT_OP_TYPES.DELETE_ROW).isOk() &&
  tableGrid(
    { ...before, rows: [...rows] },
    DOCUMENT_OP_TYPES.DELETE_ROW,
  ).isErr();

/** The table with every pending merge record read as decided. */
const withMergesRead = (table: Table, view: RevisionDecision): Table => ({
  ...table,
  rows: table.rows.map((row) => ({
    ...row,
    cells: row.cells.map((cell) => {
      if (!isMergeRecord(cell.structuralChange)) return cell;
      const merge = decidedMerge(cell, view);
      return withVerticalMerge(
        cell,
        merge === TABLE_CELL_VERTICAL_MERGES.NONE ? undefined : merge,
      );
    }),
  })),
});

/**
 * Whether an edit leaves a pending merge that one decision could no longer
 * resolve: accepting or rejecting it would continue a merge no cell starts.
 * A cell without a record of its own has nowhere to state that it starts the
 * merge under that decision alone.
 */
export const strandsAPendingMerge = (
  before: Table,
  rows: readonly TableRow[],
): boolean =>
  rows.length > 0 &&
  before.rows.some((row) =>
    row.cells.some((cell) => isMergeRecord(cell.structuralChange)),
  ) &&
  Object.values(REVISION_DECISIONS).some(
    (view) =>
      tableGrid(
        withMergesRead(before, view),
        DOCUMENT_OP_TYPES.DELETE_ROW,
      ).isOk() &&
      tableGrid(
        withMergesRead({ ...before, rows: [...rows] }, view),
        DOCUMENT_OP_TYPES.DELETE_ROW,
      ).isErr(),
  );

export const STRANDED_MERGE_MESSAGE =
  "A pending merge needs the cells this edit takes or parts; resolve it first.";
