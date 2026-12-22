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
import { tableGrid } from "./tableGrid";
import { DOCUMENT_OP_TYPES } from "./types";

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
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.DELETE_ROW);
  if (grid.isErr()) return new Set();
  const removed = grid.value.rows[rowIndex] ?? [];
  const owners = new Set<TableCell>();
  for (const slot of grid.value.rows[rowIndex + 1] ?? []) {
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
/** Whether the record says the cell continued a vertical merge before it. */
const recordsContinuation = (
  record: TableCellStructuralChange | undefined,
): record is CellMergeRecord =>
  record?.type === "tableCellMerge" &&
  record.verticalMergeOriginal === TABLE_CELL_VERTICAL_MERGES.CONTINUE;

/**
 * The row after `rowIndex` once that row is removed, when the removed row
 * starts a vertical merge the next row continues: the merge then starts in
 * the next row, with the removed cell's properties and content; it is no
 * merge at all when no later row continues it. Content the continuation held
 * stays after the moved content. `undefined` when the removed row starts no
 * merge that continues.
 */
const withMergesHandedOn = (
  table: Table,
  rowIndex: number,
): TableRow | undefined => {
  const grid = tableGrid(table, DOCUMENT_OP_TYPES.DELETE_ROW);
  if (grid.isErr()) return undefined;
  const removed = grid.value.rows[rowIndex] ?? [];
  const following = grid.value.rows[rowIndex + 1] ?? [];
  const later = grid.value.rows[rowIndex + 2] ?? [];
  const nextRow = table.rows[rowIndex + 1];
  if (nextRow === undefined) return undefined;
  let handed = false;
  const cells = nextRow.cells.map((cell, index) => {
    const slot = following.find((entry) => entry.index === index);
    if (slot === undefined) return cell;
    const merge = tableCellVerticalMerge(cell.formatting?.vMerge);
    const change = cell.structuralChange;
    if (
      table.formatting?.gridChange?.geometryChange === undefined &&
      merge !== TABLE_CELL_VERTICAL_MERGES.CONTINUE &&
      [
        change,
        ...(cell.propertyChanges ?? []).map(
          ({ previousStructuralChange }) => previousStructuralChange,
        ),
      ].some(recordsContinuation) &&
      removed.some(
        (entry) =>
          entry.start === slot.start &&
          entry.end === slot.end &&
          tableCellVerticalMerge(entry.cell.formatting?.vMerge) ===
            TABLE_CELL_VERTICAL_MERGES.RESTART,
      )
    ) {
      // Its earlier continuation used the row we just removed as its owner.
      // A later rejection must keep the surviving merge anchored here.
      handed = true;
      const keepsContinuations = later.some(
        ({ ownerRow, ownerIndex }) =>
          ownerRow === rowIndex + 1 && ownerIndex === index,
      );
      const anchored = (
        record: TableCellStructuralChange,
      ): TableCellStructuralChange => {
        if (!recordsContinuation(record)) return record;
        const { verticalMergeOriginal: _removed, ...kept } = record;
        return keepsContinuations
          ? { ...kept, verticalMergeOriginal: "rest" }
          : kept;
      };
      const propertyChanges = cell.propertyChanges?.map((property) =>
        property.previousStructuralChange === undefined
          ? property
          : {
              ...property,
              previousStructuralChange: anchored(
                property.previousStructuralChange,
              ),
            },
      );
      return {
        ...cell,
        ...(change === undefined ? {} : { structuralChange: anchored(change) }),
        ...(propertyChanges === undefined ? {} : { propertyChanges }),
      };
    }
    if (
      slot.ownerRow !== rowIndex ||
      merge !== TABLE_CELL_VERTICAL_MERGES.CONTINUE
    )
      return cell;
    const owner = removed.find((entry) => entry.index === slot.ownerIndex);
    if (owner === undefined) return cell;
    handed = true;
    const continues = later.some(
      (entry) => entry.start === slot.start && entry.ownerRow === rowIndex,
    );
    const { vMerge: _vMerge, ...formatting } = owner.cell.formatting ?? {};
    const held = cell.content.filter(
      (block) => block.type !== "paragraph" || block.content.length > 0,
    );
    const moved = { ...owner.cell, content: [...owner.cell.content, ...held] };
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
              entry.ownerRow === slot.ownerRow &&
              entry.ownerIndex === slot.ownerIndex,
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
