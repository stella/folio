/**
 * The revisions a table states itself, and the cell records a property
 * change's snapshot states a second time.
 */

import type {
  Table,
  TableCell,
  TableCellPropertyChange,
  TableRow,
  TableStructuralChangeInfo,
} from "../model/document";

type StatesRevision<Value> = Value extends readonly (infer Item)[]
  ? StatesRevision<Item>
  : Value extends { info: { id: number } }
    ? true
    : never;
/** The record's own fields that hold revisions: one it gains has to be read below. */
type RevisionField<Holder> = {
  [Field in keyof Holder]-?: [
    StatesRevision<NonNullable<Holder[Field]>>,
  ] extends [never]
    ? never
    : Field;
}[keyof Holder];
type RevisionReaders<Holder> = Record<
  RevisionField<Holder>,
  (holder: Holder) => readonly number[]
>;

const idOf = (change: TableStructuralChangeInfo | undefined): number[] =>
  change === undefined ? [] : [change.info.id];
/** The changes' own ids, with those their snapshots state. */
const idsOf = <Change extends { info: { id: number } }>(
  changes: readonly Change[] | undefined,
  snapshot: RevisionReaders<Omit<Change, "info">>,
): number[] => {
  const readers: readonly ((change: Change) => readonly number[])[] =
    Object.values(snapshot);
  return (changes ?? []).flatMap((change) =>
    [change.info.id].concat(readers.flatMap((read) => read(change))),
  );
};

const CELL_REVISIONS = {
  propertyChanges: ({ propertyChanges }) =>
    idsOf(propertyChanges, {
      previousStructuralChange: ({ previousStructuralChange }) =>
        idOf(previousStructuralChange),
    }),
  structuralChange: ({ structuralChange }) => idOf(structuralChange),
} as const satisfies RevisionReaders<TableCell>;

const ROW_REVISIONS = {
  propertyChanges: ({ propertyChanges }) => idsOf(propertyChanges, {}),
  tablePropertyExceptionChanges: ({ tablePropertyExceptionChanges }) =>
    idsOf(tablePropertyExceptionChanges, {}),
  structuralChange: ({ structuralChange }) => idOf(structuralChange),
} as const satisfies RevisionReaders<TableRow>;

const TABLE_REVISIONS = {
  propertyChanges: ({ propertyChanges }) => idsOf(propertyChanges, {}),
} as const satisfies RevisionReaders<Table>;

/** Every revision id a table states outside its cells' content. */
export const tableRevisionIds = (table: Table): Set<number> => {
  const ids = new Set<number>();
  const add = (values: readonly number[]): void => {
    for (const id of values) ids.add(id);
  };
  for (const read of Object.values(TABLE_REVISIONS)) add(read(table));
  if (table.formatting?.gridChange !== undefined)
    ids.add(table.formatting.gridChange.id);
  for (const row of table.rows) {
    for (const read of Object.values(ROW_REVISIONS)) add(read(row));
    for (const cell of row.cells)
      for (const read of Object.values(CELL_REVISIONS)) add(read(cell));
  }
  return ids;
};

/**
 * A cell states one insertion, deletion or merge (`EG_CellMarkupElements` is a
 * choice), so a snapshot's record of the kind the cell states is that record
 * stated again under another id, whoever either is attributed to.
 */
const restates = (
  own: TableStructuralChangeInfo | undefined,
  prior: TableStructuralChangeInfo | undefined,
): boolean => own !== undefined && own.type === prior?.type;

/** Select a cell's record and its copies together: deciding one decides all. */
export const selectRestatedCellRecords = (
  table: Table,
  ids: Set<number>,
): void => {
  for (const row of table.rows)
    for (const { propertyChanges, structuralChange } of row.cells) {
      if (propertyChanges === undefined || structuralChange === undefined)
        continue;
      const copies = propertyChanges.flatMap(({ previousStructuralChange }) =>
        restates(structuralChange, previousStructuralChange)
          ? idOf(previousStructuralChange)
          : [],
      );
      const stated = [structuralChange.info.id, ...copies];
      if (stated.some((id) => ids.has(id)))
        for (const id of stated) ids.add(id);
    }
};

/** Where the selected changes ending the list start: rejecting them restores that snapshot. */
const restoringIndex = (
  changes: readonly TableCellPropertyChange[],
  ids: ReadonlySet<number>,
): number => changes.findLastIndex(({ info }) => !ids.has(info.id)) + 1;

type CellRecordDecision = { ids: ReadonlySet<number>; reject: boolean };

/**
 * Whether the decision separates a cell's property change from a different
 * earlier record only its snapshot states: no cell can state both records, so
 * one of them would go undecided. Accepting a property change alone keeps the
 * cell as it is, which no longer states the earlier record.
 */
export const separatesEarlierCellRecord = (
  table: Table,
  { ids, reject }: CellRecordDecision,
): boolean =>
  table.rows.some((row) =>
    row.cells.some(({ propertyChanges: changes, structuralChange: own }) => {
      if (changes === undefined) return false;
      const restoring = restoringIndex(changes, ids);
      return changes.some((change, index) => {
        const prior = change.previousStructuralChange;
        if (prior === undefined || restates(own, prior)) return false;
        const decided = ids.has(prior.info.id);
        if (!reject) return decided && !ids.has(change.info.id);
        if (index === restoring)
          return own !== undefined && !ids.has(own.info.id);
        // A rejected change hands its snapshot to the next one left pending.
        const before = changes[index - 1];
        const replaced = before !== undefined && ids.has(before.info.id);
        return index > restoring ? !decided : decided || replaced;
      });
    }),
  );

/**
 * The cell with its merge state in the snapshots still pending: the merge was
 * decided by its own record, so rejecting a property change later keeps it.
 */
export const withMergeStatedInSnapshots = (cell: TableCell): TableCell => {
  const vMerge = cell.formatting?.vMerge;
  const propertyChanges = cell.propertyChanges?.map((change) => {
    if (change.previousFormatting?.vMerge === vMerge) return change;
    const { previousFormatting, ...rest } = change;
    const { vMerge: _earlier, ...formatting } = previousFormatting ?? {};
    if (vMerge !== undefined)
      return { ...rest, previousFormatting: { ...formatting, vMerge } };
    return Object.keys(formatting).length === 0
      ? rest
      : { ...rest, previousFormatting: formatting };
  });
  return propertyChanges === undefined ||
    propertyChanges.every(
      (change, index) => change === cell.propertyChanges?.[index],
    )
    ? cell
    : { ...cell, propertyChanges };
};

type MergeDecision = {
  cell: TableCell;
  change: Extract<TableStructuralChangeInfo, { type: "tableCellMerge" }>;
  reject: boolean;
};
/**
 * The cell once its merge record is decided: rejected, it takes the merge
 * recorded before the change; accepted, the revised one where it states none.
 */
export const withMergeDecided = ({
  cell,
  change,
  reject,
}: MergeDecision): TableCell => {
  const { structuralChange: _decided, ...rest } = cell;
  const merge = reject ? change.verticalMergeOriginal : change.verticalMerge;
  const stated = cell.formatting?.vMerge;
  const recorded =
    merge === undefined
      ? undefined
      : ({ rest: "restart", continue: "continue" } as const)[merge];
  const vMerge = reject ? recorded : (stated ?? recorded);
  if (vMerge === stated) return withMergeStatedInSnapshots(rest);
  const { formatting, ...plain } = rest;
  const { vMerge: _stated, ...unmerged } = formatting ?? {};
  if (vMerge !== undefined)
    return withMergeStatedInSnapshots({
      ...plain,
      formatting: { ...unmerged, vMerge },
    });
  return withMergeStatedInSnapshots(
    Object.keys(unmerged).length === 0
      ? plain
      : { ...plain, formatting: unmerged },
  );
};

const withCellRecordSettled = (
  source: TableCell,
  { ids, reject }: CellRecordDecision,
): TableCell => {
  const changes = source.propertyChanges;
  if (changes === undefined) return source;
  const restoring = reject ? restoringIndex(changes, ids) : undefined;
  const restored =
    restoring === undefined
      ? undefined
      : changes[restoring]?.previousStructuralChange;
  const own = source.structuralChange;
  // The earlier record takes the place of a merge rejected with the property
  // change, so the snapshot to restore takes that decision first. The cell
  // keeps its merge until then: the grid its row goes from still reads it.
  const undone =
    restored !== undefined &&
    own?.type === "tableCellMerge" &&
    ids.has(own.info.id) &&
    !restates(own, restored)
      ? withMergeDecided({ cell: source, change: own, reject })
      : undefined;
  let structuralChange = undone === undefined ? own : undefined;
  let settledAny = undone !== undefined;
  const propertyChanges = (undone ?? source).propertyChanges?.map(
    (change, index) => {
      const { previousStructuralChange: prior, ...settled } = change;
      if (prior === undefined || !ids.has(prior.info.id)) return change;
      if (!restates(own, prior)) {
        // Rejected with its property change, the record from before both is the
        // one left to reject; a rejected insertion goes with its cell.
        if (index !== restoring || own?.type === "tableCellInsertion")
          return change;
        structuralChange = prior;
      }
      settledAny = true;
      return settled;
    },
  );
  if (!settledAny || propertyChanges === undefined) return source;
  const { structuralChange: _own, ...cell } = source;
  return {
    ...cell,
    propertyChanges,
    ...(structuralChange === undefined ? {} : { structuralChange }),
  };
};

/**
 * The table with the selected records its cells' snapshots state decided, so
 * each cell's own record is the only one left to resolve and a later decision
 * on the property change brings back none that was already decided.
 */
export const withCellRecordsSettled = (
  table: Table,
  decision: CellRecordDecision,
): Table => {
  const rows = table.rows.map((row) => {
    const cells = row.cells.map((cell) =>
      withCellRecordSettled(cell, decision),
    );
    return cells.every((cell, index) => cell === row.cells[index])
      ? row
      : { ...row, cells };
  });
  return rows.every((row, index) => row === table.rows[index])
    ? table
    : { ...table, rows };
};
