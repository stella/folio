import {
  BATCH_ANNOTATION_KINDS,
  type BatchAnnotationKind,
  type BatchOrderAddress,
  contentRank,
  deletionRemovesBlock,
  type FinalBreakCandidate,
  type FinalBreakCarrier,
  finalBreakCarrier,
  groupInsertionRuns,
  orderAddressingBeforeRemoval,
  orderBatchOperations,
} from "@stll/docx-core/ops";
import { getFolioDocumentOperationRemovedBlockIds } from "@stll/folio-core/server";

import type { AppliedOperation, Mode } from "./operations.ts";
import type { Row } from "./oracle.ts";

type AnyOperation = AppliedOperation;
type Handle = { blockId: string; startOffset: number; endOffset: number };

const INSERTIONS = new Set([
  "insertAfterBlock",
  "insertBeforeBlock",
  "insertTable",
]);
const ANNOTATION_KIND_OF = new Map<string, BatchAnnotationKind>([
  ["formatRange", BATCH_ANNOTATION_KINDS.FORMATTING],
  ["commentOnRange", BATCH_ANNOTATION_KINDS.COMMENT],
  ["commentOnBlock", BATCH_ANNOTATION_KINDS.COMMENT],
]);
const RANGED = new Set(["replaceRange", "formatRange", "commentOnRange"]);

const handleOf = (operation: AnyOperation): Handle | null =>
  RANGED.has(operation.type) ? (operation["range"] as Handle) : null;
const blockIdOf = (operation: AnyOperation): string =>
  handleOf(operation)?.blockId ?? String(operation["blockId"]);

/** An offset past every one inside a block (`placement` keeps them below 10^8). */
const AFTER_EVERY_OFFSET = 99_999_999;

/**
 * Whether an insertion anchored in a table cell goes beside the outermost
 * table: a whole table always does, a paragraph when it asks for
 * `tablePlacement: "besideTable"`, and otherwise stays in the cell.
 */
const goesBesideTable = (operation: AnyOperation): boolean =>
  operation.type === "insertTable" ||
  operation["tablePlacement"] === "besideTable";

/** Whether an insertion goes before its anchor rather than after it. */
const insertsBefore = (operation: AnyOperation): boolean =>
  operation.type === "insertBeforeBlock" ||
  (operation.type === "insertTable" && operation["position"] === "before");

/**
 * The row of `preRows` a block put after an anchor they lack follows, when
 * the anchor reads as one paragraph with it: an emptied paragraph whose
 * pending join leaves that row, say.
 */
export type LandsAfter = (operation: AnyOperation) => string | undefined;

/**
 * The gap among `preRows` that an insertion anchored on a block they lack
 * lands in: a block accepting removes, or a cell of a row or table it
 * removes, named from `liveRows`. Put after a block that reads as one
 * paragraph with a row that stays (`landsAfter`), it goes right after that
 * row. Beside a table (`goesBesideTable`) it goes beside the outermost
 * table, at its first or last row that stays; with none staying, and beside
 * a removed block outside tables or in a cell, it goes before the next row
 * that stays, the one gap the blocks around the removed ones share.
 */
const absentAnchorGap = (
  operation: AnyOperation,
  preRows: readonly Row[],
  liveRows: readonly Row[],
  landsAfter?: LandsAfter,
): number | undefined => {
  const id = blockIdOf(operation);
  if (!INSERTIONS.has(operation.type) || preRows.some((row) => row.id === id))
    return undefined;
  const at = liveRows.findIndex((row) => row.id === id);
  if (at < 0) return undefined;
  const preIndex = new Map(preRows.map((row, index) => [row.id, index]));
  const follows = insertsBefore(operation)
    ? undefined
    : preIndex.get(landsAfter?.(operation) ?? "");
  if (follows !== undefined) return follows + 1;
  const outer = goesBesideTable(operation)
    ? liveRows[at]?.table?.outerTableIndex
    : undefined;
  const span =
    outer === undefined
      ? [at]
      : liveRows.flatMap((row, index) =>
          row.table?.outerTableIndex === outer ? [index] : [],
        );
  const staying = span.flatMap((index) => {
    const kept = preIndex.get(liveRows[index]?.id ?? "");
    return kept === undefined ? [] : [kept];
  });
  const first = staying.at(0);
  const last = staying.at(-1);
  if (first !== undefined && last !== undefined)
    return insertsBefore(operation) ? first : last + 1;
  for (const row of liveRows.slice((span.at(-1) ?? at) + 1)) {
    const kept = preIndex.get(row.id);
    if (kept !== undefined) return kept;
  }
  return preRows.length;
};

/**
 * The paragraphs among `rows`, outside tables, that accepting removes whole:
 * a reader lists one as a blank block, and its own mark is pending deletion
 * (`markDeleted`). The two sides of such paragraphs are one gap, as the
 * engine places blocks, unless words before them run on through them: the
 * paragraph before the blank ones has a mark pending deletion too, and the
 * join stops the gap. A cell paragraph stays: the gap is the table's.
 */
export const blanksGoingWhole = (
  rows: readonly Row[],
  markDeleted: ReadonlySet<string>,
): Set<string> => {
  const goWhole = new Set<string>();
  let joinRunsOn = false;
  for (const { id, text, table } of rows) {
    if (table !== undefined) {
      joinRunsOn = false;
      continue;
    }
    if (text === "" && markDeleted.has(id)) {
      if (!joinRunsOn) goWhole.add(id);
      continue;
    }
    joinRunsOn = markDeleted.has(id);
  }
  return goWhole;
};

const placement = (
  operation: AnyOperation,
  preRows: readonly Row[],
  joinsInto: ReadonlyMap<string, PendingJoinTarget> = new Map(),
  liveRows: readonly Row[] = preRows,
  landsAfter?: LandsAfter,
  inTextBox: ReadonlySet<string> = new Set(),
): [number, number, number] => {
  const index = preRows.findIndex((row) => row.id === blockIdOf(operation));
  const text = preRows[index]?.text ?? "";
  const handle = handleOf(operation);
  if (handle) return [index, 1, handle.startOffset];
  const absentGap = absentAnchorGap(operation, preRows, liveRows, landsAfter);
  if (absentGap !== undefined) return [absentGap, 0, 0];
  // A block added beside a table (`goesBesideTable`) goes outside it: before
  // its first row or after its last, so every anchor in one outermost table
  // shares a gap. A paragraph that stays in its cell goes next to its anchor.
  const outer = preRows[index]?.table?.outerTableIndex;
  if (
    outer !== undefined &&
    INSERTIONS.has(operation.type) &&
    goesBesideTable(operation)
  ) {
    const rows = preRows.flatMap((row, at) =>
      row.table?.outerTableIndex === outer ? [at] : [],
    );
    return insertsBefore(operation)
      ? [rows.at(0) ?? index, 0, 0]
      : [(rows.at(-1) ?? index) + 1, 0, 0];
  }
  // A paragraph put after a joining paragraph that keeps words goes after
  // the source when the survivor also keeps words; the new paragraph then
  // receives the source's join. If only one of them keeps words, the new
  // paragraph goes after the survivor. A table follows the whole joined
  // paragraph when the survivor keeps words.
  const joined = joinsInto.get(blockIdOf(operation));
  const after =
    operation.type === "insertAfterBlock" ||
    (operation.type === "insertTable" && operation["position"] !== "before");
  const joinsWords =
    joined !== undefined &&
    !(joined.keepsWords && joined.source === PENDING_JOIN_SOURCES.GOES_WHOLE);
  if (after && joined !== undefined && joinsWords) {
    const survivor = preRows.findIndex((row) => row.id === joined.survivor);
    if (survivor >= 0) {
      if (operation.type === "insertAfterBlock") {
        if ((text !== "") !== joined.keepsWords) return [survivor + 1, 0, 0];
      } else {
        return joined.keepsWords
          ? [survivor + 1, 0, 0]
          : [survivor, 1, AFTER_EVERY_OFFSET];
      }
    }
  }
  // A block put before that paragraph with no words left lands in the same
  // gap, and runs there too: alone after an edit gave it words, it would go
  // before the paragraphs the join takes in.
  const before =
    operation.type === "insertBeforeBlock" ||
    (operation.type === "insertTable" && operation["position"] === "before");
  // A blank source that carries earlier joined words shares the placement
  // immediately before its empty destination. Replaying only one first can
  // retarget the join and change which block receives those words.
  if (
    before &&
    joined?.source === PENDING_JOIN_SOURCES.RUNS_ON &&
    !joined.keepsWords
  ) {
    const survivor = preRows.findIndex((row) => row.id === joined.survivor);
    if (survivor >= 0) return [survivor, 1, AFTER_EVERY_OFFSET];
  }
  if (
    before &&
    [...joinsInto.values()].some(
      ({ survivor, keepsWords }) =>
        !keepsWords && survivor === blockIdOf(operation),
    )
  )
    return [index, 1, AFTER_EVERY_OFFSET];
  // A block put before a paragraph of a join into one that keeps words goes
  // before the first paragraph the join takes in (`pendingJoinParagraphs`),
  // the gap a block put before that one lands in.
  if (before && (text !== "" || joined?.keepsWords === true)) {
    let first = index;
    let parted = false;
    for (let at = index - 1; at >= 0; at -= 1) {
      const row = preRows[at];
      if (row === undefined) break;
      const source = joinsInto.get(row.id);
      if (source === undefined || !sameContainerRows(row, preRows[index]))
        break;
      if (row.text !== "" || source.keepsLiveContent === true) {
        parted = false;
        first = at;
      } else if (source.source === PENDING_JOIN_SOURCES.JOINS_IN) {
        if (!parted) first = at;
      } else if (source.source === PENDING_JOIN_SOURCES.GOES_WHOLE) {
        parted = true;
      }
    }
    if (first !== index) return [first, 0, 0];
  }
  const afterHost = (at: number): number => {
    let next = at + 1;
    if (inTextBox.size === 0 || inTextBox.has(preRows[at]?.id ?? "")) {
      return next;
    }
    while (next < preRows.length && inTextBox.has(preRows[next]?.id ?? "")) {
      next += 1;
    }
    return next;
  };
  switch (operation.type) {
    case "replaceInBlock":
      return [index, 1, Math.max(0, text.indexOf(String(operation["find"])))];
    case "splitBlock":
      return [index, 1, Number(operation["offset"])];
    case "insertTable":
      return [insertsBefore(operation) ? index : afterHost(index), 0, 0];
    case "mergeBlockWithNext":
      return [index + 1, 0, 0];
    case "insertAfterBlock":
      return [afterHost(index), 0, 0];
    case "setBlockParagraphProperties":
    case "insertBeforeBlock":
      return [index, 0, 0];
    default:
      return [index, 1, 0];
  }
};

const sameContainerRows = (left: Row, right: Row | undefined): right is Row =>
  right !== undefined &&
  `${left.table?.tableIndex}:${left.table?.rowIndex}:${left.table?.cellIndex}` ===
    `${right.table?.tableIndex}:${right.table?.rowIndex}:${right.table?.cellIndex}`;

/**
 * What accepting does with a paragraph of a pending join, as the engine reads
 * it (`pendingJoinParagraphs`): its words, or its empty content, run into the
 * paragraph the join leaves (`joinsIn`); its words are all pending deletion,
 * but words before it run on through it (`runsOn`); or, its words all pending
 * deletion with none running on, it goes whole (`goesWhole`).
 */
export const PENDING_JOIN_SOURCES = {
  JOINS_IN: "joinsIn",
  RUNS_ON: "runsOn",
  GOES_WHOLE: "goesWhole",
} as const;

export type PendingJoinSource =
  (typeof PENDING_JOIN_SOURCES)[keyof typeof PENDING_JOIN_SOURCES];

/**
 * The paragraph a pending join runs into, whether it keeps words, whether it
 * holds words pending deletion, and what accepting does with the joining
 * paragraph.
 */
export type PendingJoinTarget = {
  survivor: string;
  keepsWords: boolean;
  holdsStruckWords: boolean;
  source: PendingJoinSource;
  /** Whether this paragraph holds live non-text content (e.g. page break). */
  keepsLiveContent?: boolean;
};

type PendingJoinTargetsOptions = {
  rows: readonly Row[];
  /** The paragraphs whose mark is pending deletion (`markDeletedIds`). */
  markDeleted: ReadonlySet<string>;
  /** The paragraphs holding words pending deletion (`wordsDeletedIds`). */
  wordsDeleted: ReadonlySet<string>;
  /** Empty paragraphs whose marks are pending deletion (no live non-text content). */
  emptyIds?: ReadonlySet<string>;
};

/**
 * The paragraph each pending join in `rows` runs into: from a paragraph whose
 * mark is pending deletion (`markDeleted`) on past the next ones whose marks
 * go too, to the first one whose mark stays, in the same container. The
 * engine places a block put after any paragraph of the join after that one
 * when it keeps words, and in the gap before it otherwise. A row with no words
 * left is empty unless it holds words pending deletion.
 */
export const pendingJoinTargets = ({
  rows,
  markDeleted,
  wordsDeleted,
  emptyIds,
}: PendingJoinTargetsOptions): Map<string, PendingJoinTarget> => {
  const targets = new Map<string, PendingJoinTarget>();
  let wordsRunOn = false;
  for (const [index, row] of rows.entries()) {
    if (!markDeleted.has(row.id)) {
      wordsRunOn = false;
      continue;
    }
    const previous = rows[index - 1];
    if (previous === undefined || !sameContainerRows(row, previous))
      wordsRunOn = false;
    let source: PendingJoinSource = PENDING_JOIN_SOURCES.JOINS_IN;
    if (row.text === "" && wordsDeleted.has(row.id))
      source = wordsRunOn
        ? PENDING_JOIN_SOURCES.RUNS_ON
        : PENDING_JOIN_SOURCES.GOES_WHOLE;
    const keepsLiveContent =
      row.text === "" &&
      !wordsDeleted.has(row.id) &&
      emptyIds !== undefined &&
      !emptyIds.has(row.id);
    const emptyWithoutLiveRun =
      row.text === "" &&
      !wordsDeleted.has(row.id) &&
      !keepsLiveContent &&
      !wordsRunOn;
    if (row.text !== "" || keepsLiveContent) wordsRunOn = true;
    let at = index + 1;
    let crossedDeletedWords = false;
    while (
      markDeleted.has(rows[at]?.id ?? "") &&
      sameContainerRows(row, rows[at])
    ) {
      const intermediate = rows[at];
      if (
        intermediate !== undefined &&
        intermediate.text === "" &&
        wordsDeleted.has(intermediate.id)
      )
        crossedDeletedWords = true;
      at += 1;
    }
    if (emptyWithoutLiveRun && crossedDeletedWords) continue;
    const survivor = rows[at];
    if (sameContainerRows(row, survivor))
      targets.set(row.id, {
        survivor: survivor.id,
        keepsWords: survivor.text.length > 0,
        holdsStruckWords: wordsDeleted.has(survivor.id),
        source,
        ...(keepsLiveContent ? { keepsLiveContent: true } : {}),
      });
  }
  return targets;
};

/** Whether a paragraph showing `text` keeps words once `operation` edits them. */
const wordsAfter = (operation: AnyOperation, text: string): boolean => {
  const handle = handleOf(operation);
  switch (operation.type) {
    case "replaceBlock":
      return operation["text"] !== "";
    case "replaceInBlock":
      return operation["replace"] !== "" || operation["find"] !== text;
    case "replaceRange":
      return (
        operation["replace"] !== "" ||
        handle === null ||
        handle.endOffset - handle.startOffset < text.length
      );
    default:
      return text !== "";
  }
};

type SequentialGroupsOptions = {
  applied: readonly AnyOperation[];
  /** The rows the batch's outcome is read against (accepted, for tracked changes). */
  preRows: readonly Row[];
  /**
   * The live rows the operations name, when `preRows` are not those. A
   * column edit may anchor in a cell of a row pending deletion, which only
   * the live table still has; column edits order among themselves, so they
   * all take live coordinates.
   */
  liveRows?: readonly Row[];
  mode: Mode;
  /** The paragraph each pending join runs into (`pendingJoinTargets`). */
  joinsInto?: ReadonlyMap<string, PendingJoinTarget>;
  /** Blank paragraphs of `preRows` accepting removes whole (`blanksGoingWhole`). */
  goWhole?: ReadonlySet<string>;
  /** Paragraphs whose live marks are pending insertion. */
  markInserted?: ReadonlySet<string>;
  /** Where a block put after an anchor `preRows` lack lands (`LandsAfter`). */
  landsAfter?: LandsAfter;
  /** Paragraph IDs inside text boxes, so insertions after a host skip them (#4470). */
  inTextBox?: ReadonlySet<string>;
};

export const sequentialGroups = ({
  applied,
  preRows,
  liveRows = preRows,
  mode,
  joinsInto = new Map(),
  goWhole = new Set(),
  markInserted = new Set(),
  landsAfter,
  inTextBox = new Set(),
}: SequentialGroupsOptions): AnyOperation[][] => {
  // An insertion before an empty join receiver can receive the join before
  // a later insertion after its source runs. Replay both at that cut. With
  // no earlier insertion there, the after-source operation still lands
  // after the receiver and shares the gap with insertions named from there.
  const insertedBefore = new Set<string>();
  const retargeted = new Map<string, number>();
  for (const operation of applied) {
    const id = blockIdOf(operation);
    if (operation.type === "insertBeforeBlock") insertedBefore.add(id);
    if (operation.type !== "insertAfterBlock") continue;
    const join = joinsInto.get(id);
    if (join?.keepsWords !== false || !insertedBefore.has(join.survivor))
      continue;
    const source = preRows.find((row) => row.id === id);
    if (!source?.text) continue;
    const receiver = preRows.findIndex((row) => row.id === join.survivor);
    if (receiver >= 0) retargeted.set(operation.id, receiver);
  }
  // A block put beside a join source with no words left, and none between it
  // and the empty receiver, lands in the gap before that receiver too, the
  // one a block put before the receiver lands in: one gap, in batch order,
  // whichever the batch names first.
  const putBeforeReceiver = new Set(
    applied.filter(({ type }) => type === "insertBeforeBlock").map(blockIdOf),
  );
  for (const operation of applied) {
    if (!INSERTIONS.has(operation.type)) continue;
    const id = blockIdOf(operation);
    const join = joinsInto.get(id);
    if (join?.keepsWords !== false || !putBeforeReceiver.has(join.survivor))
      continue;
    const from = liveRows.findIndex((row) => row.id === id);
    const to = liveRows.findIndex((row) => row.id === join.survivor);
    if (from < 0 || to < 0) continue;
    // One put beside the table its cell stands in lands outside the cell.
    if (liveRows[from]?.table !== undefined && goesBesideTable(operation))
      continue;
    if (liveRows.slice(from, to).some(({ text }) => text !== "")) continue;
    const receiver = preRows.findIndex((row) => row.id === join.survivor);
    if (receiver >= 0) retargeted.set(operation.id, receiver);
  }
  /** Insertions put after a join source whose join an earlier block ends. */
  const besideSource = new Map<string, [number, number, number]>();
  const place = (operation: AnyOperation): [number, number, number] => {
    const source = besideSource.get(operation.id);
    if (source !== undefined) return source;
    const receiver = retargeted.get(operation.id);
    return receiver === undefined
      ? placement(
          operation,
          preRows,
          joinsInto,
          liveRows,
          landsAfter,
          inTextBox,
        )
      : [receiver, 1, AFTER_EVERY_OFFSET];
  };
  // A paragraph put after a join source with words lands after the join
  // when the paragraph it leaves keeps none. A block an earlier operation put
  // between the two ends the join there, so it lands right after the source,
  // as one at a time (`joinAsTheBatchRuns`).
  for (const [index, operation] of applied.entries()) {
    if (operation.type !== "insertAfterBlock") continue;
    const id = blockIdOf(operation);
    const join = joinsInto.get(id);
    const from = preRows.findIndex((row) => row.id === id);
    const to = preRows.findIndex((row) => row.id === join?.survivor);
    if (join === undefined || from < 0 || to < 0 || !preRows[from]?.text)
      continue;
    if (place(operation)[0] !== to + 1) continue;
    const endings = applied.slice(0, index).filter((earlier) => {
      if (!INSERTIONS.has(earlier.type)) return false;
      const [gap] = place(earlier);
      return gap > from && gap <= to;
    });
    if (endings.length === 0) continue;
    // One put before the paragraph after the source shares the gap.
    const beside = endings.find(
      (ending) =>
        insertsBefore(ending) && blockIdOf(ending) === preRows[from + 1]?.id,
    );
    besideSource.set(
      operation.id,
      beside === undefined ? [from + 1, 0, 0] : place(beside),
    );
  }
  /**
   * Where the gap at `at` starts: before the blank paragraphs right before
   * it that accepting removes whole.
   */
  const gapStart = (at: number): number => {
    let start = at;
    while (start > 0 && goWhole.has(preRows[start - 1]?.id ?? "")) start -= 1;
    return start;
  };
  /**
   * The gap an insertion lands in, which decides the run it replays in. The
   * two sides of blank paragraphs accepting removes whole are one gap: a
   * block put before the paragraph after them lands before them, beside one
   * put after the paragraph before them, in the order the batch names them.
   * One put right after such a blank paragraph runs with them too: one at a
   * time ahead of a block put before the paragraphs after it, it would stop
   * that block's walk back across the blanks.
   */
  const insertionGapKey = (operation: AnyOperation): number => {
    const [block, inside, offset] = place(operation);
    if (inside !== 0)
      return block * 1_000_000_000 + inside * 100_000_000 + offset;
    const id = blockIdOf(operation);
    const named = preRows.findIndex((row) => row.id === id);
    const from =
      goWhole.has(id) && !insertsBefore(operation) && block === named + 1
        ? named
        : block;
    return gapStart(from) * 1_000_000_000 + offset;
  };
  const indexed = applied.map((operation, index) => ({ operation, index }));
  const deletionOf = new Map(
    applied.flatMap((operation) =>
      operation.type === "deleteBlock"
        ? [[blockIdOf(operation), operation] as const]
        : [],
    ),
  );
  const containers = new Map<string, Row[]>();
  for (const row of preRows) {
    const key = row.table
      ? `${row.table.tableIndex}:${row.table.rowIndex}:${row.table.cellIndex}`
      : "story";
    const rows = containers.get(key) ?? [];
    rows.push(row);
    containers.set(key, rows);
  }
  /**
   * The paragraph that settles a deleted container-final paragraph, as the
   * engine reads it (`finalBreakCarrier`): the paragraphs before it in its
   * container, up to a table (rows of another container, `preRows` being in
   * document order) or the container's start.
   */
  const breakCandidatesOf = (last: Row): FinalBreakCandidate<Row>[] => {
    const before: FinalBreakCandidate<Row>[] = [];
    for (let at = preRows.indexOf(last) - 1; at >= 0; at -= 1) {
      const row = preRows.at(at);
      if (!sameContainerRows(last, row)) break;
      if (mode !== "direct" && !deletionOf.has(row.id) && goWhole.has(row.id))
        continue;
      before.push({ paragraph: row, deleted: deletionOf.has(row.id) });
    }
    return before;
  };
  const breakCarrierOf = (last: Row): FinalBreakCarrier<Row> =>
    finalBreakCarrier(breakCandidatesOf(last));
  /**
   * Whether the batch places a block in the gap before a deleted final
   * paragraph's run: the paragraph and the ones before it in its container the
   * batch deletes too. Whether the paragraph goes or stays emptied is read
   * from what precedes it once the batch is finished, in every mode, so its
   * deletion is replayed after such a block lands.
   */
  const placesBeforeRun = (last: Row): boolean => {
    const lastAt = preRows.indexOf(last);
    let start = lastAt;
    while (start > 0) {
      const row = preRows.at(start - 1);
      if (
        !sameContainerRows(last, row) ||
        !(deletionOf.has(row.id) || (mode !== "direct" && goWhole.has(row.id)))
      )
        break;
      start -= 1;
    }
    return applied.some((operation) => {
      if (!INSERTIONS.has(operation.type)) return false;
      const anchor = preRows.find((row) => row.id === blockIdOf(operation));
      if (anchor === undefined) return false;
      const [index] = place(operation);
      if (index < start || index > lastAt) return false;
      // A paragraph placed beside a cell goes outside the table, into the
      // container the table stands in.
      return anchor.table !== undefined && last.table === undefined
        ? operation.type !== "insertTable"
        : sameContainerRows(last, anchor);
    });
  };
  // The tables the batch removes whole, deleting them or every row, and the
  // operation deleting each table whole.
  const deletedTables = new Set<number>();
  const wholeTableRemovals = new Map<number, string>();
  // A cell identifies a table or row. Its opening boundary, not the cell,
  // orders a removal against edits inside it in a back-to-front batch.
  const tableRegions = new Map<string, { first: number; members: string[] }>();
  const tableRemovals = applied.filter(
    ({ type }) => type === "deleteTable" || type === "deleteTableRow",
  );
  if (tableRemovals.length > 0) {
    const originalBlocks = preRows.map(({ id, table }) => ({
      id,
      ...(table !== undefined && { table: { ...table, paragraphIndex: 0 } }),
    }));
    const removedRowBlocks = new Set<string>();
    const tablesWithRowRemovals = new Set<number>();
    for (const operation of tableRemovals) {
      const blockId = blockIdOf(operation);
      const table = preRows.find(({ id }) => id === blockId)?.table;
      if (table === undefined) continue;
      const removed = getFolioDocumentOperationRemovedBlockIds(originalBlocks, {
        id: operation.id,
        type:
          operation.type === "deleteTable" ? "deleteTable" : "deleteTableRow",
        blockId,
      });
      const first = preRows.findIndex(({ id }) => removed.has(id));
      if (first >= 0)
        tableRegions.set(operation.id, { first, members: [...removed] });
      const outer = table.outerTableIndex ?? table.tableIndex;
      if (table.tableIndex !== outer) continue;
      if (operation.type === "deleteTable") {
        deletedTables.add(outer);
        wholeTableRemovals.set(outer, operation.id);
        continue;
      }
      tablesWithRowRemovals.add(outer);
      for (const id of removed) removedRowBlocks.add(id);
    }
    // A nested table does not determine whether its enclosing table survives.
    for (const { id, table } of preRows) {
      if (table === undefined || removedRowBlocks.has(id)) continue;
      const outer = table.outerTableIndex ?? table.tableIndex;
      if (table.tableIndex === outer) tablesWithRowRemovals.delete(outer);
    }
    for (const table of tablesWithRowRemovals) deletedTables.add(table);
  }
  const appendedAfter = (id: string) =>
    applied.some(
      (operation) =>
        blockIdOf(operation) === id &&
        (operation.type === "insertAfterBlock" ||
          (operation.type === "insertTable" && !insertsBefore(operation))),
    );
  const retiringFinals = new Set<string>();
  const mergesBeforeRetirement = new Set<string>();
  const noFollowingWords = new Set<string>();
  const finalBlocks = new Set<string>();
  const uncarriedFinals = new Set<string>();
  const closingRuns = new Map<string, AnyOperation>();
  /** A late final deletion's block, mapped to its run's first paragraph, deleted after it. */
  const runStartAfter = new Map<string, string>();
  // A suggestion reads the live rows, where a paragraph pending deletion is a
  // blank block: the block before such blocks ends its container as the batch
  // sees it.
  const finalBeforeBlanks = new Set<string>();
  for (const [container, rows] of containers) {
    const final = rows.at(-1);
    if (
      final === undefined ||
      (container === "story" && final !== preRows.at(-1))
    )
      continue;
    finalBlocks.add(final.id);
    const beforeBlanks = rows.findLast(({ text }) => text.length > 0);
    if (mode === "suggested" && beforeBlanks) {
      finalBeforeBlanks.add(beforeBlanks.id);
    }
    // The last paragraph with words can already join into the blank closing
    // paragraph left by an earlier deletion. Replaying a deletion of that
    // last text first would assign a property change to the preceding mark
    // before its own deletion gets to run.
    const closesPendingJoin =
      mode !== "direct" &&
      beforeBlanks !== undefined &&
      !deletionOf.has(final.id) &&
      joinsInto.get(beforeBlanks.id)?.survivor === final.id;
    const last = closesPendingJoin ? beforeBlanks : final;
    const appended = applied.some(
      (operation) =>
        operation.type === "insertAfterBlock" &&
        blockIdOf(operation) === last.id,
    );
    if (appended || !deletionOf.has(last.id)) continue;
    const candidates = breakCandidatesOf(last);
    const carrier = finalBreakCarrier(candidates);
    if (carrier.type !== "kept") uncarriedFinals.add(last.id);
    // A sole paragraph with one inserted before it is deleted first, and the
    // insertion takes its place. A paragraph that ends a deleted run stays until
    // the run is gone. Applied directly only such a replacement waits, since
    // nothing before it holds a break to retire.
    const replaced = applied.some(
      (operation) =>
        operation.type === "insertBeforeBlock" &&
        blockIdOf(operation) === last.id,
    );
    const lastAt = preRows.indexOf(last);
    const endsARun =
      lastAt > 0 && sameContainerRows(last, preRows.at(lastAt - 1));
    // Applied directly, a paragraph after tables the batch removes joins the
    // paragraph before them once they are gone, as accepting the tracked
    // deletion leaves it.
    const pastRemovedTables = (): boolean => {
      if (last.table !== undefined) return false;
      for (let at = lastAt - 1; at >= 0; at -= 1) {
        const table = preRows[at]?.table;
        if (table === undefined) return at < lastAt - 1;
        if (!deletedTables.has(table.outerTableIndex ?? table.tableIndex))
          return false;
      }
      return false;
    };
    const runsLate =
      mode === "tracked-changes"
        ? !replaced || endsARun
        : mode === "direct" &&
          ((carrier.type !== "kept" && replaced && endsARun) ||
            (!replaced && pastRemovedTables()));
    const placesInRun = placesBeforeRun(last);
    // With a kept carrier, a closing suggestion and a tracked deletion at a
    // pending join into the closing blank run after the earlier deletions.
    // Running either first can give the closing paragraph a property change
    // that the preceding deletions cannot consume.
    // Before the physical closing paragraph, a pending inserted mark needs
    // the original order: deleting it first leaves a pending mark that the
    // independent closing suggestion cannot consume. The earlier pending
    // join into a blank closing paragraph already has its own receiver.
    const previous = candidates.at(0)?.paragraph;
    if (
      (mode === "suggested" || closesPendingJoin) &&
      carrier.type === "kept" &&
      !placesInRun &&
      previous !== undefined &&
      (closesPendingJoin || !markInserted.has(previous.id))
    ) {
      const carrierAt = candidates.findIndex(
        ({ paragraph }) => paragraph === carrier.paragraph,
      );
      if (carrierAt > 0) {
        const firstDeleted = candidates.at(carrierAt - 1);
        const deletion =
          firstDeleted && deletionOf.get(firstDeleted.paragraph.id);
        if (deletion !== undefined) closingRuns.set(last.id, deletion);
      }
    }
    if (!runsLate && !placesInRun) continue;
    retiringFinals.add(last.id);
    // Retiring a tracked final break and merging its carrier address the
    // same mark. On a tie the later request runs first, before retirement
    // can attach its own pending property change to the join.
    if (
      mode === "tracked-changes" &&
      !replaced &&
      carrier.type === "kept" &&
      carrier.paragraph === preRows.at(lastAt - 1)
    ) {
      const deletion = deletionOf.get(last.id);
      if (deletion !== undefined)
        for (const operation of applied.slice(applied.indexOf(deletion) + 1))
          if (
            operation.type === "mergeBlockWithNext" &&
            blockIdOf(operation) === carrier.paragraph.id
          ) {
            mergesBeforeRetirement.add(operation.id);
            if (!placesInRun && !appendedAfter(last.id))
              noFollowingWords.add(operation.id);
          }
    }
    // A run the batch deletes back to its container's start or a table
    // collapses into its first paragraph. Run late, the final paragraph's
    // deletion has to find that paragraph still standing to take its
    // properties, so the first paragraph's own deletion follows it. A block
    // the batch places in the run's gap takes the break instead.
    if (carrier.type === "runStart" && !placesInRun) {
      runStartAfter.set(last.id, carrier.paragraph.id);
    }
  }
  const isColumnEdit = (operation: AnyOperation): boolean =>
    operation.type === "insertTableColumn" ||
    operation.type === "deleteTableColumn";
  const deletedSplitTargets = new Set(
    applied
      .filter(
        (operation) =>
          mode === "tracked-changes" &&
          operation.type === "deleteBlock" &&
          applied.some(
            (candidate) =>
              candidate.type === "insertTable" &&
              candidate["position"] !== "before" &&
              blockIdOf(candidate) === blockIdOf(operation),
          ),
      )
      .map(blockIdOf),
  );
  const columnLocation = (operation: AnyOperation): [number, number] => {
    const targetId = blockIdOf(operation);
    const target = liveRows.find((row) => row.id === targetId);
    if (!target?.table)
      throw new Error(
        `Applied ${operation.type} anchor ${targetId} has no source table.`,
      );
    const sourceColumn = target.table.gridColumnIndex;
    const column =
      operation.type === "insertTableColumn" &&
      operation["position"] !== "before"
        ? sourceColumn + target.table.columnSpan
        : sourceColumn;
    return [target.table.tableIndex, column];
  };
  const carrierDeletions = new Map<string, number>();
  for (const operation of applied) {
    if (mode !== "direct" || operation.type !== "deleteBlock") continue;
    const id = blockIdOf(operation);
    if (closingRuns.has(id) || !finalBlocks.has(id) || appendedAfter(id))
      continue;
    const prepended = applied.some(
      (candidate) =>
        candidate.type === "insertBeforeBlock" && blockIdOf(candidate) === id,
    );
    if (prepended) continue;
    const row = preRows.find((candidate) => candidate.id === id);
    if (row === undefined) continue;
    const carrier = breakCarrierOf(row);
    if (carrier.type !== "kept") continue;
    const carrierIndex = preRows.findIndex(
      (candidate) => candidate.id === carrier.paragraph.id,
    );
    if (carrierIndex >= 0) carrierDeletions.set(operation.id, carrierIndex);
  }
  const ordered = orderBatchOperations(
    indexed.filter(({ operation }) => !ANNOTATION_KIND_OF.has(operation.type)),
    ({ operation, index }): BatchOrderAddress => {
      if (isColumnEdit(operation)) {
        const [tablePosition, columnIndex] = columnLocation(operation);
        return {
          type: "column",
          tablePosition,
          columnIndex,
          insertion: operation.type === "insertTableColumn",
          inputIndex: index,
        };
      }
      const closesRun =
        operation.type === "deleteBlock"
          ? closingRuns.get(blockIdOf(operation))
          : undefined;
      const directCarrierDeletion = carrierDeletions.get(operation.id);
      const [placedBlock, placedInside, placedOffset] = place(
        closesRun ?? operation,
      );
      // Physical gap placement groups `insertAfterBlock(i)` with
      // `insertBeforeBlock(i + 1)` in `insertionGapKey`, but core executes
      // `insertAfterBlock(i)` at paragraph `i`'s text end (equal to `i`'s
      // start when `i` is empty, otherwise strictly before paragraph `i + 1`'s
      // start where `setBlockParagraphProperties(i + 1)` executes). Separating
      // execution order from physical gap grouping keeps a property write on
      // `i + 1` ahead of the gap's insertion run without disturbing pending
      // joins (#4479). Similarly, a direct final deletion retiring onto a kept
      // carrier executes at the carrier's start (#4468).
      const afterBlockAtGap =
        closesRun === undefined &&
        operation.type === "insertAfterBlock" &&
        placedInside === 0 &&
        placedOffset === 0 &&
        placedBlock > 0 &&
        !joinsInto.has(blockIdOf(operation));
      let block = placedBlock;
      let inside = placedInside;
      let offset = placedOffset;
      const region = tableRegions.get(operation.id);
      if (region) {
        // Keep the table, row and first paragraph starts distinct even when
        // all three are represented by the same first pre-state block.
        block = region.first;
        inside = operation.type === "deleteTable" ? -2 : -1;
        offset = 0;
      } else if (directCarrierDeletion !== undefined) {
        block = directCarrierDeletion;
        inside = 0;
        offset = 0;
      } else if (afterBlockAtGap) {
        block = placedBlock - 1;
        inside = 1;
        offset = AFTER_EVERY_OFFSET;
      }
      const hasDeletedSplit = deletedSplitTargets.has(blockIdOf(operation));
      const position =
        hasDeletedSplit && operation.type === "deleteBlock"
          ? (block + 1) * 1_000_000_000
          : block * 1_000_000_000 + inside * 100_000_000 + offset;
      const rank = contentRank(operation, { hasDeletedSplit });
      const deferCarrierDeletion = directCarrierDeletion !== undefined;
      return {
        type: "content",
        position,
        rank:
          closesRun === undefined && !deferCarrierDeletion ? rank : rank + 1,
        inputIndex: index,
      };
    },
  );
  const rest = ordered.filter(({ operation }) => !isColumnEdit(operation));
  const columns = ordered.filter(({ operation }) => isColumnEdit(operation));
  const inputOrder = new Map(applied.map(({ id }, index) => [id, index]));
  const groups = groupInsertionRuns(
    rest.map(({ operation }) => operation),
    (operation) =>
      INSERTIONS.has(operation.type) ? insertionGapKey(operation) : null,
    // A final break retires at the carrier's start. It places nothing
    // between a table there and a paragraph after the preceding block.
    (operation) =>
      operation.type === "setBlockParagraphProperties" ||
      carrierDeletions.has(operation.id),
  ).map((group) =>
    group.toSorted(
      (left, right) =>
        (inputOrder.get(left.id) ?? Number.MAX_SAFE_INTEGER) -
        (inputOrder.get(right.id) ?? Number.MAX_SAFE_INTEGER),
    ),
  );
  // A block put before a paragraph copies its properties, and the batch runs
  // an edit of them at the same position. The run the block is part of can
  // start ahead of both, so an edit listed after every such block, which the
  // batch runs first, goes ahead of the run. A block put after a join receiver
  // whose words are all struck copies it from past those words, so it stays
  // ahead of the edit.
  const struckReceivers = new Set(
    [...joinsInto.values()].flatMap(
      ({ survivor, keepsWords, holdsStruckWords }) =>
        !keepsWords && holdsStruckWords ? [survivor] : [],
    ),
  );
  for (const edit of applied) {
    if (edit.type !== "setBlockParagraphProperties") continue;
    const id = blockIdOf(edit);
    const copies = (operation: AnyOperation) =>
      operation.type === "insertBeforeBlock" && blockIdOf(operation) === id;
    const run = groups.findIndex((group) => group.some(copies));
    const own = groups.findIndex((group) => group.includes(edit));
    const listedLast = applied
      .slice(applied.indexOf(edit))
      .every((operation) => !copies(operation));
    if (run < 0 || own < run || !listedLast) continue;
    const between = groups.splice(run, own - run + 1);
    const goesAhead = (group: readonly AnyOperation[]) =>
      group.includes(edit) ||
      (struckReceivers.has(id) &&
        group.some(
          (operation) =>
            operation.type === "insertAfterBlock" &&
            blockIdOf(operation) === id,
        ));
    groups.splice(
      run,
      0,
      ...between.filter(goesAhead),
      ...between.filter((group) => !goesAhead(group)),
    );
  }
  // A deletion removes or retires its block, so an insertion before it can
  // only be stated one at a time while the block still stands. The batch
  // keeps that gap, so the oracle runs the whole run ahead of the deletion.
  // A container's final paragraph differs. With no surviving paragraph to
  // retire its mark onto, a paragraph inserted first would carry the break,
  // or take the deleted paragraph's place directly, and the batch deletes
  // first. In a suggestion the batch hands the break to a paragraph inserted
  // into the gap before it, whichever side of the gap the insertion is stated
  // from.
  const joinSurvivors = new Map(
    [...joinsInto.values()].map(({ survivor, keepsWords }) => [
      survivor,
      keepsWords,
    ]),
  );
  // A paragraph going whole leaves nothing joined to the one after it, whose
  // own merge then runs before an insertion copies its properties.
  const joinReceivers = new Set(
    [...joinsInto.values()].flatMap(({ survivor, source }) =>
      source === PENDING_JOIN_SOURCES.GOES_WHOLE ? [] : [survivor],
    ),
  );
  const gapDeletion = (operation: AnyOperation): string | undefined => {
    const id = blockIdOf(operation);
    if (operation.type === "insertBeforeBlock") {
      const retires = mode !== "suggested" && uncarriedFinals.has(id);
      return deletionOf.has(id) && !retires ? id : undefined;
    }
    if (operation.type !== "insertAfterBlock" || mode === "direct") {
      return undefined;
    }
    const index = preRows.findIndex((row) => row.id === id);
    let at = index + 1;
    while (
      mode === "suggested" &&
      at < preRows.length &&
      goWhole.has(preRows[at]?.id ?? "")
    )
      at += 1;
    const next = preRows.at(at);
    return next !== undefined &&
      deletionOf.has(next.id) &&
      (finalBlocks.has(next.id) || finalBeforeBlanks.has(next.id)) &&
      sameContainerRows(next, preRows.at(index))
      ? next.id
      : undefined;
  };
  for (const { operation } of rest) {
    const deletedId = gapDeletion(operation);
    if (deletedId === undefined) continue;
    const from = groups.findIndex((group) => group.includes(operation));
    const target = groups.findIndex(
      (group) =>
        group.length === 1 &&
        group[0]?.type === "deleteBlock" &&
        blockIdOf(group[0]) === deletedId,
    );
    // The deletion moves, not the run: what else is at the gap keeps its place
    // beside the run, in the order the batch runs them.
    const deletion = groups[target];
    if (deletion === undefined) continue;
    const closing = deletion.at(0);
    if (
      mode === "suggested" &&
      operation.type === "insertAfterBlock" &&
      finalBlocks.has(deletedId) &&
      !joinSurvivors.has(blockIdOf(operation)) &&
      closing !== undefined &&
      applied.indexOf(closing) < applied.indexOf(operation)
    ) {
      // Its break is already retired when the later suggestion lands.
      retiringFinals.delete(deletedId);
      if (target > from) {
        groups.splice(target, 1);
        groups.splice(from, 0, deletion);
      }
      continue;
    }
    if (target >= 0 && target < from) {
      groups.splice(target, 1);
      groups.splice(from, 0, deletion);
    }
  }
  // The shared batch order: a run addressing a block goes before the run that
  // deletes or merges it away, as the engine executes the batch.
  const joinedWordsAddress = (id: string) => `joined-words:${id}`;
  // A tracked deletion moves where the words running into its paragraph
  // join. A merge that addressed those words runs first, unless requested
  // after the deletion from its blank immediate predecessor with a separator
  // for the later join. A split of them runs first too: its first half takes
  // the properties of the paragraph they join as the batch reads it.
  const joinedSourcesTakenBy = (deletion: AnyOperation): string[] => {
    if (mode !== "tracked-changes") return [];
    const id = blockIdOf(deletion);
    const at = preRows.findIndex((row) => row.id === id);
    const previous = at > 0 ? preRows.at(at - 1) : undefined;
    const deletionIndex = inputOrder.get(deletion.id);
    return [...joinsInto].flatMap(([source, { survivor, source: kind }]) => {
      if (survivor !== id) return [];
      const mergeAfterDeletion =
        kind === PENDING_JOIN_SOURCES.GOES_WHOLE &&
        source === previous?.id &&
        deletionIndex !== undefined &&
        applied.some(
          (candidate, index) =>
            index > deletionIndex &&
            candidate.type === "mergeBlockWithNext" &&
            blockIdOf(candidate) === source &&
            typeof candidate["separator"] === "string" &&
            candidate["separator"] !== "",
        );
      return mergeAfterDeletion ? [] : [joinedWordsAddress(source)];
    });
  };
  const readAddress = (id: string) => `paragraph-read:${id}`;
  const removedBy = (operation: AnyOperation): string[] => {
    const id = blockIdOf(operation);
    if (operation.type === "deleteBlock") {
      const row = preRows.find((candidate) => candidate.id === id);
      const endsContainer = finalBlocks.has(id) && !appendedAfter(id);
      const carrier = row === undefined ? undefined : breakCarrierOf(row);
      const removes =
        row === undefined ||
        deletionRemovesBlock({
          endsContainer,
          carrier: carrier?.type ?? "none",
        });
      // When a direct final deletion retires its break onto a kept carrier,
      // core joins backward from before it (`plan.address.position < plan.block`)
      // and retires the carrier's paragraph mark, so a property edit on the
      // carrier runs before the deletion (#4468).
      const prepended = applied.some(
        (candidate) =>
          candidate.type === "insertBeforeBlock" && blockIdOf(candidate) === id,
      );
      const takesCarrierMark =
        mode === "direct" &&
        endsContainer &&
        !prepended &&
        carrier?.type === "kept";
      return [
        ...(removes ? [id] : []),
        ...(takesCarrierMark ? [readAddress(carrier.paragraph.id)] : []),
        ...joinedSourcesTakenBy(operation),
      ];
    }
    if (operation.type === "deleteTableRow" || operation.type === "deleteTable")
      return tableRegions.get(operation.id)?.members ?? [id];
    if (operation.type !== "mergeBlockWithNext") return [];
    const index = preRows.findIndex((row) => row.id === id);
    const row = preRows.at(index);
    const next = preRows.at(index + 1);
    if (row === undefined || !sameContainerRows(row, next)) return [];
    // Applied directly, the join retires one paragraph's id and rewrites the
    // other; tracked, both stay until the merge is accepted.
    return mode === "direct" ? [row.id, next.id] : [next.id];
  };
  // A paragraph inserted before one a direct merge joins away goes into the
  // gap the join keeps, after the join, as the engine runs it. Beside a
  // pending join it reads where that join ends first (`joinEndReadBy`).
  const inPendingJoin = new Set(
    [...joinsInto].flatMap(([source, { survivor }]) => [source, survivor]),
  );
  const directlyJoinedAway = new Set(
    mode === "direct"
      ? applied
          .filter(({ type }) => type === "mergeBlockWithNext")
          .map(blockIdOf)
          .filter((id) => !inPendingJoin.has(id))
      : [],
  );
  // An insertion requested before one that retargets a pending join still
  // reads the original join. Keep that dependency apart from reads of the
  // paragraph's own identity, and replay later requests after retargeting.
  const retargetedMarks = new Map<string, { mark: string; survivor: string }>();
  const firstRetarget = new Map<string, number>();
  const markAddress = (id: string) => `paragraph-mark:${id}`;
  for (const { operation, index } of indexed) {
    if (operation.type !== "insertAfterBlock") continue;
    const id = blockIdOf(operation);
    const join = joinsInto.get(id);
    const source = preRows.findIndex((row) => row.id === id);
    // The accepted pre-state can see only the join's destination. Its gap
    // still marks the insertion between the live source and destination.
    const nextGap =
      source >= 0
        ? source + 1
        : preRows.findIndex((row) => row.id === join?.survivor);
    if (
      join?.keepsWords !== true ||
      !liveRows.find((row) => row.id === id)?.text ||
      nextGap < 0 ||
      place(operation)[0] !== nextGap
    )
      continue;
    const mark = markAddress(id);
    retargetedMarks.set(operation.id, { mark, survivor: join.survivor });
    if (!firstRetarget.has(mark)) firstRetarget.set(mark, index);
  }
  const joinsReadBy = (operation: AnyOperation): string[] => {
    if (!INSERTIONS.has(operation.type) || !insertsBefore(operation)) return [];
    const named = preRows.findIndex(({ id }) => id === blockIdOf(operation));
    const [gap, inside] = place(operation);
    if (inside !== 0 || gap < 0 || gap > named) return [];
    const index = inputOrder.get(operation.id);
    if (index === undefined)
      throw new Error("An applied operation has no input position.");
    // Read each mark up to the join's receiver only until an earlier
    // insertion retargets it. Later insertions copy the new receiver.
    const survivor = joinsInto.get(blockIdOf(operation))?.survivor;
    const end = preRows.findIndex(({ id }) => id === survivor);
    const read = preRows.slice(gap, Math.max(end, named + 1));
    return read.flatMap(({ id }) => {
      const mark = markAddress(id);
      const retarget = firstRetarget.get(mark);
      return retarget !== undefined && index < retarget ? [mark] : [];
    });
  };
  // A block put beside a paragraph of a pending join reads where that join
  // ends: whether its last paragraph keeps words decides the gap, and that
  // paragraph's properties are the ones the block copies. Except for an earlier
  // replacement restoring words, changes replay after the block. Deleting
  // or joining the end replays after blocks anchored to earlier paragraphs.
  const joinEndAddress = (id: string) => `join-end:${id}`;
  const joinEndWordsAddress = (id: string) => `join-end-words:${id}`;
  const joinTakenAddress = (id: string) => `join-taken:${id}`;
  // Restoring words to an empty join receiver moves the gap. A block
  // requested later reads the restored receiver, so replay the replacement
  // first even when the insertion sorts later in document order.
  const restoredBy = new Map<string, string>();
  const readsRestored = new Map<string, string>();
  const propertyMergedBlocks = new Set<string>();
  for (const operation of applied) {
    const id = blockIdOf(operation);
    if (
      operation.type === "mergeBlockWithNext" &&
      "mergedParagraphProperties" in operation &&
      operation["mergedParagraphProperties"] !== undefined
    )
      propertyMergedBlocks.add(id);
    if (
      operation.type === "replaceBlock" &&
      joinSurvivors.get(id) === false &&
      wordsAfter(operation, "")
    )
      restoredBy.set(id, operation.id);
    if (!INSERTIONS.has(operation.type)) continue;
    const replacement = restoredBy.get(joinsInto.get(id)?.survivor ?? id);
    if (replacement !== undefined) readsRestored.set(operation.id, replacement);
  }
  const restoreAddress = (id: string) => `restored-words:${id}`;
  const joinEndReadBy = (operation: AnyOperation): string[] => {
    if (!INSERTIONS.has(operation.type)) return [];
    const restored = readsRestored.has(operation.id);
    const id = blockIdOf(operation);
    const join = joinsInto.get(id);
    if (join === undefined)
      return !restored &&
        joinReceivers.has(id) &&
        !(
          operation.type === "insertBeforeBlock" && propertyMergedBlocks.has(id)
        )
        ? [joinEndWordsAddress(id)]
        : [];
    const { survivor, keepsWords } = join;
    // A suggestion before a join still addresses its source after an
    // earlier deletion moved the receiver.
    const deletion = deletionOf.get(survivor);
    if (
      mode === "suggested" &&
      operation.type === "insertBeforeBlock" &&
      markInserted.has(survivor) &&
      deletion !== undefined &&
      applied.indexOf(deletion) < applied.indexOf(operation)
    )
      return [];
    // Put after a source with no words, one lands right after it only while
    // the join still ends in an empty paragraph. A block put before that
    // paragraph takes the join, and its words end it from then on.
    const landsAtSource =
      operation.type === "insertAfterBlock" &&
      !keepsWords &&
      preRows.find((row) => row.id === id)?.text === "" &&
      !besideSource.has(operation.id) &&
      !retargeted.has(operation.id);
    const taken = landsAtSource ? [joinTakenAddress(survivor)] : [];
    // A table copies no paragraph's properties, and a last paragraph with
    // words leaves the gap where it is when it goes.
    const copiesProperties =
      operation.type === "insertBeforeBlock" ||
      operation.type === "insertAfterBlock";
    if (restored) return [joinEndAddress(survivor), ...taken];
    return copiesProperties || !keepsWords
      ? [joinEndAddress(survivor), joinEndWordsAddress(survivor), ...taken]
      : [joinEndWordsAddress(survivor)];
  };
  const joinEndChangedBy = (operation: AnyOperation): string[] => {
    const id = blockIdOf(operation);
    const keepsWords = joinSurvivors.get(id);
    if (keepsWords === undefined) return [];
    if (operation.type === "insertBeforeBlock" && !keepsWords)
      return [joinTakenAddress(id)];
    if (operation.type === "mergeBlockWithNext")
      return [joinEndAddress(id), joinEndWordsAddress(id)];
    if (operation.type === "deleteBlock") return [joinEndAddress(id)];
    const text = preRows.find((row) => row.id === id)?.text ?? "";
    return wordsAfter(operation, text) === keepsWords
      ? []
      : [joinEndWordsAddress(id)];
  };
  // A paragraph left between two tables loses its words but keeps its mark.
  // A bordering table placed by the batch has to land before that decision
  // on replay, including one addressed from the neighboring paragraph.
  const beforeParagraphDeletion = new Map<string, string[]>();
  const requireBeforeDeletion = (operationId: string, blockId: string) => {
    const blocks = beforeParagraphDeletion.get(operationId) ?? [];
    blocks.push(blockId);
    beforeParagraphDeletion.set(operationId, blocks);
  };
  // The batch gives an explicitly deleted join source its own deletion.
  // Delete its words first so the survivor's singleton cannot take them.
  if (mode === "tracked-changes") {
    for (const operation of applied) {
      if (operation.type !== "mergeBlockWithNext") continue;
      if (goWhole.has(blockIdOf(operation))) continue;
      const index = preRows.findIndex((row) => row.id === blockIdOf(operation));
      if (index < 0) continue;
      const next = preRows.at(index + 1);
      if (
        next !== undefined &&
        deletedSplitTargets.has(next.id) &&
        sameContainerRows(next, preRows.at(index))
      )
        requireBeforeDeletion(operation.id, next.id);
    }
    for (const [source, { survivor }] of joinsInto) {
      const deletion = deletionOf.get(source);
      if (deletion !== undefined && deletionOf.has(survivor))
        requireBeforeDeletion(deletion.id, survivor);
    }
    // The insertion receives the source's pending join before the former
    // destination is deleted; that deletion then takes only its own words.
    for (const [operationId, { survivor }] of retargetedMarks) {
      if (deletionOf.has(survivor))
        requireBeforeDeletion(operationId, survivor);
    }
  }
  if (mode !== "suggested" && deletionOf.size > 0) {
    const byGap = new Map<number, AnyOperation[]>();
    for (const operation of applied) {
      if (!INSERTIONS.has(operation.type)) continue;
      const [gap, inside] = place(operation);
      if (inside !== 0) continue;
      const at = byGap.get(gap) ?? [];
      at.push(operation);
      byGap.set(gap, at);
    }
    const standingTable = (row: Row | undefined): boolean => {
      const table = row?.table;
      return (
        table !== undefined &&
        !deletedTables.has(table.outerTableIndex ?? table.tableIndex)
      );
    };
    for (const [at, row] of preRows.entries()) {
      if (row.table !== undefined || !deletionOf.has(row.id)) continue;
      // A tracked deletion takes the words joined into its paragraph. The
      // bordering block may stand before the first source, or at an insertion
      // that interrupts the join. Walk left to the first of those boundaries.
      let opening = at;
      let left = byGap.get(opening)?.at(-1);
      while (mode === "tracked-changes" && left === undefined && opening > 0) {
        const previous = preRows[opening - 1];
        if (
          previous === undefined ||
          joinsInto.get(previous.id)?.survivor !== row.id
        )
          break;
        opening -= 1;
        left = byGap.get(opening)?.at(-1);
      }
      // A table put after a pending join source cannot preserve the
      // divider when its mark still belongs to the tracked split.
      if (
        mode === "tracked-changes" &&
        markInserted.has(row.id) &&
        left?.type === "insertTable" &&
        !insertsBefore(left) &&
        joinsInto.get(blockIdOf(left))?.survivor === row.id
      )
        continue;
      const right = byGap.get(at + 1)?.at(0);
      // The batch treats a table it removes as absent when deciding whether
      // to keep a separator. Replay preceding removals first: a standalone
      // paragraph deletion reads both tables as standing and keeps the mark.
      const followsWithTable =
        right === undefined
          ? preRows[at + 1]?.table !== undefined
          : right.type === "insertTable";
      if (left === undefined && followsWithTable) {
        let lastTable: number | undefined;
        for (let index = opening - 1; index >= 0; index -= 1) {
          const table = preRows[index]?.table;
          if (table === undefined) break;
          const outer = table.outerTableIndex ?? table.tableIndex;
          if (outer === lastTable) continue;
          const removal = wholeTableRemovals.get(outer);
          if (removal === undefined) break;
          requireBeforeDeletion(removal, row.id);
          lastTable = outer;
        }
      }
      if (
        !(left === undefined
          ? standingTable(preRows[opening - 1])
          : left.type === "insertTable") ||
        !(right === undefined
          ? standingTable(preRows[at + 1])
          : right.type === "insertTable")
      )
        continue;
      for (const insertion of [left, right]) {
        if (insertion === undefined) continue;
        requireBeforeDeletion(insertion.id, row.id);
      }
    }
  }
  // A property edit edits a paragraph as the batch read it. A merge of that
  // paragraph leaves its mark pending deletion, which refuses the edit one
  // at a time, so the edit replays first.
  const readBy = (operation: AnyOperation): string[] =>
    operation.type === "setBlockParagraphProperties"
      ? [readAddress(blockIdOf(operation))]
      : [];
  const groupAccess = (group: readonly AnyOperation[]) => ({
    addresses: group.flatMap((operation) => {
      const beforeDeletion = beforeParagraphDeletion.get(operation.id) ?? [];
      if (
        operation.type === "deleteBlock" ||
        operation.type === "deleteTableRow" ||
        operation.type === "deleteTable" ||
        (operation.type === "insertBeforeBlock" &&
          directlyJoinedAway.has(blockIdOf(operation)))
      )
        return beforeDeletion;
      return [
        blockIdOf(operation),
        ...(operation.type === "mergeBlockWithNext" ||
        operation.type === "splitBlock"
          ? [joinedWordsAddress(blockIdOf(operation))]
          : []),
        ...beforeDeletion,
        ...joinsReadBy(operation),
        ...joinEndReadBy(operation),
        ...(operation.type === "replaceBlock"
          ? [restoreAddress(operation.id)]
          : []),
        ...readBy(operation),
      ];
    }),
    removes: group.flatMap((operation) => {
      const replacement = readsRestored.get(operation.id);
      const restores =
        replacement === undefined ? [] : [restoreAddress(replacement)];
      const mark = retargetedMarks.get(operation.id)?.mark;
      if (mark !== undefined) return [mark, ...restores];
      return [
        ...restores,
        ...removedBy(operation),
        ...joinEndChangedBy(operation),
        ...(operation.type === "mergeBlockWithNext"
          ? [readAddress(blockIdOf(operation))]
          : []),
      ];
    }),
  });
  const reordered = orderAddressingBeforeRemoval(groups, groupAccess);
  const annotations = orderBatchOperations(
    indexed.flatMap(({ operation, index }) => {
      const kind = ANNOTATION_KIND_OF.get(operation.type);
      return kind === undefined ? [] : [{ operation, index, kind }];
    }),
    ({ operation, index, kind }): BatchOrderAddress => {
      const [position] = placement(operation, preRows);
      return { type: "annotation", kind, position, inputIndex: index };
    },
  );
  // The batch retires a final paragraph's break once, over the finished batch,
  // when what precedes it is settled. Until then the paragraphs before it can
  // still be written to and placed beside, so its deletion runs late. A merge
  // reads that break as gone unless it addresses the retiring mark first.
  const retiresBreak = (group: readonly AnyOperation[]): boolean =>
    group.every(
      (operation) =>
        operation.type === "deleteBlock" &&
        retiringFinals.has(blockIdOf(operation)),
    );
  // A run's first paragraph is deleted right after the final paragraph's
  // retirement that collapses the run into it.
  const retirements = reordered.filter(retiresBreak).flatMap((group) => {
    const head = group[0];
    const runStart =
      head === undefined ? undefined : runStartAfter.get(blockIdOf(head));
    const follower = reordered.find(
      (candidate) =>
        runStart !== undefined &&
        candidate.length === 1 &&
        candidate[0]?.type === "deleteBlock" &&
        blockIdOf(candidate[0]) === runStart,
    );
    return follower === undefined ? [group] : [group, follower];
  });
  const others = reordered.filter((group) => !retirements.includes(group));
  // Final-break retirements cannot move ahead of any group (including a merge)
  // that addresses something a retirement removes (#4487).
  const retiredAddresses = new Set(
    retirements.flatMap((group) => groupAccess(group).removes),
  );
  let minRetirementsAt = 0;
  for (const [index, group] of others.entries()) {
    if (
      group.some(({ id }) => mergesBeforeRetirement.has(id)) ||
      groupAccess(group).addresses.some((address) =>
        retiredAddresses.has(address),
      )
    ) {
      minRetirementsAt = index + 1;
    }
  }
  const firstMergeOffset = others
    .slice(minRetirementsAt)
    .findIndex((group) =>
      group.some(({ type }) => type === "mergeBlockWithNext"),
    );
  const retirementsAt =
    firstMergeOffset < 0 ? others.length : minRetirementsAt + firstMergeOffset;
  const planned = [
    ...annotations.map(({ operation }) => [operation]),
    ...others.slice(0, retirementsAt),
    ...retirements,
    ...others.slice(retirementsAt),
    ...columns.map(({ operation }) => [operation]),
  ];
  if (noFollowingWords.size === 0) return planned;
  return planned.map((group) =>
    group.map((operation) => {
      // A separator separates surviving paragraphs. A merge replayed before
      // the final deletion still sees the words the batch removes.
      if (!noFollowingWords.has(operation.id)) return operation;
      const { separator: _separator, ...withoutSeparator } = operation;
      return withoutSeparator;
    }),
  );
};
