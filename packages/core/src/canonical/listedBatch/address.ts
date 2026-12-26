/**
 * Batch address translator: moves snapshot-bound addresses across the effects
 * of operations applied earlier in listed order (the batch
 * rules, named here by heading, are in `docs/document-operation-batches.md`).
 *
 * All point and range movement delegates directly to the sequencing layer's
 * position algebra (`mapPositionOverOp` in
 * `@stll/docx-core/ops`). Paragraph identity, container block lists
 * (paragraphs, tables, wrappers), deletion holes, and gap ordering live here
 * so one owner answers "where is this address now" with a typed result.
 */
import { panic } from "better-result";

import {
  gridSpanInColumns,
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
  tableReviewGeometry,
} from "@stll/docx-core/model";
import {
  commentReferenceOffsets,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  idKey,
  inlineInsertionWidth,
  locateParagraphThroughTextBoxes,
  mapPositionOverOp,
  operationTargets,
  type OpStory,
  paragraphLength,
  paragraphsThroughTextBoxes,
  sameStory,
  type SequencedOpEffect,
  SPLIT_HALVES,
  storyBody,
  type TableInsertionPoint,
  textBoxContentsIn,
  type TextPosition,
} from "@stll/docx-core/ops";

import type {
  BlockContent,
  Document,
  Table,
  TableCell,
  TableRow,
} from "../../types/document";
import { maxOf } from "../../utils/extremes";

/** A contiguous half-open character range `[from, to)` inside one paragraph. */
type TextRange = {
  story: OpStory;
  blockId: string;
  from: number;
  to: number;
};

/** The result of moving a bound range across an applied operation. */
type RangeMapResult =
  { status: "ok"; range: TextRange } | { status: "removedContent" };

/**
 * Move a non-empty bound range `[from, to)` across one applied operation using
 * `mapPositionOverOp` on its two edges: `from` with `"after"` and `to` with
 * `"before"`. One operation cannot both insert and delete inside `[from, to)`,
 * so the range survives iff both edges map into the same paragraph and the
 * length is unchanged; otherwise it returns `{ status: "removedContent" }` and
 * never narrows. A comment's reference takes an offset and is no content: a
 * range it lands in still holds, and covers it. The range starts at its first
 * character and ends at its last, inside the zero-width children around them,
 * so what goes in among those stands beside the range.
 */
const mapRangeOverOp = (
  range: TextRange,
  op: DocumentOp,
  effect: SequencedOpEffect | undefined,
): RangeMapResult => {
  const amongChildren =
    (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
      op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT) &&
    op.at.blockId === range.blockId
      ? op.at
      : undefined;
  const from = mapPositionOverOp(
    {
      story: range.story,
      blockId: range.blockId,
      offset: range.from,
      ...(amongChildren?.offset === range.from &&
      amongChildren.zeroWidthBefore !== undefined
        ? { zeroWidthBefore: amongChildren.zeroWidthBefore }
        : {}),
    },
    op,
    effect,
    "after",
  );
  const to = mapPositionOverOp(
    {
      story: range.story,
      blockId: range.blockId,
      offset: range.to,
      ...(amongChildren?.offset === range.to &&
      amongChildren.zeroWidthBefore !== undefined
        ? { zeroWidthBefore: 0 }
        : {}),
    },
    op,
    effect,
    "before",
  );
  if (
    from === undefined ||
    to === undefined ||
    from.blockId !== to.blockId ||
    (to.offset - from.offset !== range.to - range.from &&
      op.type !== DOCUMENT_OP_TYPES.CREATE_COMMENT)
  )
    return { status: "removedContent" };
  return {
    status: "ok",
    range: {
      story: from.story,
      blockId: from.blockId,
      from: from.offset,
      to: to.offset,
    },
  };
};

/** Typed outcome of translating a snapshot-bound address to the live document. */
export type TranslationResult<T> =
  | { status: "ok"; address: T }
  | { status: "missingBlock" }
  | { status: "removedContent" };

export type LiveBlockAddress = { blockId: string };

export type LiveRangeAddress = {
  blockId: string;
  start: number;
  end: number;
};

export type LivePointAddress = {
  blockId: string;
  offset: number;
  zeroWidthBefore?: number;
};

export type LiveGapAddress = {
  side: "before" | "after";
  blockId: string;
  /** `listStart`: before everything in the list that holds `blockId`. */
  target: "paragraph" | "table" | "listStart";
};

export type TableStructureBinding = {
  tableKey: string;
  /** The table that holds the named one, through any nesting; itself if none. */
  outermostTableKey: string;
  rowKey: string;
  colStartKey: string;
  colEndKey: string;
  cellKey: string;
};

export type LiveTableRowGapAddress = {
  side: "before" | "after";
  blockId: string;
};

export type LiveTableColumnAddress = {
  blockId: string;
  columnIndex: number;
};

export type BatchAppliedIdentity =
  | { type: "joined"; blockId: string; retiredBlockId: string }
  | {
      type: "deletedFinalHoldsPrevious";
      blockId: string;
      retiredBlockId: string;
    }
  | { type: "retained"; blockId: string };

export type BatchAppliedStep = {
  ops: readonly DocumentOp[];
  /** Pre-step document used to measure split/join effects when `effects` is omitted. */
  before?: Document;
  /** Post-step document fallback when `hasLiveParagraph` is not provided. */
  after?: Document;
  /** O(1) live-paragraph membership check (avoids walking the story on tracked deletions/resolves). */
  hasLiveParagraph?: (id: string) => boolean;
  /** Live paragraph ids targeted by the step that a tracked retraction may remove. */
  candidateRemovedIds?: readonly string[];
  effects?: readonly (SequencedOpEffect | undefined)[];
  /**
   * Snapshot anchor id when the applied operation inserted blocks after it
   * (`insertAfterBlock`, `insertTable` after), so repeated insertions after
   * the same anchor stay in listed order (batch rule "Gaps").
   */
  insertedAfterSnapshotId?: string;
  /** Snapshot row key when `insertTableRow` inserted after it (batch rule "Gaps"). */
  insertedAfterRowKey?: string;
  /** Snapshot column key when `insertTableColumn` inserted after it (batch rule "Tables"). */
  insertedAfterColKey?: string;
  /** Paragraph identity reported by the applied operation, when any. */
  paragraphIdentity?: BatchAppliedIdentity;
};

type TrackedParagraph = {
  kind: "paragraph";
  /** Immutable identity key (`idKey(snapshotId)` or `idKey(insertedId)`). */
  key: string;
  /** Current live `paraId` in the document (can change on end-of-list deletion). */
  id: string;
  /** Container key holding this block. */
  containerKey: string;
};

type TrackedColumn = {
  key: string;
  tableKey: string;
};

type GoneColumn = {
  tableKey: string;
  before: string | undefined;
  after: string | undefined;
};

type TrackedCell = {
  key: string;
  tableKey: string;
  rowKey: string;
  containerKey: string;
  colStartKey: string;
  colEndKey: string;
  /** Whether it continues a vertical merge: its paragraphs may not be shown. */
  continuesMerge: boolean;
};

const continuesVerticalMerge = ({ formatting }: TableCell): boolean =>
  tableCellVerticalMerge(formatting?.vMerge) ===
  TABLE_CELL_VERTICAL_MERGES.CONTINUE;

/** `cells`, those a merge covers last: a paragraph in one may not be shown. */
const shownCellsFirst = (cells: readonly TrackedCell[]): TrackedCell[] => [
  ...cells.filter(({ continuesMerge }) => !continuesMerge),
  ...cells.filter(({ continuesMerge }) => continuesMerge),
];

type TrackedRow = {
  key: string;
  tableKey: string;
  cells: TrackedCell[];
};

type GoneRow = {
  tableKey: string;
  before: string | undefined;
  after: string | undefined;
};

type TrackedTable = {
  kind: "table";
  key: string;
  /** Keys of all cell containers inside this table. */
  cellContainerKeys: string[];
  rows: TrackedRow[];
  columns: TrackedColumn[];
  containerKey: string;
};

type TrackedWrapper = {
  kind: "wrapper";
  key: string;
  childContainerKey: string;
  containerKey: string;
};

type TrackedBlock = TrackedParagraph | TrackedTable | TrackedWrapper;

type GoneBlock =
  | {
      type: "deleted";
      containerKey: string;
      before: string | undefined;
      after: string | undefined;
    }
  | { type: "joined"; into: string };

type RecordedOp = {
  op: DocumentOp;
  effect: SequencedOpEffect | undefined;
  /** Live block id keys deleted outright by this op (direct deletion or final-deletion). */
  deletedLiveIds?: ReadonlySet<string>;
  /** The live block emptied in place (lone/table-preceded final DELETE_BLOCKS). */
  emptiedLiveBlock?: { key: string; hadWords: boolean };
  /** When end-of-list DELETE_BLOCKS moves `fromKey`'s words onto `toId`. */
  renamedLiveBlock?: { fromKey: string; toId: string };
  /** A paragraph that took a deleted one's struck words before its own. */
  prefixedLiveBlock?: { key: string; length: number };
  /**
   * The offset each comment reference this op removed took, by paragraph: a
   * comment deletion names the comment, not where its references stood.
   */
  removedReferences?: ReadonlyMap<string, readonly number[]>;
};

/** A cell with the grid columns it takes; a cell the grid does not show takes none. */
type PlacedCell = { cell: TableCell; column: number; span: number };
type PlacedRow = { cells: PlacedCell[]; columnCount: number };

/**
 * A row's cells on the table's live grid. While a merge or column deletion is
 * pending the written spans already state the decided grid, so the columns
 * come from the review geometry the projection and the snapshot read.
 */
const placedRow = (
  row: TableRow,
  review?: ReturnType<typeof tableReviewGeometry>,
): PlacedRow => {
  const formatting =
    review === undefined ? row.formatting : review.rowFormatting(row);
  let column = formatting?.gridBefore ?? 0;
  const cells = row.cells.map((cell): PlacedCell => {
    if (review?.holdsCell(cell) === false) return { cell, column, span: 0 };
    const own =
      review === undefined ? cell.formatting : review.cellFormatting(cell);
    const placed = { cell, column, span: gridSpanInColumns(own?.gridSpan) };
    column += placed.span;
    return placed;
  });
  return { cells, columnCount: column + (formatting?.gridAfter ?? 0) };
};

const placedTable = (
  table: Table,
): { rows: PlacedRow[]; columnCount: number } => {
  const review = tableReviewGeometry(table);
  const rows = table.rows.map((row) => placedRow(row, review));
  const { length } = review?.columnWidths ?? table.columnWidths ?? [];
  return {
    rows,
    columnCount: maxOf(
      rows.map(({ columnCount }) => columnCount),
      Math.max(1, length),
    ),
  };
};

/**
 * Every paragraph id inside a live block, with how many tables and wrappers
 * stand between the block and the paragraph (the block itself counts).
 */
function* paraIdsInBlock(
  block: BlockContent,
  depth = 0,
): Generator<{ id: string; depth: number }> {
  if (block.type === "paragraph") {
    if (block.paraId !== undefined) yield { id: block.paraId, depth };
    return;
  }
  if (block.type === "table") {
    for (const row of block.rows)
      for (const cell of row.cells)
        for (const child of cell.content)
          yield* paraIdsInBlock(child, depth + 1);
    return;
  }
  if (block.type === "blockSdt" || block.type === "blockCustomXml")
    for (const child of block.content) yield* paraIdsInBlock(child, depth + 1);
}

const containsParaIdDirect = (
  blocks: readonly BlockContent[],
  targetKey: string,
): boolean => {
  for (const block of blocks) {
    if (
      block.type === "paragraph" &&
      block.paraId !== undefined &&
      idKey(block.paraId) === targetKey
    ) {
      return true;
    }
    if (
      (block.type === "blockSdt" || block.type === "blockCustomXml") &&
      containsParaIdDirect(block.content, targetKey)
    ) {
      return true;
    }
  }
  return false;
};

const locateTableContainingParagraph = (
  blocks: readonly BlockContent[],
  targetKey: string,
): Table | undefined => {
  for (const block of blocks) {
    if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          const nested = locateTableContainingParagraph(
            cell.content,
            targetKey,
          );
          if (nested !== undefined) return nested;
          if (containsParaIdDirect(cell.content, targetKey)) return block;
        }
      }
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      const nested = locateTableContainingParagraph(block.content, targetKey);
      if (nested !== undefined) return nested;
    }
  }
  return undefined;
};

const findLiveTableInDocument = (
  document: Document,
  story: OpStory,
  paraId: string,
): Table | undefined => {
  const targetKey = idKey(paraId);
  const inBody = locateTableContainingParagraph(
    storyBody(document, story).content,
    targetKey,
  );
  if (inBody !== undefined) return inBody;
  for (const content of textBoxContentsIn(document, story)) {
    const found = locateTableContainingParagraph(content, targetKey);
    if (found !== undefined) return found;
  }
  return undefined;
};

const opTargetStory = (op: DocumentOp): OpStory | undefined => {
  if ("story" in op) return op.story;
  if ("at" in op && "story" in op.at) return op.at.story;
  if ("from" in op && "story" in op.from) return op.from.story;
  return undefined;
};

const opBlockKeys = (
  op: DocumentOp,
  effect: SequencedOpEffect | undefined,
): string[] => {
  const keys = new Set<string>();
  const add = (id: string | undefined) => {
    if (id !== undefined) keys.add(idKey(id));
  };
  const targets = operationTargets(op);
  if (targets !== undefined) for (const id of targets) add(id);
  if (op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS)
    for (const id of op.blockIds) add(id);
  if (effect?.type === "touchedBlocks")
    for (const id of effect.blockIds) add(id);
  if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) add(op.newBlockId);
  if (op.type === DOCUMENT_OP_TYPES.CREATE_COMMENT) {
    if (op.anchor.kind === "range") {
      add(op.anchor.from.blockId);
      add(op.anchor.to.blockId);
    }
    if (op.anchor.kind === "point") add(op.anchor.at.blockId);
  }
  return [...keys];
};

const firstGreater = (indices: readonly number[], cursor: number): number => {
  let lo = 0;
  let hi = indices.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const value = indices[mid];
    if (value !== undefined && value <= cursor) lo = mid + 1;
    else hi = mid;
  }
  return indices[lo] ?? -1;
};

/** `offset` once the references before it that took one each are gone. */
const offsetPastRemoved = (
  offset: number,
  removed: readonly number[] = [],
): number => offset - removed.filter((reference) => reference < offset).length;

type ReferencePosition = { story: OpStory; blockId: string; offset: number };

/**
 * Where a comment reference stands after `op`, undefined once it is gone. It
 * takes the offset it stands at, so content put in there comes before it.
 */
const referenceOverOp = (
  at: ReferencePosition,
  op: DocumentOp,
): ReferencePosition | undefined => {
  if (
    op.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
    op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT
  ) {
    const width =
      op.type === DOCUMENT_OP_TYPES.INSERT_TEXT
        ? op.text.length
        : inlineInsertionWidth(op);
    if (idKey(op.at.blockId) !== idKey(at.blockId)) return at;
    if (width === undefined) return undefined;
    return op.at.offset <= at.offset
      ? { ...at, offset: at.offset + width }
      : at;
  }
  if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE) {
    if (
      op.revision !== undefined ||
      idKey(op.from.blockId) !== idKey(at.blockId) ||
      at.offset < op.from.offset
    )
      return at;
    return at.offset < op.to.offset
      ? undefined
      : { ...at, offset: at.offset - (op.to.offset - op.from.offset) };
  }
  const moved = mapPositionOverOp(at, op, undefined, "after");
  return moved === undefined
    ? undefined
    : { story: at.story, blockId: moved.blockId, offset: moved.offset };
};

/**
 * Where the references each comment deletion of a step removes stood when it
 * ran, by the deletion's index. Read only when the step deletes a comment.
 */
const removedReferencesOf = (
  before: Document,
  story: OpStory,
  ops: readonly DocumentOp[],
): ReadonlyMap<number, ReadonlyMap<string, readonly number[]>> => {
  const removed = new Map<number, ReadonlyMap<string, readonly number[]>>();
  if (!ops.some(({ type }) => type === DOCUMENT_OP_TYPES.DELETE_COMMENT))
    return removed;
  const parentOf = new Map(
    (before.package.document.comments ?? []).map(({ id, parentId }) => [
      id,
      parentId,
    ]),
  );
  const inThread = (comment: number, root: number): boolean => {
    const seen = new Set<number>();
    for (
      let id: number | undefined = comment;
      id !== undefined && !seen.has(id);
      id = parentOf.get(id)
    ) {
      if (id === root) return true;
      seen.add(id);
    }
    return false;
  };
  let standing = paragraphsThroughTextBoxes(before, story).flatMap(
    ({ paragraph }) => {
      const blockId = paragraph.paraId;
      return blockId === undefined
        ? []
        : commentReferenceOffsets(paragraph).map(({ id, offset }) => ({
            id,
            at: { story, blockId, offset },
          }));
    },
  );
  for (const [index, op] of ops.entries()) {
    if (op.type !== DOCUMENT_OP_TYPES.DELETE_COMMENT) {
      standing = standing.flatMap(({ id, at }) => {
        const moved = referenceOverOp(at, op);
        return moved === undefined ? [] : [{ id, at: moved }];
      });
      continue;
    }
    const taken = new Map<string, number[]>();
    for (const { at } of standing.filter(({ id }) => inThread(id, op.id))) {
      const key = idKey(at.blockId);
      taken.set(key, [...(taken.get(key) ?? []), at.offset]);
    }
    removed.set(index, taken);
    standing = standing.flatMap(({ id, at }) =>
      inThread(id, op.id)
        ? []
        : [
            {
              id,
              at: {
                ...at,
                offset: offsetPastRemoved(
                  at.offset,
                  taken.get(idKey(at.blockId)),
                ),
              },
            },
          ],
    );
  }
  return removed;
};

const measureStepEffects = (
  before: Document,
  story: OpStory,
  ops: readonly DocumentOp[],
): (SequencedOpEffect | undefined)[] => {
  const lengthDelta = new Map<string, number>();
  const currentLength = (blockId: string): number | undefined => {
    const located = locateParagraphThroughTextBoxes(before, story, blockId);
    const para = located?.blocks[located.index];
    if (para?.type !== "paragraph") return undefined;
    return paragraphLength(para) + (lengthDelta.get(idKey(blockId)) ?? 0);
  };
  return ops.map((op): SequencedOpEffect | undefined => {
    if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT) {
      const key = idKey(op.at.blockId);
      lengthDelta.set(key, (lengthDelta.get(key) ?? 0) + op.text.length);
      return undefined;
    }
    const width = inlineInsertionWidth(op);
    if (op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT && width !== undefined) {
      const key = idKey(op.at.blockId);
      lengthDelta.set(key, (lengthDelta.get(key) ?? 0) + width);
      return undefined;
    }
    if (
      op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      op.revision === undefined
    ) {
      const key = idKey(op.from.blockId);
      lengthDelta.set(
        key,
        (lengthDelta.get(key) ?? 0) - (op.to.offset - op.from.offset),
      );
      return undefined;
    }
    if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) {
      const len = currentLength(op.at.blockId);
      return {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        newHalf:
          op.newHalf ??
          (len !== undefined && op.at.offset === len
            ? SPLIT_HALVES.SECOND
            : SPLIT_HALVES.FIRST),
      };
    }
    if (
      op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
      op.revision === undefined
    ) {
      const len = currentLength(op.blockId);
      return len === undefined
        ? undefined
        : { type: DOCUMENT_OP_TYPES.JOIN_BLOCKS, firstLength: len };
    }
    return undefined;
  });
};

/**
 * Translates snapshot-bound block, range, point, and gap addresses across
 * operations applied earlier in the same batch.
 */
export class BatchAddressTranslator {
  readonly #story: OpStory;
  readonly #containers = new Map<string, TrackedBlock[]>();
  readonly #blockByKey = new Map<string, TrackedBlock>();
  readonly #paragraphByKey = new Map<string, TrackedParagraph>();
  readonly #paragraphByLiveId = new Map<string, TrackedParagraph>();
  readonly #tableByKey = new Map<string, TrackedTable>();
  readonly #wrapperByContainer = new Map<string, TrackedWrapper>();
  /** Snapshot paragraphs no operation can address (keys). */
  readonly #unaddressable = new Set<string>();
  readonly #rowByKey = new Map<string, TrackedRow>();
  readonly #goneRow = new Map<string, GoneRow>();
  readonly #putAfterRow = new Map<string, string[]>();
  readonly #colByKey = new Map<string, TrackedColumn>();
  readonly #goneCol = new Map<string, GoneColumn>();
  readonly #putAfterCol = new Map<string, string[]>();
  readonly #cellByKey = new Map<string, TrackedCell>();
  readonly #cellByContainerKey = new Map<string, TrackedCell>();
  readonly #gone = new Map<string, GoneBlock>();
  readonly #putAfter = new Map<string, string[]>();
  readonly #opsLog: RecordedOp[] = [];
  readonly #opsByBlock = new Map<string, number[]>();
  #nextSyntheticKey = 0;

  private constructor(story: OpStory) {
    this.#story = story;
  }

  static fromDocument(
    document: Document,
    story: OpStory,
    options?: { isAddressableParagraph?: (id: string) => boolean },
  ): BatchAddressTranslator {
    const translator = new BatchAddressTranslator(story);
    const filter = options?.isAddressableParagraph;
    translator.#registerContainer(
      "root",
      storyBody(document, story).content,
      filter,
    );
    for (const [index, content] of textBoxContentsIn(document, story).entries())
      translator.#registerContainer(
        `textBox:${String(index)}`,
        content,
        filter,
      );
    return translator;
  }

  #freshSyntheticKey(prefix: string): string {
    const id = this.#nextSyntheticKey;
    this.#nextSyntheticKey += 1;
    return `${prefix}:${String(id)}`;
  }

  #registerContainer(
    containerKey: string,
    blocks: readonly BlockContent[],
    isAddressableParagraph?: (id: string) => boolean,
  ): void {
    const list: TrackedBlock[] = [];
    this.#containers.set(containerKey, list);
    for (const block of blocks) {
      const tracked = this.#registerBlock(
        block,
        containerKey,
        isAddressableParagraph,
      );
      if (tracked !== undefined) list.push(tracked);
    }
  }

  #registerBlock(
    block: BlockContent,
    containerKey: string,
    isAddressableParagraph?: (id: string) => boolean,
  ): TrackedBlock | undefined {
    if (block.type === "paragraph") {
      if (block.paraId === undefined) return undefined;
      if (
        isAddressableParagraph !== undefined &&
        !isAddressableParagraph(block.paraId)
      ) {
        this.#unaddressable.add(idKey(block.paraId));
      }
      if (this.#unaddressable.has(idKey(block.paraId))) return undefined;
      const entry: TrackedParagraph = {
        kind: "paragraph",
        key: idKey(block.paraId),
        id: block.paraId,
        containerKey,
      };
      this.#blockByKey.set(entry.key, entry);
      this.#paragraphByKey.set(entry.key, entry);
      this.#paragraphByLiveId.set(idKey(entry.id), entry);
      return entry;
    }
    if (block.type === "table")
      return this.#registerTable(block, containerKey, isAddressableParagraph);
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      const key = this.#freshSyntheticKey("wrap");
      const childContainerKey = `${key}/content`;
      const entry: TrackedWrapper = {
        kind: "wrapper",
        key,
        childContainerKey,
        containerKey,
      };
      this.#blockByKey.set(key, entry);
      this.#wrapperByContainer.set(childContainerKey, entry);
      this.#registerContainer(
        childContainerKey,
        block.content,
        isAddressableParagraph,
      );
      return entry;
    }
    return undefined;
  }

  #registerTableRow(
    table: TrackedTable,
    { cells: placed }: PlacedRow,
    isAddressableParagraph?: (id: string) => boolean,
  ): TrackedRow {
    const rowKey = this.#freshSyntheticKey("row");
    const cells: TrackedCell[] = [];
    const trackedRow: TrackedRow = {
      key: rowKey,
      tableKey: table.key,
      cells,
    };
    this.#rowByKey.set(rowKey, trackedRow);
    for (const { cell, column: col, span } of placed) {
      const colStartKey =
        table.columns[col]?.key ??
        table.columns.at(-1)?.key ??
        this.#freshSyntheticKey("col");
      const colEndKey = table.columns[col + span - 1]?.key ?? colStartKey;
      const cellKey = this.#freshSyntheticKey("cell");
      const cellContainerKey = `${table.key}:${cellKey}`;
      const trackedCell: TrackedCell = {
        key: cellKey,
        tableKey: table.key,
        rowKey,
        containerKey: cellContainerKey,
        colStartKey,
        colEndKey,
        continuesMerge: continuesVerticalMerge(cell),
      };
      cells.push(trackedCell);
      table.cellContainerKeys.push(cellContainerKey);
      this.#cellByKey.set(cellKey, trackedCell);
      this.#cellByContainerKey.set(cellContainerKey, trackedCell);
      // A continuation cell can hold words of its own. Where the projection
      // shows them they are addressed like any others.
      if (!trackedCell.continuesMerge || isAddressableParagraph !== undefined) {
        this.#registerContainer(
          cellContainerKey,
          cell.content,
          isAddressableParagraph,
        );
      } else {
        this.#containers.set(cellContainerKey, []);
      }
    }
    return trackedRow;
  }

  #registerTable(
    table: Table,
    containerKey: string,
    isAddressableParagraph?: (id: string) => boolean,
  ): TrackedTable {
    const key = this.#freshSyntheticKey("tbl");
    const { rows, columnCount } = placedTable(table);
    const columns: TrackedColumn[] = [];
    for (let c = 0; c < columnCount; c += 1) {
      const col: TrackedColumn = {
        key: this.#freshSyntheticKey("col"),
        tableKey: key,
      };
      columns.push(col);
      this.#colByKey.set(col.key, col);
    }
    const entry: TrackedTable = {
      kind: "table",
      key,
      cellContainerKeys: [],
      rows: [],
      columns,
      containerKey,
    };
    this.#blockByKey.set(key, entry);
    this.#tableByKey.set(key, entry);
    for (const row of rows) {
      entry.rows.push(
        this.#registerTableRow(entry, row, isAddressableParagraph),
      );
    }
    return entry;
  }

  /** The table cell a container belongs to, through any block wrappers. */
  #enclosingCellOf(containerKey: string): TrackedCell | undefined {
    let key = containerKey;
    for (;;) {
      const cell = this.#cellByContainerKey.get(key);
      if (cell !== undefined) return cell;
      const wrapper = this.#wrapperByContainer.get(key);
      if (wrapper === undefined) return undefined;
      key = wrapper.containerKey;
    }
  }

  #enclosingTableOf(containerKey: string): TrackedTable | undefined {
    const cell = this.#enclosingCellOf(containerKey);
    return cell === undefined ? undefined : this.#tableByKey.get(cell.tableKey);
  }

  /**
   * The tracked block a live block is, whichever container it stood in: the
   * one that holds a paragraph of it at the same nesting depth.
   */
  #trackedBlockOf(block: BlockContent): TrackedBlock | undefined {
    for (const { id, depth } of paraIdsInBlock(block)) {
      let tracked: TrackedBlock | undefined = this.#paragraphByLiveId.get(
        idKey(id),
      );
      for (let level = 0; level < depth && tracked !== undefined; level += 1) {
        const cell = this.#cellByContainerKey.get(tracked.containerKey);
        tracked =
          cell === undefined
            ? this.#wrapperByContainer.get(tracked.containerKey)
            : this.#tableByKey.get(cell.tableKey);
      }
      if (tracked !== undefined) return tracked;
    }
    return undefined;
  }

  /**
   * The first paragraph that names this container's own table structure: one
   * in a nested table names that table instead.
   */
  #ownParagraphIn(containerKey: string): TrackedParagraph | undefined {
    for (const block of this.#containers.get(containerKey) ?? []) {
      if (block.kind === "paragraph") return block;
      if (block.kind !== "wrapper") continue;
      const found = this.#ownParagraphIn(block.childContainerKey);
      if (found !== undefined) return found;
    }
    return undefined;
  }

  #ownParagraphOfTable(table: TrackedTable): TrackedParagraph | undefined {
    for (const row of table.rows) {
      const found = this.#paragraphInRow(row);
      if (found !== undefined) return found;
    }
    return undefined;
  }

  #boundaryParagraphIn(
    containerKey: string,
    edge: "first" | "last",
  ): TrackedParagraph | undefined {
    const list = this.#containers.get(containerKey);
    if (list === undefined) return undefined;
    if (edge === "first") {
      for (const block of list) {
        const found = this.#paragraphOfBlock(block, "first");
        if (found !== undefined) return found;
      }
      return undefined;
    }
    for (let i = list.length - 1; i >= 0; i -= 1) {
      const block = list[i];
      if (block === undefined) continue;
      const found = this.#paragraphOfBlock(block, "last");
      if (found !== undefined) return found;
    }
    return undefined;
  }

  #paragraphOfBlock(
    block: TrackedBlock,
    edge: "first" | "last",
  ): TrackedParagraph | undefined {
    if (block.kind === "paragraph") return block;
    if (block.kind === "table") {
      const keys =
        edge === "first"
          ? block.cellContainerKeys
          : [...block.cellContainerKeys].reverse();
      for (const cellKey of keys) {
        const found = this.#boundaryParagraphIn(cellKey, edge);
        if (found !== undefined) return found;
      }
      return undefined;
    }
    return this.#boundaryParagraphIn(block.childContainerKey, edge);
  }

  #gapAddressOf(
    block: TrackedBlock,
    side: "before" | "after",
  ): LiveGapAddress | undefined {
    if (block.kind === "paragraph")
      return { side, blockId: block.id, target: "paragraph" };
    if (block.kind === "table") {
      const representative = this.#paragraphOfBlock(block, "first");
      return representative === undefined
        ? undefined
        : { side, blockId: representative.id, target: "table" };
    }
    // A paragraph names a place inside its content control, so the place
    // beside the control is named from its other neighbour.
    const list = this.#containers.get(block.containerKey) ?? [];
    const at = list.indexOf(block) + (side === "before" ? -1 : 1);
    const neighbour = at < 0 ? undefined : list[at];
    if (neighbour !== undefined)
      return neighbour.kind === "wrapper" || this.#isNestedTable(neighbour)
        ? undefined
        : this.#gapAddressOf(neighbour, side === "before" ? "after" : "before");
    const held = list.find(({ kind }) => kind === "paragraph");
    return side === "after" || held?.kind !== "paragraph"
      ? undefined
      : { side, blockId: held.id, target: "listStart" };
  }

  #resolveInsertionSlot(at: TableInsertionPoint):
    | {
        list: TrackedBlock[];
        containerKey: string;
        insertAt: number;
      }
    | undefined {
    const anchor = this.#paragraphByLiveId.get(idKey(at.blockId));
    if (anchor === undefined) return undefined;
    switch (at.type) {
      case "before":
      case "after": {
        const list = this.#containers.get(anchor.containerKey);
        if (list === undefined) return undefined;
        const idx = list.indexOf(anchor);
        if (idx < 0) return undefined;
        return {
          list,
          containerKey: anchor.containerKey,
          insertAt: at.type === "after" ? idx + 1 : idx,
        };
      }
      case "beforeTable":
      case "afterTable": {
        const table = this.#enclosingTableOf(anchor.containerKey);
        if (table === undefined) return undefined;
        const list = this.#containers.get(table.containerKey);
        if (list === undefined) return undefined;
        const idx = list.indexOf(table);
        if (idx < 0) return undefined;
        return {
          list,
          containerKey: table.containerKey,
          insertAt: at.type === "afterTable" ? idx + 1 : idx,
        };
      }
      case "containerStart": {
        const list = this.#containers.get(anchor.containerKey);
        if (list === undefined) return undefined;
        return {
          list,
          containerKey: anchor.containerKey,
          insertAt: 0,
        };
      }
      default: {
        const exhaustive: never = at;
        return exhaustive;
      }
    }
  }

  #indexStepForBlock(blockKey: string, stepIdx: number): void {
    const list = this.#opsByBlock.get(blockKey);
    if (list === undefined) this.#opsByBlock.set(blockKey, [stepIdx]);
    else if (list.at(-1) !== stepIdx) list.push(stepIdx);
  }

  /** Record the effects of one applied operation in listed order. */
  record(step: BatchAppliedStep): void {
    const {
      ops,
      before,
      after,
      hasLiveParagraph,
      candidateRemovedIds,
      insertedAfterSnapshotId,
      insertedAfterRowKey,
      insertedAfterColKey,
      paragraphIdentity,
    } = step;
    const effects =
      step.effects ??
      (before !== undefined
        ? measureStepEffects(before, this.#story, ops)
        : undefined);
    const removedReferences =
      before === undefined
        ? undefined
        : removedReferencesOf(before, this.#story, ops);
    const startIdx = this.#opsLog.length;
    for (const [index, op] of ops.entries()) {
      const targetStory = opTargetStory(op);
      if (targetStory !== undefined && !sameStory(targetStory, this.#story))
        continue;
      const effect = effects?.at(index);
      const stepIdx = this.#opsLog.length;
      const references = removedReferences?.get(index);
      const recorded: RecordedOp = {
        op,
        effect,
        ...(references === undefined ? {} : { removedReferences: references }),
      };
      this.#opsLog.push(recorded);
      for (const key of references?.keys() ?? [])
        this.#indexStepForBlock(key, stepIdx);
      for (const key of opBlockKeys(op, effect)) {
        this.#indexStepForBlock(key, stepIdx);
      }
      this.#applyIdentityEffect(op, effect, recorded, stepIdx, {
        ...(before === undefined ? {} : { before }),
        ...(after === undefined ? {} : { after }),
        ...(hasLiveParagraph === undefined ? {} : { hasLiveParagraph }),
        ...(candidateRemovedIds === undefined ? {} : { candidateRemovedIds }),
        ...(insertedAfterSnapshotId === undefined
          ? {}
          : { insertedAfterSnapshotId }),
        ...(insertedAfterRowKey === undefined ? {} : { insertedAfterRowKey }),
        ...(insertedAfterColKey === undefined ? {} : { insertedAfterColKey }),
        ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
      });
    }
    // If a final-deletion step cleared and then retired the final paragraph
    // (`deletedFinalHoldsPrevious`), mark every op of this step with the live
    // id it deletes so points and ranges hit one uniform rule.
    if (paragraphIdentity?.type === "deletedFinalHoldsPrevious") {
      const deletedFinal = new Set([idKey(paragraphIdentity.blockId)]);
      for (let i = startIdx; i < this.#opsLog.length; i += 1) {
        const entry = this.#opsLog[i];
        if (entry !== undefined && entry.deletedLiveIds === undefined) {
          entry.deletedLiveIds = deletedFinal;
        }
      }
    }
  }

  #applyIdentityEffect(
    op: DocumentOp,
    effect: SequencedOpEffect | undefined,
    recorded: RecordedOp,
    stepIdx: number,
    meta: Pick<
      BatchAppliedStep,
      | "before"
      | "after"
      | "hasLiveParagraph"
      | "candidateRemovedIds"
      | "insertedAfterSnapshotId"
      | "insertedAfterRowKey"
      | "insertedAfterColKey"
      | "paragraphIdentity"
    >,
  ): void {
    switch (op.type) {
      case DOCUMENT_OP_TYPES.DELETE_BLOCKS: {
        if (op.revision !== undefined) {
          this.#reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
          return;
        }
        const identity = meta.paragraphIdentity;
        if (identity?.type === "deletedFinalHoldsPrevious") {
          const deletedFinal = this.#paragraphByLiveId.get(
            idKey(identity.blockId),
          );
          const retired = this.#paragraphByLiveId.get(
            idKey(identity.retiredBlockId),
          );
          if (deletedFinal !== undefined && retired !== undefined) {
            const deletedLive = new Set<string>([idKey(deletedFinal.id)]);
            this.#removeBlock(deletedFinal);
            const retiredOldKey = idKey(retired.id);
            recorded.deletedLiveIds = deletedLive;
            recorded.renamedLiveBlock = {
              fromKey: retiredOldKey,
              toId: identity.blockId,
            };
            this.#indexStepForBlock(retiredOldKey, stepIdx);
            this.#indexStepForBlock(idKey(deletedFinal.id), stepIdx);
            this.#paragraphByLiveId.delete(retiredOldKey);
            retired.id = identity.blockId;
            this.#paragraphByLiveId.set(idKey(retired.id), retired);
            return;
          }
        }
        const selected = op.blockIds
          .map((id) => this.#paragraphByLiveId.get(idKey(id)))
          .filter((p): p is TrackedParagraph => p !== undefined);
        if (selected.length === 0) return;
        const first = selected.at(0);
        const last = selected.at(-1);
        if (first === undefined || last === undefined) return;
        const list = this.#containers.get(first.containerKey);
        if (list === undefined) return;
        const firstIdx = list.indexOf(first);
        const lastIdx = list.indexOf(last);
        if (firstIdx < 0 || lastIdx < 0) return;

        // Per DeleteBlocksOp contract: at the end of a block list, the last
        // selected paragraph survives, taking the preceding paragraph's content
        // and keeping its own id; without a preceding paragraph it empties.
        if (lastIdx === list.length - 1) {
          const prev = list[firstIdx - 1];
          if (prev?.kind === "paragraph") {
            const deletedLive = new Set<string>();
            for (const target of selected) {
              deletedLive.add(idKey(target.id));
              this.#removeBlock(target);
            }
            const prevOldKey = idKey(prev.id);
            recorded.deletedLiveIds = deletedLive;
            recorded.renamedLiveBlock = { fromKey: prevOldKey, toId: last.id };
            this.#indexStepForBlock(prevOldKey, stepIdx);
            this.#paragraphByLiveId.delete(prevOldKey);
            prev.id = last.id;
            this.#paragraphByLiveId.set(idKey(prev.id), prev);
            return;
          }
          // No preceding paragraph: every selected paragraph except the last
          // is removed, and the last stays in place, emptied.
          const deletedLive = new Set<string>();
          for (const target of selected.slice(0, -1)) {
            deletedLive.add(idKey(target.id));
            this.#removeBlock(target);
          }
          if (deletedLive.size > 0) recorded.deletedLiveIds = deletedLive;
          const emptied =
            meta.before === undefined
              ? undefined
              : locateParagraphThroughTextBoxes(meta.before, op.story, last.id);
          const words = emptied?.blocks[emptied.index];
          recorded.emptiedLiveBlock = {
            key: idKey(last.id),
            hadWords: words?.type !== "paragraph" || paragraphLength(words) > 0,
          };
          return;
        }

        const deletedLive = new Set<string>();
        for (const target of selected) {
          deletedLive.add(idKey(target.id));
          this.#removeBlock(target);
        }
        recorded.deletedLiveIds = deletedLive;
        return;
      }
      case DOCUMENT_OP_TYPES.DELETE_TABLE: {
        if (op.revision !== undefined) return;
        const cellPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (cellPara === undefined) return;
        const table = this.#enclosingTableOf(cellPara.containerKey);
        if (table === undefined) return;
        const deletedLive = this.#removeTable(table);
        for (const key of deletedLive) this.#indexStepForBlock(key, stepIdx);
        recorded.deletedLiveIds = deletedLive;
        return;
      }
      case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
        if (op.revision !== undefined) {
          this.#reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
          return;
        }
        const first = this.#paragraphByLiveId.get(idKey(op.blockId));
        const second = this.#paragraphByLiveId.get(idKey(op.nextBlockId));
        if (first === undefined || second === undefined) return;
        const identity = meta.paragraphIdentity;
        if (
          identity?.type === "deletedFinalHoldsPrevious" &&
          idKey(identity.blockId) === idKey(op.nextBlockId) &&
          idKey(identity.retiredBlockId) === idKey(op.blockId)
        ) {
          // Final paragraph C is deleted; previous paragraph B takes live id C.
          recorded.deletedLiveIds = new Set([idKey(second.id)]);
          this.#removeBlock(second);
          this.#paragraphByLiveId.delete(idKey(first.id));
          first.id = identity.blockId;
          this.#paragraphByLiveId.set(idKey(first.id), first);
          return;
        }
        const survivor = op.survivor === SPLIT_HALVES.FIRST ? first : second;
        const retired = op.survivor === SPLIT_HALVES.FIRST ? second : first;
        this.#joinParagraph(retired, survivor);
        return;
      }
      case DOCUMENT_OP_TYPES.SPLIT_BLOCK: {
        const split = this.#paragraphByLiveId.get(idKey(op.at.blockId));
        if (split === undefined) return;
        const list = this.#containers.get(split.containerKey);
        if (list === undefined) return;
        const at = list.indexOf(split);
        if (at < 0) return;
        const half =
          op.newHalf ??
          (effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
            ? effect.newHalf
            : SPLIT_HALVES.SECOND);
        const created: TrackedParagraph = {
          kind: "paragraph",
          key: idKey(op.newBlockId),
          id: op.newBlockId,
          containerKey: split.containerKey,
        };
        const insertAt = half === SPLIT_HALVES.FIRST ? at : at + 1;
        list.splice(insertAt, 0, created);
        this.#blockByKey.set(created.key, created);
        this.#paragraphByKey.set(created.key, created);
        this.#paragraphByLiveId.set(idKey(created.id), created);
        if (half === SPLIT_HALVES.SECOND) {
          this.#prependPutAfter(split.key, [created.key]);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_BLOCKS: {
        const slot = this.#resolveInsertionSlot(op.at);
        if (slot === undefined) return;
        const added: TrackedBlock[] = [];
        for (const block of op.blocks) {
          const tracked = this.#registerBlock(block, slot.containerKey);
          if (tracked !== undefined) added.push(tracked);
        }
        if (added.length === 0) return;
        slot.list.splice(slot.insertAt, 0, ...added);
        if (meta.insertedAfterSnapshotId !== undefined) {
          const anchorKey = idKey(meta.insertedAfterSnapshotId);
          const anchorPara = this.#paragraphByKey.get(anchorKey);
          // At a deleted last paragraph the block can go before its anchor:
          // then it is no block put right after it.
          const standsBeforeAnchor =
            anchorPara !== undefined &&
            slot.list.indexOf(anchorPara) > slot.insertAt;
          if (!standsBeforeAnchor) {
            this.#recordPutAfter(
              anchorKey,
              added.map(({ key }) => key),
            );
          }
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_TABLE: {
        const slot = this.#resolveInsertionSlot(op.at);
        if (slot === undefined) return;
        const table = this.#registerTable(op.table, slot.containerKey);
        slot.list.splice(slot.insertAt, 0, table);
        if (meta.insertedAfterSnapshotId !== undefined) {
          this.#recordPutAfter(idKey(meta.insertedAfterSnapshotId), [
            table.key,
          ]);
        }
        return;
      }
      // Operations that change no block identity or container block list.
      case DOCUMENT_OP_TYPES.INSERT_TEXT:
      case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      case DOCUMENT_OP_TYPES.DELETE_RANGE:
      case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      case DOCUMENT_OP_TYPES.SPLIT_INLINE:
      case DOCUMENT_OP_TYPES.JOIN_INLINE:
      case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
      case DOCUMENT_OP_TYPES.SET_REVISION_INFO:
      case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
      case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
      case DOCUMENT_OP_TYPES.DELETE_COMMENT:
      case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
      case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
      case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
      case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
      case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
      case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
      case DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL:
      case DOCUMENT_OP_TYPES.SET_DRAWING:
      case DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP:
      case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
      case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
      case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
      case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
      case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
      case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
      case DOCUMENT_OP_TYPES.ADD_NOTE:
      case DOCUMENT_OP_TYPES.REMOVE_NOTE:
      case DOCUMENT_OP_TYPES.REPLACE_INLINE:
        return;
      case DOCUMENT_OP_TYPES.RESOLVE_REVISION: {
        this.#reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_ROW: {
        const anchorPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (anchorPara === undefined) return;
        const table = this.#enclosingTableOf(anchorPara.containerKey);
        if (table === undefined) return;
        const liveTable =
          meta.after === undefined
            ? undefined
            : findLiveTableInDocument(meta.after, this.#story, op.blockId);
        const newRow = this.#registerTableRow(
          table,
          (liveTable === undefined
            ? undefined
            : placedTable(liveTable).rows[op.at]) ?? placedRow(op.row),
        );
        const at = Math.max(0, Math.min(op.at, table.rows.length));
        table.rows.splice(at, 0, newRow);
        this.#rebuildTableCellContainerKeys(table);
        if (meta.insertedAfterRowKey !== undefined) {
          const existing = this.#putAfterRow.get(meta.insertedAfterRowKey);
          if (existing === undefined) {
            this.#putAfterRow.set(meta.insertedAfterRowKey, [newRow.key]);
          } else {
            existing.push(newRow.key);
          }
        }
        return;
      }
      case DOCUMENT_OP_TYPES.DELETE_ROW: {
        const anchorPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (anchorPara === undefined) return;
        const anchorCell = this.#enclosingCellOf(anchorPara.containerKey);
        if (anchorCell === undefined) return;
        const table = this.#tableByKey.get(anchorCell.tableKey);
        if (table === undefined) return;
        if (op.revision !== undefined) {
          // Tracked row deletion normally leaves the row in place; if a
          // same-author retraction actually removed the row or table in
          // `meta.after`, update structure accordingly.
          const liveTable =
            meta.after === undefined
              ? undefined
              : this.#liveTableOf(table, meta.after, op.blockId);
          if (
            liveTable !== undefined &&
            liveTable.rows.length === table.rows.length
          ) {
            return;
          }
          if (liveTable === undefined) {
            const deletedLive = this.#removeTable(table);
            for (const key of deletedLive)
              this.#indexStepForBlock(key, stepIdx);
            recorded.deletedLiveIds = deletedLive;
            return;
          }
        }
        const rowIdx = table.rows.findIndex((r) => r.key === anchorCell.rowKey);
        if (rowIdx < 0) return;
        if (table.rows.length <= 1) {
          const deletedLive = this.#removeTable(table);
          for (const key of deletedLive) this.#indexStepForBlock(key, stepIdx);
          recorded.deletedLiveIds = deletedLive;
          return;
        }
        const row = table.rows[rowIdx]!;
        this.#goneRow.set(row.key, {
          tableKey: table.key,
          before: table.rows[rowIdx - 1]?.key,
          after: table.rows[rowIdx + 1]?.key,
        });
        table.rows.splice(rowIdx, 1);
        this.#rowByKey.delete(row.key);
        const survivingPara = this.#ownParagraphOfTable(table);
        if (survivingPara !== undefined && meta.after !== undefined) {
          // Deleting a row that starts a vertical merge promotes its cell
          // (and any nested table inside it) down into the next row. Passing
          // `row.cells` to `syncTableCellsFromAfter` keeps promoted cells with
          // their original keys and removes the cells that actually vanished.
          this.#syncTableCellsFromAfter(
            table,
            survivingPara.id,
            meta.after,
            recorded,
            stepIdx,
            row.cells,
          );
        } else {
          const deletedLive = new Set<string>();
          for (const cell of row.cells) {
            for (const id of this.#removeCell(cell)) deletedLive.add(id);
          }
          this.#rebuildTableCellContainerKeys(table);
          if (deletedLive.size > 0) {
            for (const key of deletedLive)
              this.#indexStepForBlock(key, stepIdx);
            recorded.deletedLiveIds = deletedLive;
          }
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_COLUMN: {
        const anchorPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (anchorPara === undefined) return;
        const table = this.#enclosingTableOf(anchorPara.containerKey);
        if (table === undefined) return;
        const count = Math.max(1, op.count ?? 1);
        const at = Math.max(0, Math.min(op.column, table.columns.length));
        const addedCols: TrackedColumn[] = [];
        for (let i = 0; i < count; i += 1) {
          const col: TrackedColumn = {
            key: this.#freshSyntheticKey("col"),
            tableKey: table.key,
          };
          addedCols.push(col);
          this.#colByKey.set(col.key, col);
        }
        table.columns.splice(at, 0, ...addedCols);
        if (meta.insertedAfterColKey !== undefined) {
          const keys = addedCols.map((c) => c.key);
          const existing = this.#putAfterCol.get(meta.insertedAfterColKey);
          if (existing === undefined) {
            this.#putAfterCol.set(meta.insertedAfterColKey, keys);
          } else {
            existing.push(...keys);
          }
        }
        this.#syncTableCellsFromAfter(
          table,
          op.blockId,
          meta.after,
          recorded,
          stepIdx,
        );
        return;
      }
      case DOCUMENT_OP_TYPES.DELETE_COLUMN: {
        const anchorPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (anchorPara === undefined) return;
        const table = this.#enclosingTableOf(anchorPara.containerKey);
        if (table === undefined) return;
        const count = Math.max(1, op.count ?? 1);
        if (op.revision !== undefined) {
          const liveTable =
            meta.after === undefined
              ? undefined
              : this.#liveTableOf(table, meta.after, op.blockId);
          if (
            liveTable !== undefined &&
            placedTable(liveTable).columnCount === table.columns.length
          ) {
            return;
          }
          if (liveTable === undefined) {
            const deletedLive = this.#removeTable(table);
            for (const key of deletedLive)
              this.#indexStepForBlock(key, stepIdx);
            recorded.deletedLiveIds = deletedLive;
            return;
          }
        }
        if (table.columns.length <= count) {
          const deletedLive = this.#removeTable(table);
          for (const key of deletedLive) this.#indexStepForBlock(key, stepIdx);
          recorded.deletedLiveIds = deletedLive;
          return;
        }
        const start = Math.max(
          0,
          Math.min(op.column, table.columns.length - 1),
        );
        const removed = table.columns.slice(start, start + count);
        const beforeKey = table.columns[start - 1]?.key;
        const afterKey = table.columns[start + count]?.key;
        for (const col of removed) {
          this.#goneCol.set(col.key, {
            tableKey: table.key,
            before: beforeKey,
            after: afterKey,
          });
          this.#colByKey.delete(col.key);
        }
        table.columns.splice(start, count);
        this.#syncTableCellsFromAfter(
          table,
          op.blockId,
          meta.after,
          recorded,
          stepIdx,
        );
        return;
      }
      case DOCUMENT_OP_TYPES.MERGE_CELLS:
      case DOCUMENT_OP_TYPES.SPLIT_CELL:
      case DOCUMENT_OP_TYPES.SET_TABLE_ROWS:
      case DOCUMENT_OP_TYPES.SET_TABLE_GRID:
      case DOCUMENT_OP_TYPES.SET_TABLE: {
        const anchorPara = this.#paragraphByLiveId.get(idKey(op.blockId));
        if (anchorPara === undefined) return;
        const table = this.#enclosingTableOf(anchorPara.containerKey);
        if (table === undefined) return;
        this.#syncTableCellsFromAfter(
          table,
          op.blockId,
          meta.after,
          recorded,
          stepIdx,
        );
        return;
      }
      // Structural operations not yet wired to the translator: fail loudly.
      case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
      case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS:
        panic(
          "BatchAddressTranslator does not yet translate this structural operation",
          { type: op.type },
        );
      default: {
        const exhaustive: never = op;
        return exhaustive;
      }
    }
  }

  #reconcileRemovedParagraphs(
    op: DocumentOp,
    effect: SequencedOpEffect | undefined,
    meta: Pick<
      BatchAppliedStep,
      | "before"
      | "after"
      | "hasLiveParagraph"
      | "candidateRemovedIds"
      | "paragraphIdentity"
    >,
    recorded: RecordedOp,
    stepIdx: number,
  ): void {
    // A tracked deletion/join or `RESOLVE_REVISION` retracting a same-author
    // pending insertion can remove paragraphs (or rename the preceding
    // paragraph under `deletedFinalHoldsPrevious`) immediately. Check only
    // the operation's own candidate targets (O(1) per op, never walking the
    // whole story).
    const isLive =
      meta.hasLiveParagraph ??
      (meta.after !== undefined
        ? (id: string) =>
            locateParagraphThroughTextBoxes(meta.after!, this.#story, id) !==
            undefined
        : undefined);
    if (isLive === undefined) return;
    const candidateKeys = new Set<string>(opBlockKeys(op, effect));
    if (meta.candidateRemovedIds !== undefined) {
      for (const id of meta.candidateRemovedIds) candidateKeys.add(idKey(id));
    }
    const identity = meta.paragraphIdentity;
    if (identity !== undefined) {
      candidateKeys.add(idKey(identity.blockId));
      if (
        identity.type === "joined" ||
        identity.type === "deletedFinalHoldsPrevious"
      ) {
        candidateKeys.add(idKey(identity.retiredBlockId));
      }
    }
    // For `RESOLVE_REVISION`, a retracted pending insertion can also retire an
    // immediate neighbor of the targeted paragraph.
    if (op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION) {
      for (const key of [...candidateKeys]) {
        const para = this.#paragraphByLiveId.get(key);
        if (para === undefined) continue;
        const list = this.#containers.get(para.containerKey);
        if (list === undefined) continue;
        const at = list.indexOf(para);
        const prev = at > 0 ? list[at - 1] : undefined;
        const next = at >= 0 ? list[at + 1] : undefined;
        if (prev?.kind === "paragraph") candidateKeys.add(idKey(prev.id));
        if (next?.kind === "paragraph") candidateKeys.add(idKey(next.id));
      }
    }
    const removed: TrackedParagraph[] = [];
    for (const key of candidateKeys) {
      const para = this.#paragraphByLiveId.get(key);
      if (para !== undefined && !isLive(para.id)) removed.push(para);
    }
    if (removed.length === 0) return;
    if (
      op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS &&
      identity?.type === "joined" &&
      meta.before !== undefined &&
      meta.after !== undefined
    ) {
      // The deletion withdrew the author's own pending break, so the struck
      // words now stand before those of the paragraph after it.
      const lengthIn = (document: Document) => {
        const located = locateParagraphThroughTextBoxes(
          document,
          this.#story,
          identity.blockId,
        );
        return located === undefined
          ? undefined
          : paragraphLength(located.paragraph);
      };
      const [own, joined] = [lengthIn(meta.before), lengthIn(meta.after)];
      if (own !== undefined && joined !== undefined) {
        const key = idKey(identity.blockId);
        recorded.prefixedLiveBlock = { key, length: joined - own };
        this.#indexStepForBlock(key, stepIdx);
      }
    }
    const deletedLive = new Set<string>();
    const retired =
      identity?.type === "deletedFinalHoldsPrevious"
        ? removed.find((p) => idKey(p.id) === idKey(identity.retiredBlockId))
        : undefined;
    for (const para of removed) {
      if (para === retired) continue;
      const liveKey = idKey(para.id);
      deletedLive.add(liveKey);
      this.#indexStepForBlock(liveKey, stepIdx);
      this.#removeBlock(para);
    }
    if (
      retired !== undefined &&
      identity?.type === "deletedFinalHoldsPrevious"
    ) {
      const surviving = this.#paragraphByLiveId.get(idKey(identity.blockId));
      if (surviving !== undefined) {
        deletedLive.add(idKey(surviving.id));
        this.#removeBlock(surviving);
        const retiredOldKey = idKey(retired.id);
        recorded.deletedLiveIds = deletedLive;
        recorded.renamedLiveBlock = {
          fromKey: retiredOldKey,
          toId: identity.blockId,
        };
        this.#indexStepForBlock(retiredOldKey, stepIdx);
        this.#indexStepForBlock(idKey(surviving.id), stepIdx);
        this.#paragraphByLiveId.delete(retiredOldKey);
        retired.id = identity.blockId;
        this.#paragraphByLiveId.set(idKey(retired.id), retired);
        return;
      }
      // If `surviving` was already removed above, retire `retired` too.
      const retiredKey = idKey(retired.id);
      deletedLive.add(retiredKey);
      this.#indexStepForBlock(retiredKey, stepIdx);
      this.#removeBlock(retired);
    }
    recorded.deletedLiveIds = deletedLive;
  }

  #removeBlock(block: TrackedBlock): void {
    const list = this.#containers.get(block.containerKey);
    if (list === undefined) return;
    const at = list.indexOf(block);
    if (at < 0) return;
    this.#gone.set(block.key, {
      type: "deleted",
      containerKey: block.containerKey,
      before: list[at - 1]?.key,
      after: list[at + 1]?.key,
    });
    list.splice(at, 1);
    this.#blockByKey.delete(block.key);
    if (block.kind === "paragraph") {
      this.#paragraphByKey.delete(block.key);
      this.#paragraphByLiveId.delete(idKey(block.id));
    }
  }

  #moveBlock(block: TrackedBlock, containerKey: string): void {
    if (block.containerKey === containerKey) return;
    const from = this.#containers.get(block.containerKey);
    const at = from?.indexOf(block) ?? -1;
    if (at >= 0) from?.splice(at, 1);
    block.containerKey = containerKey;
    this.#containers.get(containerKey)?.push(block);
  }

  #rebuildTableCellContainerKeys(table: TrackedTable): void {
    table.cellContainerKeys = table.rows.flatMap((row) =>
      row.cells.map((cell) => cell.containerKey),
    );
  }

  /** Remove a block and everything in it; the live paragraph keys that went. */
  #removeBlockWhole(block: TrackedBlock): Set<string> {
    if (block.kind === "table") return this.#removeTable(block);
    if (block.kind === "paragraph") {
      this.#removeBlock(block);
      return new Set([idKey(block.id)]);
    }
    const deletedLive = new Set<string>();
    for (const child of [
      ...(this.#containers.get(block.childContainerKey) ?? []),
    ])
      for (const id of this.#removeBlockWhole(child)) deletedLive.add(id);
    this.#removeBlock(block);
    this.#containers.delete(block.childContainerKey);
    this.#wrapperByContainer.delete(block.childContainerKey);
    return deletedLive;
  }

  #removeCell(cell: TrackedCell): Set<string> {
    const deletedLive = new Set<string>();
    for (const child of [...(this.#containers.get(cell.containerKey) ?? [])])
      for (const id of this.#removeBlockWhole(child)) deletedLive.add(id);
    this.#containers.delete(cell.containerKey);
    this.#cellByContainerKey.delete(cell.containerKey);
    this.#cellByKey.delete(cell.key);
    return deletedLive;
  }

  /**
   * The table in `after`, found by the paragraph the operation named or, once
   * that left with its row or column, by any other the table holds.
   */
  #liveTableOf(
    table: TrackedTable,
    after: Document,
    hintBlockId: string,
  ): Table | undefined {
    const named = findLiveTableInDocument(after, this.#story, hintBlockId);
    if (named !== undefined) return named;
    for (const cell of table.rows.flatMap(({ cells }) => cells)) {
      const para = this.#ownParagraphIn(cell.containerKey);
      if (para === undefined) continue;
      const found = findLiveTableInDocument(after, this.#story, para.id);
      if (found !== undefined) return found;
    }
    return undefined;
  }

  #syncTableCellsFromAfter(
    table: TrackedTable,
    hintBlockId: string,
    after: Document | undefined,
    recorded: RecordedOp,
    stepIdx: number,
    extraOldCells: readonly TrackedCell[] = [],
  ): void {
    if (after === undefined) return;
    const liveTable = this.#liveTableOf(table, after, hintBlockId);
    if (liveTable === undefined) return;

    const oldCells = new Set<TrackedCell>([
      ...table.rows.flatMap(({ cells }) => cells),
      ...extraOldCells,
    ]);
    const keptCells = new Set<TrackedCell>();
    // A live cell is the tracked cell whose blocks it still holds.
    const trackedCellOf = (liveCell: TableCell): TrackedCell | undefined => {
      for (const block of liveCell.content) {
        const tracked = this.#trackedBlockOf(block);
        const cell =
          tracked === undefined
            ? undefined
            : this.#cellByContainerKey.get(tracked.containerKey);
        if (cell !== undefined && oldCells.has(cell) && !keptCells.has(cell))
          return cell;
      }
      return undefined;
    };

    // Ensure `table.columns` has at least the live table's column count.
    const live = placedTable(liveTable);
    while (table.columns.length < live.columnCount) {
      const col: TrackedColumn = {
        key: this.#freshSyntheticKey("col"),
        tableKey: table.key,
      };
      table.columns.push(col);
      this.#colByKey.set(col.key, col);
    }

    const oldRows = [...table.rows];
    const nextRows: TrackedRow[] = [];
    const keptRows = new Set<TrackedRow>();
    /** The live blocks of each surviving cell, in document order. */
    const blocksByCell = new Map<TrackedCell, TrackedBlock[]>();

    for (const [r, { cells: liveCells }] of live.rows.entries()) {
      // Match the live row to the existing `TrackedRow` whose surviving cell(s)
      // still live in it (so collapsing an interior row retires that
      // interior row rather than shifting keys off the end).
      let trackedRow: TrackedRow | undefined;
      for (const { cell: liveCell } of liveCells) {
        const oldCell = trackedCellOf(liveCell);
        const candidate =
          oldCell === undefined
            ? undefined
            : this.#rowByKey.get(oldCell.rowKey);
        if (candidate !== undefined && !keptRows.has(candidate)) {
          trackedRow = candidate;
          break;
        }
      }
      if (trackedRow === undefined) {
        const positional = oldRows[r];
        if (positional !== undefined && !keptRows.has(positional)) {
          trackedRow = positional;
        } else {
          trackedRow = {
            key: this.#freshSyntheticKey("row"),
            tableKey: table.key,
            cells: [],
          };
          this.#rowByKey.set(trackedRow.key, trackedRow);
        }
      }
      keptRows.add(trackedRow);
      nextRows.push(trackedRow);
      const nextCells: TrackedCell[] = [];
      for (const { cell: liveCell, column: col, span } of liveCells) {
        const colStartKey =
          table.columns[col]?.key ??
          table.columns.at(-1)?.key ??
          this.#freshSyntheticKey("col");
        const colEndKey = table.columns[col + span - 1]?.key ?? colStartKey;
        const matched = trackedCellOf(liveCell);
        if (matched !== undefined) {
          keptCells.add(matched);
          matched.rowKey = trackedRow.key;
          matched.colStartKey = colStartKey;
          matched.colEndKey = colEndKey;
          matched.continuesMerge = continuesVerticalMerge(liveCell);
          nextCells.push(matched);
          // Every block of the surviving cell keeps its identity, also one a
          // merge moved in from an absorbed cell; only a new one registers.
          const blocks: TrackedBlock[] = [];
          for (const block of liveCell.content) {
            const existing = this.#trackedBlockOf(block);
            if (existing !== undefined) {
              this.#moveBlock(existing, matched.containerKey);
              blocks.push(existing);
              continue;
            }
            const added = this.#registerBlock(block, matched.containerKey);
            if (added !== undefined) blocks.push(added);
          }
          blocksByCell.set(matched, blocks);
        } else {
          const cellKey = this.#freshSyntheticKey("cell");
          const cellContainerKey = `${table.key}:${cellKey}`;
          const createdCell: TrackedCell = {
            key: cellKey,
            tableKey: table.key,
            rowKey: trackedRow.key,
            containerKey: cellContainerKey,
            colStartKey,
            colEndKey,
            continuesMerge: continuesVerticalMerge(liveCell),
          };
          nextCells.push(createdCell);
          this.#cellByKey.set(cellKey, createdCell);
          this.#cellByContainerKey.set(cellContainerKey, createdCell);
          if (!createdCell.continuesMerge) {
            // A split shows the cell a merge hid: from here on its paragraphs
            // can be named, as in a snapshot taken now.
            if (recorded.op.type === DOCUMENT_OP_TYPES.SPLIT_CELL)
              for (const block of liveCell.content)
                for (const { id } of paraIdsInBlock(block))
                  this.#unaddressable.delete(idKey(id));
            this.#registerContainer(cellContainerKey, liveCell.content);
          } else {
            this.#containers.set(cellContainerKey, []);
          }
        }
      }
      trackedRow.cells = nextCells;
    }

    // Retire any old rows that collapsed (e.g. a merge or column deletion
    // left an interior or trailing continuation-only row empty), preserving
    // their before/after neighbors in the pre-op row order.
    for (let i = 0; i < oldRows.length; i += 1) {
      const oldRow = oldRows[i]!;
      if (keptRows.has(oldRow)) continue;
      this.#goneRow.set(oldRow.key, {
        tableKey: table.key,
        before: oldRows[i - 1]?.key,
        after: oldRows[i + 1]?.key,
      });
      this.#rowByKey.delete(oldRow.key);
    }
    table.rows = nextRows;

    // Remove cells that disappeared (from direct deleteColumn or mergeCells).
    const deletedLive = new Set<string>(recorded.deletedLiveIds ?? []);
    for (const oldCell of oldCells) {
      const kept = blocksByCell.get(oldCell);
      if (kept !== undefined) {
        const standing = new Set(kept);
        for (const block of [
          ...(this.#containers.get(oldCell.containerKey) ?? []),
        ]) {
          if (standing.has(block)) continue;
          for (const id of this.#removeBlockWhole(block)) deletedLive.add(id);
        }
        this.#containers.set(oldCell.containerKey, kept);
        continue;
      }
      for (const id of this.#removeCell(oldCell)) deletedLive.add(id);
    }
    this.#rebuildTableCellContainerKeys(table);
    if (deletedLive.size > 0) {
      for (const key of deletedLive) this.#indexStepForBlock(key, stepIdx);
      recorded.deletedLiveIds = deletedLive;
    }
  }

  #removeTable(table: TrackedTable): Set<string> {
    const deletedLive = new Set<string>();
    this.#removeBlock(table);
    this.#tableByKey.delete(table.key);
    for (const row of table.rows) {
      this.#rowByKey.delete(row.key);
      for (const cell of row.cells) {
        for (const id of this.#removeCell(cell)) deletedLive.add(id);
      }
    }
    for (const col of table.columns) {
      this.#colByKey.delete(col.key);
    }
    return deletedLive;
  }

  #joinParagraph(retired: TrackedParagraph, survivor: TrackedParagraph): void {
    const list = this.#containers.get(retired.containerKey);
    if (list !== undefined) {
      const at = list.indexOf(retired);
      if (at >= 0) list.splice(at, 1);
    }
    this.#gone.set(retired.key, { type: "joined", into: survivor.key });
    this.#blockByKey.delete(retired.key);
    this.#paragraphByKey.delete(retired.key);
    this.#paragraphByLiveId.delete(idKey(retired.id));
  }

  #recordPutAfter(anchorKey: string, keys: readonly string[]): void {
    const existing = this.#putAfter.get(anchorKey);
    if (existing === undefined) this.#putAfter.set(anchorKey, [...keys]);
    else existing.push(...keys);
  }

  #prependPutAfter(anchorKey: string, keys: readonly string[]): void {
    const existing = this.#putAfter.get(anchorKey);
    if (existing === undefined) this.#putAfter.set(anchorKey, [...keys]);
    else existing.unshift(...keys);
  }

  /**
   * Bind a snapshot paragraph to its enclosing table, row, column span, and
   * cell (batch rule "Tables"). Call in Phase A before any batch step mutates the
   * document.
   */
  bindTableStructure(
    snapshotBlockId: string,
  ): TableStructureBinding | undefined {
    const para = this.#paragraphByKey.get(idKey(snapshotBlockId));
    if (para === undefined) return undefined;
    const cell = this.#enclosingCellOf(para.containerKey);
    if (cell === undefined) return undefined;
    let outermostTableKey = cell.tableKey;
    for (;;) {
      const table = this.#tableByKey.get(outermostTableKey);
      const outer =
        table === undefined
          ? undefined
          : this.#enclosingTableOf(table.containerKey);
      if (outer === undefined) break;
      outermostTableKey = outer.key;
    }
    return {
      tableKey: cell.tableKey,
      outermostTableKey,
      rowKey: cell.rowKey,
      colStartKey: cell.colStartKey,
      colEndKey: cell.colEndKey,
      cellKey: cell.key,
    };
  }

  /** Translate a snapshot table binding to any surviving paragraph in it. */
  translateTable(tableKey: string): TranslationResult<LiveBlockAddress> {
    const table = this.#tableByKey.get(tableKey);
    if (table === undefined) return { status: "missingBlock" };
    const para = this.#ownParagraphOfTable(table);
    if (para === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: para.id } };
  }

  #paragraphInRow(row: TrackedRow): TrackedParagraph | undefined {
    for (const cell of shownCellsFirst(row.cells)) {
      const para = this.#ownParagraphIn(cell.containerKey);
      if (para !== undefined) return para;
    }
    return undefined;
  }

  /** Translate a snapshot row binding to any surviving paragraph in that row. */
  translateTableRow(
    tableKey: string,
    rowKey: string,
  ): TranslationResult<LiveBlockAddress> {
    if (!this.#tableByKey.has(tableKey)) return { status: "missingBlock" };
    const row = this.#rowByKey.get(rowKey);
    if (row === undefined) return { status: "missingBlock" };
    const para = this.#paragraphInRow(row);
    if (para === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: para.id } };
  }

  /**
   * Translate a row insertion gap (`before` / `after` a snapshot row) to its
   * current live anchor row and side (batch rules "Gaps" and "Tables").
   */
  translateTableRowGap(
    tableKey: string,
    rowKey: string,
    side: "before" | "after",
  ): TranslationResult<LiveTableRowGapAddress> {
    const table = this.#tableByKey.get(tableKey);
    if (table === undefined || table.rows.length === 0) {
      return { status: "missingBlock" };
    }
    if (side === "before") return this.#rowGapBefore(table, rowKey);
    const put = this.#putAfterRow.get(rowKey) ?? [];
    let lastStanding: string | undefined;
    for (const candidate of put) {
      if (this.#rowByKey.has(candidate)) lastStanding = candidate;
    }
    const target = lastStanding ?? put.at(-1) ?? rowKey;
    return this.#rowGapAfter(table, target);
  }

  #rowGapAfter(
    table: TrackedTable,
    rowKey: string,
  ): TranslationResult<LiveTableRowGapAddress> {
    const standing = this.#rowByKey.get(rowKey);
    if (standing !== undefined) {
      const para = this.#paragraphInRow(standing);
      if (para !== undefined) {
        return { status: "ok", address: { side: "after", blockId: para.id } };
      }
    }
    const gone = this.#goneRow.get(rowKey);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.before !== undefined) return this.#rowGapAfter(table, gone.before);
    const first = table.rows.at(0);
    const para = first === undefined ? undefined : this.#paragraphInRow(first);
    if (para === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { side: "before", blockId: para.id } };
  }

  #rowGapBefore(
    table: TrackedTable,
    rowKey: string,
  ): TranslationResult<LiveTableRowGapAddress> {
    const standing = this.#rowByKey.get(rowKey);
    if (standing !== undefined) {
      const para = this.#paragraphInRow(standing);
      if (para !== undefined) {
        return { status: "ok", address: { side: "before", blockId: para.id } };
      }
    }
    const gone = this.#goneRow.get(rowKey);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.after !== undefined) return this.#rowGapBefore(table, gone.after);
    const last = table.rows.at(-1);
    const para = last === undefined ? undefined : this.#paragraphInRow(last);
    if (para === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { side: "after", blockId: para.id } };
  }

  #paragraphForColumn(
    table: TrackedTable,
    colKey: string,
  ): TrackedParagraph | undefined {
    const cells = shownCellsFirst(table.rows.flatMap((row) => row.cells));
    for (const cell of cells) {
      if (cell.colStartKey === colKey) {
        const para = this.#ownParagraphIn(cell.containerKey);
        if (para !== undefined) return para;
      }
    }
    const colIndex = table.columns.findIndex((c) => c.key === colKey);
    if (colIndex >= 0) {
      for (const cell of cells) {
        const startIdx = table.columns.findIndex(
          (c) => c.key === cell.colStartKey,
        );
        const endIdx = table.columns.findIndex((c) => c.key === cell.colEndKey);
        if (startIdx >= 0 && startIdx <= colIndex && colIndex <= endIdx) {
          const para = this.#ownParagraphIn(cell.containerKey);
          if (para !== undefined) return para;
        }
      }
    }
    return this.#ownParagraphOfTable(table);
  }

  /** Translate a snapshot column binding to its live grid index (batch rule "Tables"). */
  translateTableColumn(
    tableKey: string,
    colKey: string,
  ): TranslationResult<LiveTableColumnAddress> {
    const table = this.#tableByKey.get(tableKey);
    if (table === undefined) return { status: "missingBlock" };
    const colIndex = table.columns.findIndex((c) => c.key === colKey);
    if (colIndex < 0) return { status: "missingBlock" };
    const para = this.#paragraphForColumn(table, colKey);
    if (para === undefined) return { status: "missingBlock" };
    return {
      status: "ok",
      address: { blockId: para.id, columnIndex: colIndex },
    };
  }

  /**
   * Translate a column insertion gap (`before` / `after` a snapshot column) to
   * its live grid insertion index `0..table.columns.length` (batch rule "Tables").
   */
  translateTableColumnGap(
    tableKey: string,
    colKey: string,
    side: "before" | "after",
  ): TranslationResult<LiveTableColumnAddress> {
    const table = this.#tableByKey.get(tableKey);
    if (table === undefined || table.columns.length === 0) {
      return { status: "missingBlock" };
    }
    const para = this.#ownParagraphOfTable(table);
    if (para === undefined) return { status: "missingBlock" };
    if (side === "before") {
      const idx = this.#colGapBefore(table, colKey);
      if (idx === undefined) return { status: "missingBlock" };
      return { status: "ok", address: { blockId: para.id, columnIndex: idx } };
    }
    const put = this.#putAfterCol.get(colKey) ?? [];
    let lastStanding: string | undefined;
    for (const candidate of put) {
      if (this.#colByKey.has(candidate)) lastStanding = candidate;
    }
    const target = lastStanding ?? put.at(-1) ?? colKey;
    const idx = this.#colGapAfter(table, target);
    if (idx === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: para.id, columnIndex: idx } };
  }

  #colGapAfter(table: TrackedTable, colKey: string): number | undefined {
    const idx = table.columns.findIndex((c) => c.key === colKey);
    if (idx >= 0) return idx + 1;
    const gone = this.#goneCol.get(colKey);
    if (gone === undefined) return undefined;
    if (gone.before !== undefined) return this.#colGapAfter(table, gone.before);
    return 0;
  }

  #colGapBefore(table: TrackedTable, colKey: string): number | undefined {
    const idx = table.columns.findIndex((c) => c.key === colKey);
    if (idx >= 0) return idx;
    const gone = this.#goneCol.get(colKey);
    if (gone === undefined) return undefined;
    if (gone.after !== undefined) return this.#colGapBefore(table, gone.after);
    return table.columns.length;
  }

  /** Translate a snapshot cell binding to any surviving paragraph in that cell. */
  translateTableCell(
    tableKey: string,
    cellKey: string,
  ): TranslationResult<LiveBlockAddress> {
    if (!this.#tableByKey.has(tableKey)) return { status: "missingBlock" };
    const cell = this.#cellByKey.get(cellKey);
    if (cell === undefined) return { status: "missingBlock" };
    const para = this.#ownParagraphIn(cell.containerKey);
    if (para === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: para.id } };
  }

  /** Translate a snapshot block id to its current live block id (batch rule "Paragraph identity"). */
  translateBlock(snapshotBlockId: string): TranslationResult<LiveBlockAddress> {
    const standing = this.#paragraphByKey.get(idKey(snapshotBlockId));
    if (standing === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: standing.id } };
  }

  /** Whether no operation of the batch has touched a snapshot paragraph. */
  isUntouched(snapshotBlockId: string): boolean {
    return !this.#opsByBlock.has(idKey(snapshotBlockId));
  }

  /**
   * Translate a snapshot range `[start, end)` to its current live range
   * (batch rule "Ranges and offsets"). Non-empty ranges survive iff every character still stands,
   * contiguous, in one paragraph, with nothing inserted strictly inside; never
   * narrowed. Empty ranges translate as a point.
   */
  translateRange(
    snapshotBlockId: string,
    start: number,
    end: number,
  ): TranslationResult<LiveRangeAddress> {
    if (start === end) {
      const point = this.translatePoint(snapshotBlockId, start);
      if (point.status !== "ok") return point;
      return {
        status: "ok",
        address: {
          blockId: point.address.blockId,
          start: point.address.offset,
          end: point.address.offset,
        },
      };
    }
    let current: TextRange = {
      story: this.#story,
      blockId: snapshotBlockId,
      from: start,
      to: end,
    };
    let cursor = -1;
    for (;;) {
      const currentKey = idKey(current.blockId);
      const indices = this.#opsByBlock.get(currentKey);
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.#opsLog[nextIdx] ??
        panic("Missing recorded batch op", { nextIdx });
      if (
        entry.deletedLiveIds?.has(currentKey) ||
        entry.emptiedLiveBlock?.key === currentKey
      )
        return { status: "removedContent" };
      if (entry.renamedLiveBlock?.fromKey === currentKey) {
        current = {
          story: current.story,
          blockId: entry.renamedLiveBlock.toId,
          from: current.from,
          to: current.to,
        };
        cursor = nextIdx;
        continue;
      }
      if (entry.prefixedLiveBlock?.key === currentKey) {
        const { length } = entry.prefixedLiveBlock;
        current = {
          ...current,
          from: current.from + length,
          to: current.to + length,
        };
        cursor = nextIdx;
        continue;
      }
      const references = entry.removedReferences?.get(currentKey);
      if (references !== undefined) {
        current = {
          ...current,
          from: offsetPastRemoved(current.from, references),
          to: offsetPastRemoved(current.to, references),
        };
        cursor = nextIdx;
        continue;
      }
      const mapped = mapRangeOverOp(current, entry.op, entry.effect);
      if (mapped.status !== "ok") return mapped;
      current = mapped.range;
      cursor = nextIdx;
    }
    return {
      status: "ok",
      address: {
        blockId: current.blockId,
        start: current.from,
        end: current.to,
      },
    };
  }

  /**
   * Translate a snapshot point `(snapshotBlockId, offset)` to its current live
   * position (batch rule "Ranges and offsets"). Uses one uniform live-deletion check across all
   * deletion forms: if an entry deletes the live paragraph the point is in, it
   * returns `missingBlock`.
   */
  translatePoint(
    snapshotBlockId: string,
    offset: number,
    zeroWidthBefore?: number,
  ): TranslationResult<LivePointAddress> {
    let point: TextPosition = {
      story: this.#story,
      blockId: snapshotBlockId,
      offset,
      ...(zeroWidthBefore === undefined ? {} : { zeroWidthBefore }),
    };
    let cursor = -1;
    for (;;) {
      const currentKey = idKey(point.blockId);
      const indices = this.#opsByBlock.get(currentKey);
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.#opsLog[nextIdx] ??
        panic("Missing recorded batch op", { nextIdx });
      if (entry.deletedLiveIds?.has(currentKey))
        return { status: "missingBlock" };
      if (entry.emptiedLiveBlock?.key === currentKey) {
        if (!entry.emptiedLiveBlock.hadWords) {
          cursor = nextIdx;
          continue;
        }
        return { status: "removedContent" };
      }
      if (entry.renamedLiveBlock?.fromKey === currentKey) {
        point = {
          story: point.story,
          blockId: entry.renamedLiveBlock.toId,
          offset: point.offset,
          ...(point.zeroWidthBefore === undefined
            ? {}
            : { zeroWidthBefore: point.zeroWidthBefore }),
        };
        cursor = nextIdx;
        continue;
      }
      if (entry.prefixedLiveBlock?.key === currentKey) {
        point = {
          ...point,
          offset: point.offset + entry.prefixedLiveBlock.length,
        };
        cursor = nextIdx;
        continue;
      }
      const references = entry.removedReferences?.get(currentKey);
      if (references !== undefined) {
        point = {
          story: point.story,
          blockId: point.blockId,
          offset: offsetPastRemoved(point.offset, references),
        };
        cursor = nextIdx;
        continue;
      }
      const { op, effect } = entry;
      // An offset names the character after it, and goes with it.
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
        op.revision === undefined &&
        idKey(op.from.blockId) === currentKey &&
        op.from.offset <= point.offset &&
        point.offset < op.to.offset
      )
        return { status: "removedContent" };
      const mapped = mapPositionOverOp(point, op, effect, "after");
      if (mapped === undefined) return { status: "removedContent" };
      point = mapped;
      cursor = nextIdx;
    }
    return {
      status: "ok",
      address: {
        blockId: point.blockId,
        offset: point.offset,
        ...(point.zeroWidthBefore === undefined
          ? {}
          : { zeroWidthBefore: point.zeroWidthBefore }),
      },
    };
  }

  /**
   * Translate a snapshot block-insertion gap to its live anchor (batch rule
   * "Gaps"). `besideTableKey` names the table an insertion goes beside through
   * a paragraph in it: the gap stays beside that table once the paragraph is
   * gone. `opensComment` tells whether a comment starts right before the table
   * that holds a live paragraph.
   */
  translateGap(
    snapshotBlockId: string,
    side: "before" | "after",
    besideTableKey?: string,
    opensComment: (blockId: string) => boolean = () => false,
  ): TranslationResult<LiveGapAddress> {
    const named = idKey(snapshotBlockId);
    const key =
      besideTableKey !== undefined &&
      !this.#blockByKey.has(named) &&
      this.#gone.get(named)?.type !== "joined"
        ? besideTableKey
        : named;
    if (side === "before") return this.#gapBefore(key, opensComment);
    const put = this.#putAfter.get(named) ?? [];
    let lastStanding: TrackedBlock | undefined;
    for (const candidateKey of put) {
      const standing = this.#blockByKey.get(candidateKey);
      if (standing !== undefined) lastStanding = standing;
    }
    const targetKey = lastStanding?.key ?? put.at(-1) ?? key;
    return this.#gapAfter(targetKey);
  }

  #isNestedTable(block: TrackedBlock): boolean {
    return (
      block.kind === "table" &&
      this.#enclosingCellOf(block.containerKey) !== undefined
    );
  }

  #gapAfter(key: string): TranslationResult<LiveGapAddress> {
    const standing = this.#blockByKey.get(key);
    if (standing !== undefined) {
      const address = this.#gapAddressOf(standing, "after");
      return address === undefined
        ? { status: "missingBlock" }
        : { status: "ok", address };
    }
    const gone = this.#gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.#gapAfter(gone.into);
    if (gone.before !== undefined) {
      const beforeBlock = this.#blockByKey.get(gone.before);
      if (
        beforeBlock !== undefined &&
        this.#isNestedTable(beforeBlock) &&
        gone.after !== undefined
      ) {
        return this.#gapBefore(gone.after);
      }
      return this.#gapAfter(gone.before);
    }
    const first = this.#containers.get(gone.containerKey)?.at(0);
    if (first === undefined) return { status: "missingBlock" };
    const address = this.#gapAddressOf(first, "before");
    return address === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address };
  }

  /**
   * The place before the comment starts that stand right before `table`, named
   * from the block before them: a block put before a paragraph that is gone
   * was put before the comment that paragraph, or the table, opens.
   */
  #gapBeforeCommentOn(
    table: TrackedBlock,
    opensComment: (blockId: string) => boolean,
  ): LiveGapAddress | undefined {
    const first = this.#paragraphOfBlock(table, "first");
    if (first === undefined || !opensComment(first.id)) return undefined;
    const list = this.#containers.get(table.containerKey) ?? [];
    const previous = list[list.indexOf(table) - 1];
    return previous === undefined
      ? undefined
      : this.#gapAddressOf(previous, "after");
  }

  #gapBefore(
    key: string,
    opensComment: (blockId: string) => boolean = () => false,
  ): TranslationResult<LiveGapAddress> {
    const standing = this.#blockByKey.get(key);
    if (standing !== undefined) {
      const address = this.#gapAddressOf(standing, "before");
      return address === undefined
        ? { status: "missingBlock" }
        : { status: "ok", address };
    }
    const gone = this.#gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.#gapBefore(gone.into, opensComment);
    if (gone.after !== undefined) {
      const afterBlock = this.#blockByKey.get(gone.after);
      if (
        afterBlock !== undefined &&
        this.#isNestedTable(afterBlock) &&
        gone.before !== undefined
      ) {
        return this.#gapAfter(gone.before);
      }
      const outside =
        afterBlock?.kind === "table"
          ? this.#gapBeforeCommentOn(afterBlock, opensComment)
          : undefined;
      return outside === undefined
        ? this.#gapBefore(gone.after, opensComment)
        : { status: "ok", address: outside };
    }
    const last = this.#containers.get(gone.containerKey)?.at(-1);
    if (last === undefined) return { status: "missingBlock" };
    const address = this.#gapAddressOf(last, "after");
    return address === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address };
  }
}
