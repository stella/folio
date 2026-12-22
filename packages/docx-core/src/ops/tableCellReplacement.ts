import { NO_READER_CAPTURES } from "../model/content";
import type {
  Paragraph,
  ParagraphContent,
  Table,
  TableCell,
} from "../model/document";
import type {
  TableGeometryCellReplacement,
  TableGeometryNativeMove,
  TableGeometrySharedMove,
} from "../model/formatting";
import { structurallyEqual } from "./equality";
import { bookmarkHandoffsMatch, idKey, packageBookmarkCensus } from "./ids";
import {
  nativeMoveContent,
  nativeMovesInParagraph,
  pairedNativeCellMoves,
  sharedMoveIdentity,
  splitSharedMoveRange,
} from "./tableNativeMoves";
import { DOCUMENT_OP_TYPES, type DocumentOp, type OpStory } from "./types";

type CellIdentities = { paragraphs: string[]; controls: number[] };

export const emptyMergeCellParagraph = (cell: TableCell) => {
  const paragraph = cell.content.at(0);
  return cell.content.length === 1 &&
    paragraph?.type === "paragraph" &&
    paragraph.content.length === 0
    ? paragraph
    : undefined;
};

const cellIdentities = (
  cells: readonly TableCell[],
  authored?: ReadonlySet<string>,
): CellIdentities => {
  const paragraphs: string[] = [];
  const controls: number[] = [];
  for (const cell of cells) {
    const empty =
      authored === undefined ? undefined : emptyMergeCellParagraph(cell);
    if (
      empty !== undefined &&
      empty.pPrMark === undefined &&
      empty.propertyChanges === undefined &&
      empty.sectionProperties === undefined &&
      empty.reviewCarrier === undefined &&
      (empty.paraId === undefined || !authored?.has(idKey(empty.paraId)))
    )
      continue;
    for (const block of cell.content) {
      if (block.type === "paragraph" && block.paraId !== undefined)
        paragraphs.push(idKey(block.paraId));
      else if (block.type === "blockSdt" && block.properties.id !== undefined)
        controls.push(block.properties.id);
    }
  }
  return { paragraphs, controls };
};

const replacementOwnership = (
  table: Table,
  record: TableGeometryCellReplacement,
  group: readonly number[],
): { source: readonly TableCell[]; replacement: TableCell } | undefined => {
  if (typeof record !== "object" || record === null || !Array.isArray(group))
    return undefined;
  const { insertion, deletions, paragraphs, controls, bookmarks } = record;
  const members = new Set(group);
  if (
    !members.has(insertion) ||
    !Array.isArray(deletions) ||
    deletions.length < 2 ||
    new Set(deletions).size !== deletions.length ||
    deletions.includes(insertion) ||
    !deletions.every((revision) => members.has(revision)) ||
    !Array.isArray(paragraphs) ||
    paragraphs.length === 0 ||
    paragraphs.some(
      (pair) =>
        !Array.isArray(pair) ||
        pair.length !== 2 ||
        pair.some((id) => typeof id !== "string"),
    ) ||
    (controls !== undefined &&
      (!Array.isArray(controls) ||
        controls.some((pair) => !Array.isArray(pair) || pair.length !== 2)))
  )
    return undefined;
  members.delete(insertion);
  for (const deletion of deletions) members.delete(deletion);
  if (
    members.size !== 1 ||
    !table.propertyChanges?.some(({ info }) => members.has(info.id))
  )
    return undefined;
  for (const row of table.rows) {
    const index = row.cells.findIndex(
      ({ structuralChange: change }) =>
        change?.type === "tableCellInsertion" && change.info.id === insertion,
    );
    const replacement = row.cells.at(index);
    if (index < 0 || replacement === undefined) continue;
    const source = row.cells.slice(index + 1, index + 1 + deletions.length);
    if (
      source.length !== deletions.length ||
      !source.every(
        ({ structuralChange: change }, offset) =>
          change?.type === "tableCellDeletion" &&
          change.info.id === deletions.at(offset),
      )
    )
      return undefined;
    if (bookmarks !== undefined) {
      const sourceCensus = packageBookmarkCensus({
        readerCaptures: NO_READER_CAPTURES,
        document: { content: source.flatMap(({ content }) => content) },
      });
      const copyCensus = packageBookmarkCensus({
        readerCaptures: NO_READER_CAPTURES,
        document: { content: replacement.content },
      });
      if (
        !bookmarkHandoffsMatch({
          originals: sourceCensus,
          copies: copyCensus,
          pairs: bookmarks,
        })
      )
        return undefined;
    }
    const originals = cellIdentities(
      source,
      new Set(paragraphs.map(([id]) => idKey(id))),
    );
    const copied = cellIdentities([replacement]);
    const copyIds = new Set(paragraphs.map(([, id]) => idKey(id)));
    const copiedOwners = copied.paragraphs.filter((id) => copyIds.has(id));
    const matches =
      originals.paragraphs.length === paragraphs.length &&
      copiedOwners.length === paragraphs.length &&
      originals.controls.length === (controls?.length ?? 0) &&
      copied.controls.length === (controls?.length ?? 0) &&
      paragraphs.every(
        ([from, to], ordinal) =>
          originals.paragraphs.at(ordinal) === idKey(from) &&
          copiedOwners.at(ordinal) === idKey(to),
      ) &&
      (controls?.every(
        ([from, to], ordinal) =>
          originals.controls.at(ordinal) === from &&
          copied.controls.at(ordinal) === to,
      ) ??
        true);
    return matches ? { source, replacement } : undefined;
  }
  return undefined;
};

export const nativeMovesInCells = (cells: readonly TableCell[]) => {
  const halves = [];
  for (const cell of cells) {
    for (const block of cell.content) {
      if (block.type !== "paragraph") continue;
      const parsed = nativeMovesInParagraph(block.content);
      if (parsed === undefined) return undefined;
      halves.push(...parsed.halves);
    }
  }
  return pairedNativeCellMoves(halves);
};

type NativePosition = { paragraph: Paragraph; index: number };

const movePositions = (
  cells: readonly TableCell[],
  revision: number,
): NativePosition[] =>
  cells.flatMap(({ content }) =>
    content.flatMap((block) =>
      block.type === "paragraph"
        ? block.content.flatMap((node, index) =>
            (node.type === "moveFrom" || node.type === "moveTo") &&
            node.info.id === revision
              ? [{ paragraph: block, index }]
              : [],
          )
        : [],
    ),
  );

type SharedMovementOptions = {
  table: Table;
  source: readonly TableCell[];
  replacement: TableCell;
  move: TableGeometrySharedMove;
  paragraphs: TableGeometryCellReplacement["paragraphs"];
};

const readSharedMovement = ({
  table,
  source,
  replacement,
  move,
  paragraphs,
}: SharedMovementOptions) => {
  const {
    range,
    revision,
    mateRange,
    mateRevision,
    copyRevision,
    startType,
    endType,
  } = sharedMoveIdentity(move);
  const original = movePositions(source, revision);
  const copy = movePositions([replacement], copyRevision);
  const outside = table.rows.flatMap(({ cells }) =>
    cells.filter((cell) => cell !== replacement && !source.includes(cell)),
  );
  const mate = movePositions(outside, mateRevision);
  const rowIndex = table.rows.findIndex(({ cells }) =>
    cells.includes(replacement),
  );
  if (rowIndex < 0) return undefined;
  const row = table.rows.at(rowIndex);
  if (row === undefined) return undefined;
  const first = row.cells.indexOf(replacement);
  const rowBoundaries =
    row.moveRangeMarkers?.filter(({ marker }) => marker.id === range) ?? [];
  const boundaries = (cells: readonly TableCell[], id: number) =>
    cells.flatMap(({ content }) =>
      content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.filter(
              (node) =>
                (node.type === "moveFromRangeStart" ||
                  node.type === "moveFromRangeEnd" ||
                  node.type === "moveToRangeStart" ||
                  node.type === "moveToRangeEnd") &&
                node.id === id,
            )
          : [],
      ),
    );
  const localBoundaries = boundaries([...source, replacement], range);
  const externalBoundaries = boundaries(outside, mateRange);
  if (original.length === 0 && copy.length === 0 && mate.length === 0)
    return rowBoundaries.length === 0 &&
      localBoundaries.length === 0 &&
      externalBoundaries.length === 0
      ? ({ state: "settled" } as const)
      : undefined;
  const from = original.at(0);
  const to = copy.at(0);
  const external = mate.at(0);
  if (
    original.length !== 1 ||
    copy.length !== 1 ||
    mate.length !== 1 ||
    rowBoundaries.length !== 2 ||
    localBoundaries.length !== 0 ||
    externalBoundaries.length !== 2 ||
    from === undefined ||
    to === undefined ||
    external === undefined ||
    from.paragraph.paraId === undefined ||
    to.paragraph.paraId === undefined ||
    external.paragraph.paraId === undefined
  )
    return undefined;
  const fromId = idKey(from.paragraph.paraId);
  const toId = idKey(to.paragraph.paraId);
  if (
    !paragraphs.some(
      ([originalId, temporaryId]) =>
        idKey(originalId) === fromId && idKey(temporaryId) === toId,
    )
  )
    return undefined;
  const opening = rowBoundaries.find(({ index }) => index === first);
  const closing = rowBoundaries.find(
    ({ index }) => index === first + source.length + 1,
  );
  if (
    opening === undefined ||
    closing === undefined ||
    opening.carrierStack !== undefined ||
    closing.carrierStack !== undefined ||
    opening.contentControls !== undefined ||
    closing.contentControls !== undefined
  )
    return undefined;
  const start = opening.marker;
  const end = closing.marker;
  const mateHalf = nativeMovesInParagraph(
    external.paragraph.content,
  )?.halves.find(
    (half) =>
      half.revision === mateRevision &&
      half.range === mateRange &&
      half.name === move.authored.name &&
      half.kind !== move.kind,
  );
  if (
    start?.type !== startType ||
    start.id !== range ||
    start.name !== move.authored.name ||
    start.colFirst !== undefined ||
    start.colLast !== undefined ||
    start.copyOriginAncestors !== undefined ||
    end?.type !== endType ||
    end.id !== range ||
    end.copyOriginAncestors !== undefined ||
    mateHalf === undefined ||
    from.paragraph.content.at(from.index)?.type !== move.kind ||
    to.paragraph.content.at(to.index)?.type !== move.kind
  )
    return undefined;
  return { state: "active", from, to, external, start, end, rowIndex } as const;
};

const matchingMoves = ({
  source,
  replacement,
  moves,
}: {
  source: readonly TableCell[];
  replacement: TableCell;
  moves: TableGeometryCellReplacement["moves"];
}):
  | readonly (readonly [TableGeometryNativeMove, TableGeometryNativeMove])[]
  | undefined => {
  const originals = nativeMovesInCells(source);
  const copies = nativeMovesInCells([replacement]);
  if (originals === undefined || copies === undefined) return undefined;
  const active: (readonly [
    TableGeometryNativeMove,
    TableGeometryNativeMove,
  ])[] = [];
  for (const pair of moves ?? []) {
    const original = originals.some((move) => structurallyEqual(move, pair[0]));
    const copy = copies.some((move) => structurallyEqual(move, pair[1]));
    if (original !== copy) return undefined;
    if (original) active.push(pair);
  }
  return originals.length === active.length && copies.length === active.length
    ? active
    : undefined;
};

export const activeReplacementMoves = (
  table: Table,
  record: TableGeometryCellReplacement,
  group: readonly number[],
) => {
  const ownership = replacementOwnership(table, record, group);
  if (record.sharedMoves !== undefined) {
    const move = record.sharedMoves.at(0);
    if (
      ownership === undefined ||
      record.sharedMoves.length !== 1 ||
      move === undefined
    )
      return undefined;
    return readSharedMovement({
      table,
      ...ownership,
      move,
      paragraphs: record.paragraphs,
    }) === undefined
      ? undefined
      : [];
  }
  return ownership === undefined
    ? undefined
    : matchingMoves({ ...ownership, moves: record.moves });
};

/** Restore the paired start/end to the one surviving physical payload. */
export const repairSharedReplacementRange = ({
  before,
  after,
  record,
  group,
  reject,
}: {
  before: Table;
  after: Table;
  record: TableGeometryCellReplacement;
  group: readonly number[];
  reject: boolean;
}): Table => {
  const move = record.sharedMoves?.at(0);
  if (move === undefined) return after;
  const ownership = replacementOwnership(before, record, group);
  const shared =
    ownership === undefined
      ? undefined
      : readSharedMovement({
          table: before,
          ...ownership,
          move,
          paragraphs: record.paragraphs,
        });
  if (shared?.state !== "active") return after;
  const { revision, copyRevision } = sharedMoveIdentity(move);
  const survivor = reject ? shared.from : shared.to;
  const survivorId = survivor.paragraph.paraId;
  const range = shared.start.id;
  return {
    ...after,
    rows: after.rows.map((row) => {
      if (
        !row.cells.some(({ content }) =>
          content.some(
            (block) =>
              block.type === "paragraph" && block.paraId === survivorId,
          ),
        )
      )
        return row;
      const retained = { ...row };
      const markers = row.moveRangeMarkers?.filter(
        ({ marker }) => marker.id !== range,
      );
      if (markers?.length) retained.moveRangeMarkers = markers;
      else delete retained.moveRangeMarkers;
      return {
        ...retained,
        cells: row.cells.map((cell) => ({
          ...cell,
          content: cell.content.map((block) => {
            if (block.type !== "paragraph" || block.paraId !== survivorId)
              return block;
            return {
              ...block,
              content: block.content.flatMap((node) => {
                if (
                  node.type !== move.kind ||
                  node.info.id !== (reject ? revision : copyRevision)
                )
                  return [node];
                return [
                  shared.start,
                  reject
                    ? node
                    : { ...node, info: { ...node.info, id: revision } },
                  shared.end,
                ];
              }),
            };
          }),
        })),
      };
    }),
  };
};

export const replacementIdentitiesMatch = (
  table: Table,
  record: TableGeometryCellReplacement,
  group: readonly number[],
): boolean => activeReplacementMoves(table, record, group) !== undefined;

type SharedMoveReviewOptions = {
  table: Table;
  record: TableGeometryCellReplacement;
  group: readonly number[];
  selected: ReadonlySet<number>;
  story: OpStory;
};

type SharedMoveDecision =
  | { type: "stale" }
  | { type: "ready"; ids: readonly number[]; edits: DocumentOp[] };

export const sharedReplacementDecision = ({
  table,
  record,
  group,
  selected,
  story,
}: SharedMoveReviewOptions): SharedMoveDecision | undefined => {
  const move = record.sharedMoves?.at(0);
  if (move === undefined) return undefined;
  const { range, revision, mateRange, mateRevision, copyRevision } =
    sharedMoveIdentity(move);
  const ids = [revision, copyRevision, mateRevision];
  if (!ids.some((id) => selected.has(id))) return undefined;
  const ownership = replacementOwnership(table, record, group);
  const shared =
    ownership === undefined
      ? undefined
      : readSharedMovement({
          table,
          ...ownership,
          move,
          paragraphs: record.paragraphs,
        });
  if (shared === undefined) return { type: "stale" };
  if (shared.state === "settled") return undefined;
  const paragraph = shared.external.paragraph;
  const anchor = shared.from.paragraph.paraId;
  if (anchor === undefined || paragraph.paraId === undefined)
    return { type: "stale" };
  const rows = table.rows.map((row, index) => {
    if (index !== shared.rowIndex) return row;
    const copy = { ...row };
    const markers = row.moveRangeMarkers?.filter(
      ({ marker }) => marker.id !== range,
    );
    if (markers?.length) copy.moveRangeMarkers = markers;
    else delete copy.moveRangeMarkers;
    return copy;
  });
  const content = paragraph.content.filter((node) => {
    switch (node.type) {
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        return node.id !== mateRange;
      default:
        return true;
    }
  });
  return {
    type: "ready",
    ids,
    edits: [
      {
        type: DOCUMENT_OP_TYPES.SET_TABLE,
        story,
        blockId: anchor,
        expected: table,
        table: { ...table, rows },
      },
      {
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story,
        blockId: paragraph.paraId,
        expected: paragraph.content,
        content,
      },
    ],
  };
};

type RewriteInline = (content: ParagraphContent[]) => ParagraphContent[];

type ReplaceCellIdentitiesOptions = {
  cell: TableCell;
  record: TableGeometryCellReplacement;
  restore: boolean;
  rewriteInline?: RewriteInline | undefined;
};

export const replaceCellIdentities = ({
  cell,
  record,
  restore,
  rewriteInline,
}: ReplaceCellIdentitiesOptions): TableCell => {
  const paragraphs = new Map(
    record.paragraphs.map(([from, to]) =>
      restore ? [idKey(to), from] : [idKey(from), to],
    ),
  );
  const controls = new Map(
    record.controls?.map(([from, to]) => (restore ? [to, from] : [from, to])),
  );
  const rewriteMove =
    record.moves === undefined
      ? undefined
      : nativeMoveContent(record.moves, restore);
  const move = record.sharedMoves?.at(0);
  const split =
    !restore && move !== undefined
      ? splitSharedMoveRange(move, "copy")
      : undefined;
  return {
    ...cell,
    content: cell.content.map((block) => {
      if (block.type === "paragraph" && block.paraId !== undefined) {
        const id = paragraphs.get(idKey(block.paraId));
        const rewritten = rewriteInline?.(block.content) ?? block.content;
        const separated = split?.(rewritten) ?? rewritten;
        const content = rewriteMove?.(separated) ?? separated;
        return id === undefined && content === block.content
          ? block
          : {
              ...block,
              ...(id === undefined ? {} : { paraId: id }),
              content,
            };
      }
      if (block.type === "blockSdt" && block.properties.id !== undefined) {
        const id = controls.get(block.properties.id);
        return id === undefined
          ? block
          : { ...block, properties: { ...block.properties, id } };
      }
      return block;
    }),
  };
};

type RestoreReplacementCellOptions = {
  table: Table;
  record: TableGeometryCellReplacement;
  rewriteInline?: RewriteInline | undefined;
};

/** The accepted cell is addressed by its former temporary paragraph identity. */
export const restoreReplacementCell = ({
  table,
  record,
  rewriteInline,
}: RestoreReplacementCellOptions): Table => {
  const anchor = record.paragraphs.at(0)?.at(1);
  if (anchor === undefined) return table;
  const key = idKey(anchor);
  const rows = table.rows.map((row) => {
    const cells = row.cells.map((cell) =>
      cell.content.some(
        (block) =>
          block.type === "paragraph" &&
          block.paraId !== undefined &&
          idKey(block.paraId) === key,
      )
        ? replaceCellIdentities({ cell, record, restore: true, rewriteInline })
        : cell,
    );
    return cells.some((cell, index) => cell !== row.cells.at(index))
      ? { ...row, cells }
      : row;
  });
  return { ...table, rows };
};
