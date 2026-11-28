import type { ParagraphContent, Table, TableCell } from "../model/document";
import type {
  TableGeometryCellReplacement,
  TableGeometryNativeMove,
} from "../model/formatting";
import { structurallyEqual } from "./equality";
import { bookmarkHandoffsMatch, idKey, packageBookmarkCensus } from "./ids";
import {
  nativeMoveContent,
  nativeMovesInParagraph,
  pairedNativeCellMoves,
} from "./tableNativeMoves";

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
        document: { content: source.flatMap(({ content }) => content) },
      });
      const copyCensus = packageBookmarkCensus({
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
  return ownership === undefined
    ? undefined
    : matchingMoves({ ...ownership, moves: record.moves });
};

export const replacementIdentitiesMatch = (
  table: Table,
  record: TableGeometryCellReplacement,
  group: readonly number[],
): boolean => activeReplacementMoves(table, record, group) !== undefined;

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
  return {
    ...cell,
    content: cell.content.map((block) => {
      if (block.type === "paragraph" && block.paraId !== undefined) {
        const id = paragraphs.get(idKey(block.paraId));
        const rewritten = rewriteInline?.(block.content) ?? block.content;
        const content = rewriteMove?.(rewritten) ?? rewritten;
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
