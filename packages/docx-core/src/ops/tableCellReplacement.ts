import type { ParagraphContent, Table, TableCell } from "../model/document";
import type { TableGeometryCellReplacement } from "../model/formatting";
import { bookmarkHandoffsMatch, idKey, packageBookmarkCensus } from "./ids";

type CellIdentities = { paragraphs: string[]; controls: number[] };

const cellIdentities = (cells: readonly TableCell[]): CellIdentities => {
  const paragraphs: string[] = [];
  const controls: number[] = [];
  for (const cell of cells) {
    for (const block of cell.content) {
      if (block.type === "paragraph" && block.paraId !== undefined)
        paragraphs.push(idKey(block.paraId));
      else if (block.type === "blockSdt" && block.properties.id !== undefined)
        controls.push(block.properties.id);
    }
  }
  return { paragraphs, controls };
};

export const replacementIdentitiesMatch = (
  table: Table,
  record: TableGeometryCellReplacement,
  group: readonly number[],
): boolean => {
  if (typeof record !== "object" || record === null || !Array.isArray(group))
    return false;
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
    return false;
  members.delete(insertion);
  for (const deletion of deletions) members.delete(deletion);
  if (
    members.size !== 1 ||
    !table.propertyChanges?.some(({ info }) => members.has(info.id))
  )
    return false;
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
      return false;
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
        return false;
    }
    const originals = cellIdentities(source);
    const copied = cellIdentities([replacement]);
    const copyIds = new Set(paragraphs.map(([, id]) => idKey(id)));
    const copiedOwners = copied.paragraphs.filter((id) => copyIds.has(id));
    return (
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
        true)
    );
  }
  return false;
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
  return {
    ...cell,
    content: cell.content.map((block) => {
      if (block.type === "paragraph" && block.paraId !== undefined) {
        const id = paragraphs.get(idKey(block.paraId));
        const content = rewriteInline?.(block.content) ?? block.content;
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
