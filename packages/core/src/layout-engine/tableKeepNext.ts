/**
 * `w:keepNext` (§17.3.1.15) between table rows: which rows it ties together,
 * and how much of the page a tied group takes.
 */

import {
  BREAK_OFFSET_EPSILON,
  buildTableRowBreakInfo,
  countHeaderRows,
  tableBandHeight,
  tableBandNotes,
  tableBandOpeningHeight,
  tableGeometrySource,
} from "./tableRowBreak";
import type { TableGeometrySource, TableRowBreakInfo } from "./tableRowBreak";
import { collectTableRowFootnoteIds } from "./tableRowFootnotes";
import type { FlowBlock, TableBlock, TableMeasure, TableRow } from "./types";

/**
 * Rows `w:keepNext` ties together. The group ends at the opening of its last
 * band (see `tableBandOpeningHeight`): that much must start beside the rest.
 */
export type TableKeepNextChain = TableKeepNextExtent & {
  fromRow: number;
  /** First row of the band the chain ends at. */
  lastBandRow: number;
};

/**
 * Whether the row keeps with the next one: the first shown paragraph of its
 * first cell carries `w:keepNext`. Where that cell opens with a table, the
 * paragraph is the first of that table; where it continues a vertical merge,
 * its own, though the merge hides it. A collapsed hidden mark also has the
 * flag set, but it follows the next paragraph of its cell.
 *
 * Known limit: a `w:keepNext` that only the table's style gives the hidden
 * paragraph of a continued merge is not seen (see `continuedFirstCell`).
 */
const rowKeepsWithNext = (row: TableRow): boolean => {
  if (row.continuedFirstCell) {
    return row.continuedFirstCell.keepNext;
  }
  for (const block of row.cells.at(0)?.blocks ?? []) {
    if (block.kind === "table") {
      const firstRow = block.rows.find(({ hidden }) => !hidden);
      return firstRow !== undefined && rowKeepsWithNext(firstRow);
    }
    if (
      block.kind === "paragraph" &&
      block.attrs?.collapsedHiddenMark !== true
    ) {
      return block.attrs?.keepNext === true;
    }
  }
  return false;
};

/**
 * Whether the block is a table in the flow whose every shown row carries
 * `w:keepNext`: its rows keep together, and with the block after it.
 */
export const isKeepNextTable = (
  block: FlowBlock | undefined,
): block is TableBlock => {
  if (block?.kind !== "table" || block.floating !== undefined) {
    return false;
  }
  const shownRows = block.rows.filter((row) => !row.hidden);
  return shownRows.length > 0 && shownRows.every(rowKeepsWithNext);
};

/** What a `w:keepNext` group (§17.3.1.15) of blocks takes of a table. */
export type TableKeepNextExtent = {
  height: number;
  /** Notes cited within that height, each once. */
  footnoteIds: readonly number[];
};

type TableOpeningOptions = {
  block: TableBlock;
  measure: TableMeasure;
  info: TableRowBreakInfo;
  footnoteHeightById: Map<number, number> | undefined;
};

/**
 * Reads the table from the top of a row through the opening of a later band
 * (see `tableBandOpeningHeight`), with the notes of the lines that shows.
 */
const openingExtents = ({
  block,
  measure,
  info,
  footnoteHeightById,
}: TableOpeningOptions) => {
  const notesOf = (from: number, to: number): number[] =>
    block.rows
      .slice(from, to)
      .flatMap((row) => collectTableRowFootnoteIds(row, footnoteHeightById));
  let geometry: TableGeometrySource | undefined;
  const openingNotes = (bandRow: number, opening: number): number[] => {
    const toRow = info.bandEnds[bandRow] ?? bandRow;
    const ids = notesOf(bandRow, toRow);
    if (ids.length === 0 || opening >= tableBandHeight(info, bandRow)) {
      return ids;
    }
    geometry ??= tableGeometrySource(block, measure);
    return tableBandNotes(geometry, bandRow, toRow, (id) => ids.includes(id))
      .filter(({ line }) => line.bottom <= opening + BREAK_OFFSET_EPSILON)
      .map(({ id }) => id);
  };
  return (fromRow: number, bandRow: number): TableKeepNextExtent => {
    const opening = tableBandOpeningHeight(block, measure, info, bandRow);
    return {
      height:
        (info.rowTops[bandRow] ?? 0) - (info.rowTops[fromRow] ?? 0) + opening,
      footnoteIds: [
        ...new Set([
          ...notesOf(fromRow, bandRow),
          ...openingNotes(bandRow, opening),
        ]),
      ],
    };
  };
};

type TableKeepNextChainsOptions = TableOpeningOptions & {
  /** Leading `w:tblHeader` rows. */
  headerRowCount: number;
};

/** Tied bands, by the first row of the first and of the last one. */
type TiedBands = { fromRow: number; lastBandRow: number; toRow: number };

const tiedBandsOf = (
  { rows }: TableBlock,
  { bandEnds }: TableRowBreakInfo,
): TiedBands[] => {
  const groups: TiedBands[] = [];
  let tied = false;
  let toRow = 0;
  for (let fromRow = 0; fromRow < rows.length; fromRow = toRow) {
    toRow = bandEnds[fromRow] ?? fromRow + 1;
    const lastShownRow = rows
      .slice(fromRow, toRow)
      .findLast((row) => !row.hidden);
    // Hidden rows show nothing, so a chain passes over them.
    if (lastShownRow === undefined) {
      continue;
    }
    const group = tied ? groups.at(-1) : undefined;
    if (group) {
      group.lastBandRow = fromRow;
      group.toRow = toRow;
    } else {
      groups.push({ fromRow, lastBandRow: fromRow, toRow });
    }
    tied = rowKeepsWithNext(lastShownRow);
  }
  return groups;
};

/**
 * The table's `w:keepNext` chains of more than one band, in row order. Each
 * row is read once; a row inside a chain starts none of its own. The chain
 * that reaches the first body band starts at the leading header rows
 * (§17.4.49), so they never stay behind when it moves.
 */
export function tableKeepNextChains({
  block,
  measure,
  info,
  headerRowCount,
  footnoteHeightById,
}: TableKeepNextChainsOptions): TableKeepNextChain[] {
  const groups = tiedBandsOf(block, info);
  const bodyIndex = groups.findIndex(({ toRow }) => toRow > headerRowCount);
  const bodyGroup = groups[bodyIndex];
  if (bodyGroup && bodyGroup.lastBandRow > bodyGroup.fromRow) {
    bodyGroup.fromRow = groups[0]?.fromRow ?? bodyGroup.fromRow;
    groups.splice(0, bodyIndex);
  }
  const chains = groups.filter(
    ({ fromRow, lastBandRow }) => lastBandRow > fromRow,
  );
  if (chains.length === 0) {
    return [];
  }
  const extentOf = openingExtents({
    block,
    measure,
    info,
    footnoteHeightById,
  });
  return chains.map(({ fromRow, lastBandRow }) => {
    const { height, footnoteIds } = extentOf(fromRow, lastBandRow);
    return { fromRow, lastBandRow, height, footnoteIds };
  });
}

type FootnoteHeightOptions = {
  ids: readonly number[];
  /** Notes the page already reserves room for. */
  placed: Iterable<number>;
  footnoteHeightById: Map<number, number> | undefined;
};

/** Height the notes `ids` add to a page that already holds `placed`. */
export const addedFootnoteHeight = ({
  ids,
  placed,
  footnoteHeightById,
}: FootnoteHeightOptions): number => {
  const onPage = placed instanceof Set ? placed : new Set(placed);
  return ids
    .filter((id) => !onPage.has(id))
    .reduce((height, id) => height + (footnoteHeightById?.get(id) ?? 0), 0);
};

type TableRowsExtentOptions = {
  block: TableBlock;
  info: TableRowBreakInfo;
  footnoteHeightById: Map<number, number> | undefined;
  toRow: number;
};

/** The table's rows above `toRow`, whole. */
const tableRowsExtent = ({
  block,
  info,
  footnoteHeightById,
  toRow,
}: TableRowsExtentOptions): TableKeepNextExtent => ({
  height: info.rowTops[toRow] ?? 0,
  footnoteIds: [
    ...new Set(
      block.rows
        .slice(0, toRow)
        .flatMap((row) => collectTableRowFootnoteIds(row, footnoteHeightById)),
    ),
  ],
});

type TableHeaderGroupOptions = Omit<TableRowsExtentOptions, "toRow"> & {
  headerRowCount: number;
  /** Body height of the page the table would start on. */
  pageHeight: number;
};

/**
 * What a table with leading header rows (§17.4.49) starts with where these stay
 * together: the header rows, and the whole first body band when the page holds
 * both.
 */
export const tableHeaderGroupExtent = ({
  headerRowCount,
  pageHeight,
  ...table
}: TableHeaderGroupOptions): TableKeepNextExtent | undefined => {
  if (headerRowCount === 0) {
    return undefined;
  }
  const bodyEnd = table.info.bandEnds[headerRowCount];
  const withBody =
    bodyEnd === undefined
      ? undefined
      : tableRowsExtent({ ...table, toRow: bodyEnd });
  return withBody !== undefined && withBody.height <= pageHeight
    ? withBody
    : tableRowsExtent({ ...table, toRow: headerRowCount });
};

export type TableKeepNextExtents = {
  /** The table whole. */
  whole: TableKeepNextExtent;
  /** The header rows (§17.4.49) and the opening of the first body band. */
  opening: TableKeepNextExtent;
  /** The chain the table opens with, when its first rows form one. */
  openingChain: TableKeepNextChain | undefined;
  /** See {@link tableHeaderGroupExtent}. */
  headerGroup: (pageHeight: number) => TableKeepNextExtent | undefined;
};

export const tableKeepNextExtents = (
  block: TableBlock,
  measure: TableMeasure,
  footnoteHeightById: Map<number, number> | undefined,
): TableKeepNextExtents => {
  const info = buildTableRowBreakInfo(block, measure);
  const headerRowCount = countHeaderRows(block);
  const firstShownRow = block.rows.findIndex((row) => !row.hidden);
  const openingChain = tableKeepNextChains({
    block,
    measure,
    info,
    headerRowCount,
    footnoteHeightById,
  }).at(0);
  return {
    whole: tableRowsExtent({
      block,
      info,
      footnoteHeightById,
      toRow: block.rows.length,
    }),
    opening: openingExtents({ block, measure, info, footnoteHeightById })(
      0,
      headerRowCount,
    ),
    openingChain:
      openingChain?.fromRow === firstShownRow ? openingChain : undefined,
    headerGroup: (pageHeight) =>
      tableHeaderGroupExtent({
        block,
        info,
        footnoteHeightById,
        headerRowCount,
        pageHeight,
      }),
  };
};
