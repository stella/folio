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
  tableKeepNextOpeningHeight,
} from "./tableRowBreak";
import type { TableGeometrySource, TableRowBreakInfo } from "./tableRowBreak";
import { collectTableRowFootnoteIds } from "./tableRowFootnotes";
import type { FlowBlock, TableBlock, TableMeasure, TableRow } from "./types";

/**
 * Rows `w:keepNext` ties together. The group ends at the opening of its last
 * band (see `tableBandOpeningHeight`): that much must start beside the rest.
 */
export type TableKeepNextChain = {
  fromRow: number;
  /** First row of the band the chain ends at. */
  lastBandRow: number;
  /** Height from the top of `fromRow` through the opening of the last band. */
  height: number;
  /** Notes cited within that height, each once. */
  footnoteIds: number[];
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

type TableKeepNextChainsOptions = {
  block: TableBlock;
  measure: TableMeasure;
  info: TableRowBreakInfo;
  /** Leading `w:tblHeader` rows. */
  headerRowCount: number;
  footnoteHeightById: Map<number, number> | undefined;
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
  const notesOf = (from: number, to: number): number[] =>
    block.rows
      .slice(from, to)
      .flatMap((row) => collectTableRowFootnoteIds(row, footnoteHeightById));
  let geometry: TableGeometrySource | undefined;
  /** The last band's notes on the lines its opening shows. */
  const openingNotes = (
    { lastBandRow, toRow }: TiedBands,
    opening: number,
  ): number[] => {
    const ids = notesOf(lastBandRow, toRow);
    if (ids.length === 0 || opening >= tableBandHeight(info, lastBandRow)) {
      return ids;
    }
    geometry ??= tableGeometrySource(block, measure);
    return tableBandNotes(geometry, lastBandRow, toRow, (id) =>
      ids.includes(id),
    )
      .filter(({ line }) => line.bottom <= opening + BREAK_OFFSET_EPSILON)
      .map(({ id }) => id);
  };
  return chains.map((bands) => {
    const { fromRow, lastBandRow } = bands;
    const opening = tableBandOpeningHeight(block, measure, info, lastBandRow);
    return {
      fromRow,
      lastBandRow,
      height:
        (info.rowTops[lastBandRow] ?? 0) -
        (info.rowTops[fromRow] ?? 0) +
        opening,
      footnoteIds: [
        ...new Set([
          ...notesOf(fromRow, lastBandRow),
          ...openingNotes(bands, opening),
        ]),
      ],
    };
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

/** What a `w:keepNext` group (§17.3.1.15) of blocks takes of a table. */
export type TableKeepNextExtent = {
  height: number;
  footnoteIds: readonly number[];
};

export type TableKeepNextExtents = {
  /** The table whole. */
  whole: TableKeepNextExtent;
  /** The header rows and the opening of the first body band. */
  openingHeight: number;
  /** The chain the table opens with, when its first rows form one. */
  openingChain: TableKeepNextChain | undefined;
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
    whole: {
      height: info.rowTops[block.rows.length] ?? 0,
      footnoteIds: [
        ...new Set(
          block.rows.flatMap((row) =>
            collectTableRowFootnoteIds(row, footnoteHeightById),
          ),
        ),
      ],
    },
    openingHeight: tableKeepNextOpeningHeight(block, measure, info),
    openingChain:
      openingChain?.fromRow === firstShownRow ? openingChain : undefined,
  };
};
