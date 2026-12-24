/**
 * `w:keepNext` (§17.3.1.15) between table rows: which rows it ties together,
 * and how much of the page a tied group takes.
 */

import {
  buildTableRowBreakInfo,
  countHeaderRows,
  tableBandHeight,
  tableBandOpeningHeight,
  tableKeepNextOpeningHeight,
} from "./tableRowBreak";
import type { TableRowBreakInfo } from "./tableRowBreak";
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
  /** Height from the top of `fromRow` to the end of the last band's opening. */
  height: number;
  /** Notes the chain's rows refer to, each once. */
  footnoteIds: number[];
};

/**
 * Whether any shown paragraph of the row's cells carries `w:keepNext`. A
 * collapsed hidden mark also has the flag set: it follows the next paragraph
 * of its cell, and says nothing about the row.
 */
const rowKeepsWithNext = (row: TableRow): boolean =>
  row.cells.some((cell) =>
    cell.blocks.some(
      (block) =>
        block.kind === "paragraph" &&
        block.attrs?.keepNext === true &&
        block.attrs.collapsedHiddenMark !== true,
    ),
  );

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
  return groups
    .filter(({ fromRow, lastBandRow }) => lastBandRow > fromRow)
    .map(({ fromRow, lastBandRow, toRow }) => {
      const notesOf = (from: number, to: number) =>
        block.rows
          .slice(from, to)
          .flatMap((row) =>
            collectTableRowFootnoteIds(row, footnoteHeightById),
          );
      const lastBandNotes = notesOf(lastBandRow, toRow);
      // A band with notes moves whole while a region can hold it.
      const lastBandHeight =
        lastBandNotes.length > 0
          ? tableBandHeight(info, lastBandRow)
          : tableBandOpeningHeight(block, measure, info, lastBandRow);
      return {
        fromRow,
        lastBandRow,
        height:
          (info.rowTops[lastBandRow] ?? 0) -
          (info.rowTops[fromRow] ?? 0) +
          lastBandHeight,
        footnoteIds: [
          ...new Set([...notesOf(fromRow, lastBandRow), ...lastBandNotes]),
        ],
      };
    });
}

type FootnoteHeightOptions = {
  ids: readonly number[];
  /** Notes the page already reserves room for. */
  placed: readonly number[];
  footnoteHeightById: Map<number, number> | undefined;
};

/** Height the notes `ids` add to a page that already holds `placed`. */
export const addedFootnoteHeight = ({
  ids,
  placed,
  footnoteHeightById,
}: FootnoteHeightOptions): number => {
  const onPage = new Set(placed);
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
  openingChain: TableKeepNextExtent | undefined;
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
