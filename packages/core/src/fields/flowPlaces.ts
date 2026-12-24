/**
 * The page of a place in the flow, for the page and for updating fields alike:
 * the page of the line that shows it, through tables split between rows or
 * lines, tables nested in them, repeated header rows and text boxes.
 */

import { panic } from "better-result";

import type { RunOrParagraph } from "../layout-engine/fieldRuns";
import type { TableFragmentOpening } from "../layout-engine/measure/measureTypes";
import {
  tableFragmentMeasure,
  type TableFragmentRowClip,
  tableFragmentRowClips,
} from "../layout-engine/measure/tableFragmentRows";
import { isTextOutsideBand } from "../layout-engine/measure/tableVisibleBand";
import {
  type TableGeometrySource,
  tableGeometrySource,
  type TableRowLine,
  tableRowLines,
} from "../layout-engine/tableRowBreak";
import type {
  BlockId,
  FlowBlock,
  Layout,
  Measure,
  Page,
  ParagraphBlock,
  Run,
  TableBlock,
} from "../layout-engine/types";
import type { NumberFormat } from "../types/document";

/** The page something is painted on, once: in the body or in a note. */
export type FieldPlace = {
  readonly page: number;
  readonly pageFormat?: NumberFormat;
  readonly sectionIndex: number;
};

export const pagePlace = (page: Page): FieldPlace => ({
  page: page.logicalNumber,
  ...(page.logicalNumberFormat === undefined
    ? {}
    : { pageFormat: page.logicalNumberFormat }),
  sectionIndex: page.sectionIndex ?? 0,
});

/** Where a run or a paragraph's first line is painted. */
export type FlowPlacement =
  /** On one page; absent for a block no page places, which reads page 1. */
  | { readonly kind: "page"; readonly place: FieldPlace | undefined }
  /** In a repeated header row: its own page first, then each repeat. */
  | {
      readonly kind: "repeated";
      readonly places: readonly [FieldPlace, ...FieldPlace[]];
    }
  /** In a split row no part of which holds its line: the row's first page stands in. */
  | {
      readonly kind: "unplaced";
      readonly place: FieldPlace;
      readonly detail: string;
    };

/** What of the flow holds a paragraph, or a text box beside one. */
type Holder =
  /** A top-level paragraph: its lines are placed one by one. */
  | { type: "paragraph"; blockId: BlockId }
  /** A top-level text box: placed whole. */
  | { type: "block"; blockId: BlockId }
  | { type: "tableRow"; blockId: BlockId; rowIndex: number };

/** A paragraph of the flow, with what of the flow holds it. */
export type PlacedParagraph = {
  readonly block: ParagraphBlock;
  readonly holder: Holder;
};

/** A finished layout with the blocks and measures it was laid out from. */
export type LaidOutFlow = {
  readonly layout: Layout;
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly Measure[];
};

export type FlowPlacesOptions = {
  readonly blocks: readonly FlowBlock[];
  /** The measures `pages` were laid out from, one per block. */
  readonly measures: readonly Measure[];
  readonly pages: readonly Page[];
};

export type FlowPlaces = {
  /** Every paragraph, through tables and text boxes, in source order. */
  readonly paragraphs: () => readonly PlacedParagraph[];
  /** Where the body paints a run of a paragraph, or without one its start. */
  readonly of: (paragraph: PlacedParagraph, run?: Run) => FlowPlacement;
  /**
   * The page of an editor position: of the run there or next in its paragraph,
   * else of the paragraph. Undefined where no page shows it.
   */
  readonly at: (position: number) => FieldPlace | undefined;
};

/** The one page of a placement: of repeated header rows, the row's own. */
export const firstPlace = (placement: FlowPlacement): FieldPlace | undefined =>
  placement.kind === "repeated" ? placement.places[0] : placement.place;

export function createFlowPlaces({
  blocks,
  measures,
  pages,
}: FlowPlacesOptions): FlowPlaces {
  if (measures.length !== blocks.length) {
    panic(
      `flow places need one measure per block (${String(blocks.length)} blocks, ${String(measures.length)} measures)`,
    );
  }
  const measureById = new Map<BlockId, Measure>();
  const tableById = new Map<BlockId, TableBlock>();
  for (const [index, block] of blocks.entries()) {
    // SAFETY: the lengths are equal, checked above.
    measureById.set(block.id, measures[index]!);
    if (block.kind === "table") {
      tableById.set(block.id, block);
    }
  }
  const inputs: PlacementInputs = {
    blockPage: once(() => buildBlockPageMap(pages)),
    linePages: once(() => buildParagraphLinePageMap(pages)),
    tableRowShowings: once(() =>
      buildTableRowShowings({ pages, measureById, tableById }),
    ),
    tableRowLine: tableRowLineLookup({ measureById, tableById }),
    measureById,
  };
  const paragraphs = once(() => collectParagraphs(blocks));
  const byPosition = once(() =>
    paragraphs()
      .filter(({ block }) => block.pmStart !== undefined)
      .toSorted((a, b) => (a.block.pmStart ?? 0) - (b.block.pmStart ?? 0)),
  );

  return {
    paragraphs,
    of: (paragraph, run) =>
      placementOf(paragraph, run ?? paragraph.block, inputs),
    at: (position) => {
      const paragraph = paragraphAt(byPosition(), position);
      if (paragraph === undefined) {
        return undefined;
      }
      const { block } = paragraph;
      const run =
        position <= (block.pmStart ?? 0)
          ? undefined
          : block.runs.find(
              ({ pmStart, pmEnd }) =>
                pmStart !== undefined && (pmEnd ?? pmStart + 1) > position,
            );
      return firstPlace(placementOf(paragraph, run ?? block, inputs));
    },
  };
}

const once = <T>(build: () => T): (() => T) => {
  let built: { value: T } | undefined;
  return () => (built ??= { value: build() }).value;
};

/** Every paragraph of the flow, through tables and text boxes, in source order. */
function collectParagraphs(blocks: readonly FlowBlock[]): PlacedParagraph[] {
  const out: PlacedParagraph[] = [];
  const visit = (block: FlowBlock, holder: Holder): void => {
    switch (block.kind) {
      case "paragraph":
        out.push({ block, holder });
        return;
      case "table":
        for (const [rowIndex, row] of block.rows.entries()) {
          for (const cell of row.cells) {
            for (const child of cell.blocks) {
              // What a cell nests belongs to the row of the outermost table.
              visit(
                child,
                holder.type === "paragraph"
                  ? { type: "tableRow", blockId: block.id, rowIndex }
                  : holder,
              );
            }
          }
        }
        return;
      case "textBox":
        for (const child of block.content) {
          visit(
            child,
            holder.type === "paragraph"
              ? { type: "block", blockId: block.id }
              : holder,
          );
        }
        return;
      default:
    }
  };
  for (const block of blocks) {
    visit(block, { type: "paragraph", blockId: block.id });
  }
  return out;
}

/** The paragraph around a position, else the next one. */
function paragraphAt(
  sorted: readonly PlacedParagraph[],
  position: number,
): PlacedParagraph | undefined {
  let low = 0;
  let high = sorted.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    // SAFETY: middle < high <= length.
    if ((sorted[middle]!.block.pmEnd ?? 0) <= position) {
      low = middle + 1;
    } else {
      high = middle;
    }
  }
  return sorted.at(low);
}

/** First page each top-level block lands on. */
function buildBlockPageMap(pages: readonly Page[]): Map<BlockId, FieldPlace> {
  const map = new Map<BlockId, FieldPlace>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (!map.has(fragment.blockId)) {
        map.set(fragment.blockId, pagePlace(page));
      }
    }
  }
  return map;
}

type LineRange = {
  readonly fromLine: number;
  readonly toLine: number;
  readonly place: FieldPlace;
};

/** Each paragraph's line ranges, with the page each range is placed on. */
function buildParagraphLinePageMap(
  pages: readonly Page[],
): Map<BlockId, LineRange[]> {
  const map = new Map<BlockId, LineRange[]>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "paragraph") {
        continue;
      }
      const ranges = map.get(fragment.blockId) ?? [];
      ranges.push({
        fromLine: fragment.fromLine,
        toLine: fragment.toLine,
        place: pagePlace(page),
      });
      map.set(fragment.blockId, ranges);
    }
  }
  return map;
}

/** A page showing a table row itself, and the part of the row it shows. */
type TableRowPart = {
  readonly place: FieldPlace;
  /** Undefined when the page shows the row whole. */
  readonly clip: TableFragmentRowClip | undefined;
  /** The opening of the band the part cuts, in whose geometry its clip lies. */
  readonly opening: TableFragmentOpening | undefined;
};

type TableRowShowings = {
  /** In page order. */
  readonly parts: TableRowPart[];
  /** Pages that repeat the row as a header row, in page order. */
  readonly repeats: FieldPlace[];
};

type BuildTableRowShowingsOptions = {
  readonly pages: readonly Page[];
  readonly measureById: ReadonlyMap<BlockId, Measure>;
  readonly tableById: ReadonlyMap<BlockId, TableBlock>;
};

/** Every page showing each table row, itself or as a repeated header row. */
function buildTableRowShowings({
  pages,
  measureById,
  tableById,
}: BuildTableRowShowingsOptions): Map<string, TableRowShowings> {
  const map = new Map<string, TableRowShowings>();
  const showingsOf = (blockId: BlockId, rowIndex: number): TableRowShowings => {
    const key = tableRowKey(blockId, rowIndex);
    let showings = map.get(key);
    if (showings === undefined) {
      showings = { parts: [], repeats: [] };
      map.set(key, showings);
    }
    return showings;
  };
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "table") {
        continue;
      }
      const place = pagePlace(page);
      for (
        let rowIndex = 0;
        rowIndex < (fragment.headerRowCount ?? 0);
        rowIndex++
      ) {
        showingsOf(fragment.blockId, rowIndex).repeats.push(place);
      }
      const measure = measureById.get(fragment.blockId);
      const block = tableById.get(fragment.blockId);
      const clips =
        measure?.kind === "table" && block !== undefined
          ? tableFragmentRowClips(
              fragment,
              tableFragmentMeasure({ fragment, block, measure }),
            )
          : undefined;
      for (
        let rowIndex = fragment.fromRow;
        rowIndex < fragment.toRow;
        rowIndex++
      ) {
        showingsOf(fragment.blockId, rowIndex).parts.push({
          place,
          clip: clips?.[rowIndex - fragment.fromRow],
          opening: fragment.opening,
        });
      }
    }
  }
  return map;
}

/**
 * Whether a page paints the line: the display list's text test against the
 * page's part of the row, its cell's own part when the cut runs per cell.
 */
const showsLine = (
  { clip }: TableRowPart,
  { cellIndex, text }: Extract<TableRowLine, { kind: "line" }>,
): boolean =>
  clip === undefined ||
  !isTextOutsideBand(clip.cells?.[cellIndex] ?? clip, text.top, text.bottom);

function tableRowKey(blockId: BlockId, rowIndex: number): string {
  return `${blockId}:${rowIndex}`;
}

type TableRowLineQuery = {
  readonly tableId: BlockId;
  readonly rowIndex: number;
  readonly content: RunOrParagraph;
  readonly opening: TableFragmentOpening | undefined;
};

/**
 * Each fragment's opening places a row's lines in its own geometry, so the
 * caches are per opening; fragments without one share the plain one.
 */
const tableRowLineLookup = ({
  measureById,
  tableById,
}: Pick<BuildTableRowShowingsOptions, "measureById" | "tableById">): ((
  query: TableRowLineQuery,
) => TableRowLine | undefined) => {
  const sources = new Map<
    TableFragmentOpening | undefined,
    Map<BlockId, TableGeometrySource>
  >();
  const rowLines = new Map<
    TableFragmentOpening | undefined,
    Map<string, ReadonlyMap<RunOrParagraph, TableRowLine>>
  >();
  const sourceOf = (
    tableId: BlockId,
    opening: TableFragmentOpening | undefined,
  ): TableGeometrySource | undefined => {
    const known = sources.get(opening)?.get(tableId);
    if (known !== undefined) {
      return known;
    }
    const table = tableById.get(tableId);
    const measure = measureById.get(tableId);
    if (table === undefined || measure?.kind !== "table") {
      return undefined;
    }
    const source = tableGeometrySource(table, measure, opening);
    const byTable =
      sources.get(opening) ?? new Map<BlockId, TableGeometrySource>();
    byTable.set(tableId, source);
    sources.set(opening, byTable);
    return source;
  };
  return ({ tableId, rowIndex, content, opening }) => {
    const key = tableRowKey(tableId, rowIndex);
    let lines = rowLines.get(opening)?.get(key);
    if (lines === undefined) {
      const source = sourceOf(tableId, opening);
      lines =
        source === undefined ? new Map() : tableRowLines(source, rowIndex);
      const byRow =
        rowLines.get(opening) ??
        new Map<string, ReadonlyMap<RunOrParagraph, TableRowLine>>();
      byRow.set(key, lines);
      rowLines.set(opening, byRow);
    }
    return lines.get(content);
  };
};

type PlacementInputs = {
  readonly blockPage: () => ReadonlyMap<BlockId, FieldPlace>;
  readonly linePages: () => ReadonlyMap<BlockId, readonly LineRange[]>;
  readonly tableRowShowings: () => ReadonlyMap<string, TableRowShowings>;
  readonly tableRowLine: (query: TableRowLineQuery) => TableRowLine | undefined;
  readonly measureById: ReadonlyMap<BlockId, Measure>;
};

/** Where a paragraph, or a run of it, is painted. */
function placementOf(
  { block, holder }: PlacedParagraph,
  content: RunOrParagraph,
  inputs: PlacementInputs,
): FlowPlacement {
  const fallback = inputs.blockPage().get(holder.blockId);
  switch (holder.type) {
    case "paragraph": {
      const measure = inputs.measureById.get(holder.blockId);
      const lines = measure?.kind === "paragraph" ? measure.lines : [];
      const run =
        content.kind === "paragraph" ? 0 : block.runs.indexOf(content);
      // Its first line holds it.
      const line = lines.findIndex(
        ({ fromRun, toRun }) => fromRun <= run && run <= toRun,
      );
      return {
        kind: "page",
        place:
          inputs
            .linePages()
            .get(holder.blockId)
            ?.find(({ fromLine, toLine }) => fromLine <= line && line < toLine)
            ?.place ?? fallback,
      };
    }
    case "block":
      return { kind: "page", place: fallback };
    case "tableRow":
      return tableRowPlacement(holder, {
        content,
        showings: inputs
          .tableRowShowings()
          .get(tableRowKey(holder.blockId, holder.rowIndex)),
        tableRowLine: inputs.tableRowLine,
        fallback,
      });
    default:
      holder satisfies never;
      return panic("unhandled flow holder");
  }
}

type TableRowPlacementInputs = Pick<PlacementInputs, "tableRowLine"> & {
  readonly content: RunOrParagraph;
  readonly showings: TableRowShowings | undefined;
  /** The table's first page, for a row no page shows. */
  readonly fallback: FieldPlace | undefined;
};

function tableRowPlacement(
  { blockId, rowIndex }: Extract<Holder, { type: "tableRow" }>,
  { content, showings, tableRowLine, fallback }: TableRowPlacementInputs,
): FlowPlacement {
  const first = showings?.parts.at(0);
  if (showings === undefined || first === undefined) {
    return { kind: "page", place: fallback };
  }
  if (showings.repeats.length > 0) {
    return { kind: "repeated", places: [first.place, ...showings.repeats] };
  }
  // A row on one page holds every line in it: no line walk.
  if (showings.parts.length === 1) {
    return { kind: "page", place: first.place };
  }
  // Only a band split between lines shows in parts; each part cuts the band
  // in the geometry of its own opening, which may clip the line or not.
  const parts = showings.parts.map((part) => ({
    part,
    line: tableRowLine({
      tableId: blockId,
      rowIndex,
      content,
      opening: part.opening,
    }),
  }));
  const shown = parts.find(
    ({ part, line }) => line?.kind === "line" && showsLine(part, line),
  );
  if (shown !== undefined) {
    return { kind: "page", place: shown.part.place };
  }
  const where = `row ${String(rowIndex)} of table ${String(blockId)}`;
  if (parts.every(({ line }) => line === undefined)) {
    return {
      kind: "unplaced",
      place: first.place,
      detail: `${where} lays out no line for it`,
    };
  }
  // Clipped away where a part would show it, so painted on no page: it takes
  // the row's first, as a field in a block no page places reads page 1.
  if (parts.some(({ line }) => line?.kind === "clippedAway")) {
    return { kind: "page", place: first.place };
  }
  return {
    kind: "unplaced",
    place: first.place,
    detail: `no part of ${where} paints its line`,
  };
}
