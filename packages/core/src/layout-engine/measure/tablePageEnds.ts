/**
 * Where the text beside a floating table leaves the table's page or column.
 *
 * Measuring does not see a page fill up, so a paragraph that moves on, or
 * continues on the next page, was measured beside a table it is not beside.
 * The layout shows where the text left the table. It is measured again with the
 * table's exclusion ending there, and text that moved on whole stays off the
 * table's page, where it would be too narrow to fit.
 */

import { measuredLineRangeHeight } from "../lineFlow";
import type {
  FlowBlock,
  Fragment,
  Layout,
  Measure,
  TableFragment,
} from "../types";

type BlockId = FlowBlock["id"];

type TablePageEnd = {
  /** The first block with text past the table's page or column. */
  blockId: BlockId;
  /** Height of its lines before that; 0 when the whole block moved on. */
  besidePx: number;
};

export type TablePageEnds = ReadonlyMap<BlockId, TablePageEnd>;

/** A table a paragraph was measured beside; its bottom from the first line. */
type TableReach = { tableId: BlockId; bottomPx: number };

const tableReaches = new WeakMap<Measure, readonly TableReach[]>();
const fragmentColumns = new WeakMap<Fragment, number>();

export const recordTableReaches = (
  measure: Measure,
  reaches: readonly TableReach[],
): void => {
  tableReaches.set(measure, reaches);
};

export const recordFragmentColumn = (
  fragment: Fragment,
  column: number,
): void => {
  fragmentColumns.set(fragment, column);
};

export const isInColumn = (fragment: Fragment, column: number): boolean =>
  fragmentColumns.get(fragment) === column;

/** Placed heights and measured ones differ by rounding only. */
export const TABLE_PAGE_END_TOLERANCE_PX = 0.5;

type FlowRegion = { page: number; column: number };

type PlacedTable = FlowRegion & {
  index: number;
  /** A float placed in row slices already advances the body past its last piece. */
  readonly paginated: boolean;
  /** Sides of the table with its distance from text. */
  left: number;
  right: number;
};

type PlacedFragment = FlowRegion & { fragment: Fragment };

const placeTable = (
  { page, column, fragment }: FlowRegion & { fragment: TableFragment },
  block: FlowBlock,
  index: number,
): PlacedTable => {
  const floating = block.kind === "table" ? block.floating : undefined;
  return {
    page,
    column,
    index,
    paginated: !fragment.isFloating,
    left: fragment.x - (floating?.leftFromText ?? 0),
    right: fragment.x + fragment.width + (floating?.rightFromText ?? 0),
  };
};

const isPast = (
  { page, column, fragment }: PlacedFragment,
  table: PlacedTable,
): boolean =>
  table.paginated ||
  page > table.page ||
  (page === table.page &&
    column > table.column &&
    (fragment.x >= table.right || fragment.x + fragment.width <= table.left));

type FloatingWrapResult = { measures: Measure[]; layout: Layout };

type PlacedFlow = {
  tables: Map<BlockId, PlacedTable>;
  /** Fragments of each block in the text flow, in order. */
  flow: Map<BlockId, PlacedFragment[]>;
};

const placeFlow = (
  layout: Layout,
  blocks: readonly FlowBlock[],
  indexes: ReadonlyMap<BlockId, number>,
): PlacedFlow => {
  const tables: PlacedFlow["tables"] = new Map();
  const flow: PlacedFlow["flow"] = new Map();
  for (const [page, { fragments }] of layout.pages.entries()) {
    for (const fragment of fragments) {
      const index = indexes.get(fragment.blockId);
      const block = index === undefined ? undefined : blocks[index];
      const column = fragmentColumns.get(fragment);
      if (index === undefined || !block || column === undefined) continue;
      if (
        fragment.kind === "table" &&
        block.kind === "table" &&
        block.floating
      ) {
        tables.set(
          fragment.blockId,
          placeTable({ page, column, fragment }, block, index),
        );
        continue;
      }
      if (
        fragment.kind === "textBox" ||
        (fragment.kind === "paragraph" &&
          fragment.paginationRole === "empty-carrier")
      ) {
        continue;
      }
      const placed = flow.get(fragment.blockId);
      if (placed) placed.push({ page, column, fragment });
      else flow.set(fragment.blockId, [{ page, column, fragment }]);
    }
  }
  return { tables, flow };
};

type IndexedEnd = TablePageEnd & { index: number };

type FindEndOptions = {
  blocks: readonly FlowBlock[];
  measures: readonly Measure[];
  flow: PlacedFlow["flow"];
  table: PlacedTable;
};

const findEnd = ({
  blocks,
  measures,
  flow,
  table,
}: FindEndOptions): IndexedEnd | undefined => {
  for (let index = table.index + 1; index < blocks.length; index += 1) {
    const blockId = blocks[index]?.id;
    const measure = measures[index];
    const placed = blockId === undefined ? undefined : flow.get(blockId);
    if (blockId === undefined || !measure || !placed) continue;
    const past = placed.findIndex((entry) => isPast(entry, table));
    if (past === 0) return { index, blockId, besidePx: 0 };
    const fragment = past === -1 ? undefined : placed[past]?.fragment;
    if (measure.kind === "paragraph" && fragment?.kind === "paragraph") {
      const besidePx = measuredLineRangeHeight(
        measure.lines,
        0,
        fragment.fromLine,
      );
      return { index, blockId, besidePx };
    }
  }
  return undefined;
};

/** Positive when the first end is further down the text than the second. */
const compareEnds = (first: IndexedEnd, second: IndexedEnd): number => {
  if (first.index !== second.index) return first.index - second.index;
  const px = first.besidePx - second.besidePx;
  return Math.abs(px) <= TABLE_PAGE_END_TOLERANCE_PX ? 0 : px;
};

/** How often a table's end may move back down before it is given up. */
const MAX_END_RETREATS = 1;

/**
 * What the passes found for a table. An end only moves up the text, except for
 * a limited number of retreats; then the table narrows all text it reaches,
 * which can be more than needed but never overlaps.
 */
type TableEndState =
  | { type: "ends"; end: TablePageEnd; retreats: number }
  | { type: "unbounded"; retreats: number }
  | { type: "narrowsAll" };

type TableEndStates = ReadonlyMap<BlockId, TableEndState>;

type NextEndsOptions = {
  blocks: readonly FlowBlock[];
  indexes: ReadonlyMap<BlockId, number>;
  result: FloatingWrapResult;
  states: TableEndStates;
};

type NextEnds = {
  states: TableEndStates;
  /** Text measured without a table may have come to stand beside it. */
  overlaps: boolean;
};

const nextEnds = ({
  blocks,
  indexes,
  result: { layout, measures },
  states,
}: NextEndsOptions): NextEnds | undefined => {
  const reached = new Map<BlockId, IndexedEnd[]>();
  for (const [index, measure] of measures.entries()) {
    const blockId = blocks[index]?.id;
    if (blockId === undefined) continue;
    for (const { tableId, bottomPx } of tableReaches.get(measure) ?? []) {
      const reaches = reached.get(tableId) ?? [];
      reaches.push({ index, blockId, besidePx: bottomPx });
      reached.set(tableId, reaches);
    }
  }
  if (reached.size === 0 && states.size === 0) return undefined;

  const { tables, flow } = placeFlow(layout, blocks, indexes);
  const next = new Map(states);
  let changed = false;
  let overlaps = false;
  for (const tableId of new Set([...reached.keys(), ...states.keys()])) {
    const state = states.get(tableId);
    const table = tables.get(tableId);
    if (state?.type === "narrowsAll" || !table) continue;
    const found = findEnd({ blocks, measures, flow, table });
    const end = state?.type === "ends" ? state.end : undefined;
    const assumedIndex = end && indexes.get(end.blockId);
    const assumed: IndexedEnd | undefined =
      end && assumedIndex !== undefined
        ? { ...end, index: assumedIndex }
        : undefined;
    const retreats = state?.retreats ?? 0;

    if (assumed && (!found || compareEnds(found, assumed) > 0)) {
      if (retreats >= MAX_END_RETREATS) {
        next.set(tableId, { type: "narrowsAll" });
      } else if (found) {
        next.set(tableId, {
          type: "ends",
          end: { blockId: found.blockId, besidePx: found.besidePx },
          retreats: retreats + 1,
        });
      } else {
        // With the old cut the remaining text fits. Measuring it at the
        // narrower width may put a later line on the next page again.
        next.set(tableId, { type: "unbounded", retreats: retreats + 1 });
      }
      changed = true;
      overlaps = true;
      continue;
    }
    if (!found || (assumed && compareEnds(found, assumed) === 0)) continue;
    // Text past the end is measured again only if the table narrowed it.
    if (reached.get(tableId)?.some((reach) => compareEnds(reach, found) > 0)) {
      next.set(tableId, {
        type: "ends",
        end: { blockId: found.blockId, besidePx: found.besidePx },
        retreats,
      });
      changed = true;
    }
  }
  return changed ? { states: next, overlaps } : undefined;
};

const MAX_PAGE_END_ROUNDS = 6;

type SettleTablePageEndsOptions = {
  blocks: readonly FlowBlock[];
  settle: (ends?: TablePageEnds) => FloatingWrapResult;
};

/** Measure text again that left the page or column of a table beside it. */
export const settleTablePageEnds = ({
  blocks,
  settle,
}: SettleTablePageEndsOptions): FloatingWrapResult => {
  const indexes = new Map(blocks.map(({ id }, index) => [id, index]));
  let result = settle();
  // The latest result whose text clears every table on its page.
  let clear = result;
  let states: TableEndStates = new Map();
  for (let round = 0; ; round += 1) {
    const next = nextEnds({ blocks, indexes, result, states });
    if (!next) return result;
    if (!next.overlaps) clear = result;
    if (round === MAX_PAGE_END_ROUNDS) return clear;
    states = next.states;
    const ends = new Map<BlockId, TablePageEnd>();
    for (const [tableId, state] of states) {
      if (state.type === "ends") ends.set(tableId, state.end);
    }
    result = settle(ends);
  }
};
