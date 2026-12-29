/**
 * Places measured tables onto pages: row splitting across pages, repeated
 * header rows, rendered-break and tracked-change row handling, row footnote
 * collection, and floating table placement.
 */

import { panic } from "better-result";

import { bandSkipSpaceBefore } from "./bandSkip";
import {
  projectedFootnoteReserveGrowth,
  RENDERED_BREAK_REFLOW_TOLERANCE_LINES,
} from "./layoutFlowShared";
import {
  resolveFloatingTablePageX,
  resolveFloatingTableY,
} from "./measure/floatingTablePosition";
import type {
  TableFragmentOpening,
  TableRowAbove,
} from "./measure/measureTypes";
import { recordTablePlacement } from "./measure/pageAnchoredTable";
import {
  NO_NESTED_OPENINGS,
  openedTableMeasure,
} from "./measure/tableFragmentRows";
import { resolveTableInlineOffset } from "./measure/tableInlinePlacement";
import { tableFragmentOpening } from "./measure/tableRowHeight";
import { createPaginator, isEmptyCarrier } from "./paginator";
import type { FlowRegion, PageState } from "./paginator";
import { isEmptyParagraph } from "./paragraphSpacing";
import {
  addedFootnoteHeight,
  tableHeaderGroupExtent,
  type TableKeepNextChain,
  tableKeepNextChains,
} from "./tableKeepNext";
import {
  bandCellBands,
  bandCellBreaks,
  type BandCellsShown,
  bandCellsShownBy,
  bandCellStarts,
  bandEmptyRest,
  bandResumesPerCell,
  BREAK_OFFSET_EPSILON,
  buildTableRowBreakInfo,
  countHeaderRows,
  getRowContinuationSkip,
  openingBandBreakInfo,
  perCellRowCut,
  sliceThroughEmptyRest,
  snapOversizedRowBreak,
  snapRowBreak,
  tableBandHasHeaderRow,
  tableBandHeight,
  tableBandNotes,
  tableBandRows,
  tableGeometrySource,
  tableSliceRoom,
} from "./tableRowBreak";
import { collectTableRowFootnoteIds } from "./tableRowFootnotes";
import { tableSliceOpening } from "./tableSliceOpening";
import type {
  FlowBlock,
  LayoutOptions,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
} from "./types";

/**
 * Calculate total height of header rows from their measures.
 */
export function getHeaderRowsHeight(
  measure: TableMeasure,
  headerRowCount: number,
): number {
  let height = 0;
  for (let i = 0; i < headerRowCount && i < measure.rows.length; i++) {
    height += measure.rows[i]!.height; // SAFETY: i < measure.rows.length
  }
  return height;
}

const tableRowStartsWithRenderedPageBreak = (
  block: TableBlock,
  rowIndex: number,
): boolean => {
  const row = block.rows[rowIndex];
  const visibleCells = row?.cells.filter((cell) =>
    cell.blocks.some(
      (cellBlock) =>
        cellBlock.kind !== "paragraph" || !isEmptyParagraph(cellBlock),
    ),
  );
  if (!visibleCells || visibleCells.length === 0) {
    return false;
  }
  const startsWithRenderedPageBreak = (cell: TableCell): boolean => {
    const firstVisibleBlock = cell.blocks.find(
      (cellBlock) =>
        cellBlock.kind !== "paragraph" || !isEmptyParagraph(cellBlock),
    );
    return (
      firstVisibleBlock?.kind === "paragraph" &&
      firstVisibleBlock.attrs?.renderedPageBreakBefore === true
    );
  };

  // A fixed row's leading marker describes the row boundary once, in its
  // first visible cell. Flexible rows need agreement across visible cells
  // because unmarked siblings may carry content from the preceding page.
  if (row?.heightRule === "exact") {
    return startsWithRenderedPageBreak(visibleCells[0]!); // SAFETY: guarded by length check.
  }
  return visibleCells.every(startsWithRenderedPageBreak);
};

const flowBlockHasTrackedChanges = (block: FlowBlock): boolean => {
  if (block.kind === "paragraph") {
    return block.runs.some((run) => {
      if (run.kind === "lineBreak") {
        return false;
      }
      return run.isInsertion || run.isDeletion;
    });
  }
  if (block.kind === "table") {
    return block.rows.some((row) =>
      row.cells.some((cell) => cell.blocks.some(flowBlockHasTrackedChanges)),
    );
  }
  if (block.kind === "textBox") {
    return block.content.some(flowBlockHasTrackedChanges);
  }
  return false;
};

const tableRowsHaveTrackedChanges = (
  block: TableBlock,
  fromRow: number,
  toRow: number,
): boolean =>
  block.rows
    .slice(fromRow, toRow)
    .some((row) =>
      row.cells.some((cell) => cell.blocks.some(flowBlockHasTrackedChanges)),
    );

const NO_OPENING: TableFragmentOpening = {
  cells: [],
  cellsAbove: [],
  gaps: [],
  rows: [],
  nested: NO_NESTED_OPENINGS,
};

type BandLines = ReturnType<typeof bandCellBreaks>;

/** Whether two layouts of a band place every line of its cells alike. */
const haveSameLines = (left: BandLines, right: BandLines): boolean =>
  left.every((row, index) =>
    row.every(({ lines }, cellIndex) =>
      lines.every((line, lineIndex) => {
        const other = right[index]?.[cellIndex]?.lines[lineIndex];
        return (
          other !== undefined &&
          Math.abs(line.top - other.top) <= BREAK_OFFSET_EPSILON &&
          Math.abs(line.bottom - other.bottom) <= BREAK_OFFSET_EPSILON
        );
      }),
    ),
  );

type LayoutTableOptions = {
  block: TableBlock;
  measure: TableMeasure;
  paginator: ReturnType<typeof createPaginator>;
  footnoteHeightById: LayoutOptions["footnoteHeightById"];
  headerGroupStart: LayoutOptions["tableHeaderGroupStart"];
  /**
   * Whether a `w:keepNext` group of blocks above the table reaches its first
   * rows. That group has already chosen where they start, and moving them on
   * would leave it behind.
   */
  startsWithBlockAbove: boolean;
};

/**
 * How a table placement meets what is above it on its page: it continues
 * the table's previous rows there, or it opens, alone or under repeated
 * header rows.
 */
type TablePlacementStart = "inFlow" | "opens" | "opensUnderHeaders";

/**
 * What of a table its page shows directly above a placement: the table's
 * rows, only header rows a fragment of hidden rows repeats, or nothing.
 */
type PriorTableRows = "rows" | "headers" | "none";

type PlacementStartOptions = {
  readonly rowIndex: number;
  readonly state: PageState;
  readonly repeatsHeaders: boolean;
};

/** Layout a table block onto pages. */
export function layoutTable({
  block,
  measure,
  paginator,
  footnoteHeightById,
  headerGroupStart,
  startsWithBlockAbove,
}: LayoutTableOptions): void {
  const rows = measure.rows;
  if (rows.length === 0) {
    return;
  }
  // A band is a row, or the rows a vertical merge ties together: pagination
  // places it whole or splits it between whole lines (`tableRowBreak.ts`), and
  // every index below that starts a placement is a band's first row.
  const breakInfo = buildTableRowBreakInfo(block, measure);
  const geometrySource = tableGeometrySource(block, measure);
  const bandEnd = (rowIndex: number): number =>
    breakInfo.bandEnds[rowIndex] ?? rowIndex + 1;
  const bandHeight = (rowIndex: number): number =>
    tableBandHeight(breakInfo, rowIndex);
  const rowFootnoteIds = block.rows.map((row) =>
    collectTableRowFootnoteIds(row, footnoteHeightById),
  );
  const noteHeightOf = (id: number): number => footnoteHeightById?.get(id) ?? 0;
  const bandFootnoteIds = (rowIndex: number): number[] => [
    ...new Set(rowFootnoteIds.slice(rowIndex, bandEnd(rowIndex)).flat()),
  ];
  // Detect header rows (consecutive rows at start with isHeader: true)
  const headerRowCount = countHeaderRows(block);
  const headerRowsHeight = getHeaderRowsHeight(measure, headerRowCount);
  // What a continuation that repeats the header rows shows above its body.
  const lastHeaderRow = block.rows
    .slice(0, headerRowCount)
    .findLastIndex((row) => !row.hidden);
  const repeatedHeaderRowAbove: TableRowAbove =
    lastHeaderRow < 0
      ? { kind: "opensFragment" }
      : { kind: "row", rowIndex: lastHeaderRow };
  // A continuation starting at `rowIndex` opens, under `rowAbove`, at the
  // first row it shows: a hidden row paints nothing. The table's first row
  // opens the table itself, as measured.
  const openingOf = (
    rowIndex: number,
    rowAbove: TableRowAbove,
  ): TableFragmentOpening | undefined => {
    const shownRow = block.rows.findIndex(
      (row, index) => index >= rowIndex && !row.hidden,
    );
    if (rowIndex === 0 || shownRow < 0) {
      return undefined;
    }
    const cells = (block.rows[shownRow]?.cells ?? []).map((cell) => ({
      rowIndex: shownRow,
      column:
        geometrySource.grid.sourceColumnsByCell.get(cell) ??
        panic("table opening: the cell is not in the grid"),
      rowAbove,
    }));
    return {
      cells,
      cellsAbove: [],
      gaps: [],
      nested: NO_NESTED_OPENINGS,
      rows: tableFragmentOpening({
        block,
        measure: openedTableMeasure({ block, measure, opening: undefined }),
        grid: geometrySource.grid,
        rowIndex: shownRow,
        cells,
        exactBand: "drops",
      }),
    };
  };
  // What the opening `placed` adds to the height of the rows in [fromRow, toRow).
  const openingGrowth = (
    fromRow: number,
    toRow: number,
    placed: TableFragmentOpening | undefined,
  ): number =>
    (placed?.rows ?? [])
      .filter((row) => row.rowIndex >= fromRow && row.rowIndex < toRow)
      .reduce(
        (growth, row) =>
          growth + row.height - (rows[row.rowIndex]?.height ?? 0),
        0,
      );
  // The height of the band at `rowIndex` where `opening` places it.
  const openedBandHeight = (
    rowIndex: number,
    opening: TableFragmentOpening | undefined,
  ): number =>
    bandHeight(rowIndex) + openingGrowth(rowIndex, bandEnd(rowIndex), opening);
  const bandBreakInfo = (opening: TableFragmentOpening | undefined) =>
    opening === undefined
      ? breakInfo
      : openingBandBreakInfo(block, measure, opening);
  const opening = paginator.getCurrentState();
  // Page and margin anchors (including the implicit margin) have the
  // same x in every column. Only a text anchor follows the column.
  const pageWide = block.floating && block.floating.horzAnchor !== "text";
  const emptyOpening = (state: PageState) =>
    block.floating
      ? state.page.fragments.every(isEmptyCarrier)
      : state.page.fragments.length === 0;
  const advanceRegion = () => {
    const state = paginator.getCurrentState();
    // If even the first line missed an empty sheet, release the anchor
    // offset once before advancing. Never rewind an occupied sheet.
    if (
      block.floating &&
      emptyOpening(state) &&
      state.columnIndex === 0 &&
      state.cursorY > state.topMargin
    ) {
      state.cursorY = state.topMargin;
      return;
    }
    if (pageWide) paginator.advanceToNextPage();
    else paginator.forceColumnBreak();
  };
  // Space above what the table places next: past a page-pinned band before its
  // first row, on the page it was measured to clear.
  const bandSkipAbove = (rowIndex: number, state: PageState): number =>
    rowIndex === 0 ? bandSkipSpaceBefore(measure, state, opening.page) : 0;
  // `addFragment` leaves the larger of that and the previous block's space.
  // It leaves none at the top of a following column.
  const spaceAbove = (rowIndex: number, state: PageState): number =>
    state.columnIndex > 0 && paginator.isAtFreshColumnRegion()
      ? 0
      : Math.max(bandSkipAbove(rowIndex, state), state.trailingSpacing);
  if (
    headerGroupStart === "keep-together" &&
    !startsWithBlockAbove &&
    headerRowCount > 0 &&
    opening.cursorY > opening.topMargin
  ) {
    const group = tableHeaderGroupExtent({
      block,
      info: breakInfo,
      footnoteHeightById,
      headerRowCount,
      pageHeight: opening.rawContentBottom - opening.topMargin,
    });
    const available = paginator.getAvailableHeight() - spaceAbove(0, opening);
    const reserveGrowth = projectedFootnoteReserveGrowth(
      opening,
      addedFootnoteHeight({
        ids: group?.footnoteIds ?? [],
        placed: opening.page.footnoteIds ?? [],
        footnoteHeightById,
      }),
      paginator.footnoteSeparatorHeight,
    );
    if (group && group.height + reserveGrowth > available) {
      // Advance once. A group taller than a full region then breaks between
      // its rows using the ordinary row flow.
      advanceRegion();
    }
  }

  let currentRowIndex = 0;

  // X position from justification / indent, recomputed per fragment because the
  // active column can change across section breaks.
  const computeTableX = ({
    columnIndex,
    rowIndex,
  }: {
    columnIndex: number;
    rowIndex: number;
  }): number => {
    if (block.floating) {
      return floatingTableX(block, measure.totalWidth, paginator, columnIndex);
    }
    const x = paginator.getColumnX(columnIndex);
    return (
      x +
      resolveTableInlineOffset({
        table: block,
        rowJustification: block.rows[rowIndex]?.justification,
        frameWidth: paginator.columnWidth,
        tableWidth: measure.totalWidth,
      })
    );
  };

  const getCurrentRowCapacity = (state = paginator.getCurrentState()): number =>
    state.rawContentBottom - state.topMargin;

  // Compare repeated header height against the page's body room after footnotes
  // (`state.contentBottom - state.topMargin`), matching the available height
  // used by the slice and row-packing loops. When repeating the header would
  // leave no room for body content on that page, suppress the repeat so the
  // body row can make progress.
  const headersRepeatWithin = (rowIndex: number, bodyRoom: number): boolean =>
    headerRowCount > 0 &&
    rowIndex >= headerRowCount &&
    headerRowsHeight < Math.max(0, bodyRoom);
  const canRepeatHeaders = (rowIndex: number, state: PageState): boolean =>
    headersRepeatWithin(rowIndex, state.contentBottom - state.topMargin);

  // A row that cannot split (`w:cantSplit`, or an exact `w:trHeight`) and
  // that a fresh flow region holds alone, but not below the repeated header
  // rows (§17.4.49 `w:tblHeader`). From compatibility mode 15, which is also
  // when a leading header group starts together, the repeat is left out and
  // the row opens the region. Earlier modes keep the repeat: a `w:cantSplit`
  // row stays whole below it and runs past the bottom of the region, and an
  // exact row is clipped there.
  const repeatsWithKeptGroup = headerGroupStart === "keep-together";
  const unsplittableRowFitsOnlyWithoutRepeat = (
    rowIndex: number,
    availableHeight: number,
  ): boolean => {
    const sourceRow = block.rows[rowIndex];
    const alone = openedBandHeight(
      rowIndex,
      placementOpening(rowIndex, "opens"),
    );
    const underHeaders =
      headerRowsHeight +
      openedBandHeight(
        rowIndex,
        placementOpening(rowIndex, "opensUnderHeaders"),
      );
    return (
      sourceRow !== undefined &&
      bandEnd(rowIndex) === rowIndex + 1 &&
      (sourceRow.cantSplit === true || sourceRow.heightRule === "exact") &&
      alone <= availableHeight &&
      underHeaders > availableHeight
    );
  };

  // What of the table this page shows directly above `rowIndex`: its rows,
  // only the header rows a fragment of hidden rows repeats, or nothing. A
  // fragment of hidden rows alone shows no row, so what is above it counts.
  const priorTableRowsOf = (
    rowIndex: number,
    state = paginator.getCurrentState(),
  ): PriorTableRows => {
    let nextRow = rowIndex;
    let nextTop = state.cursorY;
    for (const previous of state.page.fragments.toReversed()) {
      if (
        previous.kind !== "table" ||
        previous.blockId !== block.id ||
        previous.toRow !== nextRow ||
        previous.x !==
          computeTableX({
            columnIndex: state.columnIndex,
            rowIndex: previous.fromRow,
          }) ||
        previous.y + previous.height !== nextTop
      ) {
        return "none";
      }
      if (
        block.rows
          .slice(previous.fromRow, previous.toRow)
          .some((row) => !row.hidden)
      ) {
        return "rows";
      }
      if ((previous.headerRowCount ?? 0) > 0) {
        return "headers";
      }
      nextRow = previous.fromRow;
      nextTop = previous.y;
    }
    return "none";
  };

  const shouldRepeatHeaderRows = (
    rowIndex: number,
    consumed: number,
    state = paginator.getCurrentState(),
  ): boolean =>
    canRepeatHeaders(rowIndex, state) &&
    !(consumed === 0 && priorTableRowsOf(rowIndex, state) !== "none");
  // How a placement starting at `rowIndex` in `state` meets what is above
  // it: directly below the table's previous rows on the same page it
  // continues their grid, so the shared edge keeps one owner; otherwise it
  // opens, under the repeated header rows when the page repeats them.
  const placementStartOf = ({
    rowIndex,
    state,
    repeatsHeaders,
  }: PlacementStartOptions): TablePlacementStart => {
    const prior = priorTableRowsOf(rowIndex, state);
    if (prior !== "none" && repeatsHeaders) {
      return panic("header rows repeat only where a table placement opens");
    }
    switch (prior) {
      case "none":
        return repeatsHeaders ? "opensUnderHeaders" : "opens";
      case "headers":
        return "opensUnderHeaders";
      case "rows":
        return "inFlow";
      default:
        prior satisfies never;
        return panic("unhandled prior table rows");
    }
  };
  const placementOpening = (
    rowIndex: number,
    start: TablePlacementStart,
  ): TableFragmentOpening | undefined => {
    switch (start) {
      case "inFlow":
        return undefined;
      case "opens":
        return openingOf(rowIndex, { kind: "opensFragment" });
      case "opensUnderHeaders":
        return openingOf(rowIndex, repeatedHeaderRowAbove);
      default:
        start satisfies never;
        return panic("unhandled table placement start");
    }
  };
  // The band's height opening a placement in `state`.
  const currentOpenedBandHeight = (
    rowIndex: number,
    state = paginator.getCurrentState(),
  ): number =>
    openedBandHeight(
      rowIndex,
      placementOpening(
        rowIndex,
        placementStartOf({
          rowIndex,
          state,
          repeatsHeaders: shouldRepeatHeaderRows(rowIndex, 0, state),
        }),
      ),
    );

  /** Whether nothing is placed on the page yet. */
  const regionIsFresh = (state: PageState): boolean =>
    state.cursorY === state.topMargin && emptyOpening(state);
  // True when nothing of this column precedes the row except, possibly, this
  // table's own leading header rows placed at the column top. Moving on from
  // there gains no room: the next region would repeat those same headers.
  const rowOpensFlowRegion = (rowIndex: number, state: PageState): boolean => {
    if (state.cursorY === state.topMargin) {
      return true;
    }
    const previous = state.page.fragments.at(-1);
    return (
      rowIndex > 0 &&
      rowIndex <= headerRowCount &&
      previous?.kind === "table" &&
      previous.blockId === block.id &&
      previous.fromRow === 0 &&
      previous.toRow === rowIndex &&
      previous.y === state.topMargin &&
      previous.y + previous.height === state.cursorY
    );
  };

  // Each cell's breaks in a band, flattened across its rows.
  const bandCells = (rowIndex: number) =>
    bandCellBreaks(geometrySource, rowIndex, bandEnd(rowIndex)).flat();

  /** The room a fresh flow region has for body rows. */
  const freshRowRoom = (rowIndex: number, state: PageState): number =>
    getCurrentRowCapacity(state) -
    (canRepeatHeaders(rowIndex, state) ? headerRowsHeight : 0);

  const canSplitRow = (
    rowIndex: number,
    state = paginator.getCurrentState(),
  ): boolean => {
    const row = rows[rowIndex];
    const sourceRow = block.rows[rowIndex];
    const end = bandEnd(rowIndex);
    const multiRow = end > rowIndex + 1;
    if (
      !row ||
      !sourceRow ||
      (!multiRow && sourceRow.heightRule === "exact") ||
      tableBandHasHeaderRow(block, breakInfo, rowIndex)
    ) {
      return false;
    }
    // One offset is the band's own end, so only the cells' lines can break it.
    if ((breakInfo.oversizedBreakOffsets[rowIndex]?.length ?? 0) <= 1) {
      const cells = bandCells(rowIndex);
      if (!cells.some(({ lines }) => lines.length > 1)) {
        // Even single-line cells can finish separately when staggered.
        // Move the whole row first. Only split it if a fresh page with
        // its notes still cannot hold it.
        if (
          !regionIsFresh(state) ||
          multiRow ||
          sourceRow.cantSplit ||
          bandFootnoteIds(rowIndex).length === 0 ||
          sourceRow.cells.some((cell) =>
            cell.blocks.some((child) => child.kind === "table"),
          )
        ) {
          return false;
        }
        const ends = new Set(
          cells.flatMap(({ lines }) => lines.map((line) => line.bottom)),
        );
        if (ends.size < 2) return false;
      }
    }
    const freshRepeats = canRepeatHeaders(rowIndex, state);
    const freshHeaderOverhead = freshRepeats ? headerRowsHeight : 0;
    const height = currentOpenedBandHeight(rowIndex, state);
    const requiredHeight =
      openedBandHeight(
        rowIndex,
        placementOpening(
          rowIndex,
          freshRepeats ? "opensUnderHeaders" : "opens",
        ),
      ) + freshHeaderOverhead;
    const oversized = requiredHeight > getCurrentRowCapacity(state);
    // An anchored table continues between rows. A band that cannot fit
    // even on a fresh page still needs the ordinary line and note planner.
    if (
      block.floating &&
      !oversized &&
      bandFootnoteIds(rowIndex).length === 0
    ) {
      return false;
    }
    // Inside a band, a `w:cantSplit` row is kept whole by the band's offsets.
    if (!multiRow && sourceRow.cantSplit) {
      // w:cantSplit (§17.4.6) keeps the row on one page only while a page can
      // hold it. A taller row first moves to a fresh flow region and splits
      // there; an exact w:trHeight row keeps its fixed box and never splits.
      // A row the region holds alone stays whole below a repeated header
      // that leaves it short; see `repeatYieldsToWholeRow`.
      return (
        height > getCurrentRowCapacity(state) &&
        rowOpensFlowRegion(rowIndex, state)
      );
    }
    if (!multiRow && row.heightSource === "minimum" && !oversized) {
      return false;
    }

    const currentHeaderOverhead = shouldRepeatHeaderRows(rowIndex, 0, state)
      ? headerRowsHeight
      : 0;
    const currentAvailableHeight =
      paginator.getAvailableHeight() -
      currentHeaderOverhead -
      spaceAbove(rowIndex, state);
    if (oversized || height > currentAvailableHeight) {
      return true;
    }
    // A row that fits without its notes breaks above the line whose note does
    // not.
    const onPage = new Set(state.page.footnoteIds);
    let noteHeight = 0;
    for (const id of bandFootnoteIds(rowIndex)) {
      noteHeight += onPage.has(id) ? 0 : noteHeightOf(id);
    }
    return (
      height +
        projectedFootnoteReserveGrowth(
          state,
          noteHeight,
          paginator.footnoteSeparatorHeight,
        ) >
      currentAvailableHeight
    );
  };

  // Where a `w:keepNext` chain starts, it either stays with the rows above or
  // opens the next region whole. A chain no region holds breaks like rows
  // without it, so both tests count the same: the repeated header rows, the
  // rows as they open there, and the notes the page gains.
  const keepNextChains = new Map(
    tableKeepNextChains({
      block,
      measure,
      info: breakInfo,
      headerRowCount,
      footnoteHeightById,
    }).map((chain) => [chain.fromRow, chain]),
  );
  const openedChainHeight = (
    chain: TableKeepNextChain,
    placed: TableFragmentOpening | undefined,
  ): number =>
    chain.height +
    openingGrowth(chain.fromRow, bandEnd(chain.lastBandRow), placed);
  const regionHolds = (
    region: FlowRegion,
    chain: TableKeepNextChain,
  ): boolean => {
    const repeatsHeaders = headersRepeatWithin(chain.fromRow, region.height);
    return (
      openedChainHeight(
        chain,
        placementOpening(
          chain.fromRow,
          repeatsHeaders ? "opensUnderHeaders" : "opens",
        ),
      ) +
        (repeatsHeaders ? headerRowsHeight : 0) +
        projectedFootnoteReserveGrowth(
          region,
          addedFootnoteHeight({
            ids: chain.footnoteIds,
            placed: region.footnoteIds,
            footnoteHeightById,
          }),
          paginator.footnoteSeparatorHeight,
        ) <=
      region.height - region.trailingSpacing
    );
  };
  /** Where the flow would go on with the chain whole: the nearest that holds it. */
  const nextHoldOf = (
    chain: TableKeepNextChain,
  ): "region" | "page" | undefined => {
    if (regionHolds(paginator.getNextFlowRegion(), chain)) {
      return "region";
    }
    const page = paginator.getNextPageRegion();
    return page && regionHolds(page, chain) ? "page" : undefined;
  };
  const chainFitsAtCursor = (
    chain: TableKeepNextChain,
    state: PageState,
    headerOverhead: number,
  ): boolean => {
    return (
      openedChainHeight(
        chain,
        placementOpening(
          chain.fromRow,
          placementStartOf({
            rowIndex: chain.fromRow,
            state,
            repeatsHeaders: headerOverhead > 0,
          }),
        ),
      ) +
        headerOverhead +
        projectedFootnoteReserveGrowth(
          state,
          addedFootnoteHeight({
            ids: chain.footnoteIds,
            placed: state.page.footnoteIds ?? [],
            footnoteHeightById,
          }),
          paginator.footnoteSeparatorHeight,
        ) <=
      paginator.getAvailableHeight() - spaceAbove(chain.fromRow, state)
    );
  };
  const firstShownRow = block.rows.findIndex((row) => !row.hidden);

  while (currentRowIndex < rows.length) {
    const rowState = paginator.getCurrentState();
    const rowHeaderOverhead = shouldRepeatHeaderRows(
      currentRowIndex,
      0,
      rowState,
    )
      ? headerRowsHeight
      : 0;
    const rowAvailableHeight =
      paginator.getAvailableHeight() -
      rowHeaderOverhead -
      spaceAbove(currentRowIndex, rowState);
    const rowStartsFreshPage = regionIsFresh(rowState);

    const startingChain = keepNextChains.get(currentRowIndex);
    if (
      startingChain &&
      !(startsWithBlockAbove && currentRowIndex === firstShownRow) &&
      !paginator.isAtFlowRegionTop() &&
      !chainFitsAtCursor(startingChain, rowState, rowHeaderOverhead)
    ) {
      const hold = nextHoldOf(startingChain);
      if (hold !== undefined) {
        if (hold === "page") {
          paginator.advanceToNextPage();
        } else {
          advanceRegion();
        }
        continue;
      }
    }

    // A leading w:lastRenderedPageBreak is Word's cached boundary for this
    // row. Keep the hint advisory while the row fits, but when Folio would
    // otherwise split it in the remaining page space, snap the row to the
    // cached page boundary. Oversized rows still split after reaching the
    // fresh page, so the hint cannot create a retry loop.
    if (
      !rowStartsFreshPage &&
      tableRowStartsWithRenderedPageBreak(block, currentRowIndex) &&
      !tableRowsHaveTrackedChanges(
        block,
        currentRowIndex,
        bandEnd(currentRowIndex),
      ) &&
      currentOpenedBandHeight(currentRowIndex, rowState) > rowAvailableHeight
    ) {
      paginator.forcePageBreak();
      continue;
    }

    // Break permitted bands between whole text lines when they exceed the
    // current flow region; bands taller than a full region use the same path
    // repeatedly.
    if (canSplitRow(currentRowIndex)) {
      const bandStart = currentRowIndex;
      const splitEnd = bandEnd(bandStart);
      const bandNoteIds = bandFootnoteIds(bandStart);
      // The band as the openings so far place it: a continuation sizes and
      // edges its opening rows for that page, and each later slice the cells
      // its cut opens (`tableFragmentOpening`). A slice cuts in the geometry
      // its own opening gives, and carries that opening.
      const bandLayoutOf = (placed: TableFragmentOpening | undefined) => {
        const info = bandBreakInfo(placed);
        const source =
          placed === undefined
            ? geometrySource
            : tableGeometrySource(block, measure, placed);
        let cachedCellBreaks: ReturnType<typeof bandCellBreaks> | undefined;
        let cachedFlatCellBreaks:
          ReturnType<typeof bandCellBreaks>[number] | undefined;
        const cellBreaks = () =>
          (cachedCellBreaks ??= bandCellBreaks(source, bandStart, splitEnd));
        return {
          info,
          source,
          height: tableBandHeight(info, bandStart),
          rows: tableBandRows(block, info, bandStart),
          renderedBreakHints: tableRowsHaveTrackedChanges(
            block,
            bandStart,
            splitEnd,
          )
            ? []
            : (info.renderedBreakHints[bandStart] ?? []),
          cellBreaks,
          notes:
            bandNoteIds.length === 0
              ? []
              : tableBandNotes(source, bandStart, splitEnd, (id) =>
                  bandNoteIds.includes(id),
                ),
          flatCellBreaks: () => (cachedFlatCellBreaks ??= cellBreaks().flat()),
        };
      };
      const bandStartIn = (state: PageState): TablePlacementStart =>
        placementStartOf({
          rowIndex: bandStart,
          state,
          repeatsHeaders: shouldRepeatHeaderRows(bandStart, 0, state),
        });
      let bandPlacementStart = bandStartIn(paginator.getCurrentState());
      let bandOpening = placementOpening(bandStart, bandPlacementStart);
      let band = bandLayoutOf(bandOpening);
      // The opening the band had before the last cut; the next slice opens
      // the cells that cut starts, under what its page shows above them.
      let openingBeforeCut = bandOpening;
      // The inner row with `rule` that `offset` falls strictly inside.
      const innerRowAt = (
        offset: number,
        rule: (row: TableBlock["rows"][number]) => boolean,
      ) =>
        band.rows.length > 1
          ? band.rows.find(
              ({ row, top, bottom }) =>
                rule(row) &&
                top < offset - BREAK_OFFSET_EPSILON &&
                offset < bottom - BREAK_OFFSET_EPSILON,
            )
          : undefined;
      let consumed = 0;
      // What a per-cell cut showed of each cell below where the band resumes.
      let cellsShown: BandCellsShown = rows
        .slice(bandStart, splitEnd)
        .map(({ cells }) => cells.map(() => 0));
      // The band's notes earlier slices showed, by index: reading order stays
      // the same while an opening moves their lines.
      const noted = new Set<number>();
      const placedNoteIds = new Set<number>();
      // Rendered break hints below `consumed` the flow already broke the
      // band at, one per page it moved on to there. Counted from the cut, not
      // by index or offset, since an opening rebuilds the hints below it.
      let passedHints = { after: 0, count: 0 };
      const renderedBreakHintAhead = () =>
        band.renderedBreakHints
          .filter(({ offset }) => offset > consumed)
          .at(passedHints.after === consumed ? passedHints.count : 0);
      const advanceAfterNaturalFlowBreak = (
        previousPageNumber: number,
      ): void => {
        if (paginator.getCurrentState().page.number > previousPageNumber) {
          passedHints = {
            after: consumed,
            count: passedHints.after === consumed ? passedHints.count + 1 : 1,
          };
        }
      };
      while (consumed < band.height) {
        const sliceState = paginator.getCurrentState();
        const repeatHeaderRows = shouldRepeatHeaderRows(
          currentRowIndex,
          consumed,
          sliceState,
        );
        if (consumed === 0) {
          const start = bandStartIn(sliceState);
          if (start !== bandPlacementStart) {
            bandPlacementStart = start;
            bandOpening = placementOpening(bandStart, start);
            band = bandLayoutOf(bandOpening);
          }
        } else {
          const cutBand = bandLayoutOf(openingBeforeCut);
          const sliceOpening = tableSliceOpening({
            measure,
            before: openingBeforeCut,
            band: cutBand,
            bandStart,
            nextTop: consumed,
            cellStarts: bandCellStarts({
              rows: cutBand.rows,
              shown: cellsShown,
              bandTop: consumed,
            }),
            rowAbove: repeatHeaderRows
              ? repeatedHeaderRowAbove
              : { kind: "opensFragment" },
          });
          if (sliceOpening !== bandOpening) {
            bandOpening = sliceOpening;
            band = bandLayoutOf(sliceOpening);
          }
        }
        const headerOverhead = repeatHeaderRows ? headerRowsHeight : 0;
        const isFreshPage = regionIsFresh(sliceState);
        const regionAvail =
          paginator.getAvailableHeight() -
          headerOverhead -
          (consumed === 0 ? spaceAbove(bandStart, sliceState) : 0);
        const cellBreaks = band.cellBreaks();
        const cellResume = {
          rows: band.rows,
          shown: cellsShown,
          bandTop: consumed,
        };
        const cellStarts = bandCellStarts(cellResume);
        const cellCutFrom = {
          cells: band.flatCellBreaks(),
          starts: cellStarts.flat(),
          bandTop: consumed,
        };
        const { info: sliceInfo } = band;
        const sliceAvail = tableSliceRoom({
          cells: cellCutFrom.cells,
          notes: band.notes.filter(
            ({ id }, index) =>
              !noted.has(index) &&
              sliceState.page.footnoteIds?.includes(id) !== true,
          ),
          heightOf: noteHeightOf,
          growthOf: (height) =>
            projectedFootnoteReserveGrowth(
              sliceState,
              height,
              paginator.footnoteSeparatorHeight,
            ),
          from: consumed,
          available: regionAvail,
          breaksWithin: isFreshPage
            ? (maxSlice) =>
                snapOversizedRowBreak(
                  sliceInfo,
                  bandStart,
                  cellCutFrom.bandTop,
                  maxSlice,
                ) > 0 || perCellRowCut({ ...cellCutFrom, maxSlice }) !== null
            : undefined,
        });
        let slice = snapRowBreak(
          band.info,
          currentRowIndex,
          consumed,
          sliceAvail,
        );
        let forceRenderedPageBreak = false;
        let perCellCut: { cut: number; nextTop: number } | null = null;
        // Where the band resumes when an exact-height row's box is clipped.
        let clippedThrough: number | undefined;
        const sliceEnd = consumed + sliceAvail;
        // A minimum can extend past the last line by more than a page.
        // Consume its empty tail without inventing an additional line break.
        if (
          splitEnd === bandStart + 1 &&
          rows[bandStart]?.heightSource === "minimum" &&
          sliceAvail > 0 &&
          cellCutFrom.cells.every(({ lines }) =>
            lines.every(
              (line) => line.bottom <= sliceEnd + BREAK_OFFSET_EPSILON,
            ),
          )
        ) {
          slice = Math.min(sliceAvail, band.height - consumed);
        }
        const restSource = {
          rows: band.rows,
          measured: band.source.measure.rows.slice(bandStart, splitEnd),
          cells: cellBreaks,
          starts: cellStarts,
          pageRoom: freshRowRoom(bandStart, sliceState),
        };
        slice = sliceThroughEmptyRest({
          ...restSource,
          from: consumed,
          slice,
          available: sliceAvail,
        });
        if (slice <= 0) {
          if (!isFreshPage) {
            // Not even one line fits in the space left; continue in the next
            // column, or on a fresh page when this is the last column.
            const previousPageNumber = sliceState.page.number;
            advanceRegion();
            advanceAfterNaturalFlowBreak(previousPageNumber);
            continue;
          }
          // Fresh page, and the next nested row that wants to stay whole is
          // taller than it, so it breaks between its lines. If a single line
          // still exceeds the page, place it anyway so the loop makes progress.
          slice = snapOversizedRowBreak(
            band.info,
            currentRowIndex,
            consumed,
            sliceAvail,
          );
          // Whole lines come before w:cantSplit (§17.4.6). A cut at the edge
          // of a protected row a region holds keeps both: the cells' lines
          // crossing it wait for the next page.
          const keptRow = innerRowAt(
            consumed + slice,
            (row) => row.cantSplit === true,
          );
          if (keptRow && keptRow.bottom - keptRow.top <= sliceAvail) {
            for (const edge of [keptRow.bottom, keptRow.top]) {
              if (
                edge <= consumed + BREAK_OFFSET_EPSILON ||
                edge - consumed > sliceAvail
              ) {
                continue;
              }
              const cutPlan = perCellRowCut({
                ...cellCutFrom,
                maxSlice: edge - consumed,
              });
              if (cutPlan) {
                slice = edge - consumed;
                perCellCut = cutPlan;
                break;
              }
            }
          }
          if (slice <= 0) {
            const from = consumed;
            const next = band.info.oversizedBreakOffsets[currentRowIndex]?.find(
              (o) => o > from,
            );
            slice = (next ?? band.height) - consumed;
            // An exact-height row (§17.4.81) keeps its fixed box: the page
            // clips it and the band resumes below it. Otherwise no boundary
            // every cell shares fits on a page, so each cell breaks at its own
            // lines instead of the row overflowing and clipping.
            const fixedRow =
              sliceAvail > 0
                ? innerRowAt(
                    consumed + sliceAvail,
                    (row) => row.heightRule === "exact",
                  )
                : undefined;
            if (
              slice > sliceAvail &&
              sliceAvail > 0 &&
              fixedRow &&
              fixedRow.bottom > consumed + BREAK_OFFSET_EPSILON
            ) {
              slice = sliceAvail;
              clippedThrough = fixedRow.bottom;
            } else if (slice > sliceAvail && sliceAvail > 0) {
              const cutPlan = perCellRowCut({
                ...cellCutFrom,
                maxSlice: sliceAvail,
              });
              if (cutPlan) {
                slice = sliceAvail;
                perCellCut = cutPlan;
              }
            }
          }
        }
        if (!perCellCut && clippedThrough === undefined) {
          slice = sliceThroughEmptyRest({
            ...restSource,
            from: consumed,
            slice,
            available: sliceAvail,
          });
        }
        const renderedBreakHint = renderedBreakHintAhead();
        if (
          !perCellCut &&
          renderedBreakHint &&
          renderedBreakHint.offset <= consumed + slice &&
          sliceAvail - (renderedBreakHint.offset - consumed) <=
            renderedBreakHint.lineAdvance *
              RENDERED_BREAK_REFLOW_TOLERANCE_LINES
        ) {
          slice = renderedBreakHint.offset - consumed;
          forceRenderedPageBreak = true;
        }
        // Reconstructing a snapped offset after subtraction can leave a
        // fractional-pixel tail and force a blank continuation page.
        const endOffset = consumed + slice;
        let sliceBottom =
          Math.abs(band.height - endOffset) <= BREAK_OFFSET_EPSILON
            ? band.height
            : endOffset;
        const continuationSkip =
          sliceBottom < band.height
            ? getRowContinuationSkip(band.info, currentRowIndex, sliceBottom)
            : 0;
        const cutThrough =
          clippedThrough ??
          (perCellCut
            ? perCellCut.nextTop
            : Math.min(band.height, sliceBottom + continuationSkip));
        const emptyRest = bandEmptyRest({ ...restSource, cut: sliceBottom });
        let nextConsumed = cutThrough;
        if (emptyRest?.mayEnd) {
          if (emptyRest.resume < band.height || splitEnd < rows.length) {
            nextConsumed = Math.max(cutThrough, emptyRest.resume);
          } else if (emptyRest.holdsContent) {
            // The table ends here, so the row does too, with its own border
            // below its text.
            const rowTop = band.rows[emptyRest.index]?.top ?? 0;
            const ended = {
              ...(bandOpening ?? NO_OPENING),
              rows: [
                ...(bandOpening?.rows ?? []).filter(
                  ({ rowIndex }) => rowIndex !== bandStart + emptyRest.index,
                ),
                {
                  rowIndex: bandStart + emptyRest.index,
                  height: sliceBottom - rowTop,
                },
              ],
            };
            const endedBand = bandLayoutOf(ended);
            // Aligned text moves with the row's end, which it may do only
            // where this fragment shows all of the band.
            if (
              (consumed === 0 && !perCellCut) ||
              haveSameLines(cellBreaks, endedBand.cellBreaks())
            ) {
              bandOpening = ended;
              band = endedBand;
              sliceBottom = band.height;
              nextConsumed = band.height;
            }
          }
        }
        const reachesRowEnd = nextConsumed >= band.height;
        const moreAfter = !reachesRowEnd || splitEnd < rows.length;
        // Cut per cell below, or resuming below what a per-cell cut showed.
        const cellBands =
          perCellCut || bandResumesPerCell(cellResume)
            ? bandCellBands({
                cells: cellBreaks,
                starts: cellStarts,
                cut: sliceBottom,
                nextTop: perCellCut ? cutThrough : sliceBottom,
              })
            : undefined;
        const fragmentHeight = headerOverhead + slice;
        const sliceFragment: TableFragment = {
          kind: "table",
          blockId: block.id,
          x: computeTableX({
            columnIndex: sliceState.columnIndex,
            rowIndex: currentRowIndex,
          }),
          y: 0,
          width: measure.totalWidth,
          height: fragmentHeight,
          fromRow: currentRowIndex,
          toRow: splitEnd,
          ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
          ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
          ...(consumed > 0 || currentRowIndex > 0
            ? { continuesFromPrev: true }
            : {}),
          ...(moreAfter ? { continuesOnNext: true } : {}),
          ...(repeatHeaderRows ? { headerRowCount } : {}),
          ...(consumed > 0 ? { topClip: consumed } : {}),
          ...(sliceBottom >= band.height ? {} : { bottomClip: sliceBottom }),
          ...(cellBands ? { cellBands } : {}),
          ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
          ...(bandOpening ? { opening: bandOpening } : {}),
        };
        const sliceNoteIds = new Set<number>();
        for (const [
          index,
          { id, row, cellIndex, line },
        ] of band.notes.entries()) {
          const shownThrough = Math.max(
            nextConsumed,
            cellBands?.[row]?.[cellIndex]?.bottom ?? 0,
          );
          if (
            !noted.has(index) &&
            (reachesRowEnd ||
              line.bottom <= shownThrough + BREAK_OFFSET_EPSILON)
          ) {
            noted.add(index);
            placedNoteIds.add(id);
            sliceNoteIds.add(id);
          }
        }
        if (reachesRowEnd) {
          // A reference no measured line holds still shows its note.
          for (const id of bandNoteIds) {
            if (!placedNoteIds.has(id)) {
              sliceNoteIds.add(id);
            }
          }
        }
        const newNoteIds = [...sliceNoteIds].filter(
          (id) => sliceState.page.footnoteIds?.includes(id) !== true,
        );
        if (newNoteIds.length > 0) {
          let height = 0;
          for (const id of newNoteIds) {
            height += noteHeightOf(id);
          }
          paginator.addFootnoteHeight(height, newNoteIds);
        }
        const sliceResult = paginator.addFragment(
          sliceFragment,
          fragmentHeight,
          consumed === 0 ? bandSkipAbove(bandStart, sliceState) : 0,
          0,
        );
        sliceFragment.y = sliceResult.y;
        sliceFragment.x = computeTableX({
          columnIndex: sliceResult.state.columnIndex,
          rowIndex: currentRowIndex,
        });
        if (perCellCut && cellBands) {
          cellsShown = bandCellsShownBy(cellBands, band.rows);
        }
        consumed = nextConsumed;
        openingBeforeCut = bandOpening;
        if (consumed < band.height) {
          if (forceRenderedPageBreak) {
            paginator.forcePageBreak();
          } else {
            const previousPageNumber = paginator.getCurrentState().page.number;
            advanceRegion();
            advanceAfterNaturalFlowBreak(previousPageNumber);
          }
        }
      }
      currentRowIndex = splitEnd;
      continue;
    }

    const state = paginator.getCurrentState();
    const rawAvailableHeight = paginator.getAvailableHeight();
    const isFirstFragment = currentRowIndex === 0;

    const availableHeight =
      rawAvailableHeight -
      (isFirstFragment ? spaceAbove(currentRowIndex, state) : 0);

    const repeatYieldsToWholeRow =
      repeatsWithKeptGroup &&
      regionIsFresh(state) &&
      unsplittableRowFitsOnlyWithoutRepeat(currentRowIndex, availableHeight);
    const repeatHeaderRowsForNormalFragment =
      !repeatYieldsToWholeRow &&
      shouldRepeatHeaderRows(currentRowIndex, 0, state);

    // For continuation fragments, we need space for header rows + at least one content row.
    const normalHeaderOverhead = repeatHeaderRowsForNormalFragment
      ? headerRowsHeight
      : 0;

    // Calculate how many rows fit (excluding header rows which are prepended separately)
    let rowsHeight = 0;
    let fittingRows = 0;
    let exactRowBottomClip: number | undefined;
    const pageFootnoteIds = new Set(state.page.footnoteIds ?? []);
    const fragmentFootnoteIds: number[] = [];
    let fragmentFootnoteHeight = 0;
    let retryOnNextFlowRegion = false;
    const fragmentX = computeTableX({
      columnIndex: state.columnIndex,
      rowIndex: currentRowIndex,
    });

    const openingRow = placementOpening(
      currentRowIndex,
      placementStartOf({
        rowIndex: currentRowIndex,
        state,
        repeatsHeaders: repeatHeaderRowsForNormalFragment,
      }),
    );

    for (let j = currentRowIndex; j < rows.length; j = bandEnd(j)) {
      if (
        j > currentRowIndex &&
        computeTableX({ columnIndex: state.columnIndex, rowIndex: j }) !==
          fragmentX
      ) {
        break;
      }
      const chain = j > currentRowIndex ? keepNextChains.get(j) : undefined;
      if (
        chain &&
        rowsHeight +
          openedChainHeight(chain, openingRow) +
          normalHeaderOverhead +
          projectedFootnoteReserveGrowth(
            state,
            fragmentFootnoteHeight +
              addedFootnoteHeight({
                ids: chain.footnoteIds,
                placed: [...pageFootnoteIds, ...fragmentFootnoteIds],
                footnoteHeightById,
              }),
            paginator.footnoteSeparatorHeight,
          ) >
          availableHeight &&
        nextHoldOf(chain) !== undefined
      ) {
        break;
      }
      const bandRowCount = bandEnd(j) - j;
      const rowHeight = openedBandHeight(j, openingRow);
      const currentRowFootnoteIds = bandFootnoteIds(j);
      const fragmentFootnoteCountBeforeRow = fragmentFootnoteIds.length;
      let rowFootnoteHeight = 0;
      for (const id of currentRowFootnoteIds) {
        if (pageFootnoteIds.has(id) || fragmentFootnoteIds.includes(id)) {
          continue;
        }
        fragmentFootnoteIds.push(id);
        rowFootnoteHeight += footnoteHeightById?.get(id) ?? 0;
      }
      const candidateFootnoteHeight =
        fragmentFootnoteHeight + rowFootnoteHeight;
      const footnoteGrowth = projectedFootnoteReserveGrowth(
        state,
        candidateFootnoteHeight,
        paginator.footnoteSeparatorHeight,
      );
      const totalWithRow =
        rowsHeight + rowHeight + normalHeaderOverhead + footnoteGrowth;

      if (totalWithRow <= availableHeight) {
        rowsHeight += rowHeight;
        fragmentFootnoteHeight += rowFootnoteHeight;
        fittingRows += bandRowCount;
      } else if (fittingRows === 0) {
        const isFreshFlowRegion = regionIsFresh(state);
        if (isFreshFlowRegion) {
          const exactRowClip =
            bandRowCount === 1 &&
            block.rows[j]?.heightRule === "exact" &&
            rowHeight + normalHeaderOverhead + footnoteGrowth >
              availableHeight &&
            availableHeight - normalHeaderOverhead - footnoteGrowth > 0;
          const rowBand = exactRowClip
            ? availableHeight - normalHeaderOverhead - footnoteGrowth
            : rowHeight;
          rowsHeight += rowBand;
          if (exactRowClip) {
            exactRowBottomClip = rowBand;
          }
          fragmentFootnoteHeight += rowFootnoteHeight;
          fittingRows += bandRowCount;
          break;
        }
        fragmentFootnoteIds.splice(fragmentFootnoteCountBeforeRow);
        advanceRegion();
        retryOnNextFlowRegion = true;
        break;
      } else {
        fragmentFootnoteIds.splice(fragmentFootnoteCountBeforeRow);
        break;
      }
    }

    if (retryOnNextFlowRegion) {
      continue;
    }

    // Total fragment height includes header rows for continuation fragments
    const fragmentHeight = rowsHeight + normalHeaderOverhead;

    // Create fragment for these rows
    const isLastFragment = currentRowIndex + fittingRows >= rows.length;

    // Calculate x position based on table justification and indent
    const desiredX = fragmentX;

    const fragment: TableFragment = {
      kind: "table",
      blockId: block.id,
      x: desiredX,
      y: 0, // Will be set by addFragment
      width: measure.totalWidth,
      height: fragmentHeight,
      fromRow: currentRowIndex,
      toRow: currentRowIndex + fittingRows,
      ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
      ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
      ...(!isFirstFragment ? { continuesFromPrev: true } : {}),
      ...(!isLastFragment ? { continuesOnNext: true } : {}),
      ...(repeatHeaderRowsForNormalFragment ? { headerRowCount } : {}),
      ...(openingRow ? { opening: openingRow } : {}),
      ...(exactRowBottomClip !== undefined
        ? { bottomClip: exactRowBottomClip }
        : {}),
      ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
    };

    if (fragmentFootnoteHeight > 0) {
      paginator.addFootnoteHeight(fragmentFootnoteHeight, fragmentFootnoteIds);
    }
    const result = paginator.addFragment(
      fragment,
      fragmentHeight,
      bandSkipAbove(fragment.fromRow, state),
      0,
    );
    fragment.y = result.y;
    fragment.x = desiredX;

    currentRowIndex += fittingRows;

    // If more rows remain, advance to next column/page
    if (currentRowIndex < rows.length) {
      if (canSplitRow(currentRowIndex)) {
        const nextState = paginator.getCurrentState();
        const nextRepeatsHeaders = shouldRepeatHeaderRows(
          currentRowIndex,
          0,
          nextState,
        );
        const nextHeaderOverhead = nextRepeatsHeaders ? headerRowsHeight : 0;
        const nextSliceAvail =
          paginator.getAvailableHeight() -
          nextHeaderOverhead -
          nextState.trailingSpacing;
        const nextOpening = placementOpening(
          currentRowIndex,
          placementStartOf({
            rowIndex: currentRowIndex,
            state: nextState,
            repeatsHeaders: nextRepeatsHeaders,
          }),
        );
        if (
          snapRowBreak(
            bandBreakInfo(nextOpening),
            currentRowIndex,
            0,
            nextSliceAvail,
          ) > 0
        ) {
          continue;
        }
      }
      // Need space for at least one content row plus repeated header rows
      const nextState = paginator.getCurrentState();
      const nextRowHeight =
        currentOpenedBandHeight(currentRowIndex, nextState) +
        (shouldRepeatHeaderRows(currentRowIndex, 0, nextState)
          ? headerRowsHeight
          : 0);
      if (pageWide) {
        if (nextRowHeight > paginator.getAvailableHeight()) advanceRegion();
      } else {
        paginator.ensureFits(nextRowHeight);
      }
    }
  }
}

function floatingTableX(
  block: TableBlock,
  tableWidth: number,
  paginator: LayoutTableOptions["paginator"],
  column: number,
): number {
  const { page } = paginator.getCurrentState();
  const { margins } = page;
  const x = paginator.getColumnX(column);
  return block.floating
    ? resolveFloatingTablePageX({
        anchor: block.floating,
        table: block,
        tableWidth,
        marginWidth: page.size.w - margins.left - margins.right,
        pageNumber: page.number,
        pageWidth: page.size.w,
        marginLeft: margins.left,
        textFrameWidth: paginator.columnWidth,
        textFrameLeft: x,
      })
    : x;
}

/** A float stays outside the text flow while the paper holds it. */
export function layoutFloatingTable(options: LayoutTableOptions): void {
  const { block, measure, paginator } = options;
  const anchorState = paginator.getCurrentState();
  const floating = block.floating;

  const tableWidth = measure.totalWidth;
  const tableHeight = measure.totalHeight;

  if (floating?.vertAnchor === "text") {
    // The lead's after-spacing belongs above the anchor box. The anchor's own
    // before-spacing remains to be placed inside that box.
    anchorState.cursorY += anchorState.trailingSpacing;
    anchorState.trailingSpacing = 0;
  }

  const vertical = resolveFloatingTableY({
    anchor: floating,
    tableHeight,
    pageHeight: anchorState.page.size.h,
    marginTop: anchorState.page.margins.top,
    marginBottom: anchorState.page.margins.bottom,
  });
  let state = anchorState;
  if (!vertical) {
    state = paginator.ensureFits(tableHeight);
  } else if (
    floating?.vertAnchor === "text" &&
    vertical.frame === "anchor" &&
    vertical.top >= 0
  ) {
    // A float can occupy the bottom margin. Move its anchor only if the
    // physical page would clip it and a fresh text area can hold it whole.
    const extent = vertical.top + tableHeight;
    if (
      anchorState.cursorY + extent > anchorState.page.size.h &&
      extent <= paginator.getContentHeight()
    ) {
      state = paginator.ensureFits(extent);
    }
  }
  const y = vertical
    ? vertical.top + (vertical.frame === "anchor" ? state.cursorY : 0)
    : state.cursorY;

  // Keep the anchor's position for the first piece. Subsequent pieces
  // open at the next region's top and text follows the last row.
  if (
    y + tableHeight > state.page.size.h + BREAK_OFFSET_EPSILON ||
    (y < 0 && tableHeight > paginator.getContentHeight())
  ) {
    // Already placed text is a lower bound, even for a raised anchor.
    state.cursorY = Math.max(state.cursorY, state.topMargin, y);
    state.trailingSpacing = 0;
    layoutTable(options);
    if (floating?.horzAnchor !== "text" && state.page.columns) {
      const column = paginator.getCurrentState().columnIndex;
      const x = floatingTableX(block, tableWidth, paginator, column);
      paginator.reserveFollowingColumns(x, tableWidth);
    }
    return;
  }
  const x = floatingTableX(block, tableWidth, paginator, state.columnIndex);
  const fragment: TableFragment = {
    kind: "table",
    blockId: block.id,
    x,
    y,
    width: tableWidth,
    height: tableHeight,
    fromRow: 0,
    toRow: block.rows.length,
    ...(block.pmStart !== undefined ? { pmStart: block.pmStart } : {}),
    ...(block.pmEnd !== undefined ? { pmEnd: block.pmEnd } : {}),
    isFloating: true,
    ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
  };

  recordTablePlacement(fragment, {
    column: state.columnIndex,
    flowPageY:
      vertical?.frame === "page"
        ? anchorState.cursorY + anchorState.trailingSpacing
        : undefined,
  });
  paginator.addUnflowedFragment(fragment);
}
