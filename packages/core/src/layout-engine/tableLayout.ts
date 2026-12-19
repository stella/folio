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
  hasRaisedTableWrap,
  resolveFloatingTablePageX,
  resolveFloatingTableY,
} from "./measure/floatingTablePosition";
import type {
  TableCellOpening,
  TableFragmentOpening,
  TableRowAbove,
} from "./measure/measureTypes";
import { recordTableAnchorPageY } from "./measure/pageAnchoredTable";
import { openedTableMeasure } from "./measure/tableFragmentRows";
import { resolveTableInlineOffset } from "./measure/tableInlinePlacement";
import { tableFragmentOpening } from "./measure/tableRowHeight";
import { createPaginator } from "./paginator";
import type { PageState } from "./paginator";
import { isEmptyParagraph } from "./paragraphSpacing";
import {
  bandCellLineBands,
  BREAK_OFFSET_EPSILON,
  buildTableRowBreakInfo,
  cellBandFromLines,
  getRowContinuationSkip,
  openingBandBreakInfo,
  perCellRowCut,
  snapOversizedRowBreak,
  snapRowBreak,
  tableBandHeight,
  type TableBandRow,
  tableBandRows,
  tableCellGapAnchor,
  type TableGeometrySource,
  tableGeometrySource,
} from "./tableRowBreak";
import type {
  FlowBlock,
  LayoutOptions,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
} from "./types";

type SliceOpeningOptions = {
  readonly before: TableFragmentOpening | undefined;
  /** The band as `before` lays it out. */
  readonly band: {
    readonly source: TableGeometrySource;
    readonly rows: readonly TableBandRow[];
  };
  readonly bandStart: number;
  /** Where the band resumes after the cut. */
  readonly nextTop: number;
  /** Lines ending at or above this were shown by an earlier fragment. */
  readonly shownThrough: number;
  /** What the slice's page shows above the cells it opens. */
  readonly rowAbove: TableRowAbove;
};

/**
 * Count consecutive header rows at the start of a table.
 * Header rows are marked with isHeader: true in the block data.
 */
function countHeaderRows(block: TableBlock): number {
  let count = 0;
  for (const row of block.rows) {
    if (row.isHeader) {
      count++;
    } else {
      break;
    }
  }
  return count;
}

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

type LayoutTableOptions = {
  block: TableBlock;
  measure: TableMeasure;
  paginator: ReturnType<typeof createPaginator>;
  footnoteHeightById: LayoutOptions["footnoteHeightById"];
  headerGroupStart: LayoutOptions["tableHeaderGroupStart"];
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
  const bandFootnoteIds = (rowIndex: number): number[] => [
    ...new Set(rowFootnoteIds.slice(rowIndex, bandEnd(rowIndex)).flat()),
  ];
  // An authored page break before an inner row of a band breaks the band there.
  const bandHasInnerPageBreak = (rowIndex: number): boolean =>
    block.rows
      .slice(rowIndex + 1, bandEnd(rowIndex))
      .some((row) => row.breakBefore === "page");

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
  // The height of the band at `rowIndex` where `opening` places it.
  const openedBandHeight = (
    rowIndex: number,
    opening: TableFragmentOpening | undefined,
  ): number =>
    (opening?.rows ?? [])
      .filter(
        (row) => row.rowIndex >= rowIndex && row.rowIndex < bandEnd(rowIndex),
      )
      .reduce(
        (height, row) =>
          height + row.height - (rows[row.rowIndex]?.height ?? 0),
        bandHeight(rowIndex),
      );
  // An exact-height row an opening places with nothing above may give up the
  // band it kept for the previous row's bottom edge, but only where the
  // fragment still shows some of the band; otherwise it keeps the band.
  const withExactBand = <Heights>({
    size,
    shown,
  }: {
    readonly size: (exactBand: "drops" | "keeps") => Heights;
    readonly shown: (heights: Heights) => number;
  }): Heights => {
    const dropped = size("drops");
    return shown(dropped) > BREAK_OFFSET_EPSILON ? dropped : size("keeps");
  };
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
    const placed = (heights: TableFragmentOpening["rows"]) => ({
      cells,
      cellsAbove: [],
      gaps: [],
      rows: heights,
    });
    return placed(
      withExactBand({
        size: (exactBand) =>
          tableFragmentOpening({
            block,
            measure: openedTableMeasure({ block, measure, opening: undefined }),
            grid: geometrySource.grid,
            rowIndex: shownRow,
            cells,
            exactBand,
          }),
        shown: (heights) => openedBandHeight(shownRow, placed(heights)),
      }),
    );
  };
  const bandBreakInfo = (opening: TableFragmentOpening | undefined) =>
    opening === undefined
      ? breakInfo
      : openingBandBreakInfo(block, measure, opening);
  // The opening a later slice of the band at `bandStart` adds to `before`.
  // The cells whose top is where the band resumes, and that showed nothing,
  // open under `rowAbove`. The cells crossing the cut keep their row above,
  // and their unshown lines move down by what the opening grew inside them,
  // so nothing an earlier page showed moves.
  const sliceOpeningOf = ({
    before,
    band,
    bandStart,
    nextTop,
    shownThrough,
    rowAbove,
  }: SliceOpeningOptions): TableFragmentOpening | undefined => {
    const bandRowEnd = bandStart + band.rows.length;
    const lines = bandCellLineBands(band.source, bandStart, bandRowEnd);
    const opened: TableCellOpening[] = [];
    const crossing: {
      rowIndex: number;
      cellIndex: number;
      top: number;
      spanEnd: number;
    }[] = [];
    band.rows.forEach(({ row, top }, index) => {
      if (row.hidden) {
        return;
      }
      const rowIndex = bandStart + index;
      row.cells.forEach((cell, cellIndex) => {
        const column =
          geometrySource.grid.sourceColumnsByCell.get(cell) ??
          panic("table slice opening: the cell is not in the grid");
        const spanEnd = Math.min(
          bandRowEnd,
          rowIndex + Math.max(1, Math.trunc(cell.rowSpan ?? 1)),
        );
        const bottom = band.rows[spanEnd - 1 - bandStart]?.bottom ?? top;
        const showed = (lines[index]?.[cellIndex] ?? []).some(
          (line) => line.bottom <= shownThrough + BREAK_OFFSET_EPSILON,
        );
        if (Math.abs(top - nextTop) <= BREAK_OFFSET_EPSILON && !showed) {
          opened.push({ rowIndex, column, rowAbove });
        } else if (
          top < nextTop + BREAK_OFFSET_EPSILON &&
          bottom > nextTop + BREAK_OFFSET_EPSILON
        ) {
          crossing.push({ rowIndex, cellIndex, top, spanEnd });
        }
      });
    });
    // Cells earlier slices opened keep their top edge bands reserved.
    const cellsAbove = [
      ...(before?.cellsAbove ?? []),
      ...(before?.cells ?? []),
    ];
    if (opened.length === 0) {
      return before === undefined
        ? undefined
        : { cells: [], cellsAbove, gaps: before.gaps, rows: before.rows };
    }
    const heightsBefore = new Map(
      (before?.rows ?? []).map(({ rowIndex, height }) => [rowIndex, height]),
    );
    const heightIn = (heights: ReadonlyMap<number, number>, index: number) =>
      heights.get(index) ?? rows[index]?.height ?? 0;
    const openedRows = [
      ...new Set(opened.map(({ rowIndex }) => rowIndex)),
    ].sort((a, b) => a - b);
    const sized = (exactBand: "drops" | "keeps") => {
      const heights = new Map(heightsBefore);
      for (const rowIndex of openedRows) {
        const placedSoFar = openedTableMeasure({
          block,
          measure,
          opening: {
            cells: [],
            cellsAbove,
            gaps: before?.gaps ?? [],
            rows: [...heights].map(([index, height]) => ({
              rowIndex: index,
              height,
            })),
          },
        });
        for (const placed of tableFragmentOpening({
          block,
          measure: placedSoFar,
          grid: geometrySource.grid,
          rowIndex,
          cells: opened.filter((cell) => cell.rowIndex === rowIndex),
          exactBand,
        })) {
          heights.set(placed.rowIndex, placed.height);
        }
      }
      return heights;
    };
    const growthIn = (
      heights: ReadonlyMap<number, number>,
      from: number,
      to: number,
    ) => {
      let growth = 0;
      for (let index = from; index < to; index++) {
        growth += heightIn(heights, index) - heightIn(heightsBefore, index);
      }
      return growth;
    };
    const bandBottom = band.rows.at(-1)?.bottom ?? 0;
    // Not where a cell crossing the cut would lose that space too.
    const heights = withExactBand({
      size: (exactBand) => sized(crossing.length === 0 ? exactBand : "keeps"),
      shown: (placed) =>
        bandBottom + growthIn(placed, bandStart, bandRowEnd) - nextTop,
    });
    // A cell crossing the cut grows with the rows it spans: its content the
    // cut left unshown moves down by that much, what it showed stays.
    const gaps = crossing.flatMap(({ rowIndex, cellIndex, top, spanEnd }) => {
      const by = growthIn(heights, rowIndex, spanEnd);
      return by > BREAK_OFFSET_EPSILON
        ? [
            {
              rowIndex,
              cellIndex,
              anchor: tableCellGapAnchor({
                table: band.source,
                rowIndex,
                cellIndex,
                from: shownThrough - top,
              }),
              by,
            },
          ]
        : [];
    });
    return {
      cells: opened,
      cellsAbove,
      gaps: [...(before?.gaps ?? []), ...gaps],
      rows: [...heights].map(([rowIndex, height]) => ({ rowIndex, height })),
    };
  };

  const opening = paginator.getCurrentState();
  if (
    headerGroupStart === "keep-together" &&
    headerRowCount > 0 &&
    opening.cursorY > opening.topMargin &&
    !block.rows
      .slice(0, headerRowCount)
      .some((row) => row.breakBefore === "page")
  ) {
    const firstBodyRow = rows[headerRowCount];
    const firstBodyHeight = bandHeight(headerRowCount);
    const canOpenWithBodyRow =
      firstBodyRow !== undefined &&
      block.rows[headerRowCount]?.breakBefore !== "page" &&
      headerRowsHeight + firstBodyHeight <=
        opening.rawContentBottom - opening.topMargin;
    const openingRowCount = canOpenWithBodyRow
      ? bandEnd(headerRowCount)
      : headerRowCount;
    const groupHeight =
      headerRowsHeight + (canOpenWithBodyRow ? firstBodyHeight : 0);
    const seenNotes = new Set(opening.page.footnoteIds);
    let noteHeight = 0;
    for (const ids of rowFootnoteIds.slice(0, openingRowCount)) {
      for (const id of ids) {
        if (seenNotes.has(id)) {
          continue;
        }
        seenNotes.add(id);
        noteHeight += footnoteHeightById?.get(id) ?? 0;
      }
    }
    const available =
      paginator.getAvailableHeight() -
      Math.max(
        bandSkipSpaceBefore(measure, opening, opening.page),
        opening.trailingSpacing,
      );
    const reserveGrowth = projectedFootnoteReserveGrowth(
      opening,
      noteHeight,
      paginator.footnoteSeparatorHeight,
    );
    if (groupHeight + reserveGrowth > available) {
      // Advance once. A group taller than a full region then breaks between
      // its rows using the ordinary row flow.
      paginator.forceColumnBreak();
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

  const canRepeatHeaders = (rowIndex: number, state: PageState): boolean =>
    headerRowCount > 0 &&
    rowIndex >= headerRowCount &&
    headerRowsHeight < getCurrentRowCapacity(state);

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

  // Each cell's lines in a band, flattened across its rows.
  const bandCellLines = (rowIndex: number) =>
    bandCellLineBands(geometrySource, rowIndex, bandEnd(rowIndex)).flat();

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
      block.rows.slice(rowIndex, end).some((bandRow) => bandRow.isHeader)
    ) {
      return false;
    }
    if (bandHasInnerPageBreak(rowIndex)) {
      return true;
    }
    // One offset is the band's own end, so only the cells' lines can break it.
    if (
      (breakInfo.oversizedBreakOffsets[rowIndex]?.length ?? 0) <= 1 &&
      !bandCellLines(rowIndex).some((lines) => lines.length > 1)
    ) {
      return false;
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
    if (
      !oversized &&
      (state.footnoteHeight > 0 || bandFootnoteIds(rowIndex).length > 0)
    ) {
      return false;
    }

    const currentHeaderOverhead = shouldRepeatHeaderRows(rowIndex, 0, state)
      ? headerRowsHeight
      : 0;
    const currentAvailableHeight =
      paginator.getAvailableHeight() -
      currentHeaderOverhead -
      state.trailingSpacing;
    return oversized || height > currentAvailableHeight;
  };

  const bandCellBands = (
    source: TableGeometrySource,
    rowIndex: number,
    band: { shownThrough: number; cut: number },
  ) =>
    bandCellLineBands(source, rowIndex, bandEnd(rowIndex)).map((cells) =>
      cells.map((lines) => cellBandFromLines(lines, band)),
    );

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
      rowState.trailingSpacing;
    const rowStartsFreshPage =
      rowState.cursorY === rowState.topMargin &&
      rowState.page.fragments.length === 0;

    if (
      block.rows[currentRowIndex]?.breakBefore === "page" &&
      !rowStartsFreshPage
    ) {
      paginator.forcePageBreak();
      continue;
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
      // The band as the openings so far place it: a continuation sizes and
      // edges its opening rows for that page, and each later slice the cells
      // its cut opens (`tableFragmentOpening`). A slice cuts in the geometry
      // its own opening gives, and carries that opening.
      const bandLayoutOf = (placed: TableFragmentOpening | undefined) => {
        const info = bandBreakInfo(placed);
        const bandRows = tableBandRows(block, info, bandStart);
        return {
          info,
          source:
            placed === undefined
              ? geometrySource
              : tableGeometrySource(block, measure, placed),
          height: tableBandHeight(info, bandStart),
          rows: bandRows,
          authoredBreaks: bandRows
            .filter(({ row, top }) => top > 0 && row.breakBefore === "page")
            .map(({ top }) => top),
          renderedBreakHints: tableRowsHaveTrackedChanges(
            block,
            bandStart,
            splitEnd,
          )
            ? []
            : (info.renderedBreakHints[bandStart] ?? []),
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
      // Lines ending at or above this were shown by an earlier fragment.
      let shownThrough = 0;
      // Footnotes of rows starting above this are on an earlier page.
      let notedThrough = 0;
      // The not yet placed footnotes of the band rows starting in [from, to).
      const rowNotesFrom = (from: number, to: number, onPage: Set<number>) => {
        const ids: number[] = [];
        let height = 0;
        band.rows.forEach(({ top }, index) => {
          if (
            top < from - BREAK_OFFSET_EPSILON ||
            top >= to - BREAK_OFFSET_EPSILON
          ) {
            return;
          }
          for (const id of rowFootnoteIds[bandStart + index] ?? []) {
            if (!onPage.has(id) && !ids.includes(id)) {
              ids.push(id);
              height += footnoteHeightById?.get(id) ?? 0;
            }
          }
        });
        return { ids, height };
      };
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
          const sliceOpening = sliceOpeningOf({
            before: openingBeforeCut,
            band: bandLayoutOf(openingBeforeCut),
            bandStart,
            nextTop: consumed,
            shownThrough,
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
        const isFreshPage =
          sliceState.cursorY === sliceState.topMargin &&
          sliceState.page.fragments.length === 0;
        const regionAvail =
          paginator.getAvailableHeight() -
          headerOverhead -
          (consumed === 0 ? sliceState.trailingSpacing : 0);
        // Reserve the notes of every row this region could start, so the
        // slice leaves room for them. A fresh region too short for both still
        // takes the slice: nothing else can place it.
        const pageNotes = new Set(sliceState.page.footnoteIds ?? []);
        const regionNotes = rowNotesFrom(
          notedThrough,
          consumed + regionAvail,
          pageNotes,
        );
        const noteGrowth =
          regionNotes.height > 0
            ? projectedFootnoteReserveGrowth(
                sliceState,
                regionNotes.height,
                paginator.footnoteSeparatorHeight,
              )
            : 0;
        const sliceAvail =
          isFreshPage && regionAvail - noteGrowth <= 0
            ? regionAvail
            : regionAvail - noteGrowth;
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
        const cellCutFrom = {
          cellLines: bandCellLineBands(band.source, bandStart, splitEnd).flat(),
          bandTop: consumed,
          shownThrough: Math.max(shownThrough, consumed),
        };
        const sliceEnd = consumed + sliceAvail;
        // A minimum can extend past the last line by more than a page.
        // Consume its empty tail without inventing an additional line break.
        if (
          splitEnd === bandStart + 1 &&
          rows[bandStart]?.heightSource === "minimum" &&
          sliceAvail > 0 &&
          cellCutFrom.cellLines.every((lines) =>
            lines.every(
              (line) => line.bottom <= sliceEnd + BREAK_OFFSET_EPSILON,
            ),
          )
        ) {
          slice = Math.min(sliceAvail, band.height - consumed);
        }
        if (slice <= 0) {
          if (!isFreshPage) {
            // Not even one line fits in the space left; continue in the next
            // column, or on a fresh page when this is the last column.
            const previousPageNumber = sliceState.page.number;
            paginator.forceColumnBreak();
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
            const fixedRow = innerRowAt(
              consumed + sliceAvail,
              (row) => row.heightRule === "exact",
            );
            if (slice > sliceAvail && fixedRow) {
              slice = sliceAvail;
              clippedThrough = fixedRow.bottom;
            } else if (slice > sliceAvail) {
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
        // An authored page break before an inner row (§17.4.1) ends the slice
        // there; lines crossing it wait for the next page.
        const resumedFrom =
          Math.max(consumed, shownThrough) + BREAK_OFFSET_EPSILON;
        const authoredBreak = band.authoredBreaks.find(
          (offset) => offset > resumedFrom,
        );
        if (
          authoredBreak !== undefined &&
          consumed + slice > authoredBreak - BREAK_OFFSET_EPSILON
        ) {
          slice = authoredBreak - consumed;
          clippedThrough = undefined;
          const breakAt = authoredBreak;
          perCellCut = band.info.breakOffsets[bandStart]?.some(
            (offset) => Math.abs(offset - breakAt) <= BREAK_OFFSET_EPSILON,
          )
            ? null
            : perCellRowCut({ ...cellCutFrom, maxSlice: breakAt - consumed });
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
        const sliceBottom =
          Math.abs(band.height - endOffset) <= BREAK_OFFSET_EPSILON
            ? band.height
            : endOffset;
        const continuationSkip =
          sliceBottom < band.height
            ? getRowContinuationSkip(band.info, currentRowIndex, sliceBottom)
            : 0;
        const nextConsumed =
          clippedThrough ??
          (perCellCut
            ? perCellCut.nextTop
            : Math.min(band.height, sliceBottom + continuationSkip));
        const forcePageAfter =
          forceRenderedPageBreak ||
          (authoredBreak !== undefined &&
            sliceBottom >= authoredBreak - BREAK_OFFSET_EPSILON);
        const reachesRowEnd = nextConsumed >= band.height;
        const moreAfter = !reachesRowEnd || splitEnd < rows.length;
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
          ...(consumed > 0 || shownThrough > 0 || currentRowIndex > 0
            ? { continuesFromPrev: true }
            : {}),
          ...(moreAfter ? { continuesOnNext: true } : {}),
          ...(repeatHeaderRows ? { headerRowCount } : {}),
          ...(consumed > 0 ? { topClip: consumed } : {}),
          ...(sliceBottom >= band.height ? {} : { bottomClip: sliceBottom }),
          ...(perCellCut || shownThrough > consumed
            ? {
                cellLineBand: {
                  shownThrough,
                  cut: sliceBottom,
                  rows: bandCellBands(band.source, currentRowIndex, {
                    shownThrough,
                    cut: sliceBottom,
                  }),
                },
              }
            : {}),
          ...(block.sdtGroups ? { sdtGroups: block.sdtGroups } : {}),
          ...(bandOpening ? { opening: bandOpening } : {}),
        };
        const sliceNotes = rowNotesFrom(notedThrough, sliceBottom, pageNotes);
        if (sliceNotes.height > 0) {
          paginator.addFootnoteHeight(sliceNotes.height, sliceNotes.ids);
        }
        notedThrough = sliceBottom;
        const sliceResult = paginator.addFragment(
          sliceFragment,
          fragmentHeight,
          0,
          0,
        );
        sliceFragment.y = sliceResult.y;
        sliceFragment.x = computeTableX({
          columnIndex: sliceResult.state.columnIndex,
          rowIndex: currentRowIndex,
        });
        consumed = nextConsumed;
        shownThrough = perCellCut ? perCellCut.cut : consumed;
        openingBeforeCut = bandOpening;
        if (consumed < band.height) {
          if (forcePageAfter) {
            paginator.forcePageBreak();
          } else {
            const previousPageNumber = paginator.getCurrentState().page.number;
            paginator.forceColumnBreak();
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

    // Leading skip past a page-pinned band, applied only to the table's first
    // fragment (a band sits on one page). eigenpal #694.
    const bandSkip = isFirstFragment
      ? bandSkipSpaceBefore(measure, state, opening.page)
      : 0;

    // Account for the space addFragment will consume before the fragment, which
    // is max(spaceBefore, trailingSpacing). We pass bandSkip as spaceBefore, so
    // the overhead is the larger of that and the previous block's trailing space.
    const pendingSpacing = isFirstFragment
      ? Math.max(bandSkip, state.trailingSpacing)
      : 0;
    const availableHeight = rawAvailableHeight - pendingSpacing;

    const repeatYieldsToWholeRow =
      repeatsWithKeptGroup &&
      state.cursorY === state.topMargin &&
      state.page.fragments.length === 0 &&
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
        (block.rows[j]?.breakBefore === "page" || bandHasInnerPageBreak(j))
      ) {
        break;
      }
      if (
        j > currentRowIndex &&
        computeTableX({ columnIndex: state.columnIndex, rowIndex: j }) !==
          fragmentX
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
        const isFreshFlowRegion =
          state.cursorY === state.topMargin &&
          state.page.fragments.length === 0;
        if (isFreshFlowRegion) {
          const exactRowClip =
            bandRowCount === 1 &&
            block.rows[j]?.heightRule === "exact" &&
            rowHeight + normalHeaderOverhead + footnoteGrowth > availableHeight;
          const rowBand = exactRowClip
            ? Math.max(
                0,
                availableHeight - normalHeaderOverhead - footnoteGrowth,
              )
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
        paginator.forceColumnBreak();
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
    const result = paginator.addFragment(fragment, fragmentHeight, bandSkip, 0);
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
      paginator.ensureFits(nextRowHeight);
    }
  }
}

function collectTableRowFootnoteIds(
  row: TableBlock["rows"][number] | undefined,
  footnoteHeightById: Map<number, number> | undefined,
): number[] {
  // A footnote referenced only from a hidden row must not reserve or paint
  // its body — Word never renders a hidden row, so its footnote reference
  // never becomes visible either.
  if (!row || !footnoteHeightById || row.hidden) {
    return [];
  }

  const ids: number[] = [];
  const walk = (blocks: FlowBlock[]): void => {
    for (const block of blocks) {
      if (block.kind === "paragraph") {
        for (const run of block.runs) {
          if (
            run.kind === "text" &&
            run.footnoteRefId !== undefined &&
            footnoteHeightById.has(run.footnoteRefId) &&
            !ids.includes(run.footnoteRefId)
          ) {
            ids.push(run.footnoteRefId);
          }
        }
        continue;
      }
      if (block.kind === "table") {
        for (const nestedRow of block.rows) {
          if (nestedRow.hidden) {
            continue;
          }
          for (const cell of nestedRow.cells) {
            walk(cell.blocks);
          }
        }
        continue;
      }
      if (block.kind === "textBox") {
        walk(block.content);
      }
    }
  };

  for (const cell of row.cells) {
    walk(cell.blocks);
  }
  return ids;
}

/**
 * Layout a floating table (anchored) without advancing the cursor.
 */
export function layoutFloatingTable(
  block: TableBlock,
  measure: TableMeasure,
  paginator: ReturnType<typeof createPaginator>,
): void {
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
    vertical.top >= 0 &&
    !hasRaisedTableWrap(block)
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
  const { page } = state;
  const { margins } = page;
  let x = paginator.getColumnX(state.columnIndex);
  if (floating) {
    x = resolveFloatingTablePageX({
      anchor: floating,
      table: block,
      tableWidth,
      marginWidth: page.size.w - margins.left - margins.right,
      pageNumber: page.number,
      pageWidth: page.size.w,
      marginLeft: margins.left,
      textFrameWidth: paginator.columnWidth,
      textFrameLeft: paginator.getColumnX(state.columnIndex),
    });
  }

  const y = vertical
    ? vertical.top + (vertical.frame === "anchor" ? state.cursorY : 0)
    : state.cursorY;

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

  if (vertical?.frame === "page") {
    recordTableAnchorPageY(
      fragment,
      anchorState.cursorY + anchorState.trailingSpacing,
    );
  }
  paginator.addUnflowedFragment(fragment);
}
