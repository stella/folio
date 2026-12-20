/**
 * Where a page shows a table's cells and the tables nested in them. Clicks,
 * selection and carets all read cells from here, so a position, the highlight
 * over it and a click on it cannot disagree about where its line is or
 * whether the page shows it. Every coordinate is in the page's space.
 */

import { getHeaderRowsHeight } from "../../layout-engine/index";
import type { TableNestedOpenings } from "../../layout-engine/measure/measureTypes";
import {
  buildTableCellFloatingZones,
  getTableCellContentWidth,
  getTableCellFloatingImages,
} from "../../layout-engine/measure/tableCellFloating";
import {
  type PlacedTableCellMeasure,
  walkTableCellFlow,
} from "../../layout-engine/measure/tableCellFlow";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  getTableCellSpacingInsetsY,
  type TableCellGrid,
  type TableCellPlacements,
  tableCellShownRowSpan,
  tableCellSides,
} from "../../layout-engine/measure/tableCellGrid";
import {
  nestedTableMeasure,
  NO_NESTED_OPENINGS,
  tableCellShownBand,
  tableFragmentMeasure,
  type TableFragmentRowClip,
  tableFragmentRowClips,
  tablePlacedCellContentBox,
  type TablePlacedMeasure,
  tableRowsHeight,
  type TableRowsInFlow,
  tableRowsInFlow,
} from "../../layout-engine/measure/tableFragmentRows";
import {
  resolveTableInlineOffset,
  resolveTableInlinePlacement,
} from "../../layout-engine/measure/tableInlinePlacement";
import {
  bandFromOrigin,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import type {
  FlowBlock,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
} from "../../layout-engine/types";
import type { HorizontalClipViewport } from "../../utils/paragraphInlineLayout";

export type PlacedTableRow = {
  readonly rowIndex: number;
  readonly left: number;
  readonly top: number;
  readonly height: number;
  /** The last row a cell starting here is shown down to. */
  readonly lastRow: number;
  /** What the page shows of the row, when it shows only a part. */
  readonly clip: TableFragmentRowClip | undefined;
};

export type PlacedTable = {
  readonly block: TableBlock;
  readonly measure: TablePlacedMeasure;
  readonly grid: TableCellGrid;
  readonly placements: TableCellPlacements;
  /** Header rows a continuation repeats; the page that owns them has them in `rows`. */
  readonly repeatedHeader: readonly PlacedTableRow[];
  readonly rows: readonly PlacedTableRow[];
  /** What the cell holding a nested table shows; undefined on the page itself. */
  readonly holderShown: ShownContent | undefined;
};

type TableColumns = Pick<PlacedTable, "grid" | "placements">;

/**
 * One read's tables: every page of a long one shares its columns, its rows
 * before any opening and the positions each row holds.
 */
export type TableColumnsCache = WeakMap<TableBlock, SharedTable>;

type SharedTable = {
  readonly columns: TableColumns;
  readonly inFlow: TableRowsInFlow;
  readonly rowRanges: readonly PositionRange[];
};

const tableColumns = (
  block: TableBlock,
  measure: TableMeasure | TablePlacedMeasure,
): TableColumns => {
  const grid = buildTableCellGrid(block.rows, measure.columnWidths.length);
  return {
    grid,
    placements: buildTableCellPlacements({
      grid,
      columnWidths: measure.columnWidths,
      bidi: block.bidi === true,
      cellSpacing: block.cellSpacing,
    }),
  };
};

type SharedTableOptions = {
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly columns: TableColumnsCache;
};

const sharedTable = ({
  block,
  measure,
  columns,
}: SharedTableOptions): SharedTable => {
  const known = columns.get(block);
  if (known) {
    return known;
  }
  const shared = {
    columns: tableColumns(block, measure),
    inFlow: tableRowsInFlow(block, measure),
    rowRanges: block.rows.map(rowRange),
  };
  columns.set(block, shared);
  return shared;
};

type PlaceRowsOptions = {
  readonly measure: TablePlacedMeasure;
  readonly fromRow: number;
  readonly toRow: number;
  readonly leftOf: (rowIndex: number) => number;
  readonly top: number;
  readonly lastRow: number;
  readonly clips?: readonly TableFragmentRowClip[] | undefined;
};

const placeRows = ({
  measure,
  fromRow,
  toRow,
  leftOf,
  top,
  lastRow,
  clips,
}: PlaceRowsOptions): PlacedTableRow[] => {
  let rowTop = top;
  return measure.rows.slice(fromRow, toRow).map(({ height }, index) => {
    const row = {
      rowIndex: fromRow + index,
      left: leftOf(fromRow + index),
      top: rowTop,
      height,
      lastRow,
      clip: clips?.[index],
    };
    rowTop += height;
    return row;
  });
};

type TableOnPage = {
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly columns?: TableColumnsCache;
};

/** A table fragment's rows where its page lays them out. */
export const placeTableFragment = ({
  fragment,
  block,
  measure: tableMeasure,
  columns = new WeakMap(),
}: TableOnPage): PlacedTable => {
  const shared = sharedTable({ block, measure: tableMeasure, columns });
  const measure = tableFragmentMeasure({
    fragment,
    block,
    measure: tableMeasure,
    inFlow: shared.inFlow,
  });
  const headerRowCount =
    fragment.continuesFromPrev === true ? (fragment.headerRowCount ?? 0) : 0;
  const headerHeight =
    headerRowCount > 0 ? getHeaderRowsHeight(measure, headerRowCount) : 0;
  return {
    ...shared.columns,
    block,
    measure,
    repeatedHeader: placeRows({
      measure,
      fromRow: 0,
      toRow: headerRowCount,
      leftOf: () => fragment.x,
      top: fragment.y,
      lastRow: headerRowCount - 1,
    }),
    // A split band shifts every row up by what the previous page showed.
    rows: placeRows({
      measure,
      fromRow: fragment.fromRow,
      toRow: fragment.toRow,
      leftOf: () => fragment.x,
      top: fragment.y + headerHeight - (fragment.topClip ?? 0),
      lastRow: block.rows.length - 1,
      clips: tableFragmentRowClips(fragment, measure),
    }),
    holderShown: undefined,
  };
};

/** A cell clips its content to its box's sides and to a band of its height. */
export type ShownContent = VisibleBand & HorizontalClipViewport;

export type PlacedTableCell = {
  readonly cell: TableCell;
  readonly cellIndex: number;
  readonly rowIndex: number;
  readonly measure: PlacedTableCellMeasure;
  readonly contentLeft: number;
  readonly contentTop: number;
  readonly contentWidth: number;
  /** The cell box's own right side, which a left border can push content past. */
  readonly right: number;
  /** What the page shows of the cell's content, inside every cell holding it. */
  readonly shown: ShownContent;
  readonly nested: TableNestedOpenings;
};

/**
 * What `holder` leaves of `content`. Content wholly outside it closes on the
 * holder's nearer edge, so what hides a line always names a visible edge.
 */
const shownWithin = (
  content: ShownContent,
  holder: ShownContent,
): ShownContent => {
  const down = (y: number): number =>
    Math.min(Math.max(y, holder.top), holder.bottom);
  const across = (x: number): number =>
    Math.min(Math.max(x, holder.left), holder.right);
  return {
    top: down(content.top),
    bottom: down(content.bottom),
    left: across(content.left),
    right: across(content.right),
  };
};

/** Whether a holding cell leaves any width of what spans `left` to `right`. */
const showsAcross = (
  holder: ShownContent | undefined,
  left: number,
  right: number,
): boolean =>
  !holder || Math.min(right, holder.right) > Math.max(left, holder.left);

/** Whether the cell holding a table shows any of the table's cells. */
export const tableShows = ({
  grid,
  holderShown,
  placements,
  rows,
}: PlacedTable): boolean =>
  !holderShown ||
  rows.some(
    ({ rowIndex, left, top, height }) =>
      Math.min(top + height, holderShown.bottom) >
        Math.max(top, holderShown.top) &&
      [...(grid.sourceCellsByRow.get(rowIndex)?.values() ?? [])].some(
        (cell) => {
          const placement = placements.get(cell);
          const cellLeft = left + (placement?.left ?? 0);
          return (
            placement !== undefined &&
            showsAcross(holderShown, cellLeft, cellLeft + placement.width)
          );
        },
      ),
  );

/** Tops of the rows a cell covers, the first at 0. */
const coveredRowTops = (
  measure: TablePlacedMeasure,
  rowIndex: number,
  rowSpan: number,
): number[] => {
  const tops: number[] = [];
  let top = 0;
  for (let row = rowIndex; row <= rowIndex + rowSpan; row += 1) {
    tops[row] = top;
    top += measure.rows[row]?.height ?? 0;
  }
  return tops;
};

export const placedTableCell = (
  table: PlacedTable,
  row: PlacedTableRow,
  cellIndex: number,
): PlacedTableCell | undefined => {
  const { block, measure, grid, placements } = table;
  const { rowIndex, lastRow } = row;
  const cell = block.rows[rowIndex]?.cells[cellIndex];
  const cellMeasure = measure.rows[rowIndex]?.cells[cellIndex];
  const placement = cell && placements.get(cell);
  if (!cell || !cellMeasure || !placement) {
    return undefined;
  }
  // A merged cell is as tall as every row it covers.
  const rowSpan = tableCellShownRowSpan({ cell, rowIndex, lastRow });
  const spacing = getTableCellSpacingInsetsY(
    block.cellSpacing,
    rowIndex,
    rowSpan,
    block.rows.length,
  );
  const slotHeight = tableRowsHeight(measure, rowIndex, rowIndex + rowSpan);
  const boxHeight = Math.max(0, slotHeight - spacing.top - spacing.bottom);
  const bordersSeparated = (block.cellSpacing ?? 0) > 0;
  const contentBox = tablePlacedCellContentBox({
    measure,
    grid,
    cell,
    rowIndex,
    measuredHeight: cellMeasure.height,
    boxHeight,
    bordersSeparated,
  });
  const { contentLeft } = tableCellSides({
    grid,
    cell,
    placement,
    columnCount: measure.columnWidths.length,
    bidi: block.bidi === true,
    bordersSeparated,
    rowIndex,
    rowSpan,
    rowTops:
      rowSpan > 1 ? coveredRowTops(measure, rowIndex, rowSpan) : undefined,
    spacingTop: spacing.top,
    boxHeight,
  });
  const boxTop = row.top + spacing.top;
  const boxLeft = row.left + placement.left;
  const right = boxLeft + placement.width;
  const band = bandFromOrigin(
    tableCellShownBand({
      contentBox,
      rowClip: row.clip,
      cellIndex,
      boxTop: spacing.top,
    }),
    -boxTop,
  );
  const shown = {
    ...band,
    left: boxLeft,
    right,
  };
  return {
    cell,
    cellIndex,
    rowIndex,
    measure: cellMeasure,
    contentLeft: boxLeft + contentLeft,
    contentTop: boxTop + contentBox.contentTop,
    contentWidth: getTableCellContentWidth(cell, cellMeasure),
    right,
    shown: table.holderShown ? shownWithin(shown, table.holderShown) : shown,
    nested: measure.opening?.nested ?? NO_NESTED_OPENINGS,
  };
};

export type PlacedCellContent =
  | {
      readonly kind: "paragraph";
      readonly block: ParagraphBlock;
      readonly measure: ParagraphMeasure;
      readonly top: number;
    }
  | {
      readonly kind: "table";
      readonly table: PlacedTable;
      readonly top: number;
      readonly bottom: number;
    };

/**
 * How far right of the cell's content a nested table's row starts. The page
 * places the table with auto margins, which a table wider than its cell
 * leaves at nothing, and each row from the table.
 */
const nestedRowOffset = (
  row: Parameters<typeof resolveTableInlineOffset>[0],
): number => {
  const { rowJustification: _, ...table } = row;
  const tableOffset = resolveTableInlineOffset(table);
  const painted =
    resolveTableInlinePlacement(row.table).alignment === "left"
      ? tableOffset
      : Math.max(0, tableOffset);
  return painted + resolveTableInlineOffset(row) - tableOffset;
};

/**
 * A cell's paragraphs and nested tables, in order, stacked as every reader
 * stacks them, so spacing the cell flow collapses moves no line.
 */
export const placedCellContent = (
  placed: PlacedTableCell,
): PlacedCellContent[] => {
  const { cell, measure: cellMeasure, contentWidth } = placed;
  const content: PlacedCellContent[] = [];
  walkTableCellFlow(
    {
      blocks: cell.blocks,
      measures: cellMeasure.blocks,
      gaps: cellMeasure.gaps,
      wrap: { kind: "measured", width: contentWidth },
      floatingZones: buildTableCellFloatingZones(
        getTableCellFloatingImages(cell, cellMeasure, contentWidth),
        contentWidth,
      ),
    },
    (step) => {
      if (step.kind === "missing") {
        return;
      }
      const { block, measure } = step;
      const top = placed.contentTop + step.placement.contentTop;
      if (block.kind === "paragraph" && measure.kind === "paragraph") {
        content.push({ kind: "paragraph", block, measure, top });
        return;
      }
      if (block.kind === "table" && measure.kind === "table") {
        const nested = nestedTableMeasure({
          block,
          measure,
          opening: placed.nested.get(block.id),
        });
        content.push({
          kind: "table",
          table: {
            ...tableColumns(block, nested),
            block,
            measure: nested,
            repeatedHeader: [],
            rows: placeRows({
              measure: nested,
              fromRow: 0,
              toRow: block.rows.length,
              leftOf: (rowIndex) =>
                placed.contentLeft +
                nestedRowOffset({
                  table: block,
                  rowJustification: block.rows[rowIndex]?.justification,
                  frameWidth: contentWidth,
                  tableWidth: nested.totalWidth,
                }),
              top,
              lastRow: block.rows.length - 1,
            }),
            holderShown: placed.shown,
          },
          top,
          bottom: top + nested.totalHeight,
        });
      }
    },
  );
  return content;
};

/** Editor positions, both ends included. */
export type PositionRange = { readonly from: number; readonly to: number };

/** The positions of blocks in document order; open at an end they don't give. */
const blocksRange = (blocks: readonly FlowBlock[]): PositionRange => {
  const first = blocks.at(0);
  const last = blocks.at(-1);
  // A section break takes no position.
  const from = first?.kind === "sectionBreak" ? undefined : first?.pmStart;
  const to = last?.kind === "sectionBreak" ? undefined : last?.pmEnd;
  return { from: from ?? -Infinity, to: to ?? Infinity };
};

const rangesMeet = (left: PositionRange, right: PositionRange): boolean =>
  left.to >= right.from && left.from <= right.to;

/** Whether blocks in document order lie wholly outside `range`. */
export const blocksOutsideRange = (
  blocks: readonly FlowBlock[],
  range: PositionRange,
): boolean => !rangesMeet(blocksRange(blocks), range);

/** The positions a row's cells hold; open at an end its blocks don't give. */
const rowRange = ({ cells }: TableBlock["rows"][number]): PositionRange => {
  let from = Infinity;
  let to = -Infinity;
  for (const { blocks } of cells) {
    const range = blocksRange(blocks);
    from = Math.min(from, range.from);
    to = Math.max(to, range.to);
  }
  return { from, to };
};

export type PlacedCellParagraph = Extract<
  PlacedCellContent,
  { kind: "paragraph" }
> & { readonly cell: PlacedTableCell };

/**
 * The paragraphs a fragment lays out that may hold positions of `range`, in
 * the cells of its own rows and of every table nested in them. A repeated
 * header row is left out: its positions belong to the page that owns it.
 * Only rows holding the range are placed, so one position in a long table
 * costs its own row, not the table.
 */
export const tableParagraphsInRange = (
  onPage: TableOnPage,
  range: PositionRange,
): PlacedCellParagraph[] => {
  const { fragment, block, measure, columns = new WeakMap() } = onPage;
  if (blocksOutsideRange([block], range)) {
    return [];
  }
  const { rowRanges } = sharedTable({ block, measure, columns });
  let held = false;
  for (let row = fragment.fromRow; row < fragment.toRow && !held; row += 1) {
    const positions = rowRanges[row];
    held = positions !== undefined && rangesMeet(positions, range);
  }
  if (!held) {
    return [];
  }
  const paragraphs: PlacedCellParagraph[] = [];
  const visit = (table: PlacedTable): void => {
    for (const row of table.rows) {
      const cells = table.block.rows[row.rowIndex]?.cells ?? [];
      for (const [cellIndex, { blocks }] of cells.entries()) {
        if (blocksOutsideRange(blocks, range)) {
          continue;
        }
        const cell = placedTableCell(table, row, cellIndex);
        if (!cell) {
          continue;
        }
        for (const content of placedCellContent(cell)) {
          if (content.kind === "table") {
            visit(content.table);
          } else if (!blocksOutsideRange([content.block], range)) {
            paragraphs.push({ ...content, cell });
          }
        }
      }
    }
  };
  visit(placeTableFragment({ ...onPage, columns }));
  return paragraphs;
};

/** The row at `y`, or the nearest: the first above them all, the last below. */
const rowAt = (
  rows: readonly PlacedTableRow[],
  y: number,
): PlacedTableRow | undefined =>
  rows.find(({ top, height }) => y < top + height && height > 0) ?? rows.at(-1);

/**
 * The cell a point falls in: the one its row shows there, or the nearest
 * across. A merged cell owns the points beside every row it covers.
 */
export const placedCellAt = (
  table: PlacedTable,
  { x, y }: { readonly x: number; readonly y: number },
): PlacedTableCell | undefined => {
  const lastHeader = table.repeatedHeader.at(-1);
  const rows =
    lastHeader && y < lastHeader.top + lastHeader.height
      ? table.repeatedHeader
      : table.rows;
  const row = rowAt(rows, y);
  if (!row) {
    return undefined;
  }
  let nearest: { cell: TableCell; origin: PlacedTableRow } | undefined;
  let nearestDistance = Infinity;
  let nearestShows = false;
  for (const cell of new Set(
    table.grid.sourceCellsByRow.get(row.rowIndex)?.values(),
  )) {
    const placement = table.placements.get(cell);
    const sourceRow = table.grid.sourceRowByCell.get(cell);
    const origin = rows.find(({ rowIndex }) => rowIndex === sourceRow);
    if (!placement || !origin) {
      continue;
    }
    const left = origin.left + placement.left;
    const right = left + placement.width;
    // A cell the holder cuts off whole takes a click only when all are.
    const shows = showsAcross(table.holderShown, left, right);
    if (nearestShows && !shows) {
      continue;
    }
    const distance =
      x >= left && x < right
        ? -1
        : Math.min(Math.abs(x - left), Math.abs(x - right));
    if (distance < nearestDistance || (shows && !nearestShows)) {
      nearestShows = shows;
      nearestDistance = distance;
      nearest = { cell, origin };
    }
  }
  if (!nearest) {
    return undefined;
  }
  const { cell, origin } = nearest;
  const cellIndex =
    table.block.rows[origin.rowIndex]?.cells.indexOf(cell) ?? -1;
  return placedTableCell(table, origin, cellIndex);
};
