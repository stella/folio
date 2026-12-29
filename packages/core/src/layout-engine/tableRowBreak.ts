/**
 * Table row-break geometry. Ported from eigenpal/docx-editor#698 (folio subset).
 *
 * Table rows may break across flow regions unless `cantSplit` is set. When a
 * permitted row exceeds the current region, the portion that fits stays and
 * the rest continues in the next region, broken between whole text lines and
 * never through a glyph. This also prevents oversized rows from overflowing
 * one page and clipping content (upstream #570).
 *
 * This computes, per row, the safe break offsets (the y of every line bottom in
 * the row's cells) so the paginator can snap a break to the deepest whole line
 * that still fits. A nested table contributes the lines and row bottoms of its
 * own rows, so it continues across regions like the table that holds it.
 *
 * A vertically merged cell (`w:vMerge`, §17.4.84) ties the rows it covers into
 * one band: the band breaks like a single row, between whole lines of every
 * cell in it, the merged cell included, and at its inner row boundaries. All
 * geometry of a band is relative to the top of its first row.
 */

import { panic } from "better-result";

import { TEXT_DIRECTION_FLOW_BY_TOKEN } from "@stll/docx-core/model";

import { minOf } from "../utils/extremes";
import { forEachBlockContent, type RunOrParagraph } from "./fieldRuns";
import { measuredLineAdvance, measuredLineBaseline } from "./lineFlow";
import type {
  TableFragmentOpening,
  TableGapAnchor,
  TableNestedOpenings,
} from "./measure/measureTypes";
import { tableCellContentBox } from "./measure/tableCellContentBox";
import {
  buildTableCellFloatingZones,
  getTableCellContentWidth,
  getTableCellFloatingImages,
} from "./measure/tableCellFloating";
import {
  type PlacedTableCellMeasure,
  walkTableCellFlow,
} from "./measure/tableCellFlow";
import {
  buildTableCellGrid,
  getTableCellBorderInsets,
  getTableCellSpacingInsetsY,
  type TableCellGrid,
} from "./measure/tableCellGrid";
import {
  NO_NESTED_OPENINGS,
  openedTableMeasure,
  tablePlacedCellAbove,
  type TablePlacedMeasure,
  tableRowsHeight,
} from "./measure/tableFragmentRows";
import {
  isTextOutsideBand,
  type VisibleBand,
} from "./measure/tableVisibleBand";
import { isEmptyParagraph } from "./paragraphSpacing";
import {
  type FlowBlock,
  isFloatingTextBoxBlock,
  type Measure,
  type ParagraphBlock,
  type ParagraphMeasure,
  type Run,
  type TableBlock,
  type TableCell,
  type TableMeasure,
  type TableRow,
  type TableRowMeasure,
} from "./types";

type UnsafeBreakRange = {
  top: number;
  bottom: number;
};

type RenderedRowBreakHint = {
  offset: number;
  lineAdvance: number;
};

type CellBreakGeometry = {
  bottoms: number[];
  renderedBreakHints: RenderedRowBreakHint[];
  /** Text lines and atomic blocks; nothing ever breaks through one. */
  unsafeRanges: UnsafeBreakRange[];
  /**
   * Nested rows that stay whole while a flow region can hold them. A region
   * too short for one breaks it between its lines instead of losing the rest.
   */
  keepTogetherRanges: UnsafeBreakRange[];
  suppressibleLeadingRanges: UnsafeBreakRange[];
  /** The end of its last line, atomic block or nested table. */
  contentBottom: number;
};

export const BREAK_OFFSET_EPSILON = 0.01;

/**
 * Sorted, disjoint form of `ranges`. Ranges that only touch stay separate:
 * their shared edge is a clean break.
 */
const mergeBreakRanges = (ranges: UnsafeBreakRange[]): UnsafeBreakRange[] => {
  const merged: UnsafeBreakRange[] = [];
  for (const range of ranges.toSorted((a, b) => a.top - b.top)) {
    const previous = merged.at(-1);
    if (previous && range.top < previous.bottom) {
      previous.bottom = Math.max(previous.bottom, range.bottom);
      continue;
    }
    merged.push({ ...range });
  }
  return merged;
};

/**
 * Binary search over the output of `mergeBreakRanges`. An offset within rounding
 * of an edge is on that edge: nested positions are sums of more line heights
 * than the sibling line they have to meet.
 */
const isInsideMergedRanges = (
  offset: number,
  ranges: UnsafeBreakRange[],
): boolean => {
  let low = 0;
  let high = ranges.length - 1;
  while (low <= high) {
    const middle = (low + high) >> 1;
    const range = ranges[middle];
    if (!range) {
      return false;
    }
    if (offset <= range.top + BREAK_OFFSET_EPSILON) {
      high = middle - 1;
    } else if (offset >= range.bottom - BREAK_OFFSET_EPSILON) {
      low = middle + 1;
    } else {
      return true;
    }
  }
  return false;
};

/** A nested table can outgrow the argument count `push(...items)` allows. */
const appendAll = <T>(target: T[], items: readonly T[]): void => {
  for (const item of items) {
    target.push(item);
  }
};

const shiftRange = (
  range: UnsafeBreakRange,
  offset: number,
): UnsafeBreakRange => ({
  top: range.top + offset,
  bottom: range.bottom + offset,
});

function shiftCellGeometry(
  geometry: CellBreakGeometry,
  offset: number,
): CellBreakGeometry {
  if (offset <= 0) {
    return geometry;
  }
  return {
    bottoms: geometry.bottoms.map((bottom) => bottom + offset),
    renderedBreakHints: geometry.renderedBreakHints.map((hint) => ({
      offset: hint.offset + offset,
      lineAdvance: hint.lineAdvance,
    })),
    unsafeRanges: geometry.unsafeRanges.map((range) =>
      shiftRange(range, offset),
    ),
    keepTogetherRanges: geometry.keepTogetherRanges.map((range) =>
      shiftRange(range, offset),
    ),
    suppressibleLeadingRanges: geometry.suppressibleLeadingRanges.map((range) =>
      shiftRange(range, offset),
    ),
    contentBottom: geometry.contentBottom + offset,
  };
}

type RowCellVisit = {
  readonly cellIndex: number;
  readonly cell: TableCell | undefined;
  readonly measure: PlacedTableCellMeasure;
  /** Where the cell's content box starts, from the row top. */
  readonly offset: number;
  /** What of the cell shows its content, as both painters clip it, from the row top. */
  readonly clip: VisibleBand;
  /** The bottom of its content box, above its padding and border, from the row top. */
  readonly innerBottom: number;
  /** How the placement opens the tables nested in the row's cells. */
  readonly nested: TableNestedOpenings;
};

/**
 * A table's source, its rows as one placement lays them out (a continuation's
 * opening, or the table unbroken) and the grid its cells sit on.
 */
export type TableGeometrySource = {
  readonly block: TableBlock;
  readonly measure: TablePlacedMeasure;
  readonly grid: TableCellGrid;
};

export const tableGeometrySource = (
  block: TableBlock,
  measure: TableMeasure,
  opening?: TableFragmentOpening,
): TableGeometrySource => ({
  block,
  measure: openedTableMeasure({ block, measure, opening }),
  grid: buildTableCellGrid(block.rows, measure.columnWidths.length),
});

/** Visits each measured cell of one table row, with its offset in the row. */
function forEachRowCell(
  { block, measure, grid }: TableGeometrySource,
  rowIndex: number,
  visit: (cell: RowCellVisit) => void,
): void {
  const sourceCells = block.rows[rowIndex]?.cells ?? [];
  const measuredCells = measure.rows[rowIndex]?.cells ?? [];
  for (const [cellIndex, measuredCell] of measuredCells.entries()) {
    const sourceCell = sourceCells[cellIndex];
    const rowSpan = sourceCell?.rowSpan ?? 1;
    // A merged cell aligns its content within every row it covers, as painted.
    const rowHeight = tableRowsHeight(measure, rowIndex, rowIndex + rowSpan);
    const spacing = getTableCellSpacingInsetsY(
      block.cellSpacing,
      rowIndex,
      rowSpan,
      block.rows.length,
    );
    const column =
      sourceCell === undefined
        ? cellIndex
        : (grid.sourceColumnsByCell.get(sourceCell) ??
          panic("table geometry: the cell is not in the grid"));
    const placedCell = { measure, rowIndex, column };
    const { contentTop, innerBottom, clip } = tableCellContentBox({
      cell: sourceCell,
      measuredHeight: measuredCell.height,
      boxHeight: Math.max(0, rowHeight - spacing.top - spacing.bottom),
      insets: getTableCellBorderInsets({
        grid,
        cell: sourceCell,
        rowAbove: tablePlacedCellAbove(placedCell),
        bordersSeparated: (block.cellSpacing ?? 0) > 0,
      }),
    });
    visit({
      cellIndex,
      cell: sourceCell,
      measure: measuredCell,
      clip: shiftBand(clip, spacing.top),
      innerBottom: spacing.top + innerBottom,
      offset: spacing.top + contentTop,
      nested: measure.opening?.nested ?? NO_NESTED_OPENINGS,
    });
  }
}

/** Each measured cell's geometry in one table row, relative to the row top. */
function rowCellGeometries(
  table: TableGeometrySource,
  rowIndex: number,
): CellBreakGeometry[] {
  const geometries: CellBreakGeometry[] = [];
  forEachRowCell(table, rowIndex, (row) => {
    geometries.push(
      shiftCellGeometry(
        cellBreakGeometry(row.cell, row.measure, row.nested),
        row.offset,
      ),
    );
  });
  return geometries;
}

/**
 * The exclusive end row of the band each row belongs to: the row alone, or
 * every row that a chain of overlapping vertical merges ties together.
 */
export function tableRowBandEnds(block: TableBlock): number[] {
  const rowCount = block.rows.length;
  const ends = Array.from({ length: rowCount }, () => rowCount);
  let start = 0;
  let end = 0;
  for (let r = 0; r < rowCount; r++) {
    if (r >= end) {
      ends.fill(end, start, end);
      start = r;
      end = r + 1;
    }
    for (const cell of block.rows[r]?.cells ?? []) {
      end = Math.max(
        end,
        Math.min(rowCount, r + Math.max(1, Math.trunc(cell.rowSpan ?? 1))),
      );
    }
  }
  ends.fill(end, start, end);
  return ends;
}

type BandCellGeometry = CellBreakGeometry & {
  /** The bottom of the cell's content box. */
  readonly innerBottom: number;
};

/**
 * Each cell's geometry in the band `[fromRow, toRow)`, by row then cell,
 * relative to the band top.
 */
function bandCellGeometries(
  table: TableGeometrySource,
  fromRow: number,
  toRow: number,
): BandCellGeometry[][] {
  const rows: BandCellGeometry[][] = [];
  let rowTop = 0;
  for (let r = fromRow; r < toRow; r++) {
    const cells: BandCellGeometry[] = [];
    const top = rowTop;
    forEachRowCell(table, r, (cell) => {
      cells.push({
        ...shiftCellGeometry(
          cellBreakGeometry(cell.cell, cell.measure, cell.nested),
          top + cell.offset,
        ),
        innerBottom: top + cell.innerBottom,
      });
    });
    rows.push(cells);
    rowTop += table.measure.rows[r]?.height ?? 0;
  }
  return rows;
}

/**
 * What the rows inside a multi-row band add to its break geometry: each inner
 * row boundary is a break, an exact-height row (§17.4.81) never breaks inside,
 * and a `w:cantSplit` row (§17.4.6) stays whole while a region can hold it.
 */
function bandRowGeometry(
  block: TableBlock,
  measure: TableMeasure,
  fromRow: number,
  toRow: number,
): CellBreakGeometry {
  const geometry: CellBreakGeometry = {
    bottoms: [],
    renderedBreakHints: [],
    unsafeRanges: [],
    keepTogetherRanges: [],
    suppressibleLeadingRanges: [],
    contentBottom: 0,
  };
  if (toRow - fromRow <= 1) {
    return geometry;
  }
  let rowTop = 0;
  for (let r = fromRow; r < toRow; r++) {
    const row = block.rows[r];
    const band = {
      top: rowTop,
      bottom: rowTop + (measure.rows[r]?.height ?? 0),
    };
    geometry.bottoms.push(band.bottom);
    if (row?.heightRule === "exact" || row?.isHeader === true) {
      geometry.unsafeRanges.push(band);
    } else if (row?.cantSplit === true) {
      geometry.keepTogetherRanges.push(band);
    }
    rowTop = band.bottom;
  }
  return geometry;
}

/** `w:cantSplit` (§17.4.6) and header rows stay whole while a region can hold them. */
const nestedRowKeepsTogether = (row: TableRow | undefined): boolean =>
  row?.cantSplit === true || row?.isHeader === true;

/**
 * Break geometry of a table nested in a cell, relative to its top. The cells of
 * all its rows join one flat geometry: a break must clear every line of every
 * cell, including a merged cell that spans several rows. Whitespace that a
 * continuation may consume is left out, because it would have to be shared with
 * the sibling cells flattening no longer tells apart.
 */
function nestedTableBreakGeometry(
  table: TableGeometrySource,
): CellBreakGeometry {
  const { block, measure } = table;
  const nested: CellBreakGeometry = {
    bottoms: [],
    renderedBreakHints: [],
    unsafeRanges: [],
    keepTogetherRanges: [],
    suppressibleLeadingRanges: [],
    contentBottom: 0,
  };
  let rowTop = 0;
  for (let r = 0; r < measure.rows.length; r++) {
    const rowHeight = measure.rows[r]?.height ?? 0;
    const sourceRow = block.rows[r];
    if (sourceRow?.hidden !== true && rowHeight > 0) {
      const rowBand = { top: rowTop, bottom: rowTop + rowHeight };
      nested.bottoms.push(rowBand.bottom);
      if (nestedRowKeepsTogether(sourceRow)) {
        nested.keepTogetherRanges.push(rowBand);
      }
      // A fixed `w:trHeight` box never splits, and it clips its content, so
      // nothing past the box can constrain a break either.
      const fixedBox = sourceRow?.heightRule === "exact";
      if (fixedBox) {
        nested.unsafeRanges.push(rowBand);
      }
      const cells = fixedBox ? [] : rowCellGeometries(table, r);
      for (const cell of cells) {
        const geometry = shiftCellGeometry(cell, rowTop);
        appendAll(nested.bottoms, geometry.bottoms);
        appendAll(nested.renderedBreakHints, geometry.renderedBreakHints);
        appendAll(nested.unsafeRanges, geometry.unsafeRanges);
        appendAll(nested.keepTogetherRanges, geometry.keepTogetherRanges);
      }
    }
    rowTop += rowHeight;
  }
  return nested;
}

/** A block of a cell where the cell flow places it, from its content top. */
type PlacedCellBlock =
  | {
      readonly kind: "paragraph";
      /** The block's index in the cell. */
      readonly index: number;
      readonly block: ParagraphBlock;
      /** Measured against the cell's floating content, as painted. */
      readonly measure: ParagraphMeasure;
      readonly top: number;
      /** Below the resolved leading spacing: where its first line starts. */
      readonly contentTop: number;
      readonly leadingSpacing: number;
      /** The bottom of the flow so far, after this paragraph's spacing. */
      readonly flowBottom: number;
    }
  | {
      readonly kind: "box";
      /** The block's index in the cell. */
      readonly index: number;
      readonly block: FlowBlock;
      readonly measure: Measure;
      readonly contentTop: number;
      readonly contentHeight: number;
    }
  | {
      readonly kind: "table";
      /** The block's index in the cell. */
      readonly index: number;
      /** The nested table as the holding table's opening places it. */
      readonly table: TableGeometrySource;
      /** Its measure before any opening. */
      readonly measure: TableMeasure;
      readonly contentTop: number;
      /** The height the cell flow gives it, before any opening grows it. */
      readonly contentHeight: number;
    };

/**
 * Visits a cell's blocks as the painter's shared cell flow places them, so
 * row breaks and the lines they keep whole stay at the painted positions.
 */
function forEachPlacedCellBlock(
  cell: TableCell | undefined,
  measure: PlacedTableCellMeasure,
  nested: TableNestedOpenings,
  visit: (placed: PlacedCellBlock) => void,
): void {
  const contentWidth = getTableCellContentWidth(cell, measure);
  const floatingImages =
    cell !== undefined
      ? getTableCellFloatingImages(cell, measure, contentWidth)
      : [];
  const floatingZones = buildTableCellFloatingZones(
    floatingImages,
    contentWidth,
  );
  walkTableCellFlow(
    {
      blocks: cell?.blocks ?? [],
      measures: measure.blocks,
      gaps: measure.gaps,
      wrap: { kind: "measured", width: contentWidth },
      floatingZones,
    },
    (step) => {
      if (step.kind === "missing") {
        return;
      }
      const { index, block, measure: blockMeasure, placement } = step;
      if (block.kind === "paragraph" && blockMeasure.kind === "paragraph") {
        visit({
          kind: "paragraph",
          index,
          block,
          measure: blockMeasure,
          top: placement.top,
          contentTop: placement.contentTop,
          leadingSpacing: placement.leadingSpacing,
          flowBottom: step.flowBottom,
        });
        return;
      }
      visit(
        block.kind === "table" && blockMeasure.kind === "table"
          ? {
              kind: "table",
              index,
              table: tableGeometrySource(
                block,
                blockMeasure,
                nested.get(block.id),
              ),
              measure: blockMeasure,
              contentTop: placement.contentTop,
              contentHeight: placement.contentHeight,
            }
          : {
              kind: "box",
              index,
              block,
              measure: blockMeasure,
              contentTop: placement.contentTop,
              contentHeight: placement.contentHeight,
            },
      );
    },
  );
}

/** A table nested in a cell, where the cell's placement lays it out. */
export type TableCellNestedTable = {
  readonly table: TableGeometrySource;
  readonly measure: TableMeasure;
  /** Its top, from the top of the holding cell's row. */
  readonly top: number;
};

/** The tables nested in one cell of a row, as its placement lays them out. */
export function tableCellNestedTables(
  table: TableGeometrySource,
  rowIndex: number,
  cellIndex: number,
): TableCellNestedTable[] {
  const tables: TableCellNestedTable[] = [];
  forEachRowCell(table, rowIndex, (row) => {
    if (row.cellIndex !== cellIndex) {
      return;
    }
    forEachPlacedCellBlock(row.cell, row.measure, row.nested, (placed) => {
      if (placed.kind === "table") {
        tables.push({
          table: placed.table,
          measure: placed.measure,
          top: row.offset + placed.contentTop,
        });
      }
    });
  });
  return tables;
}

/**
 * Where the content of a cell that a cut at `from` (from its row's top) left
 * unshown starts: the first paragraph line or block ending below the cut,
 * for a gap that moves it and everything after it. A paragraph's first line
 * anchors at the paragraph, so the gap sits in its leading spacing; a
 * floating text box paints outside the flow and anchors nothing. When the
 * cut left nothing unshown, or the cell's text is turned, the gap sits
 * after all of it.
 */
export function tableCellGapAnchor({
  table,
  rowIndex,
  cellIndex,
  from,
}: {
  readonly table: TableGeometrySource;
  readonly rowIndex: number;
  readonly cellIndex: number;
  readonly from: number;
}): TableGapAnchor {
  let anchor: TableGapAnchor | undefined;
  forEachRowCell(table, rowIndex, (row) => {
    if (row.cellIndex !== cellIndex) {
      return;
    }
    // A turned cell's lines run across the cut, not along it: its content
    // keeps its place, and only its height grows.
    const direction = row.cell?.textDirection;
    const flow =
      direction === undefined ? "tb" : TEXT_DIRECTION_FLOW_BY_TOKEN[direction];
    if (flow !== "tb" && flow !== "tbV") {
      anchor = { kind: "end" };
      return;
    }
    const blockCount = row.cell?.blocks.length ?? 0;
    forEachPlacedCellBlock(row.cell, row.measure, row.nested, (placed) => {
      if (anchor !== undefined) {
        return;
      }
      switch (placed.kind) {
        case "paragraph": {
          let bottom = row.offset + placed.contentTop;
          for (const [line, measured] of placed.measure.lines.entries()) {
            bottom += measuredLineAdvance(measured);
            if (bottom > from + BREAK_OFFSET_EPSILON) {
              anchor =
                line === 0
                  ? { kind: "block", block: placed.index }
                  : { kind: "line", block: placed.index, line };
              return;
            }
          }
          return;
        }
        case "box":
          if (
            !(
              placed.block.kind === "textBox" &&
              isFloatingTextBoxBlock(placed.block)
            ) &&
            row.offset + placed.contentTop + placed.contentHeight >
              from + BREAK_OFFSET_EPSILON
          ) {
            anchor = { kind: "block", block: placed.index };
          }
          return;
        case "table": {
          const top = row.offset + placed.contentTop;
          if (
            top + placed.table.measure.totalHeight <=
            from + BREAK_OFFSET_EPSILON
          ) {
            return;
          }
          // A nested table the cut crosses opens by its own opening, which
          // keeps what it showed in place; what follows it moves.
          if (top >= from - BREAK_OFFSET_EPSILON) {
            anchor = { kind: "block", block: placed.index };
          } else if (placed.index + 1 < blockCount) {
            anchor = { kind: "block", block: placed.index + 1 };
          } else {
            anchor = { kind: "end" };
          }
          return;
        }
        default:
          placed satisfies never;
          panic("unhandled placed cell block");
      }
    });
  });
  return anchor ?? { kind: "end" };
}

/** Cumulative break geometry within a single cell, relative to its content top. */
function cellBreakGeometry(
  cell: TableCell | undefined,
  measure: PlacedTableCellMeasure,
  nested: TableNestedOpenings,
): CellBreakGeometry {
  const bottoms: number[] = [];
  const renderedBreakHints: RenderedRowBreakHint[] = [];
  const unsafeRanges: UnsafeBreakRange[] = [];
  const keepTogetherRanges: UnsafeBreakRange[] = [];
  const suppressibleLeadingRanges: UnsafeBreakRange[] = [];
  let contentBottom = 0;
  forEachPlacedCellBlock(cell, measure, nested, (placed) => {
    switch (placed.kind) {
      case "paragraph": {
        if (placed.leadingSpacing > 0 && isEmptyParagraph(placed.block)) {
          suppressibleLeadingRanges.push({
            top: placed.top,
            bottom: placed.contentTop,
          });
        }
        // Paragraph lines paint after the resolved leading spacing, matching
        // the paragraph fragment's top padding in the cell painter.
        let y = placed.contentTop;
        for (const line of placed.measure.lines) {
          y += line.floatSkipBefore ?? 0;
          const top = y;
          if (line.renderedPageBreakBefore === true) {
            renderedBreakHints.push({
              offset: top,
              lineAdvance: measuredLineAdvance(line),
            });
          }
          y += line.lineHeight;
          unsafeRanges.push({ top, bottom: y });
          bottoms.push(y);
          contentBottom = Math.max(contentBottom, y);
        }
        // Inter-paragraph spacing is also a safe break band. Recording the box
        // boundary lets pagination use available whitespace instead of backing
        // up to the preceding glyph line.
        bottoms.push(placed.flowBottom);
        return;
      }
      case "box": {
        const top = placed.contentTop;
        if (placed.contentHeight <= 0) {
          return;
        }
        const y = top + placed.contentHeight;
        bottoms.push(y);
        unsafeRanges.push({ top, bottom: y });
        contentBottom = Math.max(contentBottom, y);
        return;
      }
      case "table": {
        const top = placed.contentTop;
        const height = placed.table.measure.totalHeight;
        if (height <= 0) {
          return;
        }
        bottoms.push(top + height);
        contentBottom = Math.max(contentBottom, top + height);
        const geometry = shiftCellGeometry(
          nestedTableBreakGeometry(placed.table),
          top,
        );
        appendAll(bottoms, geometry.bottoms);
        appendAll(renderedBreakHints, geometry.renderedBreakHints);
        appendAll(unsafeRanges, geometry.unsafeRanges);
        appendAll(keepTogetherRanges, geometry.keepTogetherRanges);
        return;
      }
      default:
        placed satisfies never;
        return panic("unhandled placed cell block");
    }
  });
  return {
    bottoms,
    renderedBreakHints,
    unsafeRanges,
    keepTogetherRanges,
    suppressibleLeadingRanges,
    contentBottom,
  };
}

const shiftBand = ({ top, bottom }: VisibleBand, by: number): VisibleBand => ({
  top: top + by,
  bottom: bottom + by,
});

/** Where a run or a paragraph of a table row is painted: its first line. */
export type TableRowLine =
  | {
      readonly kind: "line";
      /** The row's cell it is in, directly or in a table nested in it. */
      readonly cellIndex: number;
      /** Its text, from the row top, in the coordinates of the row's clips. */
      readonly text: VisibleBand;
    }
  /** Its text lies outside the cell clip of a fixed-height row (§17.4.81). */
  | { readonly kind: "clippedAway" };

/**
 * Where each run and paragraph in a row's cells is painted, through tables
 * nested in them. What a text box holds takes the box's extent: a row never
 * breaks through a box.
 */
export function tableRowLines(
  table: TableGeometrySource,
  rowIndex: number,
): ReadonlyMap<RunOrParagraph, TableRowLine> {
  const lines = new Map<RunOrParagraph, TableRowLine>();
  const fixedHeight = table.block.rows[rowIndex]?.heightRule === "exact";
  forEachRowCell(table, rowIndex, (row) => {
    forEachCellContent(
      row.cell,
      row.measure,
      row.nested,
      (content, { text: cellText }) => {
        // Its first line holds it, as in a top-level paragraph.
        if (lines.has(content)) {
          return;
        }
        const text = shiftBand(cellText, row.offset);
        lines.set(
          content,
          fixedHeight && isTextOutsideBand(row.clip, text.top, text.bottom)
            ? { kind: "clippedAway" }
            : { kind: "line", cellIndex: row.cellIndex, text },
        );
      },
    );
  });
  return lines;
}

/** A footnote reference in a band of rows, on the line that shows it. */
export type TableBandNote = {
  readonly id: number;
  /** Its row, counted from the band's first, and the row's cell it is in. */
  readonly row: number;
  readonly cellIndex: number;
  /** The line or text box that holds it, relative to the band top. */
  readonly line: VisibleBand;
};

/**
 * The footnote references in the band `[fromRow, toRow)`, where its cells
 * place their lines: in reading order, which no opening changes.
 */
export function tableBandNotes(
  table: TableGeometrySource,
  fromRow: number,
  toRow: number,
  hasNote: (id: number) => boolean,
): TableBandNote[] {
  const notes: TableBandNote[] = [];
  const seen = new Set<Run>();
  let rowTop = 0;
  for (let r = fromRow; r < toRow; r++) {
    const top = rowTop;
    rowTop += table.measure.rows[r]?.height ?? 0;
    if (table.block.rows[r]?.hidden === true) {
      continue;
    }
    const fixedHeight = table.block.rows[r]?.heightRule === "exact";
    forEachRowCell(table, r, ({ cell, measure, nested, ...row }) => {
      forEachCellContent(
        cell,
        measure,
        nested,
        (run, { line, inHiddenRow }) => {
          if (
            run.kind !== "text" ||
            run.footnoteRefId === undefined ||
            inHiddenRow ||
            seen.has(run) ||
            !hasNote(run.footnoteRefId)
          ) {
            return;
          }
          seen.add(run);
          const { top: lineTop, bottom } = shiftBand(line, row.offset);
          // A fixed-height row (§17.4.81) clips the lines past its box.
          const end = fixedHeight ? row.clip.bottom : Number.POSITIVE_INFINITY;
          notes.push({
            id: run.footnoteRefId,
            row: r - fromRow,
            cellIndex: row.cellIndex,
            line: shiftBand(
              { top: Math.min(lineTop, end), bottom: Math.min(bottom, end) },
              top,
            ),
          });
        },
      );
    });
  }
  return notes;
}

type TableSliceRoomOptions = {
  /** The notes of lines no earlier slice showed and the page does not hold. */
  readonly notes: readonly TableBandNote[];
  readonly cells: readonly CellBreaks[];
  readonly heightOf: (id: number) => number;
  /** What notes of a height together take from the region. */
  readonly growthOf: (height: number) => number;
  /** Where the slice starts, relative to the band top. */
  readonly from: number;
  readonly available: number;
  /**
   * Whether the band can break within a slice this high, on a page nothing is
   * placed on; undefined on any other.
   */
  readonly breaksWithin: ((maxSlice: number) => boolean) | undefined;
};

/**
 * How far a slice can reach with the notes of the lines it shows below the
 * body: a line whose notes find no room starts the next slice. An empty page
 * that can break nowhere above such a line takes it, since no later page has
 * more room.
 */
export const tableSliceRoom = ({
  notes,
  cells,
  heightOf,
  growthOf,
  from,
  available,
  breaksWithin,
}: TableSliceRoomOptions): number => {
  const counted = new Set<number>();
  let height = 0;
  for (const { id, line } of notes.toSorted(
    (left, right) => left.line.bottom - right.line.bottom,
  )) {
    if (counted.has(id)) {
      continue;
    }
    const through = line.bottom - from;
    const room = available - growthOf(height);
    if (through > room + BREAK_OFFSET_EPSILON) {
      return room;
    }
    const withNote = height + heightOf(id);
    if (through + growthOf(withNote) > available + BREAK_OFFSET_EPSILON) {
      const above = Math.max(0, line.top - from);
      if (breaksWithin?.(above) !== false) {
        return above;
      }
      // A neighbouring cell can finish a line inside this one. Try its
      // latest end, even if the line itself carries no reference.
      let earlier = above;
      for (const cell of cells) {
        for (const other of cell.lines) {
          const end = other.bottom - from;
          if (end < through - BREAK_OFFSET_EPSILON) {
            earlier = Math.max(earlier, end);
          }
        }
      }
      return earlier > above && breaksWithin(earlier) ? earlier : through;
    }
    counted.add(id);
    height = withNote;
  }
  return available - growthOf(height);
};

type CellContentPlace = {
  /** Its text, which the painter tests against a slice's band. */
  readonly text: VisibleBand;
  /** The line it is on, which no slice breaks. */
  readonly line: VisibleBand;
  /** Whether it is in a nested table's row that is not shown. */
  readonly inHiddenRow: boolean;
};

/**
 * Visits each paragraph of a cell and the runs on each of its lines, where the
 * cell flow places them and through the tables nested in it. A run on several
 * lines is visited on each, and so is the paragraph.
 */
function forEachCellContent(
  cell: TableCell | undefined,
  measure: PlacedTableCellMeasure,
  nested: TableNestedOpenings,
  visit: (content: RunOrParagraph, place: CellContentPlace) => void,
): void {
  forEachPlacedCellBlock(cell, measure, nested, (placed) => {
    switch (placed.kind) {
      case "paragraph": {
        const { runs } = placed.block;
        let y = placed.contentTop;
        for (const line of placed.measure.lines) {
          const top = y + (line.floatSkipBefore ?? 0);
          y = top + line.lineHeight;
          const baseline = measuredLineBaseline(line, top);
          const place: CellContentPlace = {
            text: {
              top: baseline - line.ascent,
              bottom: baseline + line.descent,
            },
            line: { top, bottom: y },
            inHiddenRow: false,
          };
          visit(placed.block, place);
          for (let r = line.fromRun; r <= line.toRun; r++) {
            const run = runs[r];
            if (run !== undefined) {
              visit(run, place);
            }
          }
        }
        return;
      }
      case "box": {
        const { block, contentTop } = placed;
        const box = {
          top: contentTop,
          bottom: contentTop + placed.contentHeight,
        };
        forEachBlockContent(block, (content, inHiddenRow) => {
          visit(content, { text: box, line: box, inHiddenRow });
        });
        return;
      }
      case "table": {
        let rowTop = placed.contentTop;
        for (const [r, nestedRow] of placed.table.measure.rows.entries()) {
          const top = rowTop;
          const hidden = placed.table.block.rows[r]?.hidden === true;
          forEachRowCell(placed.table, r, (row) => {
            const offset = top + row.offset;
            forEachCellContent(
              row.cell,
              row.measure,
              row.nested,
              (content, place) => {
                visit(content, {
                  text: shiftBand(place.text, offset),
                  line: shiftBand(place.line, offset),
                  inHiddenRow: hidden || place.inHiddenRow,
                });
              },
            );
          });
          rowTop += nestedRow.height;
        }
        return;
      }
      default:
        placed satisfies never;
        return panic("unhandled placed cell block");
    }
  });
}

const mergeRenderedBreakHints = (
  hints: RenderedRowBreakHint[],
): RenderedRowBreakHint[] => {
  const merged: RenderedRowBreakHint[] = [];
  for (const hint of hints.sort((a, b) => a.offset - b.offset)) {
    const previous = merged.at(-1);
    if (
      previous &&
      Math.abs(previous.offset - hint.offset) <= BREAK_OFFSET_EPSILON
    ) {
      previous.lineAdvance = Math.max(previous.lineAdvance, hint.lineAdvance);
      continue;
    }
    merged.push({ ...hint });
  }
  return merged;
};

type ContinuationCell = {
  geometry: CellBreakGeometry;
  contentBottom: number;
};

const continuationSkipForCell = (
  { geometry, contentBottom }: ContinuationCell,
  offset: number,
): number | undefined => {
  if (contentBottom <= offset + BREAK_OFFSET_EPSILON) {
    return undefined;
  }

  const leadingRange = geometry.suppressibleLeadingRanges.find(
    ({ top, bottom }) =>
      top <= offset + BREAK_OFFSET_EPSILON &&
      bottom > offset + BREAK_OFFSET_EPSILON,
  );
  return leadingRange ? leadingRange.bottom - offset : 0;
};

/**
 * Leading spacing before an empty paragraph is consumed when a split row
 * resumes at the top of a fresh flow region. Only a whitespace band shared by
 * every cell with remaining content is suppressible; non-empty paragraphs,
 * line boxes, cell padding, and explicit row height retain authored space.
 */
const continuationSkipAfter = (
  cells: ContinuationCell[],
  offset: number,
): number => {
  const skips = cells
    .map((cell) => continuationSkipForCell(cell, offset))
    .filter((skip): skip is number => skip !== undefined);
  if (
    skips.length === 0 ||
    skips.some((skip) => skip <= BREAK_OFFSET_EPSILON)
  ) {
    return 0;
  }
  return minOf(skips);
};

/** Precomputed break geometry for a table. */
export type TableRowBreakInfo = {
  /** Cumulative y of the top of each row; `rowTops[rows.length]` is the table height. */
  rowTops: number[];
  /**
   * The exclusive end row of each row's band (see {@link tableRowBandEnds}).
   * Pagination places a band as one unit, so it only ever starts at a band's
   * first row; the per-band arrays below are indexed by that row and are
   * empty for the other rows of a band.
   */
  bandEnds: number[];
  /**
   * Per-band sorted, de-duplicated line-bottom offsets (relative to the band
   * top) at which a break is clean. Always includes the band's full height as
   * the final boundary.
   */
  breakOffsets: number[][];
  /**
   * `breakOffsets` plus the line bottoms inside nested rows that stay whole
   * while a flow region can hold them: where to break once none can.
   */
  oversizedBreakOffsets: number[][];
  /** Safe cached page boundaries within each band, relative to the band top. */
  renderedBreakHints: RenderedRowBreakHint[][];
  /** Suppressible leading paragraph whitespace after each matching break offset. */
  continuationSkips: number[][];
};

/** Height of the band starting at `rowIndex`. */
export const tableBandHeight = (
  info: TableRowBreakInfo,
  rowIndex: number,
): number =>
  (info.rowTops[info.bandEnds[rowIndex] ?? rowIndex + 1] ?? 0) -
  (info.rowTops[rowIndex] ?? 0);

/** A row of a band and its extent, relative to the band top. */
export type TableBandRow = { row: TableRow; top: number; bottom: number };

/** The rows of the band starting at `rowIndex`, in band coordinates. */
export function tableBandRows(
  block: TableBlock,
  info: TableRowBreakInfo,
  rowIndex: number,
): TableBandRow[] {
  const origin = info.rowTops[rowIndex] ?? 0;
  return block.rows
    .slice(rowIndex, info.bandEnds[rowIndex] ?? rowIndex + 1)
    .map((row, index) => ({
      row,
      top: (info.rowTops[rowIndex + index] ?? origin) - origin,
      bottom: (info.rowTops[rowIndex + index + 1] ?? origin) - origin,
    }));
}

/**
 * Count consecutive header rows at the start of a table.
 * Header rows are marked with isHeader: true in the block data.
 */
export function countHeaderRows(block: TableBlock): number {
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

/** Whether a header row stands in the band, which then never breaks. */
export const tableBandHasHeaderRow = (
  { rows }: TableBlock,
  { bandEnds }: TableRowBreakInfo,
  rowIndex: number,
): boolean =>
  rows
    .slice(rowIndex, bandEnds[rowIndex] ?? rowIndex + 1)
    .some(({ isHeader }) => isHeader === true);

/**
 * Height of the band at `rowIndex` that must share a page with what is above
 * it. A band that may break across pages (no `w:cantSplit`, §17.4.6) needs
 * only its first line there; an unbreakable one, as one with a header row
 * is, needs all of it.
 */
export function tableBandOpeningHeight(
  block: TableBlock,
  measure: TableMeasure,
  info: TableRowBreakInfo,
  rowIndex: number,
): number {
  const row = measure.rows[rowIndex];
  const sourceRow = block.rows[rowIndex];
  const breakOffsets = info.breakOffsets[rowIndex] ?? [];
  const firstBreak = breakOffsets.at(0);
  if (!row || !sourceRow || firstBreak === undefined) {
    // No offsets: a band that begins above, which this row is part of.
    return row?.height ?? 0;
  }
  // A multi-row band already keeps a `w:cantSplit` row whole in its offsets.
  const multiRow = (info.bandEnds[rowIndex] ?? rowIndex + 1) > rowIndex + 1;
  const mayBreak =
    breakOffsets.length > 1 &&
    !tableBandHasHeaderRow(block, info, rowIndex) &&
    (multiRow ||
      (sourceRow.cantSplit !== true &&
        sourceRow.heightRule !== "exact" &&
        row.heightSource !== "minimum"));
  return mayBreak ? firstBreak : tableBandHeight(info, rowIndex);
}

/** Build break geometry for a table from its block + measure. */
export function buildTableRowBreakInfo(
  block: TableBlock,
  measure: TableMeasure,
): TableRowBreakInfo {
  return breakInfoOf(tableGeometrySource(block, measure), () => true);
}

/**
 * Break geometry of the bands `opening` changes, their rows sized, their
 * cells' top edges owned and their unshown lines moved as it places them.
 * The table's other bands get none: a continuation lays them out as the
 * unbroken table does. A nested table's opening is not keyed by the holding
 * row, so an opening with any rebuilds every band.
 */
export function openingBandBreakInfo(
  block: TableBlock,
  measure: TableMeasure,
  opening: TableFragmentOpening,
): TableRowBreakInfo {
  return breakInfoOf(
    tableGeometrySource(block, measure, opening),
    (fromRow, toRow) =>
      opening.nested.size > 0 ||
      [
        ...opening.cells,
        ...opening.cellsAbove,
        ...opening.gaps,
        ...opening.rows,
      ].some(({ rowIndex }) => fromRow <= rowIndex && rowIndex < toRow),
  );
}

function breakInfoOf(
  table: TableGeometrySource,
  /** Whether to build the band `[fromRow, toRow)`. */
  buildsBand: (fromRow: number, toRow: number) => boolean,
): TableRowBreakInfo {
  const { block, measure } = table;
  const rowCount = measure.rows.length;
  const rowTops: number[] = [];
  let acc = 0;
  for (let r = 0; r < rowCount; r++) {
    rowTops.push(acc);
    acc += measure.rows[r]?.height ?? 0;
  }
  rowTops.push(acc);
  const bandEnds = tableRowBandEnds(block);

  const breakOffsets: number[][] = [];
  const oversizedBreakOffsets: number[][] = [];
  const renderedBreakHints: RenderedRowBreakHint[][] = [];
  const continuationSkips: number[][] = [];
  for (let r = 0; r < rowCount; r++) {
    const bandEnd = Math.min(rowCount, bandEnds[r] ?? r + 1);
    bandEnds[r] = bandEnd;
    if ((r > 0 && bandEnds[r - 1] === bandEnd) || !buildsBand(r, bandEnd)) {
      // An inner row of a band, whose first row holds its geometry, or a
      // band this build leaves out.
      breakOffsets.push([]);
      oversizedBreakOffsets.push([]);
      renderedBreakHints.push([]);
      continuationSkips.push([]);
      continue;
    }
    const bandHeight = (rowTops[bandEnd] ?? 0) - (rowTops[r] ?? 0);
    const cellGeometries = bandCellGeometries(table, r, bandEnd).flat();
    const geometries = [
      ...cellGeometries,
      bandRowGeometry(block, measure, r, bandEnd),
    ];
    const offsets = new Set<number>();
    offsets.add(bandHeight); // a band boundary is always a clean break
    for (const geometry of geometries) {
      for (const b of geometry.bottoms) {
        if (b > 0 && b < bandHeight) {
          offsets.add(b);
        }
      }
    }
    const unsafeRanges = mergeBreakRanges(
      geometries.flatMap((geometry) => geometry.unsafeRanges),
    );
    const keepTogetherRanges = mergeBreakRanges(
      geometries.flatMap((geometry) => geometry.keepTogetherRanges),
    );
    const lineSafeOffsets = [...offsets]
      .filter(
        (offset) =>
          offset === bandHeight || !isInsideMergedRanges(offset, unsafeRanges),
      )
      .sort((a, b) => a - b);
    const sortedOffsets = lineSafeOffsets.filter(
      (offset) =>
        offset === bandHeight ||
        !isInsideMergedRanges(offset, keepTogetherRanges),
    );
    breakOffsets.push(sortedOffsets);
    oversizedBreakOffsets.push(lineSafeOffsets);
    renderedBreakHints.push(
      mergeRenderedBreakHints(
        cellGeometries
          .flatMap((geometry) => geometry.renderedBreakHints)
          .filter(
            ({ offset }) =>
              offset > BREAK_OFFSET_EPSILON &&
              offset < bandHeight - BREAK_OFFSET_EPSILON &&
              !isInsideMergedRanges(offset, unsafeRanges) &&
              !isInsideMergedRanges(offset, keepTogetherRanges),
          ),
      ),
    );
    const continuationCells = cellGeometries.map((geometry) => {
      let contentBottom = Number.NEGATIVE_INFINITY;
      for (const range of geometry.unsafeRanges) {
        contentBottom = Math.max(contentBottom, range.bottom);
      }
      return { geometry, contentBottom };
    });
    continuationSkips.push(
      sortedOffsets.map((offset) =>
        continuationSkipAfter(continuationCells, offset),
      ),
    );
  }

  return {
    rowTops,
    bandEnds,
    breakOffsets,
    oversizedBreakOffsets,
    renderedBreakHints,
    continuationSkips,
  };
}

/** A line or atomic block's vertical extent. */
export type LineBand = { top: number; bottom: number };

/** Where one cell can break on its own, in the band's coordinates. */
export type CellBreaks = {
  /** Its whole lines and atomic blocks. */
  readonly lines: readonly LineBand[];
  /** The offsets no line of the cell crosses: line, row and block ends. */
  readonly offsets: readonly number[];
};

/** A cell's breaks, and where its content and the box holding it end. */
export type BandCellBreaks = CellBreaks & {
  /** The end of its last line, atomic block or nested table. */
  readonly contentBottom: number;
  /** The bottom of its content box, above its padding and bottom border. */
  readonly innerBottom: number;
};

/**
 * Each cell's own breaks in the band `[fromRow, toRow)`, by row then cell,
 * relative to the band top.
 */
export function bandCellBreaks(
  table: TableGeometrySource,
  fromRow: number,
  toRow = fromRow + 1,
): BandCellBreaks[][] {
  return bandCellGeometries(table, fromRow, toRow).map((cells) =>
    cells.map(({ unsafeRanges, bottoms, contentBottom, innerBottom }) => {
      const lines = mergeBreakRanges(unsafeRanges);
      return {
        lines,
        offsets: bottoms
          .filter((offset) => !isInsideMergedRanges(offset, lines))
          .sort((a, b) => a - b),
        contentBottom,
        innerBottom,
      };
    }),
  );
}

/**
 * How much of each cell of a band earlier fragments showed, from the cell's
 * row top, by row then cell. Kept from the row top, since an opening can move
 * a later row with what it showed.
 */
export type BandCellsShown = readonly (readonly number[])[];

type BandCellStartsOptions = {
  readonly rows: readonly TableBandRow[];
  readonly shown: BandCellsShown;
  /** Where the band's next fragment starts. */
  readonly bandTop: number;
};

/**
 * Where the next fragment starts showing each cell, in the band's coordinates:
 * at its own top, or below what it showed of the cell, whichever is lower. No
 * line of the cell crosses that start.
 */
export const bandCellStarts = ({
  rows,
  shown,
  bandTop,
}: BandCellStartsOptions): number[][] =>
  shown.map((cells, index) => {
    const row = rows[index] ?? panic("table band: a shown row is not in it");
    return cells.map((through) => Math.max(bandTop, row.top + through));
  });

type PerCellRowCutOptions = {
  cells: readonly CellBreaks[];
  /** Where each of `cells` starts (`bandCellStarts`). */
  starts: readonly number[];
  bandTop: number;
  maxSlice: number;
};

/**
 * Cut a row that no shared line boundary lets a page hold. The cut itself runs
 * through some cell's line, which then waits for the next band, so that band
 * starts at the highest such line. Null when no line would finish on this page,
 * or the next band would not start lower than this one, which is a line taller
 * than the page: only clipping can place that.
 */
export function perCellRowCut({
  cells,
  starts,
  bandTop,
  maxSlice,
}: PerCellRowCutOptions): { cut: number; nextTop: number } | null {
  const cut = bandTop + maxSlice;
  let finishesLine = false;
  let nextTop = cut;
  for (const [index, { lines }] of cells.entries()) {
    const start = starts[index] ?? bandTop;
    for (const line of lines) {
      if (line.bottom <= start + BREAK_OFFSET_EPSILON) {
        continue;
      }
      if (line.bottom <= cut + BREAK_OFFSET_EPSILON) {
        finishesLine = true;
        continue;
      }
      nextTop = Math.min(nextTop, line.top);
      break;
    }
  }
  // A line starting at or above this band, and running past the cut, would send
  // the next band back here: only clipping can place it.
  return finishesLine && nextTop > bandTop + BREAK_OFFSET_EPSILON
    ? { cut, nextTop }
    : null;
}

/**
 * Whether the fragment at `bandTop` resumes some cell below its own top, where
 * a per-cell cut ended that cell's band.
 */
export const bandResumesPerCell = ({
  rows,
  shown,
  bandTop,
}: BandCellStartsOptions): boolean =>
  shown.some((cells, index) =>
    cells.some(
      (through) =>
        // Preserve the actual clip even when two breaks are close enough
        // to count as one for pagination. A sliver can still take a click.
        through > 0 && (rows[index]?.top ?? 0) + through > bandTop,
    ),
  );

type BandCellBandsOptions = {
  readonly cells: readonly (readonly CellBreaks[])[];
  /** Where each of `cells` starts (`bandCellStarts`). */
  readonly starts: readonly (readonly number[])[];
  readonly cut: number;
  /** Where the band's next fragment starts; the cut itself when shared. */
  readonly nextTop: number;
};

/**
 * What a fragment shows of each cell, by row then cell: through the cell's own
 * last break above the cut, or through `nextTop`, which none of its lines
 * crosses, where the next fragment starts below that break. The cell's next
 * band starts where this one ends, so nothing in it is skipped or shown twice.
 */
export const bandCellBands = ({
  cells,
  starts,
  cut,
  nextTop,
}: BandCellBandsOptions): LineBand[][] =>
  cells.map((row, index) =>
    row.map(({ offsets }, cellIndex) => {
      const start =
        starts[index]?.[cellIndex] ?? panic("table band: a cell has no start");
      const top = Math.min(start, cut);
      const ownBreak =
        offsets.findLast((offset) => offset <= cut + BREAK_OFFSET_EPSILON) ??
        top;
      return { top, bottom: Math.min(cut, Math.max(top, nextTop, ownBreak)) };
    }),
  );

type EmptyRestOptions = {
  readonly rows: readonly TableBandRow[];
  readonly measured: readonly TableRowMeasure[];
  /** The breaks of each cell, by row then cell (`bandCellBreaks`). */
  readonly cells: readonly (readonly BandCellBreaks[])[];
  /** Where each of `cells` starts (`bandCellStarts`). */
  readonly starts: readonly (readonly number[])[];
  readonly cut: number;
  /** The most of a row one page holds. */
  readonly pageRoom: number;
};

/** The empty end of a tied row's minimum height, in band coordinates. */
export type BandEmptyRest = {
  /** The index in the band of the row it belongs to. */
  readonly index: number;
  /** Where text goes on: the row's end, or a merged cell's line above it. */
  readonly resume: number;
  /**
   * Whether the row may end at the cut: a page can hold it, and the cut
   * leaves no end of a nested table unshown.
   */
  readonly mayEnd: boolean;
  /**
   * Whether the cells ending with the row, made to end at the cut, still
   * hold their content above their padding, bottom border and cell spacing.
   */
  readonly holdsContent: boolean;
};

/**
 * The rest of a minimum height below `cut` when that is all the cut leaves of
 * its row: no cell of the row, and no merged cell beside it, owes a line at or
 * above the cut. Undefined for a row that is not tied to others, and for one
 * the cut leaves whole that a page can hold.
 */
export const bandEmptyRest = ({
  rows,
  measured,
  cells,
  starts,
  cut,
  pageRoom,
}: EmptyRestOptions): BandEmptyRest | undefined => {
  const index = rows.findIndex(
    ({ top, bottom }) =>
      top <= cut + BREAK_OFFSET_EPSILON && cut < bottom - BREAK_OFFSET_EPSILON,
  );
  const cutRow = rows[index];
  if (
    rows.length === 1 ||
    cutRow === undefined ||
    measured[index]?.heightSource !== "minimum"
  ) {
    return undefined;
  }
  const fitsPage = cutRow.bottom - cutRow.top <= pageRoom;
  if (fitsPage && cut <= cutRow.top + BREAK_OFFSET_EPSILON) {
    return undefined;
  }
  let resume = cutRow.bottom;
  let mayEnd = fitsPage;
  let holdsContent = true;
  for (const [rowIndex, row] of cells.entries()) {
    for (const [cellIndex, cell] of row.entries()) {
      const { lines, contentBottom, innerBottom } = cell;
      const span = rows[rowIndex]?.row.cells[cellIndex]?.rowSpan ?? 1;
      if (rowIndex + Math.max(1, Math.trunc(span)) === index + 1) {
        const endedBottom = innerBottom - (cutRow.bottom - cut);
        holdsContent &&= contentBottom <= endedBottom + BREAK_OFFSET_EPSILON;
      }
      const shown = Math.max(cut, starts[rowIndex]?.[cellIndex] ?? 0);
      const next = lines.find(
        ({ bottom }) => bottom > shown + BREAK_OFFSET_EPSILON,
      );
      if (next === undefined) {
        if (
          contentBottom > cut + BREAK_OFFSET_EPSILON &&
          contentBottom <= cutRow.bottom + BREAK_OFFSET_EPSILON
        ) {
          mayEnd = false;
        }
        continue;
      }
      const isOwn = rowIndex === index && span === 1;
      // A line the cut runs through waits at its own top, above the cut.
      if (isOwn || next.top < cut - BREAK_OFFSET_EPSILON) {
        return undefined;
      }
      resume = Math.min(resume, next.top);
    }
  }
  return { index, resume, mayEnd, holdsContent };
};

type SliceThroughEmptyRestOptions = Omit<EmptyRestOptions, "cut"> & {
  /** Where the slice starts, in band coordinates. */
  readonly from: number;
  readonly slice: number;
  readonly available: number;
};

/**
 * A slice with the empty rest it leaves of a row, as far as its page has room.
 *
 * An at-least height is room the row takes, not content: a row whose text has
 * ended fills the space left on its page and ends there, and what follows it
 * opens the next page. Only a row no page can hold takes the rest of its
 * height from the next pages.
 */
export const sliceThroughEmptyRest = ({
  from,
  slice,
  available,
  ...source
}: SliceThroughEmptyRestOptions): number => {
  if (slice >= available) {
    return slice;
  }
  const rest = bandEmptyRest({ ...source, cut: from + slice });
  return rest ? Math.min(available, rest.resume - from) : slice;
};

/** What the next fragments count as shown, after one showed `bands`. */
export const bandCellsShownBy = (
  bands: readonly (readonly LineBand[])[],
  rows: readonly TableBandRow[],
): BandCellsShown =>
  bands.map((cells, index) => {
    const rowTop = rows[index]?.top ?? 0;
    return cells.map(({ bottom }) => Math.max(0, bottom - rowTop));
  });

/** Leading empty-paragraph whitespace to consume when a row resumes after `offset`. */
export function getRowContinuationSkip(
  info: TableRowBreakInfo,
  rowIndex: number,
  offset: number,
): number {
  const offsets = info.breakOffsets[rowIndex];
  const skips = info.continuationSkips[rowIndex];
  if (!offsets || offsets.length === 0 || !skips) {
    return 0;
  }
  const target = offset - BREAK_OFFSET_EPSILON;
  let lo = 0;
  let hi = offsets.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if ((offsets[mid] ?? 0) < target) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  const candidate = offsets[lo];
  if (
    candidate === undefined ||
    Math.abs(candidate - offset) > BREAK_OFFSET_EPSILON
  ) {
    return 0;
  }
  return skips[lo] ?? 0;
}

/**
 * Given a row and how much of it has already been placed (`fromOffset`), return
 * how many more px can be placed ending on a whole line, without exceeding
 * `maxSlice`. Returns 0 when not even the first line fits.
 */
export function snapRowBreak(
  info: TableRowBreakInfo,
  rowIndex: number,
  fromOffset: number,
  maxSlice: number,
): number {
  return snapToOffsets(info.breakOffsets[rowIndex], fromOffset, maxSlice);
}

/**
 * `snapRowBreak` for a region that starts empty and still cannot hold the next
 * unit: nested rows that stay whole give way so their content stays reachable.
 */
export function snapOversizedRowBreak(
  info: TableRowBreakInfo,
  rowIndex: number,
  fromOffset: number,
  maxSlice: number,
): number {
  return snapToOffsets(
    info.oversizedBreakOffsets[rowIndex],
    fromOffset,
    maxSlice,
  );
}

function snapToOffsets(
  offsets: number[] | undefined,
  fromOffset: number,
  maxSlice: number,
): number {
  if (!offsets || offsets.length === 0) {
    return 0;
  }
  const limit = fromOffset + maxSlice;
  let lo = 0;
  let hi = offsets.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if ((offsets[mid] ?? 0) <= limit) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  const candidate = lo > 0 ? offsets[lo - 1] : undefined;
  return candidate !== undefined && candidate > fromOffset
    ? candidate - fromOffset
    : 0;
}
