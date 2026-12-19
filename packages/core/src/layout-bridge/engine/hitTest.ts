/**
 * Hit Testing Utilities
 *
 * Maps click coordinates to pages, fragments, and document positions.
 * Used by the paged editor to translate user clicks into PM positions.
 */

import { getHeaderRowsHeight } from "../../layout-engine/index";
import {
  measuredLineContentOffset,
  measuredLineRangeHeight,
} from "../../layout-engine/lineFlow";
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
  tableCellShownRowSpan,
} from "../../layout-engine/measure/tableCellGrid";
import {
  tableFragmentMeasure,
  tableFragmentRowClips,
  tablePlacedCellContentBox,
  tableRowsHeight,
} from "../../layout-engine/measure/tableFragmentRows";
import {
  bandFromOrigin,
  intersectBands,
  isTextOutsideBand,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import { resolveTableCellPadding } from "../../layout-engine/types";
import type {
  FlowBlock,
  Fragment,
  Layout,
  Measure,
  Page,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
} from "../../layout-engine/types";
import { indexBlocksById } from "./blockIndex";

// =============================================================================
// TYPES
// =============================================================================

/**
 * A 2D point in page coordinate space.
 */
export type Point = {
  x: number;
  y: number;
};

/**
 * Result of hit-testing to find which page contains a point.
 */
export type PageHit = {
  /** Index of the page (0-based). */
  pageIndex: number;
  /** The page that was hit. */
  page: Page;
  /** Y position relative to the page top. */
  pageY: number;
};

/**
 * Result of hit-testing to find which fragment contains a point.
 */
export type FragmentHit = {
  /** The fragment that was hit. */
  fragment: Fragment;
  /** The corresponding flow block. */
  block: FlowBlock;
  /** The corresponding measurement. */
  measure: Measure;
  /** Page index (0-based). */
  pageIndex: number;
  /** Y position relative to the fragment top. */
  localY: number;
  /** X position relative to the fragment left. */
  localX: number;
};

/**
 * Result of hit-testing a table to find the cell.
 */
export type TableCellHit = {
  /** The table fragment. */
  fragment: TableFragment;
  /** The table block. */
  block: TableBlock;
  /** The table measure. */
  measure: TableMeasure;
  /** Page index (0-based). */
  pageIndex: number;
  /** Row index (0-based). */
  rowIndex: number;
  /** Column index (0-based). */
  colIndex: number;
  /** The paragraph the click lands in: a line of the cell the page shows. */
  paragraph?: TableCellParagraphHit;
  /** X position relative to cell content area. */
  cellLocalX: number;
  /** Width of the cell content area after physical padding. */
  cellContentWidth: number;
  /** Y position relative to cell content area. */
  cellLocalY: number;
};

// =============================================================================
// PAGE HIT TESTING
// =============================================================================

/**
 * Hit-test pages to find which page contains a given Y coordinate.
 *
 * Pages are stacked vertically with optional gaps between them.
 * If the point is in a gap, returns the nearest page.
 *
 * @param layout - The layout containing pages.
 * @param point - The point to test (only Y is used for page lookup).
 * @returns PageHit if a page was found, null otherwise.
 */
export function hitTestPage(layout: Layout, point: Point): PageHit | null {
  if (layout.pages.length === 0) {
    return null;
  }

  const pageGap = layout.pageGap ?? 0;
  let cursorY = 0;

  // Track nearest page for gap hits
  let nearestPageIndex: number | null = null;
  let nearestDistance = Infinity;

  for (let pageIndex = 0; pageIndex < layout.pages.length; pageIndex++) {
    // SAFETY: pageIndex is bounded by layout.pages.length
    const page = layout.pages[pageIndex]!;
    const pageHeight = page.size.h;
    const pageTop = cursorY;
    const pageBottom = pageTop + pageHeight;

    // Check if point is within this page
    if (point.y >= pageTop && point.y < pageBottom) {
      return { pageIndex, page, pageY: point.y - pageTop };
    }

    // Track nearest page by distance to page center
    const pageCenter = pageTop + pageHeight / 2;
    const distance = Math.abs(point.y - pageCenter);
    if (distance < nearestDistance) {
      nearestDistance = distance;
      nearestPageIndex = pageIndex;
    }

    // Move to next page (add gap after)
    cursorY = pageBottom + pageGap;
  }

  // If point is in a gap or outside, return nearest page
  if (nearestPageIndex !== null) {
    // SAFETY: nearestPageIndex was set from a valid loop index
    const page = layout.pages[nearestPageIndex]!;
    const pageTop = getPageTop(layout, nearestPageIndex);
    return {
      pageIndex: nearestPageIndex,
      page,
      pageY: Math.max(0, Math.min(point.y - pageTop, page.size.h)),
    };
  }

  return null;
}

/**
 * Calculate the Y offset of a page from the top of the document.
 */
export function getPageTop(layout: Layout, pageIndex: number): number {
  const pageGap = layout.pageGap ?? 0;
  let y = 0;

  for (let i = 0; i < pageIndex && i < layout.pages.length; i++) {
    // SAFETY: i is bounded by layout.pages.length
    const page = layout.pages[i]!;
    const pageHeight = page.size.h;
    y += pageHeight + pageGap;
  }

  return y;
}

/**
 * Get the page index at a specific Y coordinate.
 * Returns null if the coordinate is outside all pages.
 */
export function getPageIndexAtY(layout: Layout, y: number): number | null {
  const hit = hitTestPage(layout, { x: 0, y });
  return hit?.pageIndex ?? null;
}

// =============================================================================
// FRAGMENT HIT TESTING
// =============================================================================

/**
 * Calculate the actual height of a paragraph fragment from its lines.
 */
function calculateParagraphFragmentHeight(
  fragment: ParagraphFragment,
  measure: ParagraphMeasure,
): number {
  return measuredLineRangeHeight(
    measure.lines,
    fragment.fromLine,
    fragment.toLine,
  );
}

/**
 * Hit-test fragments on a page to find which fragment contains a point.
 *
 * Fragments are checked in visual order (sorted by Y then X).
 * Only considers paragraph and table fragments (not images for now).
 *
 * @param pageHit - The page hit result from hitTestPage.
 * @param blocks - All flow blocks in the document.
 * @param measures - All measurements corresponding to blocks.
 * @param pagePoint - Point in page-relative coordinates.
 * @returns FragmentHit if a fragment was found, null otherwise.
 */
export function hitTestFragment(
  pageHit: PageHit,
  blocks: FlowBlock[],
  measures: Measure[],
  pagePoint: Point,
): FragmentHit | null {
  // Sort fragments by Y, then X for consistent hit testing
  const sortedFragments = [...pageHit.page.fragments].toSorted((a, b) => {
    const dy = a.y - b.y;
    if (Math.abs(dy) > 0.5) {
      return dy;
    }
    return a.x - b.x;
  });

  const blockIndices = indexBlocksById(blocks);
  for (const fragment of sortedFragments) {
    const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
    if (blockIndex === -1) {
      continue;
    }

    const block = blocks[blockIndex];
    const measure = measures[blockIndex];
    if (!block || !measure) {
      continue;
    }

    // Calculate fragment bounds based on type
    let fragmentHeight: number;

    if (fragment.kind === "paragraph") {
      if (block.kind !== "paragraph" || measure.kind !== "paragraph") {
        continue;
      }
      fragmentHeight = calculateParagraphFragmentHeight(fragment, measure);
    } else if (fragment.kind === "table") {
      fragmentHeight = fragment.height;
    } else if (fragment.kind === "image") {
      fragmentHeight = fragment.height;
    } else {
      continue;
    }

    // Check if point is within fragment bounds
    const withinX =
      pagePoint.x >= fragment.x && pagePoint.x <= fragment.x + fragment.width;
    const withinY =
      pagePoint.y >= fragment.y && pagePoint.y <= fragment.y + fragmentHeight;

    if (withinX && withinY) {
      return {
        fragment,
        block,
        measure,
        pageIndex: pageHit.pageIndex,
        localX: pagePoint.x - fragment.x,
        localY: pagePoint.y - fragment.y,
      };
    }
  }

  return null;
}

/**
 * Hit-test to find image fragments (they may overlap other content).
 */
export function hitTestImageFragment(
  pageHit: PageHit,
  blocks: FlowBlock[],
  measures: Measure[],
  pagePoint: Point,
): FragmentHit | null {
  const blockIndices = indexBlocksById(blocks);
  for (const fragment of pageHit.page.fragments) {
    if (fragment.kind !== "image") {
      continue;
    }

    const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
    if (blockIndex === -1) {
      continue;
    }

    const block = blocks[blockIndex];
    const measure = measures[blockIndex];
    if (!block || !measure) {
      continue;
    }

    const withinX =
      pagePoint.x >= fragment.x && pagePoint.x <= fragment.x + fragment.width;
    const withinY =
      pagePoint.y >= fragment.y && pagePoint.y <= fragment.y + fragment.height;

    if (withinX && withinY) {
      return {
        fragment,
        block,
        measure,
        pageIndex: pageHit.pageIndex,
        localX: pagePoint.x - fragment.x,
        localY: pagePoint.y - fragment.y,
      };
    }
  }

  return null;
}

// =============================================================================
// TABLE CELL HIT TESTING
// =============================================================================

export type TableCellParagraphHit = {
  readonly block: ParagraphBlock;
  readonly measure: ParagraphMeasure;
  /** The click's height in the paragraph, inside the line it resolves to. */
  readonly localY: number;
};

type CellParagraphAtOptions = {
  readonly cell: TableCell;
  readonly cellMeasure: PlacedTableCellMeasure;
  readonly contentWidth: number;
  /** What of the content the page shows. */
  readonly shown: VisibleBand;
  /** The click, from the cell's content top. */
  readonly y: number;
};

/**
 * The cell line a click at `y` lands in, laid out as every reader lays the
 * cell out. Only a line the page shows can take it: a click past them goes
 * to the nearest, and a cell showing none here goes to its nearest line.
 */
const cellParagraphAt = ({
  cell,
  cellMeasure,
  contentWidth,
  shown,
  y,
}: CellParagraphAtOptions): TableCellParagraphHit | undefined => {
  type CellLine = {
    readonly block: ParagraphBlock;
    readonly measure: ParagraphMeasure;
    readonly paragraphTop: number;
    readonly top: number;
    readonly bottom: number;
  };
  const lines: CellLine[] = [];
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
      if (
        step.kind === "missing" ||
        step.block.kind !== "paragraph" ||
        step.measure.kind !== "paragraph"
      ) {
        return;
      }
      const { block, measure, placement } = step;
      for (const [index, line] of measure.lines.entries()) {
        const top =
          placement.contentTop +
          measuredLineContentOffset(measure.lines, 0, index);
        lines.push({
          block,
          measure,
          paragraphTop: placement.contentTop,
          top,
          bottom: top + line.lineHeight,
        });
      }
    },
  );
  const shownLines = lines.filter(
    ({ top, bottom }) => !isTextOutsideBand(shown, top, bottom),
  );
  const candidates = shownLines.length > 0 ? shownLines : lines;
  let nearest: CellLine | undefined;
  let nearestDistance = Infinity;
  for (const line of candidates) {
    // Negative inside the line, so the line holding the click always wins.
    const distance =
      y >= line.top && y < line.bottom
        ? -1
        : Math.max(line.top - y, y - line.bottom);
    if (distance < nearestDistance) {
      nearest = line;
      nearestDistance = distance;
    }
  }
  if (nearest === undefined) {
    return undefined;
  }
  const lineY = nearestDistance < 0 ? y : (nearest.top + nearest.bottom) / 2;
  return {
    block: nearest.block,
    measure: nearest.measure,
    localY: lineY - nearest.paragraphTop,
  };
};

/**
 * Hit-test within a table fragment to find the specific cell.
 *
 * @param pageHit - The page hit result.
 * @param blocks - All flow blocks.
 * @param measures - All measurements.
 * @param pagePoint - Point in page-relative coordinates.
 * @returns TableCellHit if a table cell was found, null otherwise.
 */
export function hitTestTableCell(
  pageHit: PageHit,
  blocks: FlowBlock[],
  measures: Measure[],
  pagePoint: Point,
): TableCellHit | null {
  const blockIndices = indexBlocksById(blocks);
  for (const fragment of pageHit.page.fragments) {
    if (fragment.kind !== "table") {
      continue;
    }

    const tableFragment = fragment as TableFragment;

    // Check if point is within table bounds
    const withinX =
      pagePoint.x >= tableFragment.x &&
      pagePoint.x <= tableFragment.x + tableFragment.width;
    const withinY =
      pagePoint.y >= tableFragment.y &&
      pagePoint.y <= tableFragment.y + tableFragment.height;
    if (!withinX || !withinY) {
      continue;
    }

    const blockIndex = blockIndices.get(tableFragment.blockId) ?? -1;
    if (blockIndex === -1) {
      continue;
    }

    const block = blocks[blockIndex];
    const measure = measures[blockIndex];
    if (
      !block ||
      block.kind !== "table" ||
      !measure ||
      measure.kind !== "table"
    ) {
      continue;
    }

    const tableBlock = block;
    const tableMeasure = tableFragmentMeasure({
      fragment: tableFragment,
      block: tableBlock,
      measure,
    });

    // Calculate local position within table
    const localX = pagePoint.x - tableFragment.x;
    const localY = pagePoint.y - tableFragment.y;

    // Account for repeated header rows in continuation fragments
    const headerRowCount = tableFragment.headerRowCount ?? 0;
    const headerHeight =
      headerRowCount > 0 && tableFragment.continuesFromPrev
        ? getHeaderRowsHeight(tableMeasure, headerRowCount)
        : 0;

    // Find row at localY
    let rowY = 0;
    let rowIndex = -1;

    if (tableMeasure.rows.length === 0 || tableBlock.rows.length === 0) {
      continue;
    }

    // If click is within the repeated header area, map to the original header rows
    if (headerHeight > 0 && localY < headerHeight) {
      let hdrY = 0;
      for (let h = 0; h < headerRowCount && h < tableMeasure.rows.length; h++) {
        // SAFETY: h is bounded by tableMeasure.rows.length
        const hdrRowMeasure = tableMeasure.rows[h]!;
        if (localY >= hdrY && localY < hdrY + hdrRowMeasure.height) {
          rowIndex = h;
          break;
        }
        hdrY += hdrRowMeasure.height;
      }
      if (rowIndex === -1) {
        rowIndex = 0;
      }
    } else {
      // Adjust localY to skip past repeated header rows
      const adjustedLocalY =
        localY - headerHeight + (tableFragment.topClip ?? 0);
      for (
        let r = tableFragment.fromRow;
        r < tableFragment.toRow && r < tableMeasure.rows.length;
        r++
      ) {
        // SAFETY: r is bounded by tableMeasure.rows.length
        const rowMeasure = tableMeasure.rows[r]!;
        if (
          adjustedLocalY >= rowY &&
          adjustedLocalY < rowY + rowMeasure.height
        ) {
          rowIndex = r;
          break;
        }
        rowY += rowMeasure.height;
      }
    }

    // If no row found, use last row
    if (rowIndex === -1) {
      rowIndex = Math.min(
        tableFragment.toRow - 1,
        tableMeasure.rows.length - 1,
      );
      if (rowIndex < tableFragment.fromRow) {
        continue;
      }
    }

    const cellGrid = buildTableCellGrid(
      tableBlock.rows,
      tableMeasure.columnWidths.length,
    );
    const cellPlacements = buildTableCellPlacements({
      grid: cellGrid,
      columnWidths: tableMeasure.columnWidths,
      bidi: tableBlock.bidi === true,
      cellSpacing: tableBlock.cellSpacing,
    });
    // The cells this row shows: its own and any merged cell from an earlier
    // row this fragment paints, which owns the click beside it.
    const lowestOriginRow =
      headerHeight > 0 && rowIndex < headerRowCount ? 0 : tableFragment.fromRow;
    let hit: { cell: TableCell; rowIndex: number } | undefined;
    let cellLeft = 0;
    let nearestDistance = Infinity;
    for (const cell of new Set(
      cellGrid.sourceCellsByRow.get(rowIndex)?.values(),
    )) {
      const placement = cellPlacements.get(cell);
      const origin = tableBlock.rows.findIndex(
        (row, r) => r >= lowestOriginRow && row.cells.includes(cell),
      );
      if (!placement || origin < 0 || origin > rowIndex) {
        continue;
      }
      const right = placement.left + placement.width;
      const distance =
        localX >= placement.left && localX < right
          ? -1
          : Math.min(
              Math.abs(localX - placement.left),
              Math.abs(localX - right),
            );
      if (distance < nearestDistance) {
        nearestDistance = distance;
        hit = { cell, rowIndex: origin };
        cellLeft = placement.left;
      }
      if (distance < 0) {
        break;
      }
    }

    if (!hit) {
      continue;
    }
    rowIndex = hit.rowIndex;
    const cell = hit.cell;
    const colIndex = tableBlock.rows[rowIndex]?.cells.indexOf(cell) ?? -1;
    const cellMeasure = tableMeasure.rows[rowIndex]?.cells[colIndex];
    if (!cellMeasure) {
      continue;
    }

    // The found row's top: within the repeated headers, or below them from fromRow.
    const isClickOnHeader = headerHeight > 0 && rowIndex < headerRowCount;
    const rowTop = isClickOnHeader
      ? tableRowsHeight(tableMeasure, 0, rowIndex)
      : headerHeight +
        tableRowsHeight(tableMeasure, tableFragment.fromRow, rowIndex);

    // `cellLeft` is the physical cell start, including any grid-before width.
    // Expose content-relative geometry so click mapping uses the same box as
    // measurement and painting.
    const { left: padLeft } = resolveTableCellPadding(cell);
    const cellLocalX = localX - cellLeft - padLeft;
    const cellContentWidth = getTableCellContentWidth(cell, cellMeasure);
    const clipOffset = isClickOnHeader ? 0 : (tableFragment.topClip ?? 0);
    // A repeated header shows its cells only down to its own last row.
    const rowSpan = tableCellShownRowSpan({
      cell,
      rowIndex,
      lastRow: isClickOnHeader
        ? headerRowCount - 1
        : tableBlock.rows.length - 1,
    });
    const cellSpacing = getTableCellSpacingInsetsY(
      tableBlock.cellSpacing,
      rowIndex,
      rowSpan,
      tableBlock.rows.length,
    );
    const slotHeight = tableRowsHeight(
      tableMeasure,
      rowIndex,
      rowIndex + rowSpan,
    );
    const { contentTop, clip } = tablePlacedCellContentBox({
      measure: tableMeasure,
      grid: cellGrid,
      cell,
      rowIndex,
      measuredHeight: cellMeasure.height,
      boxHeight: Math.max(0, slotHeight - cellSpacing.top - cellSpacing.bottom),
      bordersSeparated: (tableBlock.cellSpacing ?? 0) > 0,
    });
    const cellLocalY =
      localY - rowTop + clipOffset - cellSpacing.top - contentTop;
    // What of the cell's content this page shows: its box, which an exact
    // row height can cut, and the page's slice of a cut row or cell.
    const rowClip = isClickOnHeader
      ? undefined
      : tableFragmentRowClips(tableFragment, tableMeasure)?.[
          rowIndex - tableFragment.fromRow
        ];
    const cellClip = rowClip?.cells?.[colIndex] ?? rowClip;
    const box = bandFromOrigin(clip, contentTop);
    const paragraph = cellParagraphAt({
      cell,
      cellMeasure,
      contentWidth: cellContentWidth,
      shown:
        cellClip === undefined
          ? box
          : intersectBands(
              bandFromOrigin(cellClip, cellSpacing.top + contentTop),
              box,
            ),
      y: Math.max(0, cellLocalY),
    });

    return {
      fragment: tableFragment,
      block: tableBlock,
      measure: tableMeasure,
      pageIndex: pageHit.pageIndex,
      rowIndex,
      colIndex,
      ...(paragraph !== undefined ? { paragraph } : {}),
      cellLocalX: Math.max(0, cellLocalX),
      cellContentWidth,
      cellLocalY: Math.max(0, cellLocalY),
    };
  }

  return null;
}

// =============================================================================
// COMBINED HIT TESTING
// =============================================================================

/**
 * Combined result of all hit testing.
 */
export type HitTestResult = {
  /** Page that was hit. */
  pageHit: PageHit | null;
  /** Fragment that was hit (if any). */
  fragmentHit: FragmentHit | null;
  /** Table cell that was hit (if fragment is a table). */
  tableCellHit: TableCellHit | null;
};

/**
 * Perform complete hit testing from document coordinates to the most specific element.
 *
 * @param layout - The layout containing pages.
 * @param blocks - All flow blocks.
 * @param measures - All measurements.
 * @param point - Point in document coordinates (Y is cumulative from document top).
 * @returns Complete hit test result.
 */
export function hitTest(
  layout: Layout,
  blocks: FlowBlock[],
  measures: Measure[],
  point: Point,
): HitTestResult {
  const result: HitTestResult = {
    pageHit: null,
    fragmentHit: null,
    tableCellHit: null,
  };

  // First, find the page
  result.pageHit = hitTestPage(layout, point);
  if (!result.pageHit) {
    return result;
  }

  // Convert to page-relative coordinates
  const pageTop = getPageTop(layout, result.pageHit.pageIndex);
  const pagePoint: Point = {
    x: point.x,
    y: point.y - pageTop,
  };

  // Find the fragment
  result.fragmentHit = hitTestFragment(
    result.pageHit,
    blocks,
    measures,
    pagePoint,
  );

  // If fragment is a table, find the cell
  if (result.fragmentHit?.fragment.kind === "table") {
    result.tableCellHit = hitTestTableCell(
      result.pageHit,
      blocks,
      measures,
      pagePoint,
    );
  }

  return result;
}

// =============================================================================
// UTILITY FUNCTIONS
// =============================================================================

/**
 * Get the total document height (all pages + gaps).
 */
export function getTotalDocumentHeight(layout: Layout): number {
  if (layout.pages.length === 0) {
    return 0;
  }

  const pageGap = layout.pageGap ?? 0;
  let height = 0;

  for (let i = 0; i < layout.pages.length; i++) {
    // SAFETY: i is bounded by layout.pages.length
    const page = layout.pages[i]!;
    height += page.size.h;
    if (i < layout.pages.length - 1) {
      height += pageGap;
    }
  }

  return height;
}

/**
 * Get Y coordinate to scroll to for a specific page.
 */
export function getScrollYForPage(layout: Layout, pageIndex: number): number {
  return getPageTop(layout, pageIndex);
}

/**
 * Get page bounds (top and bottom Y coordinates).
 */
export function getPageBounds(
  layout: Layout,
  pageIndex: number,
): { top: number; bottom: number } | null {
  if (pageIndex < 0 || pageIndex >= layout.pages.length) {
    return null;
  }

  const top = getPageTop(layout, pageIndex);
  // SAFETY: bounds check above ensures pageIndex is valid
  const page = layout.pages[pageIndex]!;
  const height = page.size.h;

  return {
    top,
    bottom: top + height,
  };
}

/**
 * Check if a point is within the content area of a page (inside margins).
 */
export function isPointInContentArea(
  _layout: Layout,
  pageHit: PageHit,
  pagePoint: Point,
): boolean {
  const page = pageHit.page;
  const margins = page.margins;

  const contentLeft = margins.left;
  const contentRight = page.size.w - margins.right;
  const contentTop = margins.top;
  const contentBottom = page.size.h - margins.bottom;

  return (
    pagePoint.x >= contentLeft &&
    pagePoint.x <= contentRight &&
    pagePoint.y >= contentTop &&
    pagePoint.y <= contentBottom
  );
}

/**
 * Find the nearest fragment to a point on a page.
 * Useful when the click is in whitespace.
 */
export function findNearestFragment(
  pageHit: PageHit,
  blocks: FlowBlock[],
  measures: Measure[],
  pagePoint: Point,
): FragmentHit | null {
  let nearestHit: FragmentHit | null = null;
  let nearestDistance = Infinity;

  const blockIndices = indexBlocksById(blocks);
  for (const fragment of pageHit.page.fragments) {
    const blockIndex = blockIndices.get(fragment.blockId) ?? -1;
    if (blockIndex === -1) {
      continue;
    }

    const block = blocks[blockIndex];
    const measure = measures[blockIndex];
    if (!block || !measure) {
      continue;
    }

    // Calculate fragment height
    let height: number;
    if (fragment.kind === "paragraph" && measure.kind === "paragraph") {
      height = calculateParagraphFragmentHeight(fragment, measure);
    } else if (fragment.kind === "table" || fragment.kind === "image") {
      height = fragment.height;
    } else {
      continue;
    }

    // Calculate distance to fragment center
    const centerX = fragment.x + fragment.width / 2;
    const centerY = fragment.y + height / 2;
    const distance = Math.hypot(pagePoint.x - centerX, pagePoint.y - centerY);

    if (distance < nearestDistance) {
      nearestDistance = distance;
      nearestHit = {
        fragment,
        block,
        measure,
        pageIndex: pageHit.pageIndex,
        localX: Math.max(0, Math.min(pagePoint.x - fragment.x, fragment.width)),
        localY: Math.max(0, Math.min(pagePoint.y - fragment.y, height)),
      };
    }
  }

  return nearestHit;
}
