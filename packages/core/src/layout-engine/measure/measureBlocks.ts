import { readTableWidthKind } from "../../types/tableWidthKind";
import { minOf } from "../../utils/extremes";
import { twipsToPixels } from "../../utils/units";
import { hasPageBreakBefore } from "../keep-together";
import {
  type MeasureOutcome,
  recordMeasureBlockError,
  recordMeasureOutcome,
} from "../layoutInstrumentation";
import { getParagraphFrame, isParagraphFrameTextBox } from "../paragraphFrame";
import {
  getParagraphSpacingBefore,
  isAtFollowingColumnStart,
  resolveFloatingTableAnchorContextualSpacing,
  resolveTableSpacing,
} from "../paragraphSpacing";
import { sectionStartAdvanceOf } from "../section-breaks";
import type { SectionStartAdvance } from "../section-breaks";
import {
  bandFragmentX,
  bandTopContentY,
  isPageFrameRelativeAnchor,
} from "../textBoxFlow";
import { getTextBoxGroupId } from "../textBoxGroup";
import {
  DEFAULT_TEXTBOX_MARGINS,
  floatingTextBoxReservesBand,
  floatingTextBoxWrapsText,
  resolveTableCellPadding,
  resolveTableWidthPx,
} from "../types";
import type {
  FlowBlock,
  ImageBlock,
  ImageRun,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableMeasure,
  TableRowMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../types";
import { getCachedParagraphMeasure, setCachedParagraphMeasure } from "./cache";
import {
  type FacingTableOffsets,
  isTextAnchoredTable,
  resolveFloatingTablePageX,
  resolveFloatingTableY,
} from "./floatingTablePosition";
import { getFloatingAvailableWidth } from "./floatingZones";
import { getHyphenationDictionaryMisses } from "./hyphenationDictionaries";
import { getListMarkerInlineWidth } from "./listMarkerWidth";
import {
  findClearLineY,
  measureParagraph,
  MIN_WRAP_SEGMENT_WIDTH,
} from "./measureParagraph";
import type { FloatingImageZone } from "./measureParagraph";
import {
  isPageAnchoredTable,
  recordAssumedTableAnchorPageY,
  type TableAnchorPageYs,
} from "./pageAnchoredTable";
import { getParagraphLineGeometry } from "./paragraphMeasureShared";
import type { RaisedTableWrapInputs } from "./raisedTableWrap";
import {
  buildTableCellFloatingZones,
  getTableCellFloatingImages,
} from "./tableCellFloating";
import {
  createTableCellFlowState,
  finishTableCellFlow,
  placeTableCellBlock,
} from "./tableCellFlow";
import {
  buildTableCellGrid,
  getExactTableRowBottomMargins,
  getFirstAvailableColumn,
  getTableCellBorderInsets,
  getTableCellSpacingInsetsX,
  getTableCellSpacingInsetsY,
  getTableGridColumnCount,
} from "./tableCellGrid";
import { resolveTableInlineAvailableWidth } from "./tableInlinePlacement";
import { recordTableMeasure, takenTableMeasure } from "./tableMeasureMemo";
import {
  expandAutoFitColumns,
  type MeasureCellContentWidthOptions,
  tableCellKeepsNoWrap,
} from "./tableNoWrapWidths";
import { readTextBoxAnchorBlockId } from "./textBoxAnchor";
import {
  markTextBoxClearancePageStart,
  recordTextBoxClearance,
  type TextBoxClearancePageStarts,
} from "./textBoxClearancePages";
import { layoutTextBoxContent } from "./textBoxParagraphLayout";

/**
 * Pseudo-infinite measurement width (px) used for `w:noWrap` table cells so
 * the paragraph line breaker never inserts a soft break. Large enough to
 * exceed any realistic single Word line; small enough to stay well clear of
 * floating-point precision concerns when summed downstream.
 */
const NO_WRAP_MEASURE_WIDTH = 1_000_000;

export type MeasureBlocksOptions = {
  /** Header/footer tabs may be authored in the page margin, beyond body width. */
  allowEndTabOverflow?: boolean;
  // Paragraph-local exclusions found from a provisional page layout.
  raisedTableWrap?: RaisedTableWrapInputs;
  facingTableOffsets?: FacingTableOffsets;
  /** Where a provisional layout anchored each table held to its page. */
  tableAnchorPageYs?: TableAnchorPageYs;
  textBoxClearancePageStarts?: TextBoxClearancePageStarts;
};

/**
 * Check if an image run is a *text-wrapping* floating image — it
 * occupies an exclusion zone the body text should flow around.
 *
 * `wrapType: "behind"` and `wrapType: "inFront"` are anchored
 * (out-of-flow) but Word's wrapNone semantics put them behind /
 * over the text without shrinking the body. They render as
 * `displayMode: "float"` in the prose model so the painter knows
 * they're out of normal flow, but `extractFloatingZones` must skip
 * them — including them here would make the line breaker wrap text
 * around a background letterhead or a foreground overlay (Codex
 * PR #258 review).
 */
function isSideWrappingImageRun(run: ImageRun): boolean {
  const wrapType = run.wrapType;
  const displayMode = run.displayMode;

  // wrapNone (behind / inFront): never an exclusion zone, regardless
  // of displayMode.
  if (wrapType === "behind" || wrapType === "inFront") {
    return false;
  }

  // Floating images have specific wrap types that allow text to flow around them
  if (wrapType && ["square", "tight", "through"].includes(wrapType)) {
    return true;
  }

  // Or explicit float display mode (only when no wrapNone semantics —
  // already filtered above).
  if (displayMode === "float") {
    return true;
  }

  return false;
}

/**
 * EMU to pixels conversion
 */
function emuToPixels(emu: number | undefined): number {
  if (emu === undefined) {
    return 0;
  }
  return Math.round((emu * 96) / 914_400);
}

/**
 * Re-measure a cell's paragraphs against the wrap exclusions of the pictures
 * anchored in it, so lines a picture displaces (beside it, or below it when it
 * leaves no room) count toward the cell height. Mirrors the painter's
 * per-paragraph re-measure so both agree on where each line sits.
 */
function wrapTableCellParagraphsAroundFloats(
  cell: TableCell,
  cellMeasure: TableCellMeasure,
  contentWidth: number,
  fieldValues: ReadonlyMap<number, string> | undefined,
): void {
  const zones = buildTableCellFloatingZones(
    getTableCellFloatingImages(cell, cellMeasure, contentWidth),
    contentWidth,
  );
  if (zones.length === 0) {
    return;
  }
  const flowState = createTableCellFlowState();
  for (let blockIdx = 0; blockIdx < cell.blocks.length; blockIdx++) {
    const block = cell.blocks[blockIdx];
    let blockMeasure = cellMeasure.blocks[blockIdx];
    if (!block || !blockMeasure) {
      continue;
    }
    if (block.kind === "paragraph") {
      const preview = placeTableCellBlock(
        { ...flowState },
        block,
        blockMeasure,
      );
      blockMeasure = measureBlock(
        block,
        contentWidth,
        zones,
        preview.contentTop,
        fieldValues,
      );
      cellMeasure.blocks[blockIdx] = blockMeasure;
    }
    placeTableCellBlock(flowState, block, blockMeasure);
  }
}

type MeasureTableCellContentWidthOptions = MeasureCellContentWidthOptions & {
  fieldValues: ReadonlyMap<number, string> | undefined;
};

const measureTableCellContentWidth = ({
  cell,
  currentContentWidth,
  fieldValues,
  mode,
}: MeasureTableCellContentWidthOptions): number => {
  let contentWidth = 0;
  for (const block of cell.blocks) {
    // Keep room for fixed grids. Other nested tables and artwork are laid
    // out with the cell's final width.
    if (
      mode === "minimum-content" &&
      block.kind !== "paragraph" &&
      (block.kind !== "table" || block.layout !== "fixed")
    ) {
      continue;
    }
    const measure =
      mode === "minimum-content" && block.kind === "paragraph"
        ? measureParagraph(block, 1, {
            widthMode: mode,
            ...(fieldValues === undefined ? {} : { fieldValues }),
          })
        : measureBlock(
            block,
            block.kind === "paragraph"
              ? NO_WRAP_MEASURE_WIDTH
              : currentContentWidth,
            undefined,
            undefined,
            fieldValues,
          );
    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      const indent = block.attrs?.indent;
      const markerWidth = getListMarkerInlineWidth(block);
      for (const [index, line] of measure.lines.entries()) {
        const firstLineOffset =
          index === 0
            ? (indent?.firstLine ?? 0) - (indent?.hanging ?? 0) + markerWidth
            : 0;
        const start = (indent?.left ?? 0) + firstLineOffset;
        const end = start + line.width + (indent?.right ?? 0);
        contentWidth = Math.max(
          contentWidth,
          Math.max(0, end) - Math.min(0, start),
        );
      }
    } else if (measure.kind === "table") {
      contentWidth = Math.max(contentWidth, measure.totalWidth);
    } else if (measure.kind === "image" || measure.kind === "textBox") {
      contentWidth = Math.max(contentWidth, measure.width);
    }
  }
  return contentWidth;
};

const FIXED_TABLE_WIDTH_TOLERANCE_PX = twipsToPixels(1) + 1e-9;

type ResolveFixedTableColumnWidthsOptions = {
  table: TableBlock;
  columnWidths: readonly number[];
  explicitWidthPx: number;
};

const resolveFixedTableColumnWidths = ({
  table,
  columnWidths,
  explicitWidthPx,
}: ResolveFixedTableColumnWidthsOptions): number[] | undefined => {
  const row = table.rows.at(0);
  if (
    table.layout !== "fixed" ||
    !row ||
    row.hidden ||
    row.gridBefore ||
    row.gridAfter
  ) {
    return undefined;
  }

  // Only a complete row that agrees with the table width can supersede
  // the imported grid. A merged cell specifies the sum, not its partition.
  const widths: number[] = [];
  let total = 0;
  for (const cell of row.cells) {
    const preferred = cell.preferredWidth;
    if (!preferred || readTableWidthKind(preferred.type) !== "twips") {
      return undefined;
    }
    const width = resolveTableWidthPx(preferred.value, preferred.type, 0);
    if (width === undefined || !Number.isFinite(width)) return undefined;

    const span = cell.colSpan ?? 1;
    const end = widths.length + span;
    if (!Number.isInteger(span) || span < 1 || end > columnWidths.length) {
      return undefined;
    }
    if (span === 1) {
      widths.push(width);
    } else {
      const group = columnWidths.slice(widths.length, end);
      if (group.some((w) => !Number.isFinite(w) || w <= 0)) return undefined;
      const groupWidth = group.reduce((sum, w) => sum + w, 0);
      for (const w of group) widths.push((w / groupWidth) * width);
    }
    total += width;
  }

  if (
    widths.length !== columnWidths.length ||
    Math.abs(total - explicitWidthPx) > FIXED_TABLE_WIDTH_TOLERANCE_PX
  ) {
    return undefined;
  }
  return total === explicitWidthPx
    ? widths
    : widths.map((w) => w * (explicitWidthPx / total));
};

export function measureTableBlock(
  tableBlock: TableBlock,
  contentWidth: number,
  fieldValues?: ReadonlyMap<number, string>,
): TableMeasure {
  // columnWidths are already in pixels (converted in toFlowBlocks)
  let columnWidths = tableBlock.columnWidths ?? [];
  const explicitWidthPx = resolveTableWidthPx(
    tableBlock.width,
    tableBlock.widthType,
    contentWidth,
  );

  const availableWidth =
    tableBlock.layout === "fixed"
      ? contentWidth
      : resolveTableInlineAvailableWidth(tableBlock, contentWidth);
  if (columnWidths.length === 0 && tableBlock.rows.length > 0) {
    const colCount = getTableGridColumnCount(tableBlock);
    const totalWidth = explicitWidthPx ?? availableWidth;
    const equalWidth = totalWidth / Math.max(1, colCount);
    columnWidths = Array.from({ length: colCount }, () => equalWidth);
  } else if (columnWidths.length > 0 && explicitWidthPx) {
    const totalWidth = columnWidths.reduce((sum, w) => sum + w, 0);
    // `w:tblW` is a preferred width under autofit. When the imported grid is
    // already wider, Word preserves that grid instead of scaling it down.
    const preserveExpandedGrid =
      tableBlock.layout !== "fixed" &&
      (tableBlock.widthType === undefined || tableBlock.widthType === "dxa") &&
      totalWidth - explicitWidthPx > 1;
    if (
      !preserveExpandedGrid &&
      totalWidth > 0 &&
      Math.abs(totalWidth - explicitWidthPx) > 1
    ) {
      const scale = explicitWidthPx / totalWidth;
      columnWidths =
        resolveFixedTableColumnWidths({
          table: tableBlock,
          columnWidths,
          explicitWidthPx,
        }) ?? columnWidths.map((w) => w * scale);
    }
  }

  const cellGrid = buildTableCellGrid(tableBlock.rows, columnWidths.length);
  const fit = expandAutoFitColumns({
    availableWidth,
    table: tableBlock,
    grid: cellGrid,
    columnWidths,
    measureContentWidth: (options) =>
      measureTableCellContentWidth({ ...options, fieldValues }),
  });
  columnWidths = fit.widths;
  // Cell content is laid out with the effective spacing of each paragraph
  // (contextual spacing, §17.3.1.9, and automatic list spacing suppress the
  // space between neighbours). The cell height must stack the same spacing,
  // or suppressed space still grows the row below the painted content.
  const spacingRows = resolveTableSpacing(tableBlock, { grid: cellGrid }).rows;
  const cellSpacing = tableBlock.cellSpacing;
  const bordersSeparated = (cellSpacing ?? 0) > 0;
  const rowCount = tableBlock.rows.length;

  // Calculate cell widths based on colSpan and columnWidths,
  // skipping columns occupied by spanning cells from previous rows.
  const rows: TableRowMeasure[] = tableBlock.rows.map((row, rowIdx) => {
    let columnIndex = getFirstAvailableColumn(
      cellGrid,
      rowIdx,
      row.gridBefore ?? 0,
    );

    return {
      cells: row.cells.map((cell, cellIdx) => {
        const colSpan = cell.colSpan ?? 1;
        // Calculate cell width as sum of spanned columns
        let cellWidth = 0;
        for (
          let c = 0;
          c < colSpan && columnIndex + c < columnWidths.length;
          c++
        ) {
          cellWidth += columnWidths[columnIndex + c] ?? 0;
        }
        // Fallback to cell.width or default if columnWidths not available
        if (cellWidth === 0) {
          cellWidth = cell.width ?? 100;
        }
        const spacingInsets = getTableCellSpacingInsetsX(
          cellSpacing,
          columnIndex,
          colSpan,
          columnWidths.length,
        );
        cellWidth = Math.max(
          0,
          cellWidth - spacingInsets.start - spacingInsets.end,
        );
        columnIndex = getFirstAvailableColumn(
          cellGrid,
          rowIdx,
          columnIndex + colSpan,
        );

        const { left: padLeft, right: padRight } =
          resolveTableCellPadding(cell);
        const cellContentWidth = Math.max(1, cellWidth - padLeft - padRight);
        const keepSingleLine = tableCellKeepsNoWrap(tableBlock, cell);
        const spacingBlocks = spacingRows[rowIdx]?.cells[cellIdx]?.blocks;
        const cellMeasure: TableCellMeasure = {
          // A nested table measures as its place in the cell resolves it: its
          // first row opens after a row end mark (§17.3.1.9).
          blocks: cell.blocks.map((cellBlock, blockIdx) => {
            const block =
              cellBlock.kind === "table"
                ? (spacingBlocks?.[blockIdx] ?? cellBlock)
                : cellBlock;
            // The normal paragraph cache assumes a tolerant line edge.
            // A column fitted below its unwrapped width must actually wrap.
            if (
              fit.mode === "intrinsic" &&
              !keepSingleLine &&
              block.kind === "paragraph"
            ) {
              return measureParagraph(block, cellContentWidth, {
                widthMode: "intrinsic-cell",
                ...(fieldValues === undefined ? {} : { fieldValues }),
              });
            }
            return measureBlock(
              block,
              keepSingleLine && block.kind === "paragraph"
                ? NO_WRAP_MEASURE_WIDTH
                : cellContentWidth,
              undefined,
              undefined,
              fieldValues,
            );
          }),
          width: cellWidth,
          height: 0, // Calculated below
        };
        if (!keepSingleLine) {
          wrapTableCellParagraphsAroundFloats(
            spacingRows[rowIdx]?.cells[cellIdx] ?? cell,
            cellMeasure,
            cellContentWidth,
            fieldValues,
          );
        }
        if (cell.colSpan !== undefined) {
          cellMeasure.colSpan = cell.colSpan;
        }
        if (cell.rowSpan !== undefined) {
          cellMeasure.rowSpan = cell.rowSpan;
        }
        return cellMeasure;
      }),
      height: 0,
    };
  });

  const exactHeight = (row: TableBlock["rows"][number] | undefined) =>
    row?.heightRule === "exact" && row.height ? row.height : undefined;
  const cellSpan = (span: number | undefined) => Math.trunc(span ?? 1);
  const exactRowBottomMargins = getExactTableRowBottomMargins(tableBlock.rows);
  // Calculate cell heights, respecting explicit row height rules
  for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
    const row = rows[rowIdx]!; // SAFETY: rowIdx < rows.length
    const sourceRow = tableBlock.rows[rowIdx];
    if (sourceRow?.hidden) {
      row.height = 0;
      row.cells = sourceRow.cells.map(() => ({
        blocks: [],
        width: 0,
        height: 0,
      }));
      continue;
    }
    const sourceRowCells = spacingRows[rowIdx]?.cells;
    // Take the max over per-cell totals (content + padding + vertical borders),
    // not the sum of an independent content-max and border-max: those two maxes
    // can come from different cells, which over-allocates the row when the
    // tallest-content cell is not also the tallest-border cell. `cell.height`
    // stays content + padding (the painter lays cell content out within it); the
    // border only contributes to the row total here.
    let maxCellHeightWithBorders = 0;
    let maxCellInsets = 0;
    for (let cellIdx = 0; cellIdx < row.cells.length; cellIdx++) {
      const cell = row.cells[cellIdx]!; // SAFETY: cellIdx < row.cells.length
      const sourceCell = sourceRowCells?.[cellIdx];
      cell.height = 0;
      const flowState = createTableCellFlowState();
      for (let blockIdx = 0; blockIdx < cell.blocks.length; blockIdx++) {
        const sourceBlock = sourceCell?.blocks[blockIdx];
        const blockMeasure = cell.blocks[blockIdx];
        if (!sourceBlock || !blockMeasure) {
          continue;
        }
        placeTableCellBlock(flowState, sourceBlock, blockMeasure);
      }
      cell.height = finishTableCellFlow(flowState);
      const { top: padTop, bottom: padBottom } =
        resolveTableCellPadding(sourceCell);
      cell.height += padTop + padBottom;
      if (cellSpan(sourceCell?.rowSpan) > 1) {
        continue;
      }
      const insets = getTableCellBorderInsets({
        grid: cellGrid,
        cell: sourceCell,
        rowIndex: rowIdx,
        bordersSeparated,
      });
      const borderHeight = insets.top + insets.bottom;
      maxCellHeightWithBorders = Math.max(
        maxCellHeightWithBorders,
        cell.height + borderHeight,
      );
      maxCellInsets = Math.max(
        maxCellInsets,
        padTop + padBottom + borderHeight,
      );
    }

    // Apply heightRule from the source row
    const explicitHeight = sourceRow?.height;
    const fixedHeight = exactHeight(sourceRow);

    // Cell spacing sits outside the cell boxes, so it adds to the row's pitch.
    // An exact height is the one exception: it already spends one spacing
    // unit, leaving the cell box that much shorter than the stated height.
    const spacing = getTableCellSpacingInsetsY(
      cellSpacing,
      rowIdx,
      1,
      rowCount,
    );
    const spacingHeight = spacing.top + spacing.bottom;
    if (fixedHeight !== undefined) {
      const exactBoxHeight = bordersSeparated
        ? Math.max(0, fixedHeight - (cellSpacing ?? 0))
        : fixedHeight;
      row.height =
        exactBoxHeight + (exactRowBottomMargins[rowIdx] ?? 0) + spacingHeight;
    } else if (explicitHeight) {
      // Compatibility layouts treat both 'atLeast' and auto-with-val as a
      // content floor; cell padding and horizontal borders remain outside it.
      const minimumHeight = explicitHeight + maxCellInsets;
      row.height =
        Math.max(maxCellHeightWithBorders, minimumHeight) + spacingHeight;
      if (explicitHeight > 0 && minimumHeight > maxCellHeightWithBorders) {
        row.heightSource = "minimum";
      }
    } else {
      // No explicit height — use content height directly.
      row.height = maxCellHeightWithBorders + spacingHeight;
    }
  }

  // A vertically merged cell occupies the combined height of all rows it
  // spans. Its content must constrain that combined area, not inflate the
  // first row independently. Resolve constraints by increasing last expandable
  // row so earlier shorter merges grow their closing row before longer
  // overlapping merges measure the combined height.
  type MergedCellHeightConstraint = {
    spanStart: number;
    spanEnd: number;
    requiredHeight: number;
  };
  let constraintsByTargetRow:
    (MergedCellHeightConstraint[] | undefined)[] | undefined;
  let lastExpandableRow: number[] | undefined;

  for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
    const sourceRow = tableBlock.rows[rowIdx];
    const measuredRow = rows[rowIdx];
    if (!sourceRow || !measuredRow || sourceRow.hidden) {
      continue;
    }
    for (let cellIdx = 0; cellIdx < sourceRow.cells.length; cellIdx++) {
      const sourceCell = sourceRow.cells[cellIdx];
      const measuredCell = measuredRow.cells[cellIdx];
      const rowSpan = cellSpan(sourceCell?.rowSpan);
      if (!sourceCell || !measuredCell || !(rowSpan > 1)) {
        continue;
      }
      if (!lastExpandableRow) {
        let lastExpandable = -1;
        lastExpandableRow = tableBlock.rows.map((row, idx) => {
          if (!row.hidden && exactHeight(row) === undefined) {
            lastExpandable = idx;
          }
          return lastExpandable;
        });
      }
      const spanEnd = Math.min(rows.length, rowIdx + rowSpan);
      const targetRowIdx = lastExpandableRow[spanEnd - 1] ?? -1;
      if (targetRowIdx < rowIdx) {
        continue;
      }
      const spanSpacing = getTableCellSpacingInsetsY(
        cellSpacing,
        rowIdx,
        rowSpan,
        rowCount,
      );
      const insets = getTableCellBorderInsets({
        grid: cellGrid,
        cell: sourceCell,
        rowIndex: rowIdx,
        bordersSeparated,
      });
      const requiredHeight =
        measuredCell.height +
        insets.top +
        insets.bottom +
        spanSpacing.top +
        spanSpacing.bottom;
      constraintsByTargetRow ??= rows.map(() => undefined);
      const bucket = constraintsByTargetRow[targetRowIdx];
      const constraint = {
        spanStart: rowIdx,
        spanEnd,
        requiredHeight,
      };
      if (bucket) {
        bucket.push(constraint);
      } else {
        constraintsByTargetRow[targetRowIdx] = [constraint];
      }
    }
  }

  if (constraintsByTargetRow) {
    const basePrefix = [0];
    for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
      basePrefix.push((basePrefix[rowIdx] ?? 0) + (rows[rowIdx]?.height ?? 0));
    }
    const finalPrefix = [0];
    for (let targetRowIdx = 0; targetRowIdx < rows.length; targetRowIdx++) {
      const targetRow = rows[targetRowIdx];
      const bucket = constraintsByTargetRow[targetRowIdx];
      if (targetRow && bucket) {
        let maxDeficit = 0;
        const prefixBeforeTarget = finalPrefix[targetRowIdx] ?? 0;
        const baseAtTarget = basePrefix[targetRowIdx] ?? 0;
        for (const constraint of bucket) {
          const combinedHeight =
            prefixBeforeTarget -
            (finalPrefix[constraint.spanStart] ?? 0) +
            ((basePrefix[constraint.spanEnd] ?? 0) - baseAtTarget);
          const deficit = constraint.requiredHeight - combinedHeight;
          if (deficit > maxDeficit) {
            maxDeficit = deficit;
          }
        }
        if (maxDeficit > 0) {
          targetRow.height += maxDeficit;
        }
      }
      finalPrefix.push(
        (finalPrefix[targetRowIdx] ?? 0) + (targetRow?.height ?? 0),
      );
    }
  }

  const totalHeight = rows.reduce((h, r) => h + r.height, 0);
  const totalWidth =
    columnWidths.reduce((w, cw) => w + cw, 0) ||
    explicitWidthPx ||
    contentWidth;

  return {
    kind: "table",
    rows,
    columnWidths,
    totalWidth,
    totalHeight,
  };
}

/**
 * Extract floating image exclusion zones from all blocks.
 * Called before measurement to determine line width reductions.
 *
 * For images with vertical align="top" relative to margin, they're at Y=0.
 * The exclusion zones define the areas where text lines need reduced widths.
 */
/**
 * Extended floating zone info that includes anchor block index
 */
type FloatingZoneWithAnchor = {
  /** Block index where this floating image is anchored */
  anchorBlockIndex: number;
  /** If true, zone is positioned relative to margin/page and applies to all blocks */
  isMarginRelative?: boolean;
  paragraphTextBoxId?: FlowBlock["id"];
} & FloatingImageZone;

type FloatingTablePageRectTemplateWithAnchor = {
  anchorBlockIndex: number;
  /** Horizontal exclusion bounds in physical-page coordinates. */
  pageLeft: number;
  pageRight: number;
  vertical: ReturnType<typeof resolveFloatingTableY>;
  tableHeight: number;
  distTop: number;
  distBottom: number;
};

type FloatingTablePageRect = {
  pageLeft: number;
  pageRight: number;
  pageTop: number;
  pageBottom: number;
};

type ExtractedFloatingZone =
  | { type: "contentZone"; zone: FloatingZoneWithAnchor }
  | { type: "tablePageRect"; rect: FloatingTablePageRectTemplateWithAnchor };

function perBlockNumberValue(
  value: number | number[],
  blockIndex: number,
  fallback: number,
): number {
  if (Array.isArray(value)) {
    return value[blockIndex] ?? fallback;
  }
  return value;
}

type TextBoxWrapSideOptions = {
  box: TextBoxBlock;
  contentX: number;
  boxWidth: number;
  contentWidth: number;
};

function textBoxWrapSide({
  box,
  contentX,
  boxWidth,
  contentWidth,
}: TextBoxWrapSideOptions): "left" | "right" {
  if (box.wrapText === "left") {
    return "left";
  }
  if (box.wrapText === "right") {
    return "right";
  }

  const leftSpace = contentX;
  const rightSpace = contentWidth - contentX - boxWidth;
  if (box.wrapText === "largest") {
    return leftSpace >= rightSpace ? "left" : "right";
  }
  return contentX + boxWidth / 2 < contentWidth / 2 ? "right" : "left";
}

// Page geometry the band extraction needs to resolve page/margin-pinned
// topAndBottom anchors (bottom-strip frames, centered/bottom align). Per-block
// because sections can vary page size and margins. eigenpal #694.
type PhysicalBandPageGeometry = {
  pageWidth: number | number[];
  pageHeight: number | number[];
  marginTop: number | number[];
  marginLeft: number | number[];
  marginRight: number | number[];
  marginBottom: number | number[];
};

type BandPageGeometry = {
  pageWidth?: number | number[];
  pageHeight: number | number[];
  marginLeft?: number | number[];
  marginRight?: number | number[];
  marginBottom: number | number[];
  /** Absolute page X of each block's active column origin. */
  contentLeft?: number | number[];
  physicalPage?: PhysicalBandPageGeometry;
  /** Authored flow-column index occupied by each block. */
  columnIndex?: number | number[];
  /** Authored flow-column count for each block's section. */
  columnCount?: number | number[];
  /** Resolved paginator transition at each section-break block. */
  sectionAdvances?: readonly (SectionStartAdvance | undefined)[];
  facingTableOffsets?: FacingTableOffsets;
};

type ExtractFloatingZonesOptions = {
  blocks: FlowBlock[];
  contentWidth: number | number[];
  marginTop: number | number[];
  pageGeometry: BandPageGeometry | undefined;
  fieldValues: ReadonlyMap<number, string> | undefined;
};

function extractFloatingZones({
  blocks,
  contentWidth,
  marginTop,
  pageGeometry,
  fieldValues,
}: ExtractFloatingZonesOptions): ExtractedFloatingZone[] {
  const zones: FloatingZoneWithAnchor[] = [];
  const tablePageRects: FloatingTablePageRectTemplateWithAnchor[] = [];
  const defaultContentWidth = Array.isArray(contentWidth)
    ? (contentWidth[0] ?? 0)
    : contentWidth;
  const textBoxGroupAnchors = new Map<string, number>();
  const blockIndexById = new Map<FlowBlock["id"], number>();
  blocks.forEach((block, blockIndex) => {
    if (!blockIndexById.has(block.id)) {
      blockIndexById.set(block.id, blockIndex);
    }
  });
  // A `paragraph`-relative vertical offset measures from the top of the
  // paragraph holding the anchor (ST_RelFromV), which layout also places the
  // box from. The box block follows that paragraph in flow order, so its
  // exclusion activates at the paragraph: the paragraph's own lines and the
  // blocks after it share the box's frame. Other boxes anchor where they sit.
  const textBoxAnchorIndex = (tb: TextBoxBlock, blockIndex: number): number => {
    if (tb.position?.vertical?.relativeTo === "paragraph") {
      const hostId = readTextBoxAnchorBlockId(tb);
      const hostIndex =
        typeof hostId === "string" ? blockIndexById.get(hostId) : undefined;
      if (hostIndex !== undefined && hostIndex <= blockIndex) {
        return hostIndex;
      }
    }
    const groupId = getTextBoxGroupId(tb);
    if (groupId === undefined) {
      return blockIndex;
    }
    const groupAnchor = textBoxGroupAnchors.get(groupId);
    if (groupAnchor !== undefined) {
      return groupAnchor;
    }
    textBoxGroupAnchors.set(groupId, blockIndex);
    return blockIndex;
  };
  const paragraphFrameGroupSizes = new Map<string, number>();
  for (const block of blocks) {
    if (block.kind !== "textBox" || !isParagraphFrameTextBox(block)) {
      continue;
    }
    const groupId = getTextBoxGroupId(block);
    if (groupId !== undefined) {
      paragraphFrameGroupSizes.set(
        groupId,
        (paragraphFrameGroupSizes.get(groupId) ?? 0) + 1,
      );
    }
  }
  const defaultMarginTop = Array.isArray(marginTop)
    ? (marginTop[0] ?? 0)
    : marginTop;
  const pageWidthInput = pageGeometry?.pageWidth ?? defaultContentWidth;
  const pageHeightInput = pageGeometry?.pageHeight ?? 0;
  const marginLeftInput = pageGeometry?.marginLeft ?? 0;
  const marginRightInput = pageGeometry?.marginRight ?? 0;
  const marginBottomInput = pageGeometry?.marginBottom ?? 0;
  const contentLeftInput = pageGeometry?.contentLeft ?? marginLeftInput;
  const physicalPageWidthInput =
    pageGeometry?.physicalPage?.pageWidth ?? pageWidthInput;
  const physicalPageHeightInput =
    pageGeometry?.physicalPage?.pageHeight ?? pageHeightInput;
  const physicalMarginTopInput =
    pageGeometry?.physicalPage?.marginTop ?? marginTop;
  const physicalMarginLeftInput =
    pageGeometry?.physicalPage?.marginLeft ?? marginLeftInput;
  const physicalMarginRightInput =
    pageGeometry?.physicalPage?.marginRight ?? marginRightInput;
  const physicalMarginBottomInput =
    pageGeometry?.physicalPage?.marginBottom ?? marginBottomInput;
  const defaultPageWidth = Array.isArray(pageWidthInput)
    ? (pageWidthInput[0] ?? defaultContentWidth)
    : pageWidthInput;
  const defaultPageHeight = Array.isArray(pageHeightInput)
    ? (pageHeightInput[0] ?? 0)
    : pageHeightInput;
  const defaultMarginLeft = Array.isArray(marginLeftInput)
    ? (marginLeftInput[0] ?? 0)
    : marginLeftInput;
  const defaultMarginRight = Array.isArray(marginRightInput)
    ? (marginRightInput[0] ?? 0)
    : marginRightInput;
  const defaultMarginBottom = Array.isArray(marginBottomInput)
    ? (marginBottomInput[0] ?? 0)
    : marginBottomInput;
  const defaultContentLeft = Array.isArray(contentLeftInput)
    ? (contentLeftInput[0] ?? defaultMarginLeft)
    : contentLeftInput;
  const defaultPhysicalPageWidth = Array.isArray(physicalPageWidthInput)
    ? (physicalPageWidthInput[0] ?? defaultPageWidth)
    : physicalPageWidthInput;
  const defaultPhysicalPageHeight = Array.isArray(physicalPageHeightInput)
    ? (physicalPageHeightInput[0] ?? defaultPageHeight)
    : physicalPageHeightInput;
  const defaultPhysicalMarginTop = Array.isArray(physicalMarginTopInput)
    ? (physicalMarginTopInput[0] ?? defaultMarginTop)
    : physicalMarginTopInput;
  const defaultPhysicalMarginLeft = Array.isArray(physicalMarginLeftInput)
    ? (physicalMarginLeftInput[0] ?? defaultMarginLeft)
    : physicalMarginLeftInput;
  const defaultPhysicalMarginRight = Array.isArray(physicalMarginRightInput)
    ? (physicalMarginRightInput[0] ?? defaultMarginRight)
    : physicalMarginRightInput;
  const defaultPhysicalMarginBottom = Array.isArray(physicalMarginBottomInput)
    ? (physicalMarginBottomInput[0] ?? defaultMarginBottom)
    : physicalMarginBottomInput;

  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex++) {
    const block = blocks[blockIndex]!; // SAFETY: blockIndex < blocks.length
    if (block.kind !== "paragraph") {
      continue;
    }

    const paragraphBlock = block as ParagraphBlock;

    for (const run of paragraphBlock.runs) {
      if (run.kind !== "image") {
        continue;
      }
      const imgRun = run as ImageRun;

      const positionedBand =
        imgRun.wrapType === "topAndBottom" && imgRun.position !== undefined;
      if (!isSideWrappingImageRun(imgRun) && !positionedBand) {
        continue;
      }

      // Calculate Y position based on vertical alignment
      let topY = 0;
      const position = imgRun.position;
      const distTop = imgRun.distTop ?? 0;
      const distBottom = imgRun.distBottom ?? 0;
      const distLeft = imgRun.distLeft ?? 12;
      const distRight = imgRun.distRight ?? 12;

      if (positionedBand && position !== undefined) {
        const vertical = position.vertical;
        const blockMarginTop = perBlockNumberValue(
          marginTop,
          blockIndex,
          defaultMarginTop,
        );
        const pageFrameRelative = isPageFrameRelativeAnchor(
          vertical?.relativeTo,
        );
        const rawTop = pageFrameRelative
          ? bandTopContentY(vertical, {
              pageHeight: perBlockNumberValue(
                pageHeightInput,
                blockIndex,
                defaultPageHeight,
              ),
              marginTop: blockMarginTop,
              marginBottom: perBlockNumberValue(
                marginBottomInput,
                blockIndex,
                defaultMarginBottom,
              ),
              boxHeight: imgRun.height,
            })
          : emuToPixels(vertical?.posOffset ?? 0);
        const bottomY = rawTop + imgRun.height + distBottom;
        if (bottomY > 0) {
          zones.push({
            leftMargin: 0,
            rightMargin: 0,
            topY: Math.max(0, rawTop - distTop),
            bottomY,
            anchorBlockIndex: blockIndex,
            ...(pageFrameRelative ? { isMarginRelative: true } : {}),
            fullWidthBlock: true,
          });
        }
        continue;
      }

      if (position?.vertical) {
        const v = position.vertical;
        if (v.align === "top" && v.relativeTo === "margin") {
          // Image at top of content area
          topY = 0;
        } else if (v.posOffset !== undefined) {
          topY = emuToPixels(v.posOffset);
        }
        // Other cases (paragraph-relative) are harder to handle without knowing paragraph positions
      }

      const bottomY = topY + imgRun.height;

      // Calculate margins based on horizontal position
      let leftMargin = 0;
      let rightMargin = 0;

      if (position?.horizontal) {
        const h = position.horizontal;
        if (h.align === "left") {
          // Image on left - text needs left margin
          leftMargin = imgRun.width + distRight;
        } else if (h.align === "right") {
          // Image on right - text needs right margin
          rightMargin = imgRun.width + distLeft;
        } else if (h.posOffset !== undefined) {
          const x = emuToPixels(h.posOffset);
          if (x < defaultContentWidth / 2) {
            leftMargin = x + imgRun.width + distRight;
          } else {
            rightMargin = defaultContentWidth - x + distLeft;
          }
        }
      } else if (imgRun.cssFloat === "left") {
        leftMargin = imgRun.width + distRight;
      } else if (imgRun.cssFloat === "right") {
        rightMargin = imgRun.width + distLeft;
      }

      if (leftMargin > 0 || rightMargin > 0) {
        // Images positioned relative to margin/page apply globally (before their anchor paragraph)
        const isMarginRelative =
          position?.vertical?.relativeTo === "margin" ||
          position?.vertical?.relativeTo === "page";
        zones.push({
          leftMargin,
          rightMargin,
          topY: topY - distTop,
          bottomY: bottomY + distBottom,
          anchorBlockIndex: blockIndex,
          isMarginRelative,
        });
      }
    }
  }

  // Floating tables (block-level) - treat them as exclusion zones for subsequent text
  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex++) {
    const block = blocks[blockIndex]!; // SAFETY: blockIndex < blocks.length
    if (block.kind !== "table") {
      continue;
    }

    const tableBlock = block as TableBlock;
    const floating = tableBlock.floating;
    if (!floating) {
      continue;
    }

    const blockPageWidth = perBlockNumberValue(
      physicalPageWidthInput,
      blockIndex,
      defaultPhysicalPageWidth,
    );
    const blockPageHeight = perBlockNumberValue(
      physicalPageHeightInput,
      blockIndex,
      defaultPhysicalPageHeight,
    );
    const blockContentTop = perBlockNumberValue(
      physicalMarginTopInput,
      blockIndex,
      defaultPhysicalMarginTop,
    );
    const blockMarginLeft = perBlockNumberValue(
      physicalMarginLeftInput,
      blockIndex,
      defaultPhysicalMarginLeft,
    );
    const blockMarginRight = perBlockNumberValue(
      physicalMarginRightInput,
      blockIndex,
      defaultPhysicalMarginRight,
    );
    const blockMarginBottom = perBlockNumberValue(
      physicalMarginBottomInput,
      blockIndex,
      defaultPhysicalMarginBottom,
    );
    const blockContentWidth = perBlockNumberValue(
      contentWidth,
      blockIndex,
      defaultContentWidth,
    );
    const blockContentLeft = perBlockNumberValue(
      contentLeftInput,
      blockIndex,
      defaultContentLeft,
    );
    const tableMeasure = measureTableBlock(
      tableBlock,
      blockContentWidth,
      fieldValues,
    );
    const tableWidth = tableMeasure.totalWidth;
    const tableHeight = tableMeasure.totalHeight;

    const distLeft = floating.leftFromText ?? 12;
    const distRight = floating.rightFromText ?? 12;
    const distTop = floating.topFromText ?? 0;
    const distBottom = floating.bottomFromText ?? 0;

    const facingOffset = pageGeometry?.facingTableOffsets?.get(block.id);
    const pageX =
      facingOffset === undefined
        ? resolveFloatingTablePageX({
            anchor: floating,
            table: tableBlock,
            tableWidth,
            marginWidth: blockPageWidth - blockMarginLeft - blockMarginRight,
            pageWidth: blockPageWidth,
            marginLeft: blockMarginLeft,
            textFrameWidth: blockContentWidth,
            textFrameLeft: blockContentLeft,
          })
        : blockMarginLeft + facingOffset;

    tablePageRects.push({
      pageLeft: pageX - distLeft,
      pageRight: pageX + tableWidth + distRight,
      vertical: resolveFloatingTableY({
        anchor: floating,
        tableHeight,
        pageHeight: blockPageHeight,
        marginTop: blockContentTop,
        marginBottom: blockMarginBottom,
      }),
      tableHeight,
      distTop,
      distBottom,
      anchorBlockIndex: blockIndex,
    });
  }

  // Positioned side-wrapped text boxes carve the same horizontal exclusion
  // during pagination that the painter applies during its final re-measure.
  // Without this pre-scan, paragraphs paint around the box but retain their
  // original page assignment, so a page-anchored frame can overlap later body
  // content or create a false extra page.
  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex++) {
    const block = blocks[blockIndex]!; // SAFETY: blockIndex < blocks.length
    if (block.kind !== "textBox") {
      continue;
    }
    const tb = block as TextBoxBlock;
    if (!floatingTextBoxWrapsText(tb) || tb.position === undefined) {
      continue;
    }

    const measure = measureTextBoxBlock(tb);
    const blockMarginTop = perBlockNumberValue(
      marginTop,
      blockIndex,
      defaultMarginTop,
    );
    const blockMarginLeft = perBlockNumberValue(
      marginLeftInput,
      blockIndex,
      defaultMarginLeft,
    );
    const blockMarginRight = perBlockNumberValue(
      marginRightInput,
      blockIndex,
      defaultMarginRight,
    );
    const blockPageWidth = perBlockNumberValue(
      pageWidthInput,
      blockIndex,
      defaultPageWidth,
    );
    const blockContentWidth = perBlockNumberValue(
      contentWidth,
      blockIndex,
      defaultContentWidth,
    );
    const blockContentLeft = perBlockNumberValue(
      contentLeftInput,
      blockIndex,
      defaultContentLeft,
    );
    const vertical = tb.position.vertical;
    const pageFrameRelative = isPageFrameRelativeAnchor(vertical?.relativeTo);
    const topY = pageFrameRelative
      ? bandTopContentY(vertical, {
          pageHeight: perBlockNumberValue(
            pageHeightInput,
            blockIndex,
            defaultPageHeight,
          ),
          marginTop: blockMarginTop,
          marginBottom: perBlockNumberValue(
            marginBottomInput,
            blockIndex,
            defaultMarginBottom,
          ),
          boxHeight: measure.height,
        })
      : emuToPixels(vertical?.posOffset ?? 0);
    const groupId = getTextBoxGroupId(tb);
    const anchorBlockIndex = textBoxAnchorIndex(tb, blockIndex);
    if (
      isParagraphFrameTextBox(tb) &&
      groupId !== undefined &&
      (paragraphFrameGroupSizes.get(groupId) ?? 0) > 1
    ) {
      zones.push({
        leftMargin: 0,
        rightMargin: 0,
        topY: 0,
        bottomY: topY + measure.height + (tb.distBottom ?? 0),
        anchorBlockIndex,
        ...(pageFrameRelative ? { isMarginRelative: true } : {}),
        fullWidthBlock: true,
      });
      continue;
    }

    const pageX = bandFragmentX(tb.position.horizontal, {
      pageWidth: blockPageWidth,
      marginLeft: blockMarginLeft,
      marginRight: blockMarginRight,
      activeColumnLeft: blockContentLeft,
      activeColumnWidth: blockContentWidth,
      boxWidth: measure.width,
    });
    const contentX = pageX - blockContentLeft;
    const wrapSide = textBoxWrapSide({
      box: tb,
      contentX,
      boxWidth: measure.width,
      contentWidth: blockContentWidth,
    });
    const leftMargin =
      wrapSide === "right"
        ? contentX + measure.width + (tb.distRight ?? 12)
        : 0;
    const rightMargin =
      wrapSide === "left"
        ? blockContentWidth - contentX + (tb.distLeft ?? 12)
        : 0;
    zones.push({
      leftMargin: Math.max(0, leftMargin),
      rightMargin: Math.max(0, rightMargin),
      topY: topY - (tb.distTop ?? 0),
      bottomY: topY + measure.height + (tb.distBottom ?? 0),
      anchorBlockIndex,
      ...(pageFrameRelative ? { isMarginRelative: true } : {}),
      ...(vertical?.relativeTo === "paragraph"
        ? { paragraphTextBoxId: tb.id }
        : {}),
    });
  }

  // Positioned topAndBottom text boxes reserve a full-width band so body text
  // flows above and below the anchored shape. Multiple boxes extracted from
  // one shape-only paragraph share an anchor and remain active together.
  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex++) {
    const block = blocks[blockIndex]!; // SAFETY: blockIndex < blocks.length
    if (block.kind !== "textBox") {
      continue;
    }
    const tb = block as TextBoxBlock;
    if (!floatingTextBoxReservesBand(tb) || tb.position === undefined) {
      continue;
    }
    const v = tb.position?.vertical;

    const height = measureTextBoxBlock(tb).height;
    const distTop = tb.distTop ?? 0;
    const distBottom = tb.distBottom ?? 0;
    const blockMarginTop = perBlockNumberValue(
      marginTop,
      blockIndex,
      defaultMarginTop,
    );
    const pageFrameRelative = isPageFrameRelativeAnchor(v?.relativeTo);
    // Shared with layoutTextBox so the reserved band and the painted box agree.
    const rawTop = pageFrameRelative
      ? bandTopContentY(v, {
          pageHeight: perBlockNumberValue(
            pageHeightInput,
            blockIndex,
            defaultPageHeight,
          ),
          marginTop: blockMarginTop,
          marginBottom: perBlockNumberValue(
            marginBottomInput,
            blockIndex,
            defaultMarginBottom,
          ),
          boxHeight: height,
        })
      : emuToPixels(v?.posOffset ?? 0);
    const bottomY = rawTop + height + distBottom;
    if (bottomY <= 0) {
      continue;
    }
    const anchorBlockIndex = textBoxAnchorIndex(tb, blockIndex);
    zones.push({
      leftMargin: 0,
      rightMargin: 0,
      topY: Math.max(0, rawTop - distTop),
      bottomY,
      anchorBlockIndex,
      ...(pageFrameRelative ? { isMarginRelative: true } : {}),
      fullWidthBlock: true,
    });
  }

  return [
    ...zones.map((zone) => ({ type: "contentZone", zone }) as const),
    ...tablePageRects.map((rect) => ({ type: "tablePageRect", rect }) as const),
  ];
}

type ProjectFloatingTablePageRectOptions = {
  rect: FloatingTablePageRect;
  contentLeft: number;
  contentTop: number;
  contentWidth: number;
};

function projectFloatingTablePageRect({
  rect,
  contentLeft,
  contentTop,
  contentWidth,
}: ProjectFloatingTablePageRectOptions): FloatingImageZone {
  const rectLeft = rect.pageLeft - contentLeft;
  const rectRight = rect.pageRight - contentLeft;
  const topY = rect.pageTop - contentTop;
  const bottomY = rect.pageBottom - contentTop;
  if (rectRight <= 0 || rectLeft >= contentWidth) {
    return {
      source: "floatingTable",
      leftMargin: 0,
      rightMargin: 0,
      topY,
      bottomY,
    };
  }

  if (rectLeft < contentWidth / 2) {
    return {
      source: "floatingTable",
      leftMargin: Math.max(0, Math.min(rectRight, contentWidth)),
      rightMargin: 0,
      topY,
      bottomY,
    };
  }

  return {
    source: "floatingTable",
    leftMargin: 0,
    rightMargin: Math.max(0, Math.min(contentWidth - rectLeft, contentWidth)),
    topY,
    bottomY,
  };
}

export function isUndecoratedParagraphMark(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") return false;
  const attrs = block.attrs;
  return (
    block.runs.every((run) => run.kind === "text" && run.text.length === 0) &&
    attrs?.listMarker === undefined &&
    attrs?.listIsBullet !== true &&
    attrs?.listMarkerHidden !== true &&
    attrs?.numPr === undefined &&
    attrs?.listMarkerFormatting === undefined &&
    attrs?.borders === undefined &&
    attrs?.shading === undefined &&
    attrs?.pageBreakBefore !== true &&
    attrs?.renderedPageBreakBefore !== true &&
    getParagraphFrame(block) === undefined
  );
}

function activateFloatingTablePageRect(
  template: FloatingTablePageRectTemplateWithAnchor,
  anchorPageY: number,
): FloatingTablePageRect {
  const tableTop =
    template.vertical?.frame === "page"
      ? template.vertical.top
      : anchorPageY + (template.vertical?.top ?? 0);
  return {
    pageLeft: template.pageLeft,
    pageRight: template.pageRight,
    pageTop: tableTop - template.distTop,
    pageBottom: tableTop + template.tableHeight + template.distBottom,
  };
}

/**
 * Measure a block based on its type.
 */
export function measureBlock(
  block: FlowBlock,
  contentWidth: number,
  floatingZones?: FloatingImageZone[],
  cumulativeY?: number,
  fieldValues?: ReadonlyMap<number, string>,
  options?: MeasureBlocksOptions,
): Measure {
  return measureBlockWithOutcome(
    block,
    contentWidth,
    floatingZones,
    cumulativeY,
    fieldValues,
    options,
  ).measure;
}

type MeasuredBlock = { measure: Measure; outcome: MeasureOutcome };

const measured = (measure: Measure): MeasuredBlock => ({
  measure,
  outcome: "measured",
});
const constant = (measure: Measure): MeasuredBlock => ({
  measure,
  outcome: "constant",
});

function measureBlockWithOutcome(
  block: FlowBlock,
  contentWidth: number,
  floatingZones?: FloatingImageZone[],
  cumulativeY?: number,
  fieldValues?: ReadonlyMap<number, string>,
  options?: MeasureBlocksOptions,
): MeasuredBlock {
  switch (block.kind) {
    case "paragraph": {
      const pBlock = block as ParagraphBlock;

      // Cache paragraph measurements when no floating zones affect this block.
      // Safe because without floating zones the result depends only on content
      // and contentWidth (both captured in the cache key). When floating zones
      // ARE present, we always measure fresh since zones depend on inter-block
      // layout context (cumulative Y, neighboring floating tables/images).
      // Resolved field values change measured field width and are not part of
      // the cache key. Only paragraphs with field runs need a fresh measure in
      // the stabilization pass; field-free paragraphs stay cacheable.
      const hasFieldRuns = pBlock.runs.some((run) => run.kind === "field");
      const cacheable =
        (!floatingZones || floatingZones.length === 0) &&
        (!fieldValues || !hasFieldRuns) &&
        options?.allowEndTabOverflow !== true;
      if (cacheable) {
        const cached = getCachedParagraphMeasure(pBlock, contentWidth);
        if (cached) {
          return { measure: cached, outcome: "reused" };
        }
      }

      const measureOpts: Parameters<typeof measureParagraph>[2] = {
        paragraphYOffset: cumulativeY ?? 0,
      };
      if (floatingZones) {
        measureOpts.floatingZones = floatingZones;
      }
      if (fieldValues) {
        measureOpts.fieldValues = fieldValues;
      }
      if (options?.allowEndTabOverflow === true) {
        measureOpts.allowEndTabOverflow = true;
      }
      const missesBefore = getHyphenationDictionaryMisses();
      const result = measureParagraph(pBlock, contentWidth, measureOpts);

      // A paragraph measured without a dictionary it asked for is re-measured
      // by every run until the dictionary loads, so each run (and each editor)
      // learns that it lacked it.
      if (cacheable && getHyphenationDictionaryMisses() === missesBefore) {
        setCachedParagraphMeasure(pBlock, contentWidth, result);
      }

      return measured(result);
    }

    case "table": {
      const table = block as TableBlock;
      // As for paragraphs: without floating zones and resolved field values a
      // table's measure depends only on the table and the width. A measure
      // that layout writes a band skip into is never taken or handed out here.
      const reusable =
        (!floatingZones || floatingZones.length === 0) && !fieldValues;
      if (reusable) {
        const taken = takenTableMeasure(table, contentWidth);
        if (taken) return { measure: taken, outcome: "reused" };
      }
      const missesBefore = getHyphenationDictionaryMisses();
      const result = measureTableBlock(table, contentWidth, fieldValues);
      if (reusable && getHyphenationDictionaryMisses() === missesBefore)
        recordTableMeasure(table, contentWidth, result);
      return measured(result);
    }

    case "image": {
      const imageBlock = block as ImageBlock;
      return constant({
        kind: "image",
        width: imageBlock.width,
        height: imageBlock.height,
      });
    }

    case "textBox": {
      return measured(measureTextBoxBlock(block as TextBoxBlock, fieldValues));
    }

    case "pageBreak":
      return constant({ kind: "pageBreak" });

    case "columnBreak":
      return constant({ kind: "columnBreak" });

    case "sectionBreak":
      return constant({ kind: "sectionBreak" });

    default:
      // Unknown block type - return empty paragraph measure
      return constant({
        kind: "paragraph",
        lines: [],
        totalHeight: 0,
      });
  }
}

export function measureTextBoxBlock(
  tb: TextBoxBlock,
  fieldValues?: ReadonlyMap<number, string>,
): TextBoxMeasure {
  const margins = tb.margins ?? DEFAULT_TEXTBOX_MARGINS;
  const innerWidth = tb.width - margins.left - margins.right;
  const innerMeasures = tb.content.map((block) => {
    if (block.kind === "table") {
      return measureTableBlock(block, innerWidth, fieldValues);
    }
    const measureWidth =
      tb.textWrap === "none" ? NO_WRAP_MEASURE_WIDTH : innerWidth;
    return measureParagraph(
      block,
      measureWidth,
      fieldValues ? { fieldValues } : undefined,
    );
  });
  let naturalContentWidth = 0;
  for (let index = 0; index < innerMeasures.length; index++) {
    const measure = innerMeasures[index]!;
    if (measure.kind === "table") {
      naturalContentWidth = Math.max(naturalContentWidth, measure.totalWidth);
      continue;
    }
    const block = tb.content[index];
    if (!block || block.kind !== "paragraph") {
      continue;
    }
    const indent = block.attrs?.indent;
    const left = indent?.left ?? 0;
    const right = indent?.right ?? 0;
    for (let lineIndex = 0; lineIndex < measure.lines.length; lineIndex++) {
      const line = measure.lines[lineIndex]!;
      const firstLineOffset =
        lineIndex === 0 ? (indent?.firstLine ?? 0) - (indent?.hanging ?? 0) : 0;
      const start = left + firstLineOffset;
      const end = start + line.width + right;
      naturalContentWidth = Math.max(
        naturalContentWidth,
        Math.max(0, end) - Math.min(0, start),
      );
    }
  }
  const fittedWidth = naturalContentWidth + margins.left + margins.right;
  const totalWidth =
    tb.autoFit === "shape" && tb.textWrap === "none"
      ? Math.max(tb.width, fittedWidth)
      : tb.width;
  const contentHeight = layoutTextBoxContent(
    tb.content,
    innerMeasures,
  ).totalHeight;
  const contentBoxHeight = contentHeight + margins.top + margins.bottom;
  const totalHeight =
    tb.autoFit === "shape" ? contentBoxHeight : (tb.height ?? contentBoxHeight);
  return {
    kind: "textBox",
    width: totalWidth,
    height: totalHeight,
    innerMeasures,
  };
}

/**
 * Measure all blocks with floating image support.
 *
 * Pre-scans all blocks to find floating images and creates exclusion zones.
 * Then measures each block, passing the zones so paragraphs can calculate
 * per-line widths based on vertical overlap with floating images.
 */
export function measureBlocks(
  blocks: FlowBlock[],
  contentWidth: number | number[],
  marginTop: number | number[] = 0,
  pageGeometry?: BandPageGeometry,
  fieldValues?: ReadonlyMap<number, string>,
  options?: MeasureBlocksOptions,
): Measure[] {
  blocks = resolveFloatingTableAnchorContextualSpacing(blocks);
  const defaultWidth = Array.isArray(contentWidth)
    ? (contentWidth[0] ?? 0)
    : contentWidth;
  const facingTableOffsets = options?.facingTableOffsets;
  // Pre-extract floating image exclusion zones with anchor block indices
  const extractedZones = extractFloatingZones({
    blocks,
    contentWidth,
    marginTop,
    pageGeometry: !facingTableOffsets?.size
      ? pageGeometry
      : {
          ...(pageGeometry ?? { pageHeight: 0, marginBottom: 0 }),
          facingTableOffsets,
        },
    fieldValues,
  });
  const floatingZonesWithAnchors: FloatingZoneWithAnchor[] = [];
  const tablePageRects: FloatingTablePageRectTemplateWithAnchor[] = [];
  for (const extracted of extractedZones) {
    switch (extracted.type) {
      case "contentZone":
        floatingZonesWithAnchors.push(extracted.zone);
        break;
      case "tablePageRect":
        tablePageRects.push(extracted.rect);
        break;
      default:
        extracted satisfies never;
    }
  }

  // Margin-relative zones (positioned relative to page/margin) on the same vertical
  // position are likely on the same page. Group them and activate all from the earliest
  // anchor so text wraps around ALL images from the first paragraph onward.
  // e.g. left-aligned and right-aligned images at margin top should both affect text
  // starting from the first anchor paragraph, not just the one containing each image.
  // Full-width topAndBottom bands are excluded: each pins to its own text box, so a
  // second band sharing the same topY (e.g. body banners in different sections) must
  // not be rewritten to the earliest anchor, or earlier pages would reserve a band
  // that is painted elsewhere. They keep their own anchor below. eigenpal #694.
  const marginRelative = floatingZonesWithAnchors.filter(
    (z) => z.isMarginRelative && !z.fullWidthBlock,
  );
  const ownAnchorZones = floatingZonesWithAnchors.filter(
    (z) => !z.isMarginRelative || z.fullWidthBlock,
  );

  // Group margin-relative zones by topY and move all to earliest anchor in group
  const marginByTopY = new Map<number, FloatingZoneWithAnchor[]>();
  for (const z of marginRelative) {
    const group = marginByTopY.get(z.topY) ?? [];
    group.push(z);
    marginByTopY.set(z.topY, group);
  }

  const adjustedZones: FloatingZoneWithAnchor[] = [...ownAnchorZones];
  for (const group of marginByTopY.values()) {
    const minAnchor = minOf(group.map((z) => z.anchorBlockIndex));
    for (const z of group) {
      adjustedZones.push({ ...z, anchorBlockIndex: minAnchor });
    }
  }

  // Group zones by effective anchor block index. A page/margin-pinned band is
  // positioned against the page cursor; every other zone against the top of
  // the anchor it sits at. One anchor can hold both (a paragraph holding a
  // page-pinned picture and owning a paragraph-relative text box), so the
  // frame is kept per zone.
  const zonesByAnchor = new Map<number, FloatingImageZone[]>();
  const pagePinnedBandZones = new Set<FloatingImageZone>();
  const paragraphTextBoxes = new Map<FloatingImageZone, FlowBlock["id"]>();
  for (const z of adjustedZones) {
    const existing = zonesByAnchor.get(z.anchorBlockIndex) ?? [];
    // Strip the anchor-tracking fields; the rest IS a FloatingImageZone. Spread
    // (rather than copying each field) so fullWidthBlock/segments can't be
    // dropped here.
    const {
      anchorBlockIndex: _anchorBlockIndex,
      isMarginRelative: _isMarginRelative,
      paragraphTextBoxId,
      ...zone
    } = z;
    if (paragraphTextBoxId !== undefined) {
      paragraphTextBoxes.set(zone, paragraphTextBoxId);
    }
    if (z.fullWidthBlock && z.isMarginRelative) {
      pagePinnedBandZones.add(zone);
    }
    existing.push(zone);
    zonesByAnchor.set(z.anchorBlockIndex, existing);
  }

  const tableRectsByAnchor = new Map<
    number,
    FloatingTablePageRectTemplateWithAnchor[]
  >();
  for (const rect of tablePageRects) {
    const existing = tableRectsByAnchor.get(rect.anchorBlockIndex) ?? [];
    existing.push(rect);
    tableRectsByAnchor.set(rect.anchorBlockIndex, existing);
  }

  const anchorIndices = new Set([
    ...zonesByAnchor.keys(),
    ...tableRectsByAnchor.keys(),
  ]);

  // Two running Y cursors for floating-zone overlap:
  //  - cumulativeY resets to 0 at content-local floating-image anchors.
  //    Floating-table page rects instead retain the page cursor.
  //  - pageRelativeY is the current column's page-relative body cursor. It
  //    resets at page/column boundaries, never at a float anchor, so fixed-page
  //    zones and anchor-relative table rects share one vertical frame.
  let cumulativeY = 0;
  let pageRelativeY = 0;
  let columnRegionMaxBottom = 0;
  let activeZones: FloatingImageZone[] = [];
  let activeTablePageRects: FloatingTablePageRect[] = [];
  const contentLeftInput =
    pageGeometry?.contentLeft ?? pageGeometry?.marginLeft ?? 0;
  const defaultContentLeft = Array.isArray(contentLeftInput)
    ? (contentLeftInput[0] ?? 0)
    : contentLeftInput;
  const physicalMarginTopInput =
    pageGeometry?.physicalPage?.marginTop ?? marginTop;
  const defaultPhysicalMarginTop = Array.isArray(physicalMarginTopInput)
    ? (physicalMarginTopInput[0] ?? 0)
    : physicalMarginTopInput;
  const columnIndexInput = pageGeometry?.columnIndex ?? 0;
  const columnCountInput = pageGeometry?.columnCount ?? 1;
  const sectionAdvances = pageGeometry?.sectionAdvances;

  return blocks.map((block, blockIndex) => {
    const blockWidth = Array.isArray(contentWidth)
      ? (contentWidth[blockIndex] ?? defaultWidth)
      : contentWidth;
    const blockContentLeft = perBlockNumberValue(
      contentLeftInput,
      blockIndex,
      defaultContentLeft,
    );
    const blockContentTop = perBlockNumberValue(
      physicalMarginTopInput,
      blockIndex,
      defaultPhysicalMarginTop,
    );
    const blockColumnIndex = perBlockNumberValue(
      columnIndexInput,
      blockIndex,
      0,
    );
    const blockColumnCount = perBlockNumberValue(
      columnCountInput,
      blockIndex,
      1,
    );
    const sectionAdvance =
      sectionAdvances?.[blockIndex] ??
      (block.kind === "sectionBreak"
        ? sectionStartAdvanceOf(block.type)
        : undefined);

    // A hard page/section break or pageBreakBefore starts a fresh page. Any active zone — including
    // a page-pinned topAndBottom band — belongs to the page it was anchored on,
    // so drop the active zones and restart both cursors at the new page top. A
    // band anchor on the new page re-establishes its own zone below; without
    // this, the first block after the break would be measured against a stale
    // band (a phantom float-skip) while layout paints no band there, opening a
    // gap. eigenpal #694.
    const previousPageBoxes = options?.textBoxClearancePageStarts?.get(
      block.id,
    );
    if (
      previousPageBoxes !== undefined ||
      block.kind === "pageBreak" ||
      sectionAdvance === "page" ||
      hasPageBreakBefore(block)
    ) {
      activeZones = [];
      activeTablePageRects = [];
      cumulativeY = 0;
      pageRelativeY = 0;
      columnRegionMaxBottom = 0;
    } else if (block.kind === "columnBreak" || sectionAdvance === "column") {
      // A new column starts again at the page's body top. Page-positioned
      // exclusions remain active, but their vertical comparisons use the new
      // column's local cursor.
      if (blockColumnIndex + 1 >= blockColumnCount) {
        activeZones = [];
        activeTablePageRects = [];
        columnRegionMaxBottom = 0;
      } else {
        columnRegionMaxBottom = Math.max(columnRegionMaxBottom, pageRelativeY);
      }
      cumulativeY = 0;
      pageRelativeY = 0;
    }

    // Check if this block is an anchor for floating images
    // If so, replace active zones (old zones from previous anchors are invalid
    // after a Y reset since their topY/bottomY are in the old coordinate system).
    if (anchorIndices.has(blockIndex)) {
      const anchorPageY = options?.tableAnchorPageYs?.get(block.id);
      if (anchorPageY !== undefined) {
        pageRelativeY = anchorPageY - blockContentTop;
      }
      const anchorZones = zonesByAnchor.get(blockIndex) ?? [];
      activeTablePageRects = (tableRectsByAnchor.get(blockIndex) ?? []).map(
        (template) =>
          activateFloatingTablePageRect(
            template,
            blockContentTop + pageRelativeY,
          ),
      );
      // Floating-image anchors open a fresh local frame (cumulativeY → 0), as
      // do bands positioned from their paragraph or line. A page/margin-pinned
      // band instead reserves against the page, so it
      // measures from pageRelativeY — the real page cursor, which a prior float
      // anchor has not reset. This is a no-op when no float precedes the band on
      // the page (the two cursors agree) and 0 right after a hard break, so the
      // band still reserves from the real cursor down rather than re-reserving
      // the whole band over content that already precedes its anchor. eigenpal #694.
      const bandOnlyAnchor =
        activeTablePageRects.length === 0 &&
        anchorZones.length > 0 &&
        anchorZones.every((zone) => pagePinnedBandZones.has(zone));
      cumulativeY =
        bandOnlyAnchor || activeTablePageRects.length > 0 ? pageRelativeY : 0;
      // A page-pinned band sharing a local frame moves into that frame.
      const pageFrameShift = cumulativeY - pageRelativeY;
      activeZones = anchorZones;
      if (pageFrameShift !== 0) {
        activeZones = [];
        for (const zone of anchorZones) {
          activeZones.push(
            pagePinnedBandZones.has(zone)
              ? Object.assign({}, zone, {
                  topY: zone.topY + pageFrameShift,
                  bottomY: zone.bottomY + pageFrameShift,
                })
              : zone,
          );
        }
      }
    }

    // Reported after the recovery below, so an instrumentation callback that
    // throws cannot turn a block measured well into the fallback.
    let outcome: MeasureOutcome;
    let measure: Measure;
    try {
      const anchorSpaceBefore =
        activeTablePageRects.length > 0 &&
        block.kind === "paragraph" &&
        isTextAnchoredTable(blocks[blockIndex - 1]) &&
        !isAtFollowingColumnStart(blockColumnIndex, pageRelativeY === 0)
          ? getParagraphSpacingBefore(block)
          : 0;
      const firstLineWidth =
        anchorSpaceBefore !== 0 && block.kind === "paragraph"
          ? getParagraphLineGeometry(block, blockWidth).baseFirstLineWidth
          : blockWidth;
      const projectedTableZones = activeTablePageRects.map((rect) => {
        const zone = projectFloatingTablePageRect({
          rect,
          contentLeft: blockContentLeft,
          contentTop: blockContentTop,
          contentWidth: blockWidth,
        });
        // A side wrap starts after the paragraph's before-spacing. A line
        // that has to clear the table keeps that spacing below the exclusion.
        if (
          anchorSpaceBefore === 0 ||
          getFloatingAvailableWidth(zone, firstLineWidth) <
            MIN_WRAP_SEGMENT_WIDTH
        ) {
          return zone;
        }
        zone.topY -= anchorSpaceBefore;
        zone.bottomY -= anchorSpaceBefore;
        return zone;
      });
      const earlierTableZones = options?.raisedTableWrap?.get(block.id);
      if (earlierTableZones) {
        for (const zone of earlierTableZones) {
          projectedTableZones.push({
            ...zone,
            topY: zone.topY + cumulativeY,
            bottomY: zone.bottomY + cumulativeY,
          });
        }
      }
      const zones =
        activeZones.length > 0 || projectedTableZones.length > 0
          ? [...activeZones, ...projectedTableZones]
          : undefined;
      const blockZones =
        zones && isUndecoratedParagraphMark(block)
          ? zones.flatMap((zone) => {
              if (zone.source !== "floatingTable") {
                return [zone];
              }
              if (
                zone.topY < cumulativeY &&
                getFloatingAvailableWidth(zone, blockWidth) <
                  MIN_WRAP_SEGMENT_WIDTH
              ) {
                return [{ ...zone, fullWidthBlock: true }];
              }
              return [];
            })
          : zones;
      ({ measure, outcome } = measureBlockWithOutcome(
        block,
        blockWidth,
        blockZones,
        cumulativeY,
        fieldValues,
        options,
      ));
      if (measure.kind === "paragraph") {
        if (previousPageBoxes !== undefined) {
          measure = markTextBoxClearancePageStart(measure, previousPageBoxes);
        } else if ((measure.lines.at(0)?.floatSkipBefore ?? 0) > 0) {
          // A zone that ends above the paragraph did not move it; every zone
          // that reaches it must be a box whose page the settle step can check.
          const boxIds = blockZones
            ?.filter((zone) => zone.bottomY > cumulativeY)
            .map((zone) => paragraphTextBoxes.get(zone));
          if (boxIds?.length && boxIds.every((id) => id !== undefined)) {
            recordTextBoxClearance(measure, boxIds);
          }
        }
      }

      // Paragraphs clear floating exclusions internally (findClearLineY inside
      // measureParagraph). An in-flow table cannot reflow its cells around a
      // side exclusion, so require room for the whole table. Block images keep
      // the existing full-width-band behavior.
      const clearingZones =
        measure.kind === "table"
          ? zones
          : zones?.filter((zone) => zone.fullWidthBlock);
      if (
        clearingZones?.length &&
        (measure.kind === "image" ||
          (measure.kind === "table" && !(block as TableBlock).floating))
      ) {
        const blockHeight =
          measure.kind === "image" ? measure.height : measure.totalHeight;
        const requiredWidth =
          measure.kind === "table"
            ? Math.min(blockWidth, measure.totalWidth)
            : MIN_WRAP_SEGMENT_WIDTH;
        const skip =
          findClearLineY(
            cumulativeY,
            blockHeight,
            clearingZones,
            blockWidth,
            Math.max(MIN_WRAP_SEGMENT_WIDTH, requiredWidth),
          ) - cumulativeY;
        if (skip > 0) {
          measure.bandSkipBefore = skip;
          cumulativeY += skip;
          pageRelativeY += skip;
        }
      }

      if (isPageAnchoredTable(block)) {
        recordAssumedTableAnchorPageY(measure, blockContentTop + pageRelativeY);
      }

      // Advance both cursors for the next block.
      if (
        "totalHeight" in measure &&
        !(block.kind === "table" && (block as TableBlock).floating)
      ) {
        cumulativeY += measure.totalHeight;
        pageRelativeY += measure.totalHeight;
      }

      if (sectionAdvance === "region") {
        const nextSectionY = Math.max(pageRelativeY, columnRegionMaxBottom);
        cumulativeY = nextSectionY;
        pageRelativeY = nextSectionY;
        columnRegionMaxBottom = 0;
      }
    } catch (error) {
      // A single bad block must not crash pagination, so fall back to a minimal
      // real measure (downstream layout treats it as a single-line paragraph of
      // fixed height). Route the failure through the layout instrumentation hook
      // so it stays traceable instead of vanishing silently.
      recordMeasureBlockError(blockIndex, block, error);
      const fallback: ParagraphMeasure = {
        kind: "paragraph",
        lines: [],
        totalHeight: 20,
      };
      cumulativeY += fallback.totalHeight;
      pageRelativeY += fallback.totalHeight;
      return fallback;
    }
    recordMeasureOutcome(blockIndex, block, outcome);
    return measure;
  });
}

export function measureSingleBlockWithoutFloatingZones(
  block: FlowBlock,
  blockWidth: number,
  blockIndex: number,
): Measure {
  const { measure, outcome } = measureBlockWithOutcome(block, blockWidth);
  recordMeasureOutcome(blockIndex, block, outcome);
  return measure;
}
