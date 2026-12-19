/**
 * Table Renderer
 *
 * Renders table fragments to DOM. Handles:
 * - Multi-row tables split across pages
 * - Cell content (paragraphs within cells)
 * - Column widths and cell spans
 * - Basic cell styling (borders, backgrounds)
 */

import { panic } from "better-result";

import {
  TEXT_DIRECTION_FLOW_BY_TOKEN,
  type TextDirection,
  type TextDirectionFlow,
} from "@stll/docx-core/model";

import { CSS_BORDER_STROKE_PATTERNS } from "../display-list/build/strokes";
import { STROKE_DASH_FACTORS } from "../display-list/primitives";
import {
  measuredFieldValues,
  measureParagraph,
} from "../layout-engine/measure";
import {
  type TableBorderSide,
  tableCellBorderBands,
  tableCellBorderDash,
  tableCellBorderHatch,
  tableCellEdgeInset,
} from "../layout-engine/measure/tableBorderBands";
import { tableCellContentBox } from "../layout-engine/measure/tableCellContentBox";
import {
  buildTableCellFloatingZones,
  getTableCellContentWidth,
  getTableCellFloatingImages,
} from "../layout-engine/measure/tableCellFloating";
import {
  createTableCellFlowState,
  finishTableCellFlow,
  placeTableCellBlock,
} from "../layout-engine/measure/tableCellFlow";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  buildTableCellSideSegments,
  collapsedInteriorLeftBorderInset,
  continuedExactRowBorderDrop,
  effectiveCellBottomBorder,
  effectiveCellSideBorderAt,
  effectiveCellTopBorder,
  getSourceCellAt,
  getTableCellBorderInsets,
  getTableCellSpacingInsetsY,
  type TableCellBorderInsets,
  type TableCellGrid,
  tableCellNeighbourAbove,
  tableCellPaintsTopEdge,
  type TableCellPlacements,
  type TableCellSideSegment,
  type TableRowAbove,
  tableRowAbove,
} from "../layout-engine/measure/tableCellGrid";
import { tableFragmentBottomBorders } from "../layout-engine/measure/tableFragmentBorderGeometry";
import { tableFragmentRowClips } from "../layout-engine/measure/tableFragmentRows";
import { tableRowGapRects } from "../layout-engine/measure/tableGapFill";
import {
  resolveTableInlineOffset,
  resolveTableInlinePlacement,
} from "../layout-engine/measure/tableInlinePlacement";
import { tableCellKeepsNoWrap } from "../layout-engine/measure/tableNoWrapWidths";
import {
  bandFromOrigin,
  intersectBands,
  isOutsideBand,
  tableHasFloatingCellContent,
  tableRowPaintBottom,
  type VisibleBand,
} from "../layout-engine/measure/tableVisibleBand";
import type {
  CellBorderSpec,
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableFragment,
  TableMeasure,
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../layout-engine/types";
import {
  isFloatingTextBoxBlock,
  resolveTableCellPadding,
} from "../layout-engine/types";
import { LAYOUT_IMAGE_CLASSES } from "../render-dom/imageClassNames";
import { paintedStrokeWidth, paintsCssBorder } from "../utils/borderCss";
import { diagonalHatchGradient } from "../utils/diagonalHatch";
import {
  writePaintedRange,
  writePaintedTableStart,
} from "../utils/paintedPositions";
import { repeatingStrokeGradient } from "../utils/repeatingStrokeGradient";
import { applySanitizedImageSrc } from "../utils/sanitizeImageSrc";
import { emuToPixels } from "../utils/units";
import {
  type PageGeometry,
  resolveAnchoredImagePosition,
} from "./anchoredImagePosition";
import { borderStrokeToCss, resolveCssBorderStroke } from "./borderStroke";
import {
  getAutomaticTextColorForBackground,
  setAuthoredBackgroundColor,
  setAuthoredTextColor,
} from "./documentColors";
import { paintedImageSource } from "./previewSvg";
import {
  applyImageVisualAttrs,
  hasImageCrop,
  hasImageVisualAttrs,
} from "./renderImage";
import { renderParagraphFragment } from "./renderParagraph";
import { renderTextBoxFragment } from "./renderTextBox";
import type { RenderContext } from "./renderUtils";
import { ownedRowBottomBorderOffsets } from "./tableRowPaintGeometry";

/**
 * CSS class names for table elements
 */
export const TABLE_CLASS_NAMES = {
  table: "layout-table",
  row: "layout-table-row",
  cell: "layout-table-cell",
  cellContent: "layout-table-cell-content",
  resizeHandle: "layout-table-resize-handle",
  rowResizeHandle: "layout-table-row-resize-handle",
  tableEdgeHandleBottom: "layout-table-edge-handle-bottom",
  tableEdgeHandleRight: "layout-table-edge-handle-right",
};

const CELL_DIAGONAL_BORDER_CLASS = "layout-table-cell-diagonal-border";
const CELL_BOTTOM_BORDER_CLASS = "layout-table-cell-bottom-border";
const CELL_SIDE_BORDER_SEGMENT_CLASS = "layout-table-cell-side-border-segment";
const CELL_CENTERED_SIDE_RULE_CLASS = "layout-table-cell-centered-side-rule";
const TABLE_GAP_CLASS = "layout-table-gap";

const isSimpleSideRule = (border: CellBorderSpec | undefined): boolean =>
  hasVisibleBorder(border) &&
  tableCellBorderBands(border) === undefined &&
  tableCellBorderHatch(border) === undefined;

/**
 * Quarter turn a text flow puts on cell content.
 *
 * Keyed by flow, not by token: `ST_TextDirection` spells each of these six
 * flows twice, and the two spellings have to turn the same way. `lr` runs
 * bottom-to-top up the left edge, so it turns counter-clockwise; `rl` and
 * `lrV` run down the right edge and turn clockwise. `tb` and `tbV` are the
 * horizontal flows and do not turn at all.
 *
 * Total over the flows on purpose: a flow nobody mapped has to state its turn
 * here rather than silently falling back to horizontal.
 */
const CELL_TEXT_ROTATION_DEGREES = {
  tb: 0,
  tbV: 0,
  rl: 90,
  rlV: 90,
  lrV: 90,
  lr: -90,
} as const satisfies Record<TextDirectionFlow, number>;

type CellTextRotation = (typeof CELL_TEXT_ROTATION_DEGREES)[TextDirectionFlow];

/** The quarter turn a cell's `w:textDirection` puts on its content. */
export const cellTextRotationDegrees = (
  direction: TextDirection | undefined,
): CellTextRotation =>
  direction === undefined
    ? 0
    : CELL_TEXT_ROTATION_DEGREES[TEXT_DIRECTION_FLOW_BY_TOKEN[direction]];

/** A length of `percent` of the element's own box plus `px`. */
type InsetLength = { readonly percent: number; readonly px: number };

const insetLengthCss = ({ percent, px }: InsetLength): string => {
  if (percent === 0) {
    return `${px}px`;
  }
  return `calc(${percent}% ${px < 0 ? "-" : "+"} ${Math.abs(px)}px)`;
};

/** Where a cell's content element sits, in the cell's border box. */
type CellContentPlacement =
  | {
      readonly rotation: 0;
      /** The element's top-left corner. */
      readonly left: number;
      readonly top: number;
    }
  | {
      readonly rotation: 90 | -90;
      /** The point the element is centred on before it turns. */
      readonly centerX: number;
      readonly centerY: number;
    };

type CellContentClipPathOptions = {
  readonly placement: CellContentPlacement;
  /** The clip, from the top of the cell's border box. */
  readonly band: VisibleBand;
  readonly cellWidth: number;
};

/**
 * The `clip-path` that clips a cell's content element to the cell's width and
 * `band`. An inset is read in the element's own, unturned box, so a turned
 * element's insets swap axes.
 */
const cellContentClipPath = ({
  placement,
  band,
  cellWidth,
}: CellContentClipPathOptions): string => {
  let insets: readonly [InsetLength, InsetLength, InsetLength, InsetLength];
  switch (placement.rotation) {
    case 0: {
      const { left, top } = placement;
      insets = [
        { percent: 0, px: band.top - top },
        { percent: 100, px: left - cellWidth },
        { percent: 100, px: top - band.bottom },
        { percent: 0, px: -left },
      ];
      break;
    }
    case 90: {
      // Turned clockwise: the element's x runs down the cell, its y leftwards.
      const { centerX, centerY } = placement;
      insets = [
        { percent: 50, px: centerX - cellWidth },
        { percent: 50, px: centerY - band.bottom },
        { percent: 50, px: -centerX },
        { percent: 50, px: band.top - centerY },
      ];
      break;
    }
    case -90: {
      // Turned anticlockwise: the element's x runs up the cell, its y rightwards.
      const { centerX, centerY } = placement;
      insets = [
        { percent: 50, px: -centerX },
        { percent: 50, px: band.top - centerY },
        { percent: 50, px: centerX - cellWidth },
        { percent: 50, px: centerY - band.bottom },
      ];
      break;
    }
    default:
      placement satisfies never;
      return panic("unhandled cell content placement");
  }
  return `inset(${insets.map(insetLengthCss).join(" ")})`;
};

/**
 * Options for rendering a table fragment
 */
export type RenderTableFragmentOptions = {
  document?: Document;
  pageGeometry?: PageGeometry;
};

type PageContentPosition = {
  geometry: PageGeometry;
  x: number;
  y: number;
};

/**
 * Render cell content (paragraphs and nested tables)
 */
type RenderedCellContent = {
  content: HTMLElement;
  floatingLayers: HTMLElement[];
};

type RenderCellContentOptions = {
  cell: TableCell;
  cellMeasure: TableCellMeasure;
  context: RenderContext;
  doc: Document;
  contentWidthOverride?: number;
  pageContentPosition?: PageContentPosition;
  /** What of this content the page shows; a nested table outside it stays unbuilt. */
  visibleBand?: VisibleBand;
};

type CellContentClip = {
  top: number;
  bottom: number;
};

function renderCellContent({
  cell,
  cellMeasure,
  context,
  doc,
  contentWidthOverride,
  pageContentPosition,
  visibleBand,
}: RenderCellContentOptions): RenderedCellContent {
  const contentEl = doc.createElement("div");
  contentEl.className = TABLE_CLASS_NAMES.cellContent;
  contentEl.style.position = "relative";
  // Content width must account for cell padding since the cell uses border-box sizing.
  // Without this, content is wider than the available area, causing centering and
  // clipping issues (especially for nested tables).
  const contentWidth =
    contentWidthOverride ?? getTableCellContentWidth(cell, cellMeasure);
  const cellPadding = resolveTableCellPadding(cell);
  contentEl.style.width = `${contentWidth}px`;

  // Extract floating images from cell paragraphs
  const cellFloatingImages = getTableCellFloatingImages(
    cell,
    cellMeasure,
    contentWidth,
    pageContentPosition
      ? (run, paragraphY) => {
          const position = resolveAnchoredImagePosition(
            run,
            pageContentPosition.y + paragraphY,
            pageContentPosition.geometry,
          );
          return {
            x: position.x - pageContentPosition.x,
            y: position.y - pageContentPosition.y,
            side: position.side,
          };
        }
      : undefined,
  );

  // Build floating zones for measurement and render floating layer
  const floatingZones = buildTableCellFloatingZones(
    cellFloatingImages,
    contentWidth,
  );
  const floatingLayers: HTMLElement[] = [];
  if (cellFloatingImages.length > 0) {
    // Render floating image layer within the cell
    const floatingLayer = doc.createElement("div");
    floatingLayer.className = "layout-cell-floating-images-layer";
    floatingLayer.style.position = "absolute";
    floatingLayer.style.top = "0";
    floatingLayer.style.left = "0";
    floatingLayer.style.width = "100%";
    floatingLayer.style.height = "100%";
    floatingLayer.style.pointerEvents = "none";
    floatingLayer.style.zIndex = "10";
    floatingLayer.style.overflow = "visible";

    for (const img of cellFloatingImages) {
      const imgContainer = doc.createElement("div");
      imgContainer.className = LAYOUT_IMAGE_CLASSES.cellFloatingImage;
      imgContainer.style.position = "absolute";
      imgContainer.style.left = `${img.x}px`;
      imgContainer.style.top = `${img.y}px`;
      imgContainer.style.pointerEvents = "auto";
      writePaintedRange(imgContainer, img.pmStart, img.pmEnd);

      const imgEl = doc.createElement("img");
      applySanitizedImageSrc(imgEl, paintedImageSource(img));
      imgEl.style.width = `${img.width}px`;
      imgEl.style.height = `${img.height}px`;
      imgEl.style.display = "block";
      imgEl.style.maxWidth = "none";
      imgEl.style.maxHeight = "none";
      if (img.alt) {
        imgEl.alt = img.alt;
      }
      if (img.transform) {
        imgEl.style.transform = img.transform;
      }
      if (hasImageVisualAttrs(img)) {
        if (hasImageCrop(img)) {
          imgContainer.style.width = `${img.width}px`;
          imgContainer.style.height = `${img.height}px`;
          imgContainer.style.overflow = "hidden";
        }
        applyImageVisualAttrs(imgEl, img);
      }
      imgContainer.append(imgEl);
      floatingLayer.append(imgContainer);
    }

    floatingLayers.push(floatingLayer);
  }

  const flowState = createTableCellFlowState();
  let anchorParagraphY = 0;
  let floatingTextBoxesLayer: HTMLElement | undefined;
  for (let i = 0; i < cell.blocks.length; i++) {
    const block = cell.blocks[i];
    const measure = cellMeasure.blocks[i];

    if (block?.kind === "paragraph" && measure?.kind === "paragraph") {
      const paragraphBlock = block as ParagraphBlock;
      let paragraphMeasure = measure as ParagraphMeasure;

      // Re-measure when wrapping width changes or floating exclusions apply.
      if (floatingZones.length > 0 || contentWidthOverride !== undefined) {
        const previewState = { ...flowState };
        const preview = placeTableCellBlock(
          previewState,
          paragraphBlock,
          paragraphMeasure,
        );
        paragraphMeasure = measureParagraph(paragraphBlock, contentWidth, {
          fieldValues: measuredFieldValues(paragraphBlock, paragraphMeasure),
          floatingZones,
          paragraphYOffset: preview.contentTop,
        });
      }
      const placement = placeTableCellBlock(
        flowState,
        paragraphBlock,
        paragraphMeasure,
      );

      // Create synthetic fragment for the paragraph
      const syntheticFragment: ParagraphFragment = {
        kind: "paragraph",
        blockId: paragraphBlock.id,
        x: 0,
        y: 0,
        width: contentWidth,
        height: placement.contentHeight,
        fromLine: 0,
        toLine: paragraphMeasure.lines.length,
        ...(paragraphBlock.pmStart !== undefined
          ? { pmStart: paragraphBlock.pmStart }
          : {}),
        ...(paragraphBlock.pmEnd !== undefined
          ? { pmEnd: paragraphBlock.pmEnd }
          : {}),
      };

      // Consecutive paragraphs sharing border definitions and box edges form
      // one frame with an interior `w:between` rule (ECMA-376 §17.3.1.7,
      // §17.3.1.24).
      const previousBlock = cell.blocks[i - 1];
      const nextBlock = cell.blocks[i + 1];
      const prevParagraph =
        previousBlock?.kind === "paragraph"
          ? { block: previousBlock, gapPx: placement.leadingSpacing }
          : undefined;
      const nextParagraph =
        nextBlock?.kind === "paragraph" ? { block: nextBlock } : undefined;
      const inlinePictureSizing =
        cell.textDirection === "btLr"
          ? ("textColumnFit" as const)
          : ("authoredExtent" as const);
      const cellContext = {
        ...context,
        insideTableCell: true as const,
        inlinePictureOriginX: 0,
        inlinePictureViewport:
          cell.textDirection === "btLr"
            ? { left: 0, right: contentWidth }
            : {
                left: -cellPadding.left,
                right: contentWidth + cellPadding.right,
              },
        inlinePictureSizing,
      };
      const fragEl = renderParagraphFragment(
        syntheticFragment,
        paragraphBlock,
        paragraphMeasure,
        cellContext,
        {
          document: doc,
          leadingSpacingIncludedInFragment: true,
          ...(prevParagraph !== undefined ? { prevParagraph } : {}),
          ...(nextParagraph !== undefined ? { nextParagraph } : {}),
        },
      );

      fragEl.style.position = "relative";
      fragEl.style.boxSizing = "border-box";
      fragEl.style.height = `${placement.leadingSpacing + placement.contentHeight}px`;
      if (placement.leadingSpacing > 0) {
        fragEl.style.paddingTop = `${placement.leadingSpacing}px`;
      }
      contentEl.append(fragEl);
      anchorParagraphY = placement.contentTop;
    } else if (block?.kind === "table" && measure?.kind === "table") {
      // Nested table - render in normal document flow.
      // Avoid cumulative marginTop offsets here: cell content already flows vertically,
      // and compounding offsets can produce enormous heights on deeply nested tables.
      const tableBlock = block as TableBlock;
      const tableMeasure = measure as TableMeasure;
      const placement = placeTableCellBlock(
        flowState,
        tableBlock,
        tableMeasure,
      );
      if (
        isOutsideBand(
          visibleBand,
          placement.top,
          placement.contentTop + placement.contentHeight,
        )
      ) {
        const unbuilt = doc.createElement("div");
        unbuilt.style.height = `${placement.leadingSpacing + placement.contentHeight}px`;
        contentEl.append(unbuilt);
        anchorParagraphY = flowState.height;
        continue;
      }

      const nestedTableEl = renderNestedTable(
        tableBlock,
        tableMeasure,
        context,
        doc,
        contentWidth,
        visibleBand && bandFromOrigin(visibleBand, placement.contentTop),
      );
      nestedTableEl.style.position = "relative";
      if (placement.leadingSpacing > 0) {
        const spacer = doc.createElement("div");
        spacer.style.height = `${placement.leadingSpacing}px`;
        contentEl.append(spacer);
      }
      contentEl.append(nestedTableEl);
      // A standalone anchored shape after a nested table belongs to a
      // shape-only host paragraph at the current flow position. That host is
      // omitted from the ProseMirror cell, so the nested table's bottom is the
      // anchor Y for the following floating text box.
      anchorParagraphY = flowState.height;
    } else if (block?.kind === "textBox" && measure?.kind === "textBox") {
      const textBoxBlock = block as TextBoxBlock;
      const textBoxMeasure = measure as TextBoxMeasure;
      const syntheticFragment: TextBoxFragment = {
        kind: "textBox",
        blockId: textBoxBlock.id,
        x: 0,
        y: 0,
        width: textBoxMeasure.width,
        height: textBoxMeasure.height,
        ...(textBoxBlock.pmStart !== undefined
          ? { pmStart: textBoxBlock.pmStart }
          : {}),
        ...(textBoxBlock.pmEnd !== undefined
          ? { pmEnd: textBoxBlock.pmEnd }
          : {}),
      };
      const textBoxEl = renderTextBoxFragment(
        syntheticFragment,
        textBoxBlock,
        textBoxMeasure,
        { ...context, insideTableCell: true },
        { document: doc, renderTable: renderNestedTable },
      );

      if (isFloatingTextBoxBlock(textBoxBlock)) {
        floatingTextBoxesLayer ??= createCellFloatingTextBoxesLayer(doc);
        textBoxEl.style.left = `${resolveCellTextBoxX(textBoxBlock, contentWidth)}px`;
        textBoxEl.style.top = `${anchorParagraphY + resolveCellTextBoxY(textBoxBlock)}px`;
        textBoxEl.style.pointerEvents = "auto";
        floatingTextBoxesLayer.append(textBoxEl);
        continue;
      }

      const placement = placeTableCellBlock(
        flowState,
        textBoxBlock,
        textBoxMeasure,
      );
      if (placement.leadingSpacing > 0) {
        const spacer = doc.createElement("div");
        spacer.style.height = `${placement.leadingSpacing}px`;
        contentEl.append(spacer);
      }
      textBoxEl.style.position = "relative";
      textBoxEl.style.left = "0";
      textBoxEl.style.top = "0";
      contentEl.append(textBoxEl);
      anchorParagraphY = flowState.height;
    }
  }
  contentEl.style.height = `${finishTableCellFlow(flowState)}px`;

  if (floatingTextBoxesLayer) {
    floatingLayers.push(floatingTextBoxesLayer);
  }

  return {
    content: contentEl,
    floatingLayers,
  };
}

function createCellFloatingTextBoxesLayer(doc: Document): HTMLElement {
  const layer = doc.createElement("div");
  layer.className = "layout-cell-floating-text-boxes-layer";
  layer.style.position = "absolute";
  layer.style.inset = "0";
  layer.style.pointerEvents = "none";
  layer.style.zIndex = "10";
  layer.style.overflow = "visible";
  return layer;
}

function resolveCellTextBoxX(
  block: TextBoxBlock,
  contentWidth: number,
): number {
  const horizontal = block.position?.horizontal;
  if (horizontal?.posOffset !== undefined) {
    return emuToPixels(horizontal.posOffset);
  }
  if (horizontal?.align === "center") {
    return (contentWidth - block.width) / 2;
  }
  if (horizontal?.align === "right" || horizontal?.align === "outside") {
    return contentWidth - block.width;
  }
  return 0;
}

function resolveCellTextBoxY(block: TextBoxBlock): number {
  const vertical = block.position?.vertical;
  if (vertical?.posOffset !== undefined) {
    return emuToPixels(vertical.posOffset);
  }
  return 0;
}

/**
 * Render a nested table (within a cell). A `visibleBand` builds only the rows
 * that band shows; the table keeps its full height, so the rest of the cell
 * flows the same.
 */
export function renderNestedTable(
  block: TableBlock,
  measure: TableMeasure,
  context: RenderContext,
  doc: Document,
  frameWidth: number = context.contentWidth ?? measure.totalWidth,
  visibleBand?: VisibleBand,
): HTMLElement {
  const tableEl = doc.createElement("div");
  tableEl.className = `${TABLE_CLASS_NAMES.table} layout-nested-table`;

  // Positioning (relative, not absolute)
  tableEl.style.position = "relative";
  tableEl.style.width = `${measure.totalWidth}px`;
  tableEl.style.display = "block";

  const placement = resolveTableInlinePlacement(block);
  const tableInlineOffset = resolveTableInlineOffset({
    table: block,
    frameWidth,
    tableWidth: measure.totalWidth,
  });
  if (placement.alignment === "center") {
    tableEl.style.marginLeft = "auto";
    tableEl.style.marginRight = "auto";
  } else if (placement.alignment === "right") {
    tableEl.style.marginLeft = "auto";
    tableEl.style.marginRight = `${placement.offset}px`;
  } else {
    tableEl.style.marginLeft = `${placement.offset}px`;
  }

  // Store metadata
  tableEl.dataset["blockId"] = String(block.id);

  writePaintedRange(tableEl, block.pmStart, block.pmEnd);

  // Build row Y positions for rowSpan height calculation
  const rowYPositions: number[] = [];
  let yPos = 0;
  for (const i_item of measure.rows) {
    rowYPositions.push(yPos);
    yPos += i_item.height;
  }
  rowYPositions.push(yPos);

  // Render all rows
  const keepCellUnwrapped = (cell: TableCell) =>
    tableCellKeepsNoWrap(block, cell);
  const cellGrid = buildTableCellGrid(block.rows, measure.columnWidths.length);
  const cellPlacements = buildTableCellPlacements({
    grid: cellGrid,
    columnWidths: measure.columnWidths,
    bidi: block.bidi === true,
    cellSpacing: block.cellSpacing,
  });
  let y = 0;
  let paintedRow = false;
  for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex++) {
    const row = block.rows[rowIndex];
    const rowMeasure = measure.rows[rowIndex];

    if (!row || !rowMeasure) {
      continue;
    }
    if (
      row.hidden ||
      isOutsideBand(
        visibleBand,
        y,
        tableRowPaintBottom(row, rowIndex, rowYPositions),
      )
    ) {
      y += rowMeasure.height;
      continue;
    }

    const rowEl = renderTableRow({
      row,
      rowMeasure,
      rowIndex,
      y,
      columnWidths: measure.columnWidths,
      totalRows: block.rows.length,
      context,
      doc,
      rowYPositions,
      rowAbove: tableRowAbove({
        rowIndex,
        fromRow: 0,
        repeatedHeaderRow: undefined,
        firstShown: !paintedRow,
        rowTop: y,
        visibleBand,
      }),
      bidi: block.bidi === true,
      keepCellUnwrapped,
      cellGrid,
      cellPlacements,
      cellSpacing: block.cellSpacing,
      ...(visibleBand ? { visibleBand: bandFromOrigin(visibleBand, y) } : {}),
      inlineOffset:
        resolveTableInlineOffset({
          table: block,
          rowJustification: row.justification,
          frameWidth,
          tableWidth: measure.totalWidth,
        }) - tableInlineOffset,
    });
    tableEl.append(rowEl);
    paintedRow = true;
    y += rowMeasure.height;
  }

  tableEl.style.height = `${y}px`;

  return tableEl;
}

/**
 * Apply a single border to an element.
 */
type CellBorderPaintOptions = {
  side: TableBorderSide;
  border: CellBorderSpec | undefined;
  paddingPx?: number;
};

const BORDER_BOX_SIDES = {
  top: { border: "borderTop", padding: "paddingTop" },
  right: { border: "borderRight", padding: "paddingRight" },
  bottom: { border: "borderBottom", padding: "paddingBottom" },
  left: { border: "borderLeft", padding: "paddingLeft" },
} as const;

const prependBackgroundLayer = (existing: string, layer: string): string =>
  existing ? `${layer}, ${existing}` : layer;

type EdgeGradientOptions = {
  readonly border: CellBorderSpec;
  readonly horizontal: boolean;
  /** The edge's band, `tableCellEdgeInset`. */
  readonly widthPx: number;
};

/**
 * An edge thinner than a pixel: CSS widens a fractional border width to a
 * device pixel, so a band keeps the width the display list strokes.
 */
function subPixelEdgeGradient({
  border,
  horizontal,
  widthPx,
}: EdgeGradientOptions): string {
  const color = border.color ?? "#000000";
  const pattern =
    border.style === undefined
      ? "solid"
      : CSS_BORDER_STROKE_PATTERNS[border.style];
  switch (pattern) {
    case "dashed":
    case "dotted": {
      const { dash, gap } = STROKE_DASH_FACTORS[pattern];
      return repeatingStrokeGradient({
        color,
        direction: horizontal ? "to right" : "to bottom",
        dashArrayPx: [widthPx * dash, widthPx * gap],
      });
    }
    // A double rule thinner than a pixel cannot show its gap.
    case "solid":
    case "double":
    case "none":
      return `linear-gradient(${color}, ${color})`;
    default:
      pattern satisfies never;
      return panic(`unknown table border pattern ${String(pattern)}`);
  }
}

/**
 * What paints a cell edge in its band, or `undefined` for an edge a CSS
 * border draws at exactly that width.
 */
function authoredEdgeGradient({
  border,
  horizontal,
  widthPx,
}: EdgeGradientOptions): string | undefined {
  const hatch = tableCellBorderHatch(border);
  if (hatch) {
    return diagonalHatchGradient(border.color ?? "#000000", hatch.hatch);
  }
  const dash = tableCellBorderDash(border);
  if (dash) {
    return repeatingStrokeGradient({
      color: border.color ?? "#000000",
      direction: horizontal ? "to right" : "to bottom",
      dashArrayPx: dash.dashArrayPx,
    });
  }
  const strokeBand = tableCellBorderBands(border);
  if (!strokeBand) {
    return widthPx === resolveCssBorderStroke(border).width
      ? undefined
      : subPixelEdgeGradient({ border, horizontal, widthPx });
  }
  const stops = [];
  let endPx = 0;
  for (const { color, offsetPx, widthPx: bandPx } of strokeBand.bands) {
    if (offsetPx > endPx) stops.push(`transparent ${endPx}px ${offsetPx}px`);
    endPx = offsetPx + bandPx;
    stops.push(
      `rgb(${color.r}, ${color.g}, ${color.b}) ${offsetPx}px ${endPx}px`,
    );
  }
  return `linear-gradient(to ${horizontal ? "bottom" : "right"}, ${stops.join(", ")})`;
}

/**
 * How a painted edge moves an absolutely positioned child's origin (the
 * padding box): a CSS border moves the padding box itself, a background band
 * widens the padding inside it.
 */
type AppliedBorder = {
  readonly cssBorderPx: number;
  readonly bandPx: number;
};

const NO_APPLIED_BORDER: AppliedBorder = { cssBorderPx: 0, bandPx: 0 };

function applyBorder(
  el: HTMLElement,
  { side, border, paddingPx = 0 }: CellBorderPaintOptions,
): AppliedBorder {
  const props = BORDER_BOX_SIDES[side];
  if (!border || !paintsCssBorder(border.style)) {
    el.style[props.border] = "none";
    return NO_APPLIED_BORDER;
  }
  const horizontal = side === "top" || side === "bottom";
  const widthPx = tableCellEdgeInset(border);
  const gradient = authoredEdgeGradient({ border, horizontal, widthPx });
  if (gradient === undefined) {
    el.style[props.border] = borderStrokeToCss(border);
    return { cssBorderPx: widthPx, bandPx: 0 };
  }
  // CSS rounds border widths, so reserve the precise stroke band in the
  // border box with padding and paint the strokes on top of the cell fill.
  el.style[props.border] = "none";
  el.style[props.padding] = `${paddingPx + widthPx}px`;
  el.style.backgroundOrigin = "border-box";
  el.style.backgroundClip = "border-box";
  el.style.backgroundRepeat = "no-repeat";
  el.style.backgroundImage = prependBackgroundLayer(
    el.style.backgroundImage,
    gradient,
  );
  el.style.backgroundPosition = prependBackgroundLayer(
    el.style.backgroundPosition,
    side,
  );
  el.style.backgroundSize = prependBackgroundLayer(
    el.style.backgroundSize,
    horizontal ? `100% ${widthPx}px` : `${widthPx}px 100%`,
  );
  return { cssBorderPx: 0, bandPx: widthPx };
}

type CellDiagonalDirection =
  "top-left-to-bottom-right" | "top-right-to-bottom-left";

type RenderCellDiagonalBorderOptions = {
  border: CellBorderSpec | undefined;
  direction: CellDiagonalDirection;
  cellWidth: number;
  cellHeight: number;
  doc: Document;
};

function renderCellDiagonalBorder({
  border,
  direction,
  cellWidth,
  cellHeight,
  doc,
}: RenderCellDiagonalBorderOptions): HTMLElement | null {
  if (!hasVisibleBorder(border)) {
    return null;
  }

  const line = doc.createElement("div");
  const strokeWidth = paintedStrokeWidth(border?.width);
  const color = border?.color ?? "#000000";
  const length = Math.hypot(cellWidth, cellHeight);
  const angle = Math.atan2(cellHeight, cellWidth);

  line.className = CELL_DIAGONAL_BORDER_CLASS;
  line.dataset["direction"] = direction;
  line.style.position = "absolute";
  line.style.left = "0";
  line.style.top =
    direction === "top-left-to-bottom-right"
      ? `${-strokeWidth / 2}px`
      : `${cellHeight - strokeWidth / 2}px`;
  line.style.width = `${length}px`;
  line.style.height = `${strokeWidth}px`;
  line.style.transformOrigin = "0 50%";
  line.style.transform = `rotate(${direction === "top-left-to-bottom-right" ? angle : -angle}rad)`;
  line.style.pointerEvents = "none";
  line.style.zIndex = "1";

  switch (border?.style) {
    case "dashed":
      line.style.backgroundImage = `repeating-linear-gradient(to right, ${color} 0, ${color} ${strokeWidth * 3}px, transparent ${strokeWidth * 3}px, transparent ${strokeWidth * 5}px)`;
      break;
    case "dotted":
      line.style.backgroundImage = `radial-gradient(circle at ${strokeWidth / 2}px 50%, ${color} ${strokeWidth / 2}px, transparent ${strokeWidth / 2}px)`;
      line.style.backgroundSize = `${strokeWidth * 2}px ${strokeWidth}px`;
      break;
    case "double":
      line.style.backgroundImage = `linear-gradient(to bottom, ${color} 0, ${color} 33%, transparent 33%, transparent 67%, ${color} 67%, ${color} 100%)`;
      break;
    default:
      line.style.backgroundColor = color;
      break;
  }

  return line;
}

/**
 * Render a single table cell
 */
type RenderTableCellOptions = {
  cell: TableCell;
  cellMeasure: TableCellMeasure;
  x: number;
  /** Top of the cell box inside its row (the `w:tblCellSpacing` inset). */
  y?: number;
  width: number;
  rowHeight: number;
  /** The border bands layout reserved in the box (`getTableCellBorderInsets`). */
  borderInsets: TableCellBorderInsets;
  borderFlags: {
    drawTop: boolean;
    drawBottom: boolean;
    isLastRow: boolean;
    drawLeft: boolean;
    drawRight?: boolean;
    isLastCol: boolean;
  };
  sideSegments?: readonly TableCellSideSegment[];
  collapsedLeftInsetPx?: number;
  keepUnwrapped: boolean;
  context: RenderContext;
  doc: Document;
  contentClip?: CellContentClip;
  /** What of this cell box the page shows; nested rows outside it stay unbuilt. */
  visibleBand?: VisibleBand;
  pageContentPosition?: PageContentPosition;
};

function renderTableCell({
  cell,
  cellMeasure,
  x,
  y = 0,
  width,
  rowHeight,
  borderInsets,
  borderFlags,
  sideSegments,
  collapsedLeftInsetPx = 0,
  keepUnwrapped,
  context,
  doc,
  contentClip,
  visibleBand,
  pageContentPosition,
}: RenderTableCellOptions): HTMLElement {
  const cellEl = doc.createElement("div");
  cellEl.className = TABLE_CLASS_NAMES.cell;

  // Positioning
  cellEl.style.position = "absolute";
  cellEl.style.left = `${x}px`;
  cellEl.style.top = `${y}px`;
  cellEl.style.width = `${width}px`;
  cellEl.style.height = `${rowHeight}px`;
  cellEl.style.boxSizing = "border-box";
  // Use per-cell padding from DOCX margins, default to Word's visual rendering
  const {
    top: padTop,
    right: padRight,
    bottom: padBottom,
    left: padLeft,
  } = resolveTableCellPadding(cell);
  const effectivePadLeft = padLeft + collapsedLeftInsetPx;
  cellEl.style.padding = `${padTop}px ${padRight}px ${padBottom}px ${effectivePadLeft}px`;

  // Apply borders - use cell borders if available, otherwise no border
  const topBorder = effectiveCellTopBorder(cell);
  const bottomBorder = effectiveCellBottomBorder(cell);
  const paintSideSegments =
    sideSegments !== undefined && sideSegments.length > 0;
  let appliedTop = NO_APPLIED_BORDER;
  let appliedBottom = NO_APPLIED_BORDER;
  let appliedLeft = NO_APPLIED_BORDER;
  let appliedRight = NO_APPLIED_BORDER;
  if (cell.borders || cell.rowBorders) {
    // Collapse shared borders to avoid double-thick lines.
    // Strategy: "bottom wins" for rows, "right wins" for columns.
    // Each cell's bottom border represents the shared edge with the row below.
    // Each cell's right border represents the shared edge with the column to its right.
    // Top/left edges are retained when the adjacent cell does not already
    // own the shared edge. This also preserves partial boxes that begin inside
    // a table instead of limiting those sides to the table perimeter.
    if (borderFlags.drawTop) {
      appliedTop = applyBorder(cellEl, {
        side: "top",
        border: topBorder,
        paddingPx: padTop,
      });
    }
    if (borderFlags.drawBottom) {
      appliedBottom = applyBorder(cellEl, {
        side: "bottom",
        border: bottomBorder,
        paddingPx: padBottom,
      });
    }
    if (!paintSideSegments) {
      if (borderFlags.drawLeft) {
        appliedLeft = applyBorder(cellEl, {
          side: "left",
          border: cell.borders?.left,
          paddingPx: effectivePadLeft,
        });
      }
      if (borderFlags.drawRight !== false) {
        appliedRight = applyBorder(cellEl, {
          side: "right",
          border: cell.borders?.right,
          paddingPx: padRight,
        });
      }
    }
  }
  // No default border - cells without explicit borders should be borderless

  // Background color
  if (cell.background) {
    setAuthoredBackgroundColor(cellEl.style, cell.background);
    const automaticTextColor = getAutomaticTextColorForBackground(
      cell.background,
    );
    if (automaticTextColor) {
      setAuthoredTextColor(cellEl.style, automaticTextColor);
    }
  }

  // `w:noWrap` (§17.4.30): forbid soft-wrapping inside the cell. This applies
  // only when the columns can grow to honor it (auto-width table); measurement
  // then collapses the cell to a single MeasuredLine (see NO_WRAP_MEASURE_WIDTH)
  // and this style is the inline-content guard that stops the browser from
  // re-wrapping the single line div (e.g. user zoom, font fallback widening).
  // When the columns are pinned Word cannot honor `w:noWrap`, so measurement
  // wrapped the cell; emitting `nowrap` here would collapse those lines and
  // desync the painted height from the measured height. eigenpal #424.
  if (keepUnwrapped) {
    cellEl.style.whiteSpace = "nowrap";
  }

  // Render cell content
  const cellTextRotation = cellTextRotationDegrees(cell.textDirection);
  const contentWidthOverride =
    cellTextRotation === 0
      ? undefined
      : Math.max(1, rowHeight - padTop - padBottom);
  const contentBox = tableCellContentBox({
    cell,
    measuredHeight: cellMeasure.height,
    boxHeight: rowHeight,
    insets: borderInsets,
  });
  // The content's origin from the cell's border-box corner. The content, its
  // floating layers and page-anchored floats all place from it; absolutely
  // positioned children measure from the padding box, inside the CSS borders.
  const contentOrigin = {
    x: appliedLeft.cssBorderPx + appliedLeft.bandPx + effectivePadLeft,
    y: contentBox.contentTop,
  };
  const contentLeftInPaddingBox = contentOrigin.x - appliedLeft.cssBorderPx;
  const contentTopInPaddingBox = contentOrigin.y - appliedTop.cssBorderPx;
  // Turned content centres between the edge bands, wherever each band is
  // painted (CSS border or background), as the display list turns it.
  const turnCenter = {
    x:
      (width +
        appliedLeft.cssBorderPx +
        appliedLeft.bandPx -
        appliedRight.cssBorderPx -
        appliedRight.bandPx) /
      2,
    y:
      (rowHeight +
        appliedTop.cssBorderPx +
        appliedTop.bandPx -
        appliedBottom.cssBorderPx -
        appliedBottom.bandPx) /
      2,
  };
  const contentBand =
    visibleBand && cellTextRotation === 0
      ? bandFromOrigin(visibleBand, contentBox.contentTop)
      : undefined;
  const renderedContent = renderCellContent({
    cell,
    cellMeasure,
    context,
    doc,
    ...(contentBand ? { visibleBand: contentBand } : {}),
    ...(contentWidthOverride !== undefined ? { contentWidthOverride } : {}),
    ...(pageContentPosition
      ? {
          pageContentPosition: {
            geometry: pageContentPosition.geometry,
            x: pageContentPosition.x + contentOrigin.x,
            y: pageContentPosition.y + contentOrigin.y,
          },
        }
      : {}),
  });
  renderedContent.content.style.position = "absolute";
  if (cellTextRotation === 0) {
    // Stated, so the content does not take its static position from the
    // inline direction of an ancestor.
    renderedContent.content.style.left = `${contentLeftInPaddingBox}px`;
    renderedContent.content.style.top = `${contentTopInPaddingBox}px`;
  } else {
    renderedContent.content.style.left = `${turnCenter.x - appliedLeft.cssBorderPx}px`;
    renderedContent.content.style.top = `${turnCenter.y - appliedTop.cssBorderPx}px`;
    renderedContent.content.style.transform = `translate(-50%, -50%) rotate(${cellTextRotation}deg)`;
  }
  // The cell box itself clips nothing: the content element alone is clipped,
  // to the band the display list clips to, so the cell's own floating
  // layers paint above it unclipped.
  renderedContent.content.style.clipPath = cellContentClipPath({
    placement:
      cellTextRotation === 0
        ? {
            rotation: cellTextRotation,
            left: contentOrigin.x,
            top: contentOrigin.y,
          }
        : {
            rotation: cellTextRotation,
            centerX: turnCenter.x,
            centerY: turnCenter.y,
          },
    band: contentClip
      ? intersectBands(contentBox.clip, contentClip)
      : contentBox.clip,
    cellWidth: width,
  });
  cellEl.append(renderedContent.content);
  if (paintSideSegments) {
    for (const segment of sideSegments) {
      const segEl = doc.createElement("div");
      segEl.className = CELL_SIDE_BORDER_SEGMENT_CLASS;
      segEl.dataset["memberRowIndex"] = String(segment.rowIndex);
      segEl.style.position = "absolute";
      segEl.style.left = "0";
      segEl.style.top = `${segment.topOffset}px`;
      segEl.style.width = `${width}px`;
      segEl.style.height = `${segment.height}px`;
      segEl.style.boxSizing = "border-box";
      segEl.style.pointerEvents = "none";
      segEl.style.zIndex = "1";
      if (segment.drawLeft) {
        applyBorder(segEl, { side: "left", border: segment.left });
      }
      applyBorder(segEl, { side: "right", border: segment.right });
      cellEl.append(segEl);
    }
  }
  const topLeftToBottomRight = renderCellDiagonalBorder({
    border: cell.borders?.topLeftToBottomRight,
    direction: "top-left-to-bottom-right",
    cellWidth: width,
    cellHeight: rowHeight,
    doc,
  });
  if (topLeftToBottomRight) {
    cellEl.append(topLeftToBottomRight);
  }
  const topRightToBottomLeft = renderCellDiagonalBorder({
    border: cell.borders?.topRightToBottomLeft,
    direction: "top-right-to-bottom-left",
    cellWidth: width,
    cellHeight: rowHeight,
    doc,
  });
  if (topRightToBottomLeft) {
    cellEl.append(topRightToBottomLeft);
  }
  for (const floatingLayer of renderedContent.floatingLayers) {
    floatingLayer.style.left = `${contentLeftInPaddingBox}px`;
    floatingLayer.style.top = `${contentTopInPaddingBox}px`;
    cellEl.append(floatingLayer);
  }

  // Store PM positions for selection
  if (cell.blocks.length > 0) {
    const firstBlock = cell.blocks.at(0);
    const lastBlock = cell.blocks.at(-1);
    const pmStart =
      firstBlock !== undefined && "pmStart" in firstBlock
        ? firstBlock.pmStart
        : undefined;
    writePaintedRange(
      cellEl,
      pmStart,
      lastBlock && "pmEnd" in lastBlock ? lastBlock.pmEnd : undefined,
    );
  }

  return cellEl;
}

const hasVisibleBorder = (border: CellBorderSpec | undefined): boolean =>
  border !== undefined && paintsCssBorder(border.style);

const isMinimumHeightRow = (
  row: TableBlock["rows"][number] | undefined,
): boolean => row?.height !== undefined && row.heightRule !== "exact";

const rowHasVerticalMerge = (
  row: TableBlock["rows"][number] | undefined,
): boolean => row?.cells.some((cell) => (cell.rowSpan ?? 1) > 1) === true;

const continuationRowBottomBorderOffsets = (
  fragment: TableFragment,
  block: TableBlock,
  measure: TableMeasure,
  cellGrid: TableCellGrid,
): number[] => {
  const rowHeights = measure.rows
    .slice(fragment.fromRow, fragment.toRow)
    .map(({ height }) => height);
  const fragmentHasVerticalMerge = block.rows
    .slice(fragment.fromRow, fragment.toRow)
    .some(
      (row, fragmentRowIndex) =>
        rowHasVerticalMerge(row) ||
        (cellGrid.occupiedColumnsByRow.get(fragment.fromRow + fragmentRowIndex)
          ?.size ?? 0) > 0,
    );
  if (
    fragment.continuesFromPrev !== true ||
    fragment.headerRowCount ||
    fragment.topClip !== undefined ||
    fragment.bottomClip !== undefined ||
    fragmentHasVerticalMerge
  ) {
    return rowHeights.map(() => 0);
  }

  const snapAfterRow = rowHeights.slice(0, -1).map((_, fragmentRowIndex) => {
    const rowIndex = fragment.fromRow + fragmentRowIndex;
    const row = block.rows[rowIndex];
    const nextRow = block.rows[rowIndex + 1];
    return (
      isMinimumHeightRow(row) &&
      isMinimumHeightRow(nextRow) &&
      !rowHasVerticalMerge(row) &&
      !rowHasVerticalMerge(nextRow) &&
      row?.cells.some((cell) => hasVisibleBorder(cell.borders?.bottom)) === true
    );
  });
  if (!snapAfterRow.some(Boolean)) {
    return rowHeights.map(() => 0);
  }
  return ownedRowBottomBorderOffsets({
    origin: fragment.y,
    rowHeights,
    snapAfterRow,
  });
};

/**
 * Render a table row with rowSpan support
 */
type RenderTableRowOptions = {
  row: TableBlock["rows"][number];
  rowMeasure: TableMeasure["rows"][number];
  rowIndex: number;
  y: number;
  columnWidths: number[];
  totalRows: number;
  context: RenderContext;
  doc: Document;
  rowYPositions?: number[];
  rowAbove: TableRowAbove;
  bidi?: boolean;
  centerSideOnGrid?: boolean;
  keepCellUnwrapped: (cell: TableCell) => boolean;
  cellGrid: TableCellGrid;
  cellPlacements: TableCellPlacements;
  cellSpacing?: number | undefined;
  contentClip?: CellContentClip;
  cellBands?: readonly { top: number; bottom: number }[];
  visibleBand?: VisibleBand;
  pageContentPosition?: PageContentPosition;
  inlineOffset?: number;
  bottomBorderOffset?: number;
};

function renderTableRow({
  row,
  rowMeasure,
  rowIndex,
  y,
  columnWidths,
  totalRows,
  context,
  doc,
  rowYPositions,
  rowAbove,
  bidi = false,
  centerSideOnGrid = false,
  keepCellUnwrapped,
  cellGrid,
  cellPlacements,
  cellSpacing,
  contentClip,
  cellBands,
  visibleBand,
  pageContentPosition,
  inlineOffset = 0,
  bottomBorderOffset = 0,
}: RenderTableRowOptions): HTMLElement {
  const bordersSeparated = (cellSpacing ?? 0) > 0;
  const rowEl = doc.createElement("div");
  rowEl.className = TABLE_CLASS_NAMES.row;

  // Positioning
  rowEl.style.position = "absolute";
  rowEl.style.left = `${inlineOffset}px`;
  rowEl.style.top = `${y}px`;
  rowEl.style.width = "100%";
  rowEl.style.height = `${rowMeasure.height}px`;

  // Data attributes
  rowEl.dataset["rowIndex"] = String(rowIndex);

  // The table's shading fills the cell-spacing gaps under the cells' own
  // fills; an unshaded cell is left as a hole.
  if (row.gapFill !== undefined && rowYPositions) {
    for (const rect of tableRowGapRects({
      rowCount: totalRows,
      rowIndex,
      rowTops: rowYPositions,
      grid: cellGrid,
      placements: cellPlacements,
      columnWidths,
      cellSpacing,
      bidi,
    })) {
      const gapEl = doc.createElement("div");
      gapEl.className = TABLE_GAP_CLASS;
      gapEl.style.position = "absolute";
      gapEl.style.left = `${rect.x}px`;
      gapEl.style.top = `${rect.y}px`;
      gapEl.style.width = `${rect.width}px`;
      gapEl.style.height = `${rect.height}px`;
      setAuthoredBackgroundColor(gapEl.style, row.gapFill);
      gapEl.style.pointerEvents = "none";
      rowEl.append(gapEl);
    }
  }

  for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex++) {
    const cell = row.cells[cellIndex];
    const cellMeasure = rowMeasure.cells[cellIndex];

    if (!cell || !cellMeasure) {
      continue;
    }

    const placement = cellPlacements.get(cell);
    if (!placement) {
      continue;
    }
    const {
      sourceColumn: columnIndex,
      columnSpan: colSpan,
      left: cellLeft,
      width,
    } = placement;
    const rowSpan = cell.rowSpan ?? 1;

    // Calculate cell height - for spanning cells, use total height of spanned rows
    let cellHeight = rowMeasure.height;
    if (rowSpan > 1 && rowYPositions) {
      cellHeight = 0;
      for (
        let r = rowIndex;
        r < rowIndex + rowSpan && r < rowYPositions.length - 1;
        r++
      ) {
        cellHeight += (rowYPositions[r + 1] ?? 0) - (rowYPositions[r] ?? 0);
      }
      // Fallback if rowYPositions doesn't have enough entries
      if (cellHeight === 0) {
        cellHeight = rowMeasure.height * rowSpan;
      }
    }

    const isLastRow = rowIndex + rowSpan >= totalRows;
    // Outer-border sides are visual: in RTL the logical last column is the
    // visual first (leftmost), so swap which cell draws the left/right border.
    const atLogicalStart = columnIndex === 0;
    const atLogicalEnd = columnIndex + colSpan >= columnWidths.length;
    const isFirstCol = bidi ? atLogicalEnd : atLogicalStart;
    const isLastCol = bidi ? atLogicalStart : atLogicalEnd;
    const leftNeighborColumn = bidi ? columnIndex + colSpan : columnIndex - 1;
    const leftCell = getSourceCellAt(cellGrid, rowIndex, leftNeighborColumn);
    // Spaced cells share no edge, so each one paints all four of its own.
    const drawTop = tableCellPaintsTopEdge({
      bordersSeparated,
      ...tableCellNeighbourAbove(cellGrid, rowAbove, columnIndex),
    });
    const drawLeft =
      bordersSeparated ||
      isFirstCol ||
      !hasVisibleBorder(
        effectiveCellSideBorderAt(cellGrid, leftCell, "right", rowIndex),
      );
    const spacing = getTableCellSpacingInsetsY(
      cellSpacing,
      rowIndex,
      rowSpan,
      totalRows,
    );
    const boxHeight = Math.max(0, cellHeight - spacing.top - spacing.bottom);
    const cellClip = cellBands?.[cellIndex] ?? contentClip;
    const boxClip = cellClip
      ? {
          top: cellClip.top - spacing.top,
          bottom: cellClip.bottom - spacing.top,
        }
      : undefined;

    const sideSegments =
      rowSpan > 1 && rowYPositions && cell.rowBorders !== undefined
        ? buildTableCellSideSegments({
            cell,
            rowIndex,
            rowSpan,
            rowTops: rowYPositions,
            spacingTop: spacing.top,
            boxHeight,
            grid: cellGrid,
            leftNeighborColumn,
            isFirstColumn: isFirstCol,
            bordersSeparated,
          })
        : undefined;
    const firstSegment = sideSegments?.[0];
    const collapsedLeftInsetPx = collapsedInteriorLeftBorderInset({
      bordersSeparated,
      isFirstColumn: isFirstCol,
      drawLeft: firstSegment ? firstSegment.drawLeft : drawLeft,
      bidi,
      ownLeftBorder: firstSegment
        ? firstSegment.left
        : effectiveCellSideBorderAt(cellGrid, cell, "left", rowIndex),
    });
    const centerSimpleLeft =
      centerSideOnGrid &&
      !bordersSeparated &&
      !sideSegments &&
      drawLeft &&
      isSimpleSideRule(cell.borders?.left);
    const centerSimpleRight =
      centerSideOnGrid &&
      !bordersSeparated &&
      !sideSegments &&
      isSimpleSideRule(cell.borders?.right);
    const effectiveBottom = effectiveCellBottomBorder(cell);
    const paintBottomBorderSeparately =
      bottomBorderOffset > 0 && hasVisibleBorder(effectiveBottom);
    const cellEl = renderTableCell({
      cell,
      cellMeasure,
      x: cellLeft,
      y: spacing.top,
      width,
      rowHeight: boxHeight,
      borderInsets: getTableCellBorderInsets({
        grid: cellGrid,
        cell,
        rowIndex,
        bordersSeparated,
      }),
      borderFlags: {
        drawTop,
        drawBottom: !paintBottomBorderSeparately,
        isLastRow,
        drawLeft: drawLeft && !centerSimpleLeft,
        drawRight: !centerSimpleRight,
        isLastCol,
      },
      ...(sideSegments && sideSegments.length > 0 ? { sideSegments } : {}),
      collapsedLeftInsetPx,
      keepUnwrapped: keepCellUnwrapped(cell),
      context,
      doc,
      ...(boxClip ? { contentClip: boxClip } : {}),
      ...(visibleBand
        ? { visibleBand: bandFromOrigin(visibleBand, spacing.top) }
        : {}),
      ...(pageContentPosition
        ? {
            pageContentPosition: {
              geometry: pageContentPosition.geometry,
              x: pageContentPosition.x + inlineOffset + cellLeft,
              y: pageContentPosition.y + spacing.top,
            },
          }
        : {}),
    });
    cellEl.dataset["cellIndex"] = String(cellIndex);
    cellEl.dataset["columnIndex"] = String(columnIndex);

    // Store rowSpan info for styling
    if (rowSpan > 1) {
      cellEl.dataset["rowSpan"] = String(rowSpan);
    }

    rowEl.append(cellEl);
    const appendCenteredSideRule = (
      side: "left" | "right",
      border: CellBorderSpec | undefined,
      edgeX: number,
    ): void => {
      if (!border) {
        return;
      }
      const strokeWidth = tableCellEdgeInset(border);
      if (strokeWidth <= 0) {
        return;
      }
      const ruleEl = doc.createElement("div");
      ruleEl.className = CELL_CENTERED_SIDE_RULE_CLASS;
      ruleEl.dataset["side"] = side;
      ruleEl.style.position = "absolute";
      ruleEl.style.left = `${edgeX - strokeWidth / 2}px`;
      ruleEl.style.top = `${spacing.top}px`;
      ruleEl.style.width = `${strokeWidth}px`;
      ruleEl.style.height = `${boxHeight}px`;
      ruleEl.style.boxSizing = "border-box";
      ruleEl.style.pointerEvents = "none";
      ruleEl.style.zIndex = "1";
      applyBorder(ruleEl, { side: "left", border });
      rowEl.append(ruleEl);
    };
    if (centerSimpleLeft) {
      appendCenteredSideRule("left", cell.borders?.left, cellLeft);
    }
    if (centerSimpleRight) {
      appendCenteredSideRule("right", cell.borders?.right, cellLeft + width);
    }
    if (paintBottomBorderSeparately) {
      const bottomBorderEl = doc.createElement("div");
      bottomBorderEl.className = CELL_BOTTOM_BORDER_CLASS;
      bottomBorderEl.style.position = "absolute";
      bottomBorderEl.style.left = `${cellLeft}px`;
      bottomBorderEl.style.top = `${spacing.top}px`;
      bottomBorderEl.style.width = `${width}px`;
      bottomBorderEl.style.height = `${boxHeight + bottomBorderOffset}px`;
      bottomBorderEl.style.boxSizing = "border-box";
      bottomBorderEl.style.pointerEvents = "none";
      bottomBorderEl.style.zIndex = "1";
      applyBorder(bottomBorderEl, {
        side: "bottom",
        border: effectiveBottom,
      });
      rowEl.append(bottomBorderEl);
    }
  }

  return rowEl;
}

/**
 * Render a table fragment to DOM
 *
 * @param fragment - The table fragment to render
 * @param block - The full table block
 * @param measure - The full table measure
 * @param context - Rendering context
 * @param options - Rendering options
 * @returns The table DOM element
 */
export function renderTableFragment(
  fragment: TableFragment,
  block: TableBlock,
  measure: TableMeasure,
  context: RenderContext,
  options: RenderTableFragmentOptions = {},
): HTMLElement {
  const doc = options.document ?? document;
  const tablePageContentPosition = options.pageGeometry
    ? {
        geometry: options.pageGeometry,
        x: fragment.x - options.pageGeometry.marginLeft,
        y: fragment.y - options.pageGeometry.marginTop,
      }
    : undefined;

  const tableEl = doc.createElement("div");
  tableEl.className = TABLE_CLASS_NAMES.table;

  // Basic table styling
  tableEl.style.position = "absolute";
  tableEl.style.width = `${fragment.width}px`;
  tableEl.style.height = `${fragment.height}px`;
  const hasFloatingCellContent = tableHasFloatingCellContent(block);
  tableEl.style.overflow = hasFloatingCellContent ? "visible" : "hidden";

  // Store metadata
  tableEl.dataset["blockId"] = String(fragment.blockId);
  tableEl.dataset["fromRow"] = String(fragment.fromRow);
  tableEl.dataset["toRow"] = String(fragment.toRow);

  writePaintedRange(tableEl, fragment.pmStart, fragment.pmEnd);

  // Add column resize handles at each column boundary. For RTL tables the
  // boundary at the running left offset maps to the mirrored visual position
  // so handles stay on the visible column edges (eigenpal/docx-editor#940).
  const tableColumnsWidth = block.bidi
    ? measure.columnWidths.reduce((sum, columnWidth) => sum + columnWidth, 0)
    : 0;
  let handleX = 0;
  for (let col = 0; col < measure.columnWidths.length - 1; col++) {
    handleX += measure.columnWidths[col] ?? 0;
    const handleLeft = block.bidi ? tableColumnsWidth - handleX : handleX;
    const handle = doc.createElement("div");
    handle.className = TABLE_CLASS_NAMES.resizeHandle;
    handle.style.position = "absolute";
    handle.style.left = `${handleLeft - 3}px`;
    handle.style.top = "0";
    handle.style.width = "6px";
    handle.style.height = "100%";
    handle.style.cursor = "col-resize";
    handle.style.zIndex = "10";
    handle.dataset["columnIndex"] = String(col);
    handle.dataset["tableBlockId"] = String(fragment.blockId);
    // RTL boundary: the two columns are visually mirrored, so the resize path
    // must invert the drag delta (eigenpal/docx-editor#940).
    if (block.bidi) {
      handle.dataset["bidi"] = "true";
    }
    if (fragment.pmStart !== undefined) {
      writePaintedTableStart(handle, fragment.pmStart);
    }
    tableEl.append(handle);
  }

  const cellGrid = buildTableCellGrid(block.rows, measure.columnWidths.length);
  const openingExactRowDrop =
    fragment.continuesFromPrev === true &&
    (fragment.headerRowCount ?? 0) === 0 &&
    fragment.topClip === undefined
      ? continuedExactRowBorderDrop(block, fragment.fromRow, cellGrid)
      : 0;
  const effectiveRowHeight = (rowIdx: number): number => {
    const baseHeight = measure.rows[rowIdx]?.height ?? 0;
    return rowIdx === fragment.fromRow && openingExactRowDrop > 0
      ? Math.max(0, baseHeight - openingExactRowDrop)
      : baseHeight;
  };
  // Build row Y positions for rowSpan height calculation
  const rowYPositions: number[] = [];
  let yPos = 0;
  for (let rowIdx = 0; rowIdx < measure.rows.length; rowIdx++) {
    rowYPositions.push(yPos);
    yPos += effectiveRowHeight(rowIdx);
  }
  rowYPositions.push(yPos); // Add final position for height calculation

  const keepCellUnwrapped = (cell: TableCell) =>
    tableCellKeepsNoWrap(block, cell);
  const cellPlacements = buildTableCellPlacements({
    grid: cellGrid,
    columnWidths: measure.columnWidths,
    bidi: block.bidi === true,
    cellSpacing: block.cellSpacing,
  });
  const contentRowBottomBorderOffsets = continuationRowBottomBorderOffsets(
    fragment,
    block,
    measure,
    cellGrid,
  );

  // Render repeated header rows for continuation fragments. For a mid-content
  // row break (eigenpal #698), keep repeated headers pinned to the fragment top
  // and offset only the content row stack by topClip.
  const headerRowCount = fragment.headerRowCount ?? 0;
  let y = 0;
  let repeatedHeaderRow: number | undefined;
  if (headerRowCount > 0 && fragment.continuesFromPrev) {
    for (let hdrIdx = 0; hdrIdx < headerRowCount; hdrIdx++) {
      const hdrRow = block.rows[hdrIdx];
      const hdrRowMeasure = measure.rows[hdrIdx];
      if (!hdrRow || !hdrRowMeasure) {
        continue;
      }
      if (hdrRow.hidden) {
        y += hdrRowMeasure.height;
        continue;
      }

      const rowEl = renderTableRow({
        row: hdrRow,
        rowMeasure: hdrRowMeasure,
        rowIndex: hdrIdx,
        y,
        columnWidths: measure.columnWidths,
        totalRows: block.rows.length,
        context,
        doc,
        rowYPositions,
        rowAbove: tableRowAbove({
          rowIndex: hdrIdx,
          fromRow: 0,
          repeatedHeaderRow: undefined,
          firstShown: repeatedHeaderRow === undefined,
          rowTop: y,
          visibleBand: undefined,
        }),
        bidi: block.bidi === true,
        centerSideOnGrid: block.sideBorderAlignment === "gridCenter",
        keepCellUnwrapped,
        cellGrid,
        cellPlacements,
        cellSpacing: block.cellSpacing,
        ...(tablePageContentPosition
          ? {
              pageContentPosition: {
                ...tablePageContentPosition,
                y: tablePageContentPosition.y + y,
              },
            }
          : {}),
      });
      rowEl.dataset["repeatedHeader"] = "true";
      tableEl.append(rowEl);
      repeatedHeaderRow = hdrIdx;
      y += hdrRowMeasure.height;
    }
  }

  const topClip = fragment.topClip ?? 0;
  const bodyTop = y;
  const clipsBody =
    (fragment.topClip !== undefined || fragment.bottomClip !== undefined) &&
    !hasFloatingCellContent;
  // What of the body rows the page shows, in the coordinates `y` takes below.
  let bodyBand: VisibleBand | undefined;
  let contentParent: HTMLElement = tableEl;
  if (headerRowCount > 0 && fragment.continuesFromPrev && topClip > 0) {
    const contentClipEl = doc.createElement("div");
    contentClipEl.style.position = "absolute";
    contentClipEl.style.left = "0";
    contentClipEl.style.top = `${y}px`;
    contentClipEl.style.width = "100%";
    contentClipEl.style.height = `${Math.max(0, fragment.height - y)}px`;
    contentClipEl.style.overflow = "hidden";
    tableEl.append(contentClipEl);
    contentParent = contentClipEl;
    y = -topClip;
    bodyBand = clipsBody
      ? { top: 0, bottom: fragment.height - bodyTop }
      : undefined;
  } else {
    y -= topClip;
    bodyBand = clipsBody
      ? { top: bodyTop, bottom: fragment.height }
      : undefined;
  }

  // Render content rows from fragment.fromRow to fragment.toRow
  const rowClips = tableFragmentRowClips(fragment, measure);
  let shownBodyRow = false;
  for (let rowIndex = fragment.fromRow; rowIndex < fragment.toRow; rowIndex++) {
    const row = block.rows[rowIndex];
    const rowMeasure = measure.rows[rowIndex];

    if (!row || !rowMeasure) {
      continue;
    }
    if (row.hidden) {
      y += rowMeasure.height;
      continue;
    }

    const rowAbove = tableRowAbove({
      rowIndex,
      fromRow: fragment.fromRow,
      repeatedHeaderRow,
      firstShown: !shownBodyRow,
      rowTop: y,
      visibleBand: bodyBand,
    });
    shownBodyRow ||= !isOutsideBand(
      bodyBand,
      y,
      y +
        tableRowPaintBottom(row, rowIndex, rowYPositions) -
        (rowYPositions[rowIndex] ?? 0),
    );
    const rowClip = rowClips?.[rowIndex - fragment.fromRow];
    const contentClip = rowClip
      ? { top: rowClip.top, bottom: rowClip.bottom }
      : undefined;
    const cellBands = rowClip?.cells;

    const adjustedRowHeight = effectiveRowHeight(rowIndex);
    const adjustedRowMeasure =
      adjustedRowHeight === rowMeasure.height
        ? rowMeasure
        : { ...rowMeasure, height: adjustedRowHeight };
    const rowEl = renderTableRow({
      ...(cellBands ? { cellBands } : {}),
      row,
      rowMeasure: adjustedRowMeasure,
      rowIndex,
      y,
      columnWidths: measure.columnWidths,
      totalRows: block.rows.length,
      context,
      doc,
      rowYPositions,
      rowAbove,
      bidi: block.bidi === true,
      centerSideOnGrid: block.sideBorderAlignment === "gridCenter",
      keepCellUnwrapped,
      cellGrid,
      cellPlacements,
      cellSpacing: block.cellSpacing,
      bottomBorderOffset:
        contentRowBottomBorderOffsets[rowIndex - fragment.fromRow] ?? 0,
      ...(contentClip ? { contentClip } : {}),
      ...(contentClip && !hasFloatingCellContent
        ? { visibleBand: contentClip }
        : {}),
      ...(tablePageContentPosition
        ? {
            pageContentPosition: {
              ...tablePageContentPosition,
              y: tablePageContentPosition.y + y,
            },
          }
        : {}),
    });

    contentParent.append(rowEl);
    y += adjustedRowHeight;
  }

  for (const { left, width, border } of tableFragmentBottomBorders({
    fragment,
    block,
    measure,
    placements: cellPlacements,
  })) {
    const borderEl = doc.createElement("div");
    borderEl.className = CELL_BOTTOM_BORDER_CLASS;
    borderEl.style.position = "absolute";
    borderEl.style.left = `${left}px`;
    borderEl.style.top = "0";
    borderEl.style.width = `${width}px`;
    borderEl.style.height = `${fragment.height}px`;
    borderEl.style.boxSizing = "border-box";
    borderEl.style.pointerEvents = "none";
    borderEl.style.zIndex = "1";
    applyBorder(borderEl, { side: "bottom", border });
    tableEl.append(borderEl);
  }

  // Add row resize handles at each row boundary (between consecutive rows)
  let handleY = 0;
  for (let rowIdx = fragment.fromRow; rowIdx < fragment.toRow; rowIdx++) {
    if (block.rows[rowIdx]?.hidden) {
      continue;
    }
    handleY += measure.rows[rowIdx]?.height ?? 0;

    // Don't add a handle after the last row in this fragment (unless it's the table's last row — that's the bottom edge)
    if (rowIdx < fragment.toRow - 1) {
      const rowHandle = doc.createElement("div");
      rowHandle.className = TABLE_CLASS_NAMES.rowResizeHandle;
      rowHandle.style.position = "absolute";
      rowHandle.style.left = "0";
      rowHandle.style.top = `${handleY - 3}px`;
      rowHandle.style.width = "100%";
      rowHandle.style.height = "6px";
      rowHandle.style.cursor = "row-resize";
      rowHandle.style.zIndex = "10";
      rowHandle.dataset["rowIndex"] = String(rowIdx);
      rowHandle.dataset["tableBlockId"] = String(fragment.blockId);
      if (fragment.pmStart !== undefined) {
        writePaintedTableStart(rowHandle, fragment.pmStart);
      }
      tableEl.append(rowHandle);
    }
  }

  // Bottom edge handle (only on fragments containing the last row)
  if (fragment.toRow === block.rows.length) {
    const bottomHandle = doc.createElement("div");
    bottomHandle.className = TABLE_CLASS_NAMES.tableEdgeHandleBottom;
    bottomHandle.style.position = "absolute";
    bottomHandle.style.left = "0";
    bottomHandle.style.top = `${handleY - 3}px`;
    bottomHandle.style.width = "100%";
    bottomHandle.style.height = "6px";
    bottomHandle.style.cursor = "row-resize";
    bottomHandle.style.zIndex = "10";
    bottomHandle.dataset["rowIndex"] = String(block.rows.length - 1);
    bottomHandle.dataset["tableBlockId"] = String(fragment.blockId);
    bottomHandle.dataset["isEdge"] = "bottom";
    if (fragment.pmStart !== undefined) {
      writePaintedTableStart(bottomHandle, fragment.pmStart);
    }
    tableEl.append(bottomHandle);
  }

  // Right edge handle (only on fragments containing the last row)
  if (fragment.toRow === block.rows.length) {
    const totalWidth = measure.columnWidths.reduce((w, cw) => w + cw, 0);
    const rightHandle = doc.createElement("div");
    rightHandle.className = TABLE_CLASS_NAMES.tableEdgeHandleRight;
    rightHandle.style.position = "absolute";
    rightHandle.style.left = `${totalWidth - 3}px`;
    rightHandle.style.top = "0";
    rightHandle.style.width = "6px";
    rightHandle.style.height = "100%";
    rightHandle.style.cursor = "col-resize";
    rightHandle.style.zIndex = "10";
    // The visual right edge belongs to logical column 0 in an RTL table, so the
    // edge handle resizes that column instead of the last one
    // (eigenpal/docx-editor#940).
    rightHandle.dataset["columnIndex"] = String(
      block.bidi ? 0 : measure.columnWidths.length - 1,
    );
    rightHandle.dataset["tableBlockId"] = String(fragment.blockId);
    rightHandle.dataset["isEdge"] = "right";
    if (fragment.pmStart !== undefined) {
      writePaintedTableStart(rightHandle, fragment.pmStart);
    }
    tableEl.append(rightHandle);
  }

  return tableEl;
}
