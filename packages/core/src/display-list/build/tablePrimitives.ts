/**
 * Table fragments → primitives.
 *
 * Order per cell is fixed here rather than left to a backend: background,
 * borders, content, diagonals. `renderTable.ts` gets that order from CSS
 * (a background paints under its own border, a `z-index: 1` diagonal over the
 * content); nothing in a display list would reproduce it by accident. What
 * floats out of a cell paints after every cell of its table, above them all,
 * as the painter's `z-index: 10` floating layers do.
 *
 * One deliberate divergence from the painter: `renderCellDiagonalBorder`
 * (`renderTable.ts:533`) emulates a diagonal with a rotated bar whose dash
 * pattern is a CSS gradient. Here it is a real diagonal `line` with the
 * authored stroke pattern, so a backend draws a line rather than reverse
 * engineering a gradient.
 */

import { panic } from "better-result";

import {
  TEXT_DIRECTION_FLOW_BY_TOKEN,
  type TextDirection,
  type TextDirectionFlow,
} from "@stll/docx-core/model";

import type { FloatingImageZone } from "../../layout-engine/measure/floatingZones";
import type {
  TableNestedOpenings,
  TableRowAbove,
} from "../../layout-engine/measure/measureTypes";
import {
  type TableBorderSide,
  tableCellBorderBands,
  tableCellBorderDash,
  tableCellBorderHatch,
  tableCellEdgeStrokeWidth,
} from "../../layout-engine/measure/tableBorderBands";
import {
  tableCellContentBox,
  tableCellTurnCentre,
} from "../../layout-engine/measure/tableCellContentBox";
import {
  buildTableCellFloatingZones,
  getTableCellFloatingImages,
  type ResolveTableCellFloatingPosition,
  tableCellFloatingTextBoxOrigin,
} from "../../layout-engine/measure/tableCellFloating";
import {
  createTableCellFlowState,
  finishTableCellFlow,
  type PlacedTableCellMeasure,
  placeTableCellBlock,
  reflowTableCellParagraph,
  type TableCellGaps,
} from "../../layout-engine/measure/tableCellFlow";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  buildTableCellSideSegments,
  collapsedInteriorLeftBorderInset,
  effectiveCellBottomBorder,
  effectiveCellSideBorderAt,
  effectiveCellTopBorder,
  getSourceCellAt,
  getTableCellBorderInsets,
  getTableCellEdgeBands,
  getTableCellSpacingInsetsY,
  type TableCellBorderInsets,
  tableCellNeighbourAbove,
  tableCellPaintsTopEdge,
  tableCellShownRowSpan,
  type TableCellSideSegment,
  tableCellSpansShownRowAfter,
} from "../../layout-engine/measure/tableCellGrid";
import { tableFragmentBottomBorders } from "../../layout-engine/measure/tableFragmentBorderGeometry";
import {
  nestedTableMeasure,
  type NestedTablePlacedMeasure,
  NO_NESTED_OPENINGS,
  tableFragmentMeasure,
  type TableFragmentRowClip,
  tableFragmentRowClips,
  tablePlacedCellAbove,
  type TablePlacedMeasure,
} from "../../layout-engine/measure/tableFragmentRows";
import { tableRowGapRects } from "../../layout-engine/measure/tableGapFill";
import {
  intersectBands,
  isOutsideBand,
  repeatedHeaderRowTops,
  tableHasFloatingCellContent,
  tableRowPaintBottom,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import {
  isFloatingTextBoxBlock,
  resolveTableCellPadding,
} from "../../layout-engine/types";
import type {
  CellBorderSpec,
  FlowBlock,
  Measure,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
  TableRow,
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../../layout-engine/types";
import {
  type PageGeometry,
  resolveAnchoredImagePosition,
} from "../../layout-painter/anchoredImagePosition";
import { cellTextRotationDegrees } from "../../layout-painter/renderTable";
import { paintsCssBorder } from "../../utils/borderCss";
import { intersectHorizontalClipViewports } from "../../utils/paragraphInlineLayout";
import type { HorizontalClipViewport } from "../../utils/paragraphInlineLayout";
import { HIT_REGION_KINDS } from "../primitives";
import type { DisplayPrimitive, DisplayRect, DisplayStroke } from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import type { BuildContext } from "./buildContext";
import { parseDisplayColor } from "./colors";
import { paintImage, paintImageFragment } from "./imagePrimitives";
import { paintParagraphFragment } from "./paragraphPrimitives";
import { primitivesBounds } from "./primitiveBounds";
import { blockRegion, createPageComposer, type PageComposer } from "./regions";
import { resolveBorderStroke } from "./strokes";
import { unsupportedItem, unsupportedRunItem } from "./unsupported";

/** A cell edge is "visible" for collapse purposes on style alone, as the painter decides it. */
const hasVisibleBorder = (border: CellBorderSpec | undefined): boolean =>
  border !== undefined && paintsCssBorder(border.style);

/**
 * How each `ST_TextDirection` flow paints in the display list.
 *
 * `lr` (`btLr`) and `rl` (`tbRl`) rotate cell content by a quarter turn inside
 * a `rotateGroup`, matching `renderTable.ts`. The upright vertical flows
 * (`rlV`/`tbRlV`, `lrV`/`tbLrV`) still paint horizontally and remain reported
 * as unsupported until vertical glyph layout exists.
 */
const CELL_TEXT_DIRECTION_MODE = {
  tb: "horizontal",
  tbV: "horizontal",
  lr: "rotated",
  rl: "rotated",
  rlV: "unsupported",
  lrV: "unsupported",
} as const satisfies Record<
  TextDirectionFlow,
  "horizontal" | "rotated" | "unsupported"
>;

type CellTextDirectionMode =
  (typeof CELL_TEXT_DIRECTION_MODE)[TextDirectionFlow];

const cellTextDirectionMode = (
  direction: TextDirection | undefined,
): CellTextDirectionMode =>
  direction === undefined
    ? "horizontal"
    : CELL_TEXT_DIRECTION_MODE[TEXT_DIRECTION_FLOW_BY_TOKEN[direction]];

const measureCellContentHeight = (
  blocks: readonly FlowBlock[],
  measures: readonly (Measure | undefined)[],
  gaps: TableCellGaps,
): number => {
  const flowState = createTableCellFlowState({ blocks, gaps });
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];
    const measure = measures[index];
    if (!block || !measure) {
      continue;
    }
    placeTableCellBlock(flowState, block, measure);
  }
  return finishTableCellFlow(flowState);
};

type RotatedCellMeasuresOptions = {
  readonly cell: TableCell;
  readonly cellMeasure: PlacedTableCellMeasure;
  /** The cell's height less its padding, which turned lines run along. */
  readonly width: number;
};

/** A turned cell's blocks, its paragraphs wrapped to the turned width. */
const rotatedCellMeasures = ({
  cell,
  cellMeasure,
  width,
}: RotatedCellMeasuresOptions): (Measure | undefined)[] => {
  const flowState = createTableCellFlowState({
    blocks: cell.blocks,
    gaps: cellMeasure.gaps,
  });
  return cell.blocks.map((block, index) => {
    const measured = cellMeasure.blocks[index];
    if (measured === undefined) {
      return undefined;
    }
    const measure =
      block.kind === "paragraph" && measured.kind === "paragraph"
        ? reflowTableCellParagraph(flowState, {
            block,
            measure: measured,
            width,
            floatingZones: [],
          })
        : measured;
    placeTableCellBlock(flowState, block, measure);
    return measure;
  });
};

type CellBox = {
  readonly xPx: number;
  readonly yPx: number;
  readonly widthPx: number;
  readonly heightPx: number;
};

const strokeFor = (
  border: CellBorderSpec | undefined,
  context: BuildContext,
  label: string,
): DisplayStroke | undefined => {
  if (!hasVisibleBorder(border) || !border) {
    return undefined;
  }
  const { stroke, unresolvedColor } = resolveBorderStroke(border);
  if (unresolvedColor !== undefined) {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
      pageIndex: context.pageIndex,
      detail: `${label} colour ${unresolvedColor}`,
    });
  }
  return stroke;
};

type PaintBorderEdgeOptions = {
  border: CellBorderSpec | undefined;
  side: TableBorderSide;
  box: CellBox;
  context: BuildContext;
  label?: string;
  centerSideOnGrid?: boolean;
};

function paintBorderEdge(
  primitives: DisplayPrimitive[],
  {
    border,
    side,
    box,
    context,
    label = `table cell ${side} border`,
    centerSideOnGrid = false,
  }: PaintBorderEdgeOptions,
): void {
  const width = tableCellEdgeStrokeWidth(border);
  if (width <= 0) return;
  const strokeBand = tableCellBorderBands(border);
  const hatch = tableCellBorderHatch(border);
  const bands = [];
  if (strokeBand) {
    for (const { offsetPx, widthPx, color } of strokeBand.bands) {
      bands.push({
        offsetPx,
        stroke: { color, pattern: "solid" as const, thicknessPx: widthPx },
      });
    }
  } else {
    let stroke = strokeFor(border, context, label);
    if (!stroke) return;
    const dash = tableCellBorderDash(border);
    if (hatch) {
      stroke = {
        color: stroke.color,
        thicknessPx: hatch.widthPx,
        pattern: "solid",
      };
    } else if (dash) {
      stroke = {
        color: stroke.color,
        thicknessPx: dash.widthPx,
        pattern: "dashed",
        dashArrayPx: dash.dashArrayPx,
      };
    }
    bands.push({ offsetPx: 0, stroke });
  }
  const across = side === "top" || side === "bottom";
  const x2 = box.xPx + box.widthPx;
  const y2 = box.yPx + box.heightPx;
  const start = across ? box.yPx : box.xPx;
  const end = across ? y2 : x2;
  const centerSimpleSideRule =
    centerSideOnGrid &&
    !across &&
    strokeBand === undefined &&
    hatch === undefined;
  let origin: number;
  if (centerSimpleSideRule) {
    const gridEdge = side === "right" ? end : start;
    origin = gridEdge - width / 2;
  } else if (side === "bottom" || side === "right") {
    origin = end - width;
  } else {
    origin = start;
  }
  for (const { offsetPx, stroke } of bands) {
    const center = origin + offsetPx + stroke.thicknessPx / 2;
    primitives.push({
      kind: "line",
      x1Px: across ? box.xPx : center,
      y1Px: across ? center : box.yPx,
      x2Px: across ? x2 : center,
      y2Px: across ? center : y2,
      stroke,
      ...(hatch === undefined ? {} : { hatch: hatch.hatch }),
    });
  }
}

/** Content within this of its box still fits: measurement rounding, not overflow. */
const CELL_OVERFLOW_EPSILON_PX = 0.5;

/**
 * Paints of content floating out of table cells, held back until the table's
 * cells, rows and diagonals are painted: floating content paints above all of
 * them, as an in-front-of-text object sits over the text and the page
 * painter's floating layers sit above later cells.
 */
type FloatingLayer = ((composer: PageComposer) => void)[];

const paintFloatingLayer = (
  layer: FloatingLayer,
  composer: PageComposer,
): void => {
  for (const paint of layer) {
    paint(composer);
  }
};

type PaintCellOptions = {
  readonly composer: PageComposer;
  /** Where the cell's own floating content paints, above the cell's clip. */
  readonly floatingLayer: FloatingLayer;
  /** Resolves pictures anchored to the page rather than the cell. */
  readonly pageGeometry: PageGeometry | undefined;
  readonly cell: TableCell;
  readonly cellMeasure: PlacedTableCellMeasure;
  /** How the holding table's opening opens the tables nested in the cell. */
  readonly nested: TableNestedOpenings;
  readonly box: CellBox;
  /** The border bands layout reserved in the box (`getTableCellBorderInsets`). */
  readonly borderInsets: TableCellBorderInsets;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
  readonly visibleBand: VisibleBand | undefined;
  /** The band of this cell's content a line-by-line row cut shows, on the page. */
  readonly contentBandPx?: VisibleBand;
  readonly sides: {
    readonly top: boolean;
    readonly bottom: boolean;
    readonly left: boolean;
    readonly right: boolean;
  };
  readonly sideSegments?: readonly TableCellSideSegment[];
  readonly collapsedLeftInsetPx?: number;
  readonly centerSideOnGrid?: boolean;
};

/** A band of a cell's box, from the box's top, on the page. */
const bandFrom = (box: CellBox, band: VisibleBand): VisibleBand => ({
  top: box.yPx + band.top,
  bottom: box.yPx + band.bottom,
});

/** The cell's width across a page band. */
const bandRect = (box: CellBox, band: VisibleBand): DisplayRect => ({
  xPx: box.xPx,
  yPx: band.top,
  widthPx: box.widthPx,
  heightPx: Math.max(0, band.bottom - band.top),
});

const paintCell = ({
  composer,
  floatingLayer,
  pageGeometry,
  cell,
  cellMeasure,
  nested,
  box,
  borderInsets,
  context,
  paintTextBox,
  visibleBand,
  contentBandPx: lineBandPx,
  sides,
  sideSegments,
  collapsedLeftInsetPx = 0,
  centerSideOnGrid = false,
}: PaintCellOptions): void => {
  const primitives: DisplayPrimitive[] = [];

  if (cell.background) {
    const fill = parseDisplayColor(cell.background);
    if (fill) {
      primitives.push({
        kind: "rect",
        rect: {
          xPx: box.xPx,
          yPx: box.yPx,
          widthPx: box.widthPx,
          heightPx: box.heightPx,
        },
        fill,
      });
    } else {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `table cell background ${cell.background}`,
      });
    }
  }

  const borders = cell.borders;
  const topBorder = effectiveCellTopBorder(cell);
  const bottomBorder = effectiveCellBottomBorder(cell);
  paintBorderEdge(primitives, {
    side: "top",
    border: sides.top ? topBorder : undefined,
    box,
    context,
  });
  paintBorderEdge(primitives, {
    side: "bottom",
    border: sides.bottom ? bottomBorder : undefined,
    box,
    context,
  });
  if (sideSegments && sideSegments.length > 0) {
    for (const segment of sideSegments) {
      const segBox: CellBox = {
        xPx: box.xPx,
        yPx: box.yPx + segment.topOffset,
        widthPx: box.widthPx,
        heightPx: segment.height,
      };
      paintBorderEdge(primitives, {
        side: "left",
        border: segment.drawLeft ? segment.left : undefined,
        box: segBox,
        context,
        centerSideOnGrid,
      });
      paintBorderEdge(primitives, {
        side: "right",
        border: segment.right,
        box: segBox,
        context,
        centerSideOnGrid,
      });
    }
  } else {
    paintBorderEdge(primitives, {
      side: "left",
      border: sides.left ? borders?.left : undefined,
      box,
      context,
      centerSideOnGrid,
    });
    paintBorderEdge(primitives, {
      side: "right",
      border: borders?.right,
      box,
      context,
      centerSideOnGrid,
    });
  }
  const edgeBands = getTableCellEdgeBands({
    cell,
    insets: borderInsets,
    drawLeft: sides.left,
    sideSegments,
  });

  const padding = resolveTableCellPadding(cell);
  const directionMode = cellTextDirectionMode(cell.textDirection);
  // A rotateGroup carries its children's regions in its unturned space, but
  // links and comment rectangles are collected in page space, so only a print
  // cell of plain text runs rotates; any other paints horizontally, reported.
  const isRotated =
    directionMode === "rotated" &&
    context.cellTextMode === "print" &&
    cell.blocks.every(
      (block) =>
        block.kind === "paragraph" &&
        block.runs.every(
          (run) =>
            run.kind === "text" && !run.hyperlink && !run.commentIds?.length,
        ),
    );
  if (!isRotated && directionMode !== "horizontal") {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.verticalCellText,
      pageIndex: context.pageIndex,
      detail: `w:textDirection ${cell.textDirection} paints horizontally`,
    });
  }
  const rotationDegrees = cellTextRotationDegrees(cell.textDirection);

  // Measurement used `cellWidth - padLeft - padRight`, so horizontal paint must
  // too: subtracting the border widths as well would wrap text the engine did
  // not. Rotated cells swap axes (`renderTable.ts`): text wraps along the
  // cell's vertical span and the content box centres on the cell before turning.
  const contentWidthPx = isRotated
    ? Math.max(1, box.heightPx - padding.top - padding.bottom)
    : Math.max(0, cellMeasure.width - padding.left - padding.right);
  const blockMeasures = isRotated
    ? rotatedCellMeasures({ cell, cellMeasure, width: contentWidthPx })
    : cellMeasure.blocks;
  const turnCentre = tableCellTurnCentre({
    boxWidth: box.widthPx,
    boxHeight: box.heightPx,
    bands: edgeBands,
  });
  const originXPx = box.xPx + turnCentre.x;
  const originYPx = box.yPx + turnCentre.y;
  const contentXPx = isRotated
    ? originXPx - contentWidthPx / 2
    : box.xPx + edgeBands.left + collapsedLeftInsetPx + padding.left;
  // A turned cell's content height runs across the cell's width.
  const contentHeightPx = isRotated
    ? measureCellContentHeight(cell.blocks, blockMeasures, cellMeasure.gaps)
    : cellMeasure.height;
  // The content box applies `w:vAlign`'s spare height, as the editor's caret
  // and the page painter place it.
  const contentBox = tableCellContentBox({
    cell,
    measuredHeight: cellMeasure.height,
    boxHeight: box.heightPx,
    insets: borderInsets,
  });
  const contentYPx = isRotated
    ? originYPx - contentHeightPx / 2
    : box.yPx + contentBox.contentTop;
  const cellPictureViewport = isRotated
    ? { left: contentXPx, right: contentXPx + contentWidthPx }
    : intersectHorizontalClipViewports(context.inlinePictureViewport, {
        left: box.xPx,
        right: box.xPx + box.widthPx,
      });

  // The cell's own chrome first, then its content through the composer so the
  // blocks inside it open their regions here, then anything drawn over them.
  composer.push(primitives);
  primitives.length = 0;
  // The cell clips its content to the band its content box gives, as the
  // page painter does: a fixed row (§17.4.81) cuts off what it cannot hold.
  // Content inside the band needs no clip group.
  const cellClipPx = bandFrom(box, contentBox.clip);
  const contentExtent = isRotated
    ? {
        left: originXPx - contentHeightPx / 2,
        right: originXPx + contentHeightPx / 2,
        top: originYPx - contentWidthPx / 2,
        bottom: originYPx + contentWidthPx / 2,
      }
    : {
        left: box.xPx,
        right: box.xPx + box.widthPx,
        top: contentYPx,
        bottom:
          contentYPx +
          Math.max(0, cellMeasure.height - padding.top - padding.bottom),
      };
  const overflows =
    contentExtent.left < box.xPx - CELL_OVERFLOW_EPSILON_PX ||
    contentExtent.right > box.xPx + box.widthPx + CELL_OVERFLOW_EPSILON_PX ||
    contentExtent.top < cellClipPx.top - CELL_OVERFLOW_EPSILON_PX ||
    contentExtent.bottom > cellClipPx.bottom + CELL_OVERFLOW_EPSILON_PX;
  let contentBandPx: VisibleBand | undefined;
  if (lineBandPx) {
    contentBandPx = intersectBands(lineBandPx, cellClipPx);
  } else if (overflows) {
    contentBandPx = cellClipPx;
  }
  // Content floating in a nested table stays inside this cell's clip;
  // content floating out of the cell's own flow escapes it and paints over
  // the nested content, pictures under text boxes, in the painter's order.
  const contentLayer: FloatingLayer = [];
  const ownLayer: FloatingLayer = [];
  const resolvePageAnchored: ResolveTableCellFloatingPosition | undefined =
    pageGeometry &&
    ((run, paragraphY) => {
      const position = resolveAnchoredImagePosition(
        run,
        contentYPx - pageGeometry.marginTop + paragraphY,
        pageGeometry,
      );
      return {
        x: pageGeometry.marginLeft + position.x - contentXPx,
        y: pageGeometry.marginTop + position.y - contentYPx,
        side: position.side,
      };
    });
  const floatingImages = getTableCellFloatingImages(
    cell,
    cellMeasure,
    contentWidthPx,
    resolvePageAnchored,
  );
  for (const image of floatingImages) {
    ownLayer.push((target) => {
      target.push(
        paintImage({
          source: image,
          rect: {
            xPx: contentXPx + image.x,
            yPx: contentYPx + image.y,
            widthPx: image.width,
            heightPx: image.height,
          },
          context,
          label: "table cell floating image",
          item: unsupportedRunItem(
            context,
            image.anchor.block,
            image.anchor.run,
          ),
        }),
      );
    });
  }
  const contentComposer = createPageComposer();
  let contentVisibleBand = visibleBand ?? contentBandPx;
  if (contentVisibleBand && contentBandPx) {
    contentVisibleBand = intersectBands(contentVisibleBand, contentBandPx);
  }
  const horizontalBand =
    context.splitRowText === "visible" ? contentVisibleBand : visibleBand;
  paintCellBlocks({
    composer: contentComposer,
    floatingLayer: ownLayer,
    contentLayer,
    blocks: cell.blocks,
    measures: blockMeasures,
    xPx: contentXPx,
    yPx: contentYPx,
    widthPx: contentWidthPx,
    inlinePictureViewport: cellPictureViewport,
    context,
    paintTextBox,
    visibleBand: isRotated ? undefined : horizontalBand,
    gaps: cellMeasure.gaps,
    nested,
    floatingZones: isRotated
      ? []
      : buildTableCellFloatingZones(floatingImages, contentWidthPx),
  });
  // The page painter clips a cell's content across to the cell's box too, so
  // a line its indents carry past a side needs the clip a fitting row skips.
  const contentBounds =
    isRotated || contentBandPx
      ? undefined
      : primitivesBounds(contentComposer.primitives());
  if (
    contentBounds &&
    (contentBounds.left < box.xPx - CELL_OVERFLOW_EPSILON_PX ||
      contentBounds.right > box.xPx + box.widthPx + CELL_OVERFLOW_EPSILON_PX)
  ) {
    contentBandPx = cellClipPx;
  }
  if (isRotated || contentBandPx) {
    const children = [...contentComposer.primitives()];
    const painted: DisplayPrimitive[] =
      isRotated && children.length
        ? [
            {
              kind: "rotateGroup",
              degrees: rotationDegrees,
              originXPx,
              originYPx,
              children,
              regions: [...contentComposer.regions()],
            },
          ]
        : children;
    if (contentBandPx) {
      composer.push([
        {
          kind: "clipGroup",
          rect: bandRect(box, contentBandPx),
          children: painted,
          regions: isRotated ? [] : [...contentComposer.regions()],
        },
      ]);
    } else {
      composer.push(painted);
    }
  } else {
    composer.adopt(contentComposer);
  }
  if (contentLayer.length > 0) {
    // The painter's cell box clips what floats in its nested tables whether
    // or not the cell's own flow fits it.
    const nestedClip = contentBandPx ?? cellClipPx;
    floatingLayer.push((target) => {
      const clipped = createPageComposer();
      paintFloatingLayer(contentLayer, clipped);
      target.push([
        {
          kind: "clipGroup",
          rect: bandRect(box, nestedClip),
          children: [...clipped.primitives()],
          regions: [...clipped.regions()],
        },
      ]);
    });
  }
  floatingLayer.push(...ownLayer);

  const diagonals = [
    { border: borders?.topLeftToBottomRight, from: "topLeft" as const },
    { border: borders?.topRightToBottomLeft, from: "topRight" as const },
  ];
  for (const { border, from } of diagonals) {
    const stroke = strokeFor(border, context, "table cell diagonal border");
    if (!stroke) {
      continue;
    }
    primitives.push({
      kind: "line",
      x1Px: box.xPx,
      y1Px: from === "topLeft" ? box.yPx : box.yPx + box.heightPx,
      x2Px: box.xPx + box.widthPx,
      y2Px: from === "topLeft" ? box.yPx + box.heightPx : box.yPx,
      stroke,
    });
  }

  composer.push(primitives);
};

type PaintCellBlocksOptions = {
  readonly composer: PageComposer;
  /** Where content floating out of the cell's own flow paints. */
  readonly floatingLayer: FloatingLayer;
  /** Where content floating in the cell's nested tables paints. */
  readonly contentLayer: FloatingLayer;
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly (Measure | undefined)[];
  readonly xPx: number;
  readonly yPx: number;
  readonly widthPx: number;
  readonly inlinePictureViewport: HorizontalClipViewport;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
  readonly visibleBand: VisibleBand | undefined;
  readonly gaps: TableCellGaps;
  readonly nested: TableNestedOpenings;
  /** The cell's floats its paragraphs wrap around; none for turned text. */
  readonly floatingZones: FloatingImageZone[];
};

type PaintTextBox = (options: {
  readonly composer: PageComposer;
  readonly fragment: TextBoxFragment;
  readonly block: TextBoxBlock;
  readonly measure: TextBoxMeasure;
  readonly context: BuildContext;
}) => void;

/**
 * A cell's inner blocks, stacked by the same flow state the measurer used, so
 * paragraph spacing collapses in paint exactly where it collapsed in layout.
 */
const paintCellBlocks = ({
  composer,
  floatingLayer,
  contentLayer,
  blocks,
  measures,
  xPx,
  yPx,
  widthPx,
  inlinePictureViewport,
  context,
  paintTextBox,
  visibleBand,
  gaps,
  nested,
  floatingZones,
}: PaintCellBlocksOptions): void => {
  const flowState = createTableCellFlowState({ blocks, gaps });

  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];
    const measured = measures[index];
    if (!block || !measured) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.missingBlock,
        pageIndex: context.pageIndex,
        detail:
          block === undefined
            ? `table cell content at index ${String(index)} has no block`
            : `table cell block ${String(block.id)} has no measure`,
        ...(block === undefined
          ? {}
          : { item: unsupportedItem(context, block.id) }),
      });
      continue;
    }
    // Wrapped around the cell's floats where the flow places it now, as
    // every other reader wraps it.
    const measure =
      block.kind === "paragraph" &&
      measured.kind === "paragraph" &&
      floatingZones.length > 0
        ? reflowTableCellParagraph(flowState, {
            block,
            measure: measured,
            width: widthPx,
            floatingZones,
          })
        : measured;
    const placement = placeTableCellBlock(flowState, block, measure);
    // A nested table as the holding table's opening places it: taller by
    // what the opening grew, into the space the cell flow keeps after it.
    const nestedPlaced =
      block.kind === "table" && measure.kind === "table"
        ? nestedTableMeasure({
            block,
            measure,
            opening: nested.get(block.id),
          })
        : undefined;
    if (
      nestedPlaced !== undefined &&
      isOutsideBand(
        visibleBand,
        yPx + placement.top,
        yPx + placement.contentTop + nestedPlaced.totalHeight,
      )
    ) {
      continue;
    }

    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      const previous = blocks[index - 1];
      const next = blocks[index + 1];
      const fragment = {
        kind: "paragraph",
        blockId: block.id,
        x: xPx,
        y: yPx + placement.contentTop,
        width: widthPx,
        height: placement.contentHeight,
        fromLine: 0,
        toLine: measure.lines.length,
      } as const;
      composer.region(
        blockRegion({ fragment, kind: HIT_REGION_KINDS.paragraph, context }),
        () => {
          paintParagraphFragment({
            composer,
            fragment,
            block,
            measure,
            context,
            inlinePictureViewport,
            ...(context.splitRowText === "visible" && visibleBand
              ? { visibleBand }
              : {}),
            ...(previous?.kind === "paragraph"
              ? {
                  prevParagraph: {
                    block: previous,
                    gapPx: placement.leadingSpacing,
                  },
                }
              : {}),
            ...(next?.kind === "paragraph"
              ? { nextParagraph: { block: next } }
              : {}),
          });
        },
      );
      continue;
    }

    if (block.kind === "table" && nestedPlaced !== undefined) {
      const fragment = {
        blockId: block.id,
        x: xPx,
        y: yPx + placement.contentTop,
        width: nestedPlaced.totalWidth,
        height: nestedPlaced.totalHeight,
      };
      composer.region(
        blockRegion({ fragment, kind: HIT_REGION_KINDS.table, context }),
        () => {
          paintTableBlock({
            composer,
            block,
            measure: nestedPlaced,
            xPx: fragment.x,
            yPx: fragment.y,
            context: {
              ...context,
              inlinePictureViewport,
            },
            paintTextBox,
            visibleBand,
            floatingLayer: contentLayer,
          });
        },
      );
      continue;
    }

    if (block.kind === "image" && measure.kind === "image") {
      const fragment = {
        kind: "image",
        blockId: block.id,
        x: xPx,
        y: yPx + placement.contentTop,
        width: measure.width,
        height: measure.height,
      } as const;
      composer.region(
        blockRegion({ fragment, kind: HIT_REGION_KINDS.image, context }),
        () => {
          composer.push(paintImageFragment(fragment, block, context));
        },
      );
      continue;
    }

    if (block.kind === "textBox" && measure.kind === "textBox") {
      const floating = isFloatingTextBoxBlock(block);
      const origin = floating
        ? tableCellFloatingTextBoxOrigin({
            block,
            anchorTop: flowState.floatAnchorTop,
            contentWidth: widthPx,
          })
        : { x: 0, y: placement.contentTop };
      const fragment = {
        kind: "textBox",
        blockId: block.id,
        x: xPx + origin.x,
        y: yPx + origin.y,
        width: measure.width,
        height: measure.height,
      } as const;
      const paint = (target: PageComposer): void => {
        target.region(
          blockRegion({ fragment, kind: HIT_REGION_KINDS.textBox, context }),
          () => {
            paintTextBox({
              composer: target,
              fragment,
              block,
              measure,
              context,
            });
          },
        );
      };
      if (floating) {
        floatingLayer.push(paint);
      } else {
        paint(composer);
      }
      continue;
    }

    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.fragmentKind,
      pageIndex: context.pageIndex,
      detail: `table cell content of kind ${block.kind} is not painted`,
      item: unsupportedItem(context, block.id),
    });
  }
};

/** The rows one call paints: a continuation's repeated header, or body rows. */
type TableBodyRows =
  | { readonly kind: "repeatedHeader"; readonly headerRowCount: number }
  | { readonly kind: "body"; readonly fromRow: number; readonly toRow: number };

type PaintTableBodyOptions = {
  readonly composer: PageComposer;
  readonly floatingLayer: FloatingLayer;
  readonly pageGeometry: PageGeometry | undefined;
  readonly block: TableBlock;
  readonly measure: TablePlacedMeasure;
  readonly xPx: number;
  readonly yPx: number;
  readonly rows: TableBodyRows;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
  /** What of this table the page shows, in page coordinates. */
  readonly visibleBand: VisibleBand | undefined;
  /** What a split fragment shows of each body row (`tableFragmentRows.ts`). */
  readonly rowClips?: readonly TableFragmentRowClip[] | undefined;
};

type PaintRowCellsOptions = {
  readonly row: TableRow;
  readonly rowMeasure: TablePlacedMeasure["rows"][number];
  readonly rowIndex: number;
  readonly rowYPx: number;
  /** What the page paints above the row's cell in `column`. */
  readonly paintedAbove: (column: number) => TableRowAbove;
};

const rowIsPainted = (row: TableRow | undefined): row is TableRow =>
  row !== undefined && row.hidden !== true;

const paintTableBody = ({
  composer,
  floatingLayer,
  pageGeometry,
  block,
  measure,
  xPx,
  yPx,
  rows,
  context,
  paintTextBox,
  visibleBand,
  rowClips,
}: PaintTableBodyOptions): void => {
  const grid = buildTableCellGrid(block.rows, measure.columnWidths.length);
  const placements = buildTableCellPlacements({
    grid,
    columnWidths: measure.columnWidths,
    bidi: block.bidi === true,
    cellSpacing: block.cellSpacing,
  });
  const bordersSeparated = (block.cellSpacing ?? 0) > 0;
  // A rowSpan cell is as tall as the rows it covers, measured over the whole
  // table (not the fragment), matching `rowYPositions` in the painter.
  const tableRowTops: number[] = [0];
  for (let rowIndex = 0; rowIndex < measure.rows.length; rowIndex += 1) {
    tableRowTops.push(
      (tableRowTops.at(-1) ?? 0) + (measure.rows[rowIndex]?.height ?? 0),
    );
  }
  // `lastRow`: the row the call shows its merged cells down to.
  const { fromRow, toRow, rowTops, lastRow } = (() => {
    switch (rows.kind) {
      case "repeatedHeader":
        return {
          fromRow: 0,
          toRow: rows.headerRowCount,
          rowTops: repeatedHeaderRowTops(tableRowTops, rows.headerRowCount),
          lastRow: rows.headerRowCount - 1,
        };
      case "body":
        return {
          fromRow: rows.fromRow,
          toRow: rows.toRow,
          rowTops: tableRowTops,
          lastRow: measure.rows.length - 1,
        };
      default:
        rows satisfies never;
        return panic("unhandled table rows");
    }
  })();

  const paintRow = (rowIndex: number, rowYPx: number): void => {
    const row = block.rows[rowIndex];
    const rowMeasure = measure.rows[rowIndex];
    if (!rowIsPainted(row) || !rowMeasure) {
      return;
    }
    const rowTop = rowTops[rowIndex] ?? 0;
    if (
      isOutsideBand(
        visibleBand,
        rowYPx,
        rowYPx + tableRowPaintBottom(row, rowIndex, rowTops) - rowTop,
      )
    ) {
      return;
    }
    const paintedAbove = (column: number): TableRowAbove =>
      tablePlacedCellAbove({ measure, rowIndex, column });
    composer.region(
      {
        kind: HIT_REGION_KINDS.tableRow,
        rect: {
          xPx,
          yPx: rowYPx,
          widthPx: measure.columnWidths.reduce(
            (total, width) => total + width,
            0,
          ),
          heightPx: rowMeasure.height,
        },
        model: { rowIndex },
      },
      () => {
        paintRowGaps(row, rowIndex, rowYPx);
        paintRowCells({ row, rowMeasure, rowIndex, rowYPx, paintedAbove });
      },
    );
  };

  // The table's shading fills the cell-spacing gaps under the cells' own
  // fills; an unshaded cell is left as a hole.
  const paintRowGaps = (row: TableRow, rowIndex: number, rowYPx: number) => {
    if (row.gapFill === undefined) {
      return;
    }
    const fill = parseDisplayColor(row.gapFill);
    if (!fill) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `table cell spacing fill ${row.gapFill}`,
      });
      return;
    }
    const rects = tableRowGapRects({
      rowCount: block.rows.length,
      lastRow,
      rowIndex,
      rowTops,
      grid,
      placements,
      columnWidths: measure.columnWidths,
      cellSpacing: block.cellSpacing,
      bidi: block.bidi === true,
    });
    composer.push(
      rects.map((rect): DisplayPrimitive => ({
        kind: "rect",
        rect: {
          xPx: xPx + rect.x,
          yPx: rowYPx + rect.y,
          widthPx: rect.width,
          heightPx: rect.height,
        },
        fill,
      })),
    );
  };

  const paintRowCells = ({
    row,
    rowMeasure,
    rowIndex,
    rowYPx,
    paintedAbove,
  }: PaintRowCellsOptions): void => {
    const cellBands =
      rowIndex >= fromRow ? rowClips?.[rowIndex - fromRow]?.cells : undefined;
    for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex += 1) {
      const cell = row.cells[cellIndex];
      const cellMeasure = rowMeasure.cells[cellIndex];
      if (!cell || !cellMeasure) {
        continue;
      }
      const cellBand = cellBands?.[cellIndex];
      const placement = placements.get(cell);
      if (!placement) {
        continue;
      }
      const placedCell = {
        measure,
        rowIndex,
        column: placement.sourceColumn,
      };

      const rowSpan = tableCellShownRowSpan({ cell, rowIndex, lastRow });
      const spanEnd = Math.min(rowTops.length - 1, rowIndex + rowSpan);
      const slotHeightPx =
        // SAFETY: both indices are inside `rowTops`, which has rows.length + 1 entries.
        spanEnd > rowIndex
          ? rowTops[spanEnd]! - rowTops[rowIndex]!
          : rowMeasure.height;
      const spacing = getTableCellSpacingInsetsY(
        block.cellSpacing,
        rowIndex,
        rowSpan,
        block.rows.length,
      );
      const heightPx = Math.max(0, slotHeightPx - spacing.top - spacing.bottom);

      const atLogicalStart = placement.sourceColumn === 0;
      const atLogicalEnd =
        placement.sourceColumn + placement.columnSpan >=
        measure.columnWidths.length;
      const isFirstColumn = block.bidi === true ? atLogicalEnd : atLogicalStart;
      const leftNeighborColumn =
        block.bidi === true
          ? placement.sourceColumn + placement.columnSpan
          : placement.sourceColumn - 1;
      const leftCell = getSourceCellAt(grid, rowIndex, leftNeighborColumn);

      const box = {
        xPx: xPx + placement.left,
        yPx: rowYPx + spacing.top,
        widthPx: placement.width,
        heightPx,
      };
      const sideSegments =
        rowSpan > 1 && cell.rowBorders !== undefined
          ? buildTableCellSideSegments({
              cell,
              rowIndex,
              rowSpan,
              rowTops,
              spacingTop: spacing.top,
              boxHeight: heightPx,
              grid,
              leftNeighborColumn,
              isFirstColumn,
              bordersSeparated,
            })
          : undefined;
      const drawLeft =
        bordersSeparated ||
        isFirstColumn ||
        !hasVisibleBorder(
          effectiveCellSideBorderAt(grid, leftCell, "right", rowIndex),
        );
      const firstSegment = sideSegments?.[0];
      const collapsedLeftInsetPx = collapsedInteriorLeftBorderInset({
        bordersSeparated,
        isFirstColumn,
        drawLeft: firstSegment ? firstSegment.drawLeft : drawLeft,
        bidi: block.bidi === true,
        ownLeftBorder: firstSegment
          ? firstSegment.left
          : effectiveCellSideBorderAt(grid, cell, "left", rowIndex),
      });
      const centerSideOnGrid =
        block.sideBorderAlignment === "gridCenter" && !bordersSeparated;
      composer.region(
        {
          kind: HIT_REGION_KINDS.tableCell,
          rect: box,
          model: { rowIndex, columnIndex: placement.sourceColumn },
        },
        () => {
          paintCell({
            composer,
            floatingLayer,
            pageGeometry,
            cell,
            cellMeasure,
            nested: measure.opening?.nested ?? NO_NESTED_OPENINGS,
            box,
            borderInsets: getTableCellBorderInsets({
              grid,
              cell,
              rowAbove: tablePlacedCellAbove(placedCell),
              bordersSeparated,
            }),
            context,
            paintTextBox,
            visibleBand,
            ...(cellBand
              ? {
                  contentBandPx: {
                    top: rowYPx + cellBand.top,
                    bottom: rowYPx + cellBand.bottom,
                  },
                }
              : {}),
            ...(sideSegments && sideSegments.length > 0
              ? { sideSegments }
              : {}),
            collapsedLeftInsetPx,
            centerSideOnGrid,
            sides: {
              // The shared edge belongs to the upper / leading cell; the other
              // side suppresses its own only when that owner actually draws one.
              // Spaced cells share no edge, so each one paints all four.
              top: tableCellPaintsTopEdge({
                bordersSeparated,
                ...tableCellNeighbourAbove(
                  grid,
                  paintedAbove(placement.sourceColumn),
                  placement.sourceColumn,
                ),
              }),
              bottom: !tableCellSpansShownRowAfter(grid, cell, lastRow),
              left: drawLeft,
              right: true,
            },
          });
        },
      );
    }
  };

  let cursorYPx = yPx;
  for (let rowIndex = fromRow; rowIndex < toRow; rowIndex += 1) {
    const rowMeasure = measure.rows[rowIndex];
    if (!rowMeasure) {
      continue;
    }
    paintRow(rowIndex, cursorYPx);
    cursorYPx += rowMeasure.height;
  }
};

type PaintFragmentBottomBordersOptions = {
  readonly composer: PageComposer;
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TablePlacedMeasure;
  readonly context: BuildContext;
};

const paintFragmentBottomBorders = ({
  composer,
  fragment,
  block,
  measure,
  context,
}: PaintFragmentBottomBordersOptions): void => {
  if (fragment.continuesOnNext !== true || fragment.bottomClip === undefined)
    return;

  const primitives: DisplayPrimitive[] = [];
  for (const { left, width, border } of tableFragmentBottomBorders({
    fragment,
    block,
    measure,
  })) {
    paintBorderEdge(primitives, {
      border,
      side: "bottom",
      label: "table fragment bottom border",
      box: {
        xPx: fragment.x + left,
        yPx: fragment.y,
        widthPx: width,
        heightPx: fragment.height,
      },
      context,
    });
  }
  composer.push(primitives);
};

export type TableBlockPaintOptions = {
  readonly composer: PageComposer;
  /**
   * The enclosing table's floating layer, for a table nested in a cell; a
   * table without one paints its floating content after its cells.
   */
  readonly floatingLayer?: FloatingLayer;
  readonly block: TableBlock;
  /** The table as the box holding it places it. */
  readonly measure: NestedTablePlacedMeasure;
  readonly xPx: number;
  readonly yPx: number;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
  readonly visibleBand?: VisibleBand | undefined;
};

/** A table nested in a cell or box, as the box holding it places it. */
export const paintTableBlock = ({
  composer,
  floatingLayer,
  block,
  measure,
  xPx,
  yPx,
  context,
  paintTextBox,
  visibleBand,
}: TableBlockPaintOptions): void => {
  const layer = floatingLayer ?? [];
  paintTableBody({
    composer,
    floatingLayer: layer,
    // The painter resolves page-anchored pictures in a top-level table only.
    pageGeometry: undefined,
    block,
    measure,
    xPx,
    yPx,
    rows: { kind: "body", fromRow: 0, toRow: block.rows.length },
    context,
    paintTextBox,
    visibleBand,
  });
  if (floatingLayer === undefined) {
    paintFloatingLayer(layer, composer);
  }
};

export type TablePaintOptions = {
  readonly composer: PageComposer;
  /** The page a body table is on; story tables resolve no page anchors. */
  readonly pageGeometry: PageGeometry | undefined;
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
};

type PaintFragmentBodyOptions = {
  readonly into: PageComposer;
  readonly floatingLayer: FloatingLayer;
  readonly visibleBand?: VisibleBand | undefined;
};

/**
 * A table fragment's primitives. A fragment that cuts a row mid-content wraps
 * its rows in a `clipGroup` and starts them `topClip` px higher, which is what
 * the painter's negative row-stack offset plus `overflow: hidden` does.
 */
export const paintTableFragment = ({
  composer,
  pageGeometry,
  fragment,
  block,
  measure: tableMeasure,
  context,
  paintTextBox,
}: TablePaintOptions): void => {
  const measure = tableFragmentMeasure({
    fragment,
    block,
    measure: tableMeasure,
  });
  const headerRowCount =
    fragment.continuesFromPrev === true ? (fragment.headerRowCount ?? 0) : 0;
  let headerHeightPx = 0;
  for (let rowIndex = 0; rowIndex < headerRowCount; rowIndex += 1) {
    headerHeightPx += measure.rows[rowIndex]?.height ?? 0;
  }

  const paintHeaders = (
    into: PageComposer,
    floatingLayer: FloatingLayer,
  ): void => {
    if (headerRowCount === 0) {
      return;
    }
    paintTableBody({
      composer: into,
      floatingLayer,
      pageGeometry,
      block,
      measure,
      xPx: fragment.x,
      yPx: fragment.y,
      rows: { kind: "repeatedHeader", headerRowCount },
      context,
      paintTextBox,
      visibleBand: undefined,
    });
  };

  const topClipPx = fragment.topClip ?? 0;
  const paintBody = ({
    into,
    floatingLayer,
    visibleBand,
  }: PaintFragmentBodyOptions): void => {
    paintTableBody({
      composer: into,
      floatingLayer,
      pageGeometry,
      block,
      measure,
      xPx: fragment.x,
      yPx: fragment.y + headerHeightPx - topClipPx,
      rows: {
        kind: "body",
        fromRow: fragment.fromRow,
        toRow: fragment.toRow,
      },
      context,
      paintTextBox,
      visibleBand,
      rowClips: tableFragmentRowClips(fragment, measure),
    });
  };

  if (fragment.topClip === undefined && fragment.bottomClip === undefined) {
    const floatingLayer: FloatingLayer = [];
    paintHeaders(composer, floatingLayer);
    paintBody({ into: composer, floatingLayer });
    paintFloatingLayer(floatingLayer, composer);
    return;
  }

  // A fragment that cuts a row mid-content keeps its body primitives and hit
  // regions together inside the clip group. Both use page coordinates, so a
  // structured backend can preserve row, cell and text ancestry while paint
  // backends ignore the hit data.
  // The fragment clips its body rows and what floats out of them; repeated
  // header rows sit outside that clip, and so does what floats out of them.
  const headerLayer: FloatingLayer = [];
  paintHeaders(composer, headerLayer);
  const clip: DisplayRect = {
    xPx: fragment.x,
    yPx: fragment.y + headerHeightPx,
    widthPx: fragment.width,
    heightPx: Math.max(0, fragment.height - headerHeightPx),
  };
  const clipped = createPageComposer();
  const bodyLayer: FloatingLayer = [];
  paintBody({
    into: clipped,
    floatingLayer: bodyLayer,
    visibleBand: tableHasFloatingCellContent(block)
      ? undefined
      : { top: clip.yPx, bottom: clip.yPx + clip.heightPx },
  });
  paintFloatingLayer(bodyLayer, clipped);
  composer.push([
    {
      kind: "clipGroup",
      rect: clip,
      children: [...clipped.primitives()],
      regions: [...clipped.regions()],
    },
  ]);
  paintFloatingLayer(headerLayer, composer);
  paintFragmentBottomBorders({ composer, fragment, block, measure, context });
};
