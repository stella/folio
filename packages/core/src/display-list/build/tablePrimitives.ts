/**
 * Table fragments → primitives.
 *
 * Order is fixed here rather than left to a backend. Every fill a table shows
 * on a page paints before any of its cells: a cell's fill starts on the outer edge of
 * its neighbour's border, and a rasteriser that fills each pixel a shape
 * touches would cover that border with it. Per cell the order is then borders,
 * content, diagonals. `renderTable.ts` gets its order from CSS (a background
 * paints under its own border, a `z-index: 1` diagonal over the content);
 * nothing in a display list would reproduce it by accident. What floats out of
 * a cell paints after every cell of its table, above them all, as the
 * painter's `z-index: 10` floating layers do.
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
import type { TableNestedOpenings } from "../../layout-engine/measure/measureTypes";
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
  type PlacedTableCellMeasure,
  type TableCellGaps,
  type TableCellWrap,
  walkTableCellFlow,
} from "../../layout-engine/measure/tableCellFlow";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  effectiveCellBottomBorder,
  effectiveCellTopBorder,
  getTableCellBorderInsets,
  getTableCellEdgeBands,
  getTableCellSpacingInsetsY,
  type TableCellBorderInsets,
  tableCellNeighbourAbove,
  tableCellPaintsTopEdge,
  type TableCellPlacement,
  tableCellShownRowSpan,
  tableCellSides,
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
  isFloatingImageRun,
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
import {
  blockRegion,
  createPageComposer,
  type DeferredPaint,
  type PageComposer,
  storyBlockRegion,
} from "./regions";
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

/**
 * Whether a cell's content turns in print. A rotateGroup carries its
 * children's regions in its own space, but links and comment rectangles are
 * collected in page space, so a cell holding them, or anything but text and
 * floats, paints horizontally. Floats stay upright outside the group, as
 * the page painter places them.
 */
const turnsInPrint = (blocks: readonly FlowBlock[]): boolean =>
  blocks.every((block) => {
    if (block.kind === "textBox") {
      return isFloatingTextBoxBlock(block);
    }
    return (
      block.kind === "paragraph" &&
      block.runs.every((run) =>
        run.kind === "image"
          ? isFloatingImageRun(run)
          : run.kind === "text" &&
            run.hyperlink === undefined &&
            (run.commentIds?.length ?? 0) === 0,
      )
    );
  });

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
type FloatingLayer = DeferredPaint[];

const paintFloatingLayer = (
  layer: FloatingLayer,
  composer: PageComposer,
): void => {
  for (const paint of layer) {
    paint(composer);
  }
};

/** A layer painted together, cut to a rectangle. */
const clippedLayer =
  (layer: FloatingLayer, rect: DisplayRect): DeferredPaint =>
  (composer) => {
    const clipped = createPageComposer();
    paintFloatingLayer(layer, clipped);
    composer.push([
      {
        kind: "clipGroup",
        rect,
        children: [...clipped.primitives()],
        regions: [...clipped.regions()],
      },
    ]);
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
  /** Left edge of upright content, from the cell box's (`tableCellSides`). */
  readonly contentLeftPx: number;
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
  contentLeftPx,
  centerSideOnGrid = false,
}: PaintCellOptions): void => {
  const primitives: DisplayPrimitive[] = [];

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
  const isRotated =
    directionMode === "rotated" &&
    context.cellTextMode === "print" &&
    turnsInPrint(cell.blocks);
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
  const wrap = isRotated
    ? ({ kind: "turned", width: contentWidthPx } as const)
    : ({ kind: "measured", width: contentWidthPx } as const);
  const turnCentre = tableCellTurnCentre({
    boxWidth: box.widthPx,
    boxHeight: box.heightPx,
    bands: edgeBands,
  });
  const originXPx = box.xPx + turnCentre.x;
  const originYPx = box.yPx + turnCentre.y;
  // Where the cell's flow starts upright: its floats place from here even
  // when its text turns.
  const flowLeftPx = box.xPx + contentLeftPx;
  const contentXPx = isRotated ? originXPx - contentWidthPx / 2 : flowLeftPx;
  // The content box applies `w:vAlign`'s spare height, as the editor's caret
  // and the page painter place it.
  const contentBox = tableCellContentBox({
    cell,
    measuredHeight: cellMeasure.height,
    boxHeight: box.heightPx,
    insets: borderInsets,
  });
  const flowTopPx = box.yPx + contentBox.contentTop;
  const resolvePageAnchored: ResolveTableCellFloatingPosition | undefined =
    pageGeometry === undefined
      ? undefined
      : (run, paragraphY) => {
          const position = resolveAnchoredImagePosition(
            run,
            flowTopPx - pageGeometry.marginTop + paragraphY,
            pageGeometry,
          );
          return {
            x: pageGeometry.marginLeft + position.x - flowLeftPx,
            y: pageGeometry.marginTop + position.y - flowTopPx,
            side: position.side,
          };
        };
  const floatingImages = getTableCellFloatingImages(
    cell,
    cellMeasure,
    contentWidthPx,
    resolvePageAnchored,
  );
  const floatingZones = buildTableCellFloatingZones(
    floatingImages,
    contentWidthPx,
  );
  // A turned cell's content height runs across the cell's width.
  const contentHeightPx = isRotated
    ? walkTableCellFlow(
        {
          blocks: cell.blocks,
          measures: cellMeasure.blocks,
          gaps: cellMeasure.gaps,
          wrap,
          floatingZones,
        },
        () => undefined,
      )
    : cellMeasure.height;
  const contentYPx = isRotated ? originYPx - contentHeightPx / 2 : flowTopPx;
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
  for (const image of floatingImages) {
    ownLayer.push((target) => {
      target.push(
        paintImage({
          source: image,
          rect: {
            xPx: flowLeftPx + image.x,
            yPx: flowTopPx + image.y,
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
  const { behindText } = context;
  const firstBehind = behindText.length;
  const nestedBehind: FloatingLayer = [];
  paintCellBlocks({
    composer: contentComposer,
    floatingLayer: ownLayer,
    contentLayer,
    nestedBehind,
    blocks: cell.blocks,
    measures: cellMeasure.blocks,
    xPx: contentXPx,
    yPx: contentYPx,
    floatOrigin: { xPx: flowLeftPx, yPx: flowTopPx },
    wrap,
    inlinePictureViewport: cellPictureViewport,
    context,
    paintTextBox,
    visibleBand: isRotated ? undefined : horizontalBand,
    gaps: cellMeasure.gaps,
    nested,
    floatingZones,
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
    // Content may overrun the band by rounding and still paint whole; a click
    // on that overrun belongs to the cell below.
    composer.adopt(contentComposer, cellClipPx);
  }
  // The painter's cell box clips what floats in its nested tables whether
  // or not the cell's own flow fits it.
  const nestedClip = bandRect(box, contentBandPx ?? cellClipPx);
  if (contentLayer.length > 0) {
    floatingLayer.push(clippedLayer(contentLayer, nestedClip));
  }
  if (nestedBehind.length > 0) {
    behindText.splice(firstBehind, 0, clippedLayer(nestedBehind, nestedClip));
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
  /** What the cell's nested tables hold behind their text. */
  readonly nestedBehind: FloatingLayer;
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly Measure[];
  readonly xPx: number;
  readonly yPx: number;
  readonly wrap: TableCellWrap;
  /** Where the cell's floats place from: upright, even for turned text. */
  readonly floatOrigin: { readonly xPx: number; readonly yPx: number };
  readonly inlinePictureViewport: HorizontalClipViewport;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
  readonly visibleBand: VisibleBand | undefined;
  readonly gaps: TableCellGaps;
  readonly nested: TableNestedOpenings;
  /** The cell's floats its paragraphs wrap around. */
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
  nestedBehind,
  blocks,
  measures,
  xPx,
  yPx,
  floatOrigin,
  wrap,
  inlinePictureViewport,
  context,
  paintTextBox,
  visibleBand,
  gaps,
  nested,
  floatingZones,
}: PaintCellBlocksOptions): void => {
  const widthPx = wrap.width;
  walkTableCellFlow({ blocks, measures, gaps, wrap, floatingZones }, (step) => {
    if (step.kind === "missing") {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.missingBlock,
        pageIndex: context.pageIndex,
        detail:
          step.block === undefined
            ? `table cell content at index ${String(step.index)} has no block`
            : `table cell block ${String(step.block.id)} has no measure`,
        ...(step.block === undefined
          ? {}
          : { item: unsupportedItem(context, step.block.id) }),
      });
      return;
    }
    const { index, block, measure, placement, floatAnchorTop } = step;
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
      return;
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
      return;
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
          const firstNested = context.behindText.length;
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
          nestedBehind.push(...context.behindText.splice(firstNested));
        },
      );
      return;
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
      return;
    }

    if (block.kind === "textBox" && measure.kind === "textBox") {
      const floating = isFloatingTextBoxBlock(block);
      const origin = floating
        ? tableCellFloatingTextBoxOrigin({
            block,
            anchorTop: floatAnchorTop,
            contentWidth: widthPx,
          })
        : { x: 0, y: placement.contentTop };
      const corner = floating ? floatOrigin : { xPx, yPx };
      const fragment = {
        kind: "textBox",
        blockId: block.id,
        x: corner.xPx + origin.x,
        y: corner.yPx + origin.y,
        width: measure.width,
        height: measure.height,
      } as const;
      const paint = (target: PageComposer): void => {
        target.region(
          // Behind the text it stands outside its story's own region.
          (block.wrapType === "behind" ? storyBlockRegion : blockRegion)({
            fragment,
            kind: HIT_REGION_KINDS.textBox,
            context,
          }),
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
      if (floating && block.wrapType === "behind") {
        context.behindText.push(paint);
      } else if (floating) {
        floatingLayer.push(paint);
      } else {
        paint(composer);
      }
      return;
    }

    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.fragmentKind,
      pageIndex: context.pageIndex,
      detail: `table cell content of kind ${block.kind} is not painted`,
      item: unsupportedItem(context, block.id),
    });
  });
};

/** The rows one call paints: a continuation's repeated header, or body rows. */
type TableBodyRows =
  | { readonly kind: "repeatedHeader"; readonly headerRowCount: number }
  | { readonly kind: "body"; readonly fromRow: number; readonly toRow: number };

type TableBodyPaintOptions = {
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
  /** What a split fragment shows of its rows' fills; its cells clip as a group. */
  readonly fillClip?: DisplayRect | undefined;
  /** What a split fragment shows of each body row (`tableFragmentRows.ts`). */
  readonly rowClips?: readonly TableFragmentRowClip[] | undefined;
};

const rowIsPainted = (row: TableRow | undefined): row is TableRow =>
  row !== undefined && row.hidden !== true;

/**
 * Rows painted in two steps: the fills of everything one table shows on a page
 * go down before the first of its cells.
 */
export type TableRowsPaint = {
  /** Cell and cell-spacing fills. */
  readonly paintFills: (composer: PageComposer) => void;
  /** Borders and content, each row and cell in its own region. */
  readonly paintCells: (composer: PageComposer) => void;
};

type PlacedCell = {
  readonly cell: TableCell;
  readonly cellIndex: number;
  readonly cellMeasure: PlacedTableCellMeasure;
  readonly placement: TableCellPlacement;
  readonly box: CellBox;
  readonly rowSpan: number;
  readonly spacingTop: number;
};

type TableFill = {
  readonly color: string;
  /** What the fill is, for a color no backend can paint. */
  readonly label: string;
  readonly rects: readonly DisplayRect[];
};

/** The part of `rect` inside `clip`, or undefined when none is. */
const cutRect = (
  rect: DisplayRect,
  clip: DisplayRect,
): DisplayRect | undefined => {
  const xPx = Math.max(rect.xPx, clip.xPx);
  const yPx = Math.max(rect.yPx, clip.yPx);
  const widthPx =
    Math.min(rect.xPx + rect.widthPx, clip.xPx + clip.widthPx) - xPx;
  const heightPx =
    Math.min(rect.yPx + rect.heightPx, clip.yPx + clip.heightPx) - yPx;
  return widthPx > 0 && heightPx > 0
    ? { xPx, yPx, widthPx, heightPx }
    : undefined;
};

type PlacedRow = {
  readonly row: TableRow;
  readonly rowMeasure: TablePlacedMeasure["rows"][number];
  readonly rowIndex: number;
  readonly rowYPx: number;
};

const tableBodyPaint = ({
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
  fillClip,
  rowClips,
}: TableBodyPaintOptions): TableRowsPaint => {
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

  const eachPlacedRow = (visit: (row: PlacedRow) => void): void => {
    let rowYPx = yPx;
    for (let rowIndex = fromRow; rowIndex < toRow; rowIndex += 1) {
      const row = block.rows[rowIndex];
      const rowMeasure = measure.rows[rowIndex];
      if (!rowMeasure) {
        continue;
      }
      if (
        rowIsPainted(row) &&
        !isOutsideBand(
          visibleBand,
          rowYPx,
          rowYPx +
            tableRowPaintBottom(row, rowIndex, rowTops) -
            (rowTops[rowIndex] ?? 0),
        )
      ) {
        visit({ row, rowMeasure, rowIndex, rowYPx });
      }
      rowYPx += rowMeasure.height;
    }
  };

  const eachPlacedCell = (
    { row, rowMeasure, rowIndex, rowYPx }: PlacedRow,
    visit: (cell: PlacedCell) => void,
  ): void => {
    for (const [cellIndex, cell] of row.cells.entries()) {
      const cellMeasure = rowMeasure.cells[cellIndex];
      const placement = placements.get(cell);
      if (!cellMeasure || !placement) {
        continue;
      }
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
      visit({
        cell,
        cellIndex,
        cellMeasure,
        placement,
        rowSpan,
        spacingTop: spacing.top,
        box: {
          xPx: xPx + placement.left,
          yPx: rowYPx + spacing.top,
          widthPx: placement.width,
          heightPx: Math.max(0, slotHeightPx - spacing.top - spacing.bottom),
        },
      });
    }
  };

  // The table's shading fills the cell-spacing gaps between the cells; an
  // unshaded cell is left as a hole.
  const rowGapRects = (rowIndex: number, rowYPx: number): DisplayRect[] =>
    tableRowGapRects({
      rowCount: block.rows.length,
      lastRow,
      rowIndex,
      rowTops,
      grid,
      placements,
      columnWidths: measure.columnWidths,
      cellSpacing: block.cellSpacing,
      bidi: block.bidi === true,
    }).map((rect) => ({
      xPx: xPx + rect.x,
      yPx: rowYPx + rect.y,
      widthPx: rect.width,
      heightPx: rect.height,
    }));

  const paintFills = (composer: PageComposer): void => {
    const primitives: DisplayPrimitive[] = [];
    const paintFill = ({ color, label, rects }: TableFill): void => {
      const fill = parseDisplayColor(color);
      if (!fill) {
        context.unsupported.report({
          construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
          pageIndex: context.pageIndex,
          detail: `${label} ${color}`,
        });
        return;
      }
      for (const authored of rects) {
        const rect = fillClip ? cutRect(authored, fillClip) : authored;
        if (rect) {
          primitives.push({ kind: "rect", rect, fill });
        }
      }
    };
    eachPlacedRow((placedRow) => {
      const { row, rowIndex, rowYPx } = placedRow;
      if (row.gapFill !== undefined) {
        paintFill({
          color: row.gapFill,
          label: "table cell spacing fill",
          rects: rowGapRects(rowIndex, rowYPx),
        });
      }
      eachPlacedCell(placedRow, ({ cell, box }) => {
        if (cell.background) {
          paintFill({
            color: cell.background,
            label: "table cell background",
            rects: [box],
          });
        }
      });
    });
    composer.push(primitives);
  };

  const paintPlacedCell = (
    composer: PageComposer,
    { rowIndex, rowYPx }: PlacedRow,
    {
      cell,
      cellIndex,
      cellMeasure,
      placement,
      box,
      rowSpan,
      spacingTop,
    }: PlacedCell,
  ): void => {
    const cellBand =
      rowIndex >= fromRow
        ? rowClips?.[rowIndex - fromRow]?.cells?.[cellIndex]
        : undefined;
    const rowAbove = tablePlacedCellAbove({
      measure,
      rowIndex,
      column: placement.sourceColumn,
    });
    const { drawLeft, sideSegments, contentLeft } = tableCellSides({
      grid,
      cell,
      placement,
      columnCount: measure.columnWidths.length,
      bidi: block.bidi === true,
      bordersSeparated,
      rowIndex,
      rowSpan,
      rowTops,
      spacingTop,
      boxHeight: box.heightPx,
    });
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
            rowAbove,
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
          ...(sideSegments && sideSegments.length > 0 ? { sideSegments } : {}),
          contentLeftPx: contentLeft,
          centerSideOnGrid:
            block.sideBorderAlignment === "gridCenter" && !bordersSeparated,
          sides: {
            // The shared edge belongs to the upper / leading cell; the other
            // side suppresses its own only when that owner actually draws one.
            // Spaced cells share no edge, so each one paints all four.
            top: tableCellPaintsTopEdge({
              bordersSeparated,
              ...tableCellNeighbourAbove(
                grid,
                rowAbove,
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
  };

  const paintCells = (composer: PageComposer): void => {
    eachPlacedRow((placedRow) => {
      composer.region(
        {
          kind: HIT_REGION_KINDS.tableRow,
          rect: {
            xPx,
            yPx: placedRow.rowYPx,
            widthPx: measure.columnWidths.reduce(
              (total, width) => total + width,
              0,
            ),
            heightPx: placedRow.rowMeasure.height,
          },
          model: { rowIndex: placedRow.rowIndex },
        },
        () => {
          eachPlacedCell(placedRow, (placedCell) => {
            paintPlacedCell(composer, placedRow, placedCell);
          });
        },
      );
    });
  };

  return { paintFills, paintCells };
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
  const body = tableBodyPaint({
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
  body.paintFills(composer);
  body.paintCells(composer);
  if (floatingLayer === undefined) {
    paintFloatingLayer(layer, composer);
  }
};

export type TablePaintOptions = {
  /** The page a body table is on; story tables resolve no page anchors. */
  readonly pageGeometry: PageGeometry | undefined;
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly context: BuildContext;
  readonly paintTextBox: PaintTextBox;
};

/**
 * A table fragment's paint. Fragments of one table can follow each other on a
 * page, so whoever paints them puts the fills of all under the cells of all. A fragment that cuts a row mid-content wraps
 * its rows in a `clipGroup` and starts them `topClip` px higher, which is what
 * the painter's negative row-stack offset plus `overflow: hidden` does.
 */
export const tableFragmentPaint = ({
  pageGeometry,
  fragment,
  block,
  measure: tableMeasure,
  context,
  paintTextBox,
}: TablePaintOptions): TableRowsPaint => {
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

  const headerPaint = (
    floatingLayer: FloatingLayer,
  ): TableRowsPaint | undefined =>
    headerRowCount === 0
      ? undefined
      : tableBodyPaint({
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

  const topClipPx = fragment.topClip ?? 0;
  type BodyClip = {
    readonly visibleBand: VisibleBand | undefined;
    readonly fillClip: DisplayRect;
  };
  const bodyPaint = (
    floatingLayer: FloatingLayer,
    clip?: BodyClip,
  ): TableRowsPaint =>
    tableBodyPaint({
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
      visibleBand: clip?.visibleBand,
      fillClip: clip?.fillClip,
      rowClips: tableFragmentRowClips(fragment, measure),
    });

  if (fragment.topClip === undefined && fragment.bottomClip === undefined) {
    const floatingLayer: FloatingLayer = [];
    const headers = headerPaint(floatingLayer);
    const body = bodyPaint(floatingLayer);
    return {
      paintFills: (composer) => {
        headers?.paintFills(composer);
        body.paintFills(composer);
      },
      paintCells: (composer) => {
        headers?.paintCells(composer);
        body.paintCells(composer);
        paintFloatingLayer(floatingLayer, composer);
      },
    };
  }

  // A fragment that cuts a row mid-content keeps its rows' borders, content
  // and hit regions together inside the clip group. Both use page coordinates,
  // so a structured backend can preserve row, cell and text ancestry while
  // paint backends ignore the hit data. The rows' fills go under the header
  // rows' borders, so they stand before the group, each cut to its rect.
  // The fragment clips its body rows and what floats out of them; repeated
  // header rows sit outside that clip, and so does what floats out of them.
  const clip: DisplayRect = {
    xPx: fragment.x,
    yPx: fragment.y + headerHeightPx,
    widthPx: fragment.width,
    heightPx: Math.max(0, fragment.height - headerHeightPx),
  };
  const headerLayer: FloatingLayer = [];
  const bodyLayer: FloatingLayer = [];
  const headers = headerPaint(headerLayer);
  const body = bodyPaint(bodyLayer, {
    visibleBand: tableHasFloatingCellContent(block)
      ? undefined
      : { top: clip.yPx, bottom: clip.yPx + clip.heightPx },
    fillClip: clip,
  });
  return {
    paintFills: (composer) => {
      headers?.paintFills(composer);
      body.paintFills(composer);
    },
    paintCells: (composer) => {
      headers?.paintCells(composer);
      const { behindText } = context;
      const firstBehind = behindText.length;
      const paintFloats: DeferredPaint = (clipped) => {
        paintFloatingLayer(bodyLayer, clipped);
      };
      clippedLayer([body.paintCells, paintFloats], clip)(composer);
      const bodyBehind = behindText.splice(firstBehind);
      if (bodyBehind.length > 0) {
        behindText.push(clippedLayer(bodyBehind, clip));
      }
      paintFloatingLayer(headerLayer, composer);
      paintFragmentBottomBorders({
        composer,
        fragment,
        block,
        measure,
        context,
      });
    },
  };
};
