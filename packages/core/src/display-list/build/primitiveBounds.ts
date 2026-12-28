import { panic } from "better-result";

import { maxOf, minOf } from "../../utils/extremes";
import { pdfQuantized, strokeCrossExtentPx } from "../primitives";
import type {
  DisplayPrimitive,
  DisplayRotateGroup,
  DisplayStroke,
} from "../types";

/** A box on the page, by its edges. */
export type PrimitiveBounds = {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
};

type Point = { readonly x: number; readonly y: number };

const boundsOfPoints = (
  points: readonly Point[],
): PrimitiveBounds | undefined =>
  points.length === 0
    ? undefined
    : {
        left: minOf(points.map(({ x }) => x)),
        right: maxOf(points.map(({ x }) => x)),
        top: minOf(points.map(({ y }) => y)),
        bottom: maxOf(points.map(({ y }) => y)),
      };

const union = (
  a: PrimitiveBounds | undefined,
  b: PrimitiveBounds | undefined,
): PrimitiveBounds | undefined => {
  if (!a) return b;
  if (!b) return a;
  return {
    left: Math.min(a.left, b.left),
    right: Math.max(a.right, b.right),
    top: Math.min(a.top, b.top),
    bottom: Math.max(a.bottom, b.bottom),
  };
};

/**
 * The PDF backend strokes a polyline as one path and leaves its join at the
 * format's default: a miter, cut to a bevel once the miter is longer than
 * this many stroke widths (ISO 32000-1, 8.4.3.5). The DOM backend paints each
 * segment as its own box, which the segments' bands cover.
 */
const PDF_DEFAULT_MITER_LIMIT = 10;

type SegmentBandOptions = {
  readonly from: Point;
  readonly to: Point;
  /** How far the stroke reaches each side of the segment. */
  readonly reach: number;
};

/** The corners of the butt-ended band a stroke paints along a segment. */
const segmentBand = ({ from, to, reach }: SegmentBandOptions): Point[] => {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  if (length === 0) return [from];
  const nx = (-(to.y - from.y) / length) * reach;
  const ny = ((to.x - from.x) / length) * reach;
  return [
    { x: from.x + nx, y: from.y + ny },
    { x: from.x - nx, y: from.y - ny },
    { x: to.x + nx, y: to.y + ny },
    { x: to.x - nx, y: to.y - ny },
  ];
};

const unit = (from: Point, to: Point): Point | undefined => {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  return length === 0
    ? undefined
    : { x: (to.x - from.x) / length, y: (to.y - from.y) / length };
};

type MiterTipOptions = {
  readonly previous: Point;
  readonly at: Point;
  readonly next: Point;
  /** Half the width of the stroke that joins there. */
  readonly reach: number;
};

/** Where a mitred join at `at` reaches, when the miter limit keeps it. */
const miterTip = ({
  previous,
  at,
  next,
  reach,
}: MiterTipOptions): Point | undefined => {
  const incoming = unit(previous, at);
  const outgoing = unit(at, next);
  if (!incoming || !outgoing) return undefined;
  // The tip lies outside the turn, along the bisector of the two directions.
  const outward = unit(outgoing, incoming);
  if (!outward) return undefined;
  const cosine = -(incoming.x * outgoing.x + incoming.y * outgoing.y);
  const sinHalf = Math.sqrt(Math.max(0, (1 - cosine) / 2));
  if (sinHalf === 0 || 1 / sinHalf > PDF_DEFAULT_MITER_LIMIT) return undefined;
  const distance = reach / sinHalf;
  return { x: at.x + outward.x * distance, y: at.y + outward.y * distance };
};

/**
 * Every point a stroke along `points` paints out to: each segment's band of
 * the stroke's cross extent, along the points the DOM backend places and
 * the rounded ones the PDF backend writes, and, where the PDF backend joins
 * segments of one path at the stroke's width, the tips of those joins.
 * Rounding turns a short segment's band, and moves a tip near the miter
 * limit or turns it to a bevel.
 */
const strokedPathReach = (
  points: readonly Point[],
  stroke: DisplayStroke,
): Point[] => {
  const reach = strokeCrossExtentPx(stroke) / 2;
  const written = points.map(({ x, y }) => ({
    x: pdfQuantized(x),
    y: pdfQuantized(y),
  }));
  const bands = [points, written].flatMap((path) =>
    path
      .slice(1)
      .flatMap((point, index) =>
        segmentBand({ from: path[index] ?? point, to: point, reach }),
      ),
  );
  const tipReach = pdfQuantized(stroke.thicknessPx) / 2;
  const tips = written.slice(1, -1).flatMap((at, index) => {
    const previous = written[index];
    const next = written[index + 2];
    const tip =
      previous && next
        ? miterTip({ previous, at, next, reach: tipReach })
        : undefined;
    return tip ? [tip] : [];
  });
  return [...(bands.length > 0 ? bands : points), ...tips];
};

const corners = ({ left, right, top, bottom }: PrimitiveBounds): Point[] => [
  { x: left, y: top },
  { x: right, y: top },
  { x: left, y: bottom },
  { x: right, y: bottom },
];

/**
 * The box `primitives` paint in. A glyph run spans its advances across and a
 * full em above and below its baseline; a stroke counts out to the edge of
 * the band it paints, joins included.
 * Undefined when nothing is painted.
 */
export const primitivesBounds = (
  primitives: readonly DisplayPrimitive[],
): PrimitiveBounds | undefined => {
  let bounds: PrimitiveBounds | undefined;
  for (const primitive of primitives) {
    bounds = union(bounds, primitiveBounds(primitive));
  }
  return bounds;
};

const primitiveBounds = (
  primitive: DisplayPrimitive,
): PrimitiveBounds | undefined => {
  switch (primitive.kind) {
    case "glyphRun": {
      const width = primitive.advancesPx.reduce(
        (sum, advance) => sum + advance,
        0,
      );
      return {
        left: primitive.xPx,
        right: primitive.xPx + width,
        top: primitive.baselineYPx - primitive.fontSizePx,
        bottom: primitive.baselineYPx + primitive.fontSizePx,
      };
    }
    case "rect": {
      // A stroke centred on the box's edges reaches half its band outside.
      const reach = primitive.stroke
        ? strokeCrossExtentPx(primitive.stroke) / 2
        : 0;
      return {
        left: primitive.rect.xPx - reach,
        right: primitive.rect.xPx + primitive.rect.widthPx + reach,
        top: primitive.rect.yPx - reach,
        bottom: primitive.rect.yPx + primitive.rect.heightPx + reach,
      };
    }
    case "image":
      return {
        left: primitive.rect.xPx,
        right: primitive.rect.xPx + primitive.rect.widthPx,
        top: primitive.rect.yPx,
        bottom: primitive.rect.yPx + primitive.rect.heightPx,
      };
    case "line":
      return boundsOfPoints(
        strokedPathReach(
          [
            { x: primitive.x1Px, y: primitive.y1Px },
            { x: primitive.x2Px, y: primitive.y2Px },
          ],
          primitive.stroke,
        ),
      );
    case "polygon":
      return boundsOfPoints(
        primitive.points.map(({ xPx, yPx }) => ({ x: xPx, y: yPx })),
      );
    case "polyline":
      return boundsOfPoints(
        strokedPathReach(
          primitive.points.map(({ xPx, yPx }) => ({ x: xPx, y: yPx })),
          primitive.stroke,
        ),
      );
    case "clipGroup": {
      const children = primitivesBounds(primitive.children);
      if (!children) return undefined;
      const { xPx, yPx, widthPx, heightPx } = primitive.rect;
      const left = Math.max(children.left, xPx);
      const right = Math.min(children.right, xPx + widthPx);
      const top = Math.max(children.top, yPx);
      const bottom = Math.min(children.bottom, yPx + heightPx);
      // A rule along the clip keeps its zero width or height.
      return left <= right && top <= bottom
        ? { left, right, top, bottom }
        : undefined;
    }
    case "rotateGroup": {
      const children = primitivesBounds(primitive.children);
      if (!children) return undefined;
      return rotatedBounds(primitive, children);
    }
    case "opacityGroup":
      return primitivesBounds(primitive.children);
    default:
      primitive satisfies never;
      return panic("unhandled display primitive kind");
  }
};

/** Bounds in the parent coordinate system, including reflections. */
export const rotatedBounds = (
  primitive: DisplayRotateGroup,
  children: PrimitiveBounds,
) => {
  const radians = (primitive.degrees * Math.PI) / 180;
  const { originXPx: ox, originYPx: oy } = primitive;
  const scaleX = primitive.scaleX ?? 1;
  const scaleY = primitive.scaleY ?? 1;
  return boundsOfPoints(
    corners(children).map(({ x, y }) => {
      const dx = (x - ox) * scaleX;
      const dy = (y - oy) * scaleY;
      return {
        x: ox + dx * Math.cos(radians) - dy * Math.sin(radians),
        y: oy + dx * Math.sin(radians) + dy * Math.cos(radians),
      };
    }),
  );
};
