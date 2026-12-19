import { panic } from "better-result";

import { maxOf, minOf } from "../../utils/extremes";
import { strokeCrossExtentPx } from "../primitives";
import type { DisplayPrimitive, DisplayStroke } from "../types";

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

/** The corners of the band a stroke of `reach` each side paints along `a` to `b`, with butt ends. */
const segmentBand = (a: Point, b: Point, reach: number): Point[] => {
  const length = Math.hypot(b.x - a.x, b.y - a.y);
  if (length === 0) return [a];
  const nx = (-(b.y - a.y) / length) * reach;
  const ny = ((b.x - a.x) / length) * reach;
  return [
    { x: a.x + nx, y: a.y + ny },
    { x: a.x - nx, y: a.y - ny },
    { x: b.x + nx, y: b.y + ny },
    { x: b.x - nx, y: b.y - ny },
  ];
};

const unit = (from: Point, to: Point): Point | undefined => {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  return length === 0
    ? undefined
    : { x: (to.x - from.x) / length, y: (to.y - from.y) / length };
};

/** Where a mitred join at `at` reaches, when the miter limit keeps it. */
const miterTip = (
  previous: Point,
  at: Point,
  next: Point,
  reach: number,
): Point | undefined => {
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

/** Every point a stroke along `points` paints out to. */
const strokedPathReach = (
  points: readonly Point[],
  stroke: DisplayStroke,
): Point[] => {
  const reach = strokeCrossExtentPx(stroke) / 2;
  const bands = points
    .slice(1)
    .flatMap((point, index) =>
      segmentBand(points[index] ?? point, point, reach),
    );
  const tips = points.slice(1, -1).flatMap((point, index) => {
    const previous = points[index];
    const next = points[index + 2];
    const tip =
      previous && next ? miterTip(previous, point, next, reach) : undefined;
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
    }
    case "opacityGroup":
      return primitivesBounds(primitive.children);
    default:
      primitive satisfies never;
      return panic("unhandled display primitive kind");
  }
};
