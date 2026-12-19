import { panic } from "better-result";

import { maxOf, minOf } from "../../utils/extremes";
import type { DisplayPrimitive } from "../types";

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

const corners = ({ left, right, top, bottom }: PrimitiveBounds): Point[] => [
  { x: left, y: top },
  { x: right, y: top },
  { x: left, y: bottom },
  { x: right, y: bottom },
];

/**
 * The box `primitives` paint in. A glyph run spans its advances across and a
 * full em above and below its baseline; strokes count by their centre line.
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
    case "rect":
    case "image":
      return {
        left: primitive.rect.xPx,
        right: primitive.rect.xPx + primitive.rect.widthPx,
        top: primitive.rect.yPx,
        bottom: primitive.rect.yPx + primitive.rect.heightPx,
      };
    case "line":
      return boundsOfPoints([
        { x: primitive.x1Px, y: primitive.y1Px },
        { x: primitive.x2Px, y: primitive.y2Px },
      ]);
    case "polygon":
    case "polyline":
      return boundsOfPoints(
        primitive.points.map(({ xPx, yPx }) => ({ x: xPx, y: yPx })),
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
