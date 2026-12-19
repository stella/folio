/**
 * The box `primitivesBounds` gives holds every point a stroke paints: the
 * band its cross extent covers each side of the path, and the tip of every
 * join the PDF backend mitres. A cell decides from this box whether its
 * content needs the clip the page painter always applies.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { BLACK, strokeCrossExtentPx } from "../primitives";
import type {
  DisplayPrimitive,
  DisplayStroke,
  DisplayStrokePattern,
} from "../types";
import { primitivesBounds } from "./primitiveBounds";

type Point = { readonly x: number; readonly y: number };

const EPSILON = 1e-6;
/** Samples across and along each stroked segment. */
const SAMPLES = 8;
/** ISO 32000-1, 8.4.3.5: the miter limit a PDF content stream starts with. */
const PDF_MITER_LIMIT = 10;
const PATTERNS = [
  "solid",
  "dashed",
  "dotted",
  "double",
  "wavy",
] as const satisfies readonly DisplayStrokePattern[];

const strokeArbitrary: fc.Arbitrary<DisplayStroke> = fc.record({
  color: fc.constant(BLACK),
  thicknessPx: fc.double({ min: 0.25, max: 24, noNaN: true }),
  pattern: fc.constantFrom(...PATTERNS),
});
const coordinate = fc.double({ min: -300, max: 300, noNaN: true });
const pointArbitrary = fc.record({ xPx: coordinate, yPx: coordinate });

const strokedArbitrary: fc.Arbitrary<DisplayPrimitive> = fc.oneof(
  fc.record({
    kind: fc.constant("line" as const),
    x1Px: coordinate,
    y1Px: coordinate,
    x2Px: coordinate,
    y2Px: coordinate,
    stroke: strokeArbitrary,
  }),
  fc.record({
    kind: fc.constant("polyline" as const),
    points: fc.array(pointArbitrary, { minLength: 2, maxLength: 5 }),
    stroke: strokeArbitrary,
  }),
  fc.record({
    kind: fc.constant("rect" as const),
    rect: fc.record({
      xPx: coordinate,
      yPx: coordinate,
      widthPx: fc.double({ min: 0, max: 300, noNaN: true }),
      heightPx: fc.double({ min: 0, max: 300, noNaN: true }),
    }),
    stroke: strokeArbitrary,
  }),
);

const along = (a: Point, b: Point, t: number): Point => ({
  x: a.x + (b.x - a.x) * t,
  y: a.y + (b.y - a.y) * t,
});

/** Points spread over the band a stroke of `reach` paints along `a` to `b`. */
const bandSamples = (a: Point, b: Point, reach: number): Point[] => {
  const length = Math.hypot(b.x - a.x, b.y - a.y);
  if (length === 0) return [];
  const normal = { x: -(b.y - a.y) / length, y: (b.x - a.x) / length };
  return Array.from({ length: SAMPLES + 1 }, (_, i) => i / SAMPLES).flatMap(
    (t) =>
      Array.from({ length: SAMPLES + 1 }, (_, j) => (2 * j) / SAMPLES - 1).map(
        (s) => {
          const centre = along(a, b, t);
          return {
            x: centre.x + normal.x * s * reach,
            y: centre.y + normal.y * s * reach,
          };
        },
      ),
  );
};

/**
 * The outer corner a mitred join paints to: where the two segments' outer
 * edges meet, when it lies within the miter limit.
 */
const miterCorner = (
  [previous, at, next]: readonly [Point, Point, Point],
  reach: number,
): Point | undefined => {
  const d1 = { x: at.x - previous.x, y: at.y - previous.y };
  const d2 = { x: next.x - at.x, y: next.y - at.y };
  const cross = d1.x * d2.y - d1.y * d2.x;
  const l1 = Math.hypot(d1.x, d1.y);
  const l2 = Math.hypot(d2.x, d2.y);
  if (l1 === 0 || l2 === 0 || Math.abs(cross) < EPSILON * l1 * l2) {
    return undefined;
  }
  // The outer side is right of a left turn and left of a right turn.
  const side = cross > 0 ? -1 : 1;
  const n1 = { x: (-d1.y / l1) * side, y: (d1.x / l1) * side };
  const n2 = { x: (-d2.y / l2) * side, y: (d2.x / l2) * side };
  const p1 = { x: at.x + n1.x * reach, y: at.y + n1.y * reach };
  const p2 = { x: at.x + n2.x * reach, y: at.y + n2.y * reach };
  // p1 + u * d1 = p2 + v * d2
  const u = ((p2.x - p1.x) * d2.y - (p2.y - p1.y) * d2.x) / cross;
  const corner = { x: p1.x + u * d1.x, y: p1.y + u * d1.y };
  const miter = Math.hypot(corner.x - at.x, corner.y - at.y);
  return miter / reach <= PDF_MITER_LIMIT ? corner : undefined;
};

const paintedSamples = (primitive: DisplayPrimitive): Point[] => {
  switch (primitive.kind) {
    case "line": {
      const reach = strokeCrossExtentPx(primitive.stroke) / 2;
      return bandSamples(
        { x: primitive.x1Px, y: primitive.y1Px },
        { x: primitive.x2Px, y: primitive.y2Px },
        reach,
      );
    }
    case "polyline": {
      const reach = strokeCrossExtentPx(primitive.stroke) / 2;
      const points = primitive.points.map(({ xPx, yPx }) => ({
        x: xPx,
        y: yPx,
      }));
      const bands = points
        .slice(1)
        .flatMap((point, index) =>
          bandSamples(points[index] ?? point, point, reach),
        );
      const corners = points.slice(1, -1).flatMap((point, index) => {
        const previous = points[index];
        const next = points[index + 2];
        const corner =
          previous && next
            ? miterCorner([previous, point, next], reach)
            : undefined;
        return corner ? [corner] : [];
      });
      return [...bands, ...corners];
    }
    case "rect": {
      const { xPx, yPx, widthPx, heightPx } = primitive.rect;
      const reach = primitive.stroke
        ? strokeCrossExtentPx(primitive.stroke) / 2
        : 0;
      const corners = [
        { x: xPx, y: yPx },
        { x: xPx + widthPx, y: yPx },
        { x: xPx + widthPx, y: yPx + heightPx },
        { x: xPx, y: yPx + heightPx },
      ];
      const edges = corners.flatMap((corner, index) =>
        bandSamples(
          corner,
          corners[(index + 1) % corners.length] ?? corner,
          reach,
        ),
      );
      return [...corners, ...edges];
    }
    default:
      return [];
  }
};

const checkContains = (primitive: DisplayPrimitive): void => {
  const bounds = primitivesBounds([primitive]);
  for (const { x, y } of paintedSamples(primitive)) {
    if (
      !bounds ||
      x < bounds.left - EPSILON ||
      x > bounds.right + EPSILON ||
      y < bounds.top - EPSILON ||
      y > bounds.bottom + EPSILON
    ) {
      throw new Error(
        `${primitive.kind} paints (${x.toFixed(3)}, ${y.toFixed(3)}) outside ${JSON.stringify(bounds)}`,
      );
    }
  }
};

describe("primitive bounds", () => {
  test(
    "hold every point a stroke paints",
    async () => {
      await assertProperty(fc.property(strokedArbitrary, checkContains), {
        numRuns: 300,
        id: "primitive bounds hold every stroked point",
      });
    },
    propertyTestTimeout(30_000),
  );

  test("a thick vertical rule reaches half its width past its centre line", () => {
    const bounds = primitivesBounds([
      {
        kind: "line",
        x1Px: 184,
        y1Px: 10,
        x2Px: 184,
        y2Px: 30,
        stroke: { color: BLACK, thicknessPx: 12, pattern: "solid" },
      },
    ]);
    expect(bounds).toEqual({ left: 178, right: 190, top: 10, bottom: 30 });
  });
});
