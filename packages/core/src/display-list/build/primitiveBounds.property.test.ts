/**
 * The box `primitivesBounds` gives is the box the backends paint a stroke in:
 * every point the PDF backend's operators paint inside their clip, and every
 * box the DOM backend paints, and nothing past both. A cell decides from this
 * box whether its content needs the clip the page painter always applies.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { paintPage } from "../../pdf/paint";
import { BLACK, strokeCrossExtentPx } from "../primitives";
import type {
  DisplayPrimitive,
  DisplayStroke,
  DisplayStrokePattern,
} from "../types";
import { type PrimitiveBounds, primitivesBounds } from "./primitiveBounds";

type Point = { readonly x: number; readonly y: number };

/** The PDF writer rounds coordinates; compare to within its precision. */
const EPSILON = 0.01;
/** ISO 32000-1, 8.4.3.5: the miter limit a content stream starts with. */
const PDF_MITER_LIMIT = 10;
/** A zero-length segment paints nothing in either backend. */
const MIN_SEGMENT_PX = 0.5;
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
const extent = fc.double({ min: MIN_SEGMENT_PX, max: 300, noNaN: true });
type PointPx = { readonly xPx: number; readonly yPx: number };
const pointArbitrary = fc.record({ xPx: coordinate, yPx: coordinate });
const apart = (a: PointPx, b: PointPx): boolean =>
  Math.hypot(b.xPx - a.xPx, b.yPx - a.yPx) >= MIN_SEGMENT_PX;

/** The join angle at which a miter reaches the limit and turns to a bevel. */
const MITER_CUTOFF_ANGLE = 2 * Math.asin(1 / PDF_MITER_LIMIT);

/**
 * A polyline joining two short segments at an angle near the miter cutoff,
 * where the tip moves most with the coordinates the PDF writer rounds to.
 */
const acuteJoinArbitrary: fc.Arbitrary<DisplayPrimitive> = fc
  .record({
    at: pointArbitrary,
    heading: fc.double({ min: 0, max: 2 * Math.PI, noNaN: true }),
    angle: fc.double({
      min: MITER_CUTOFF_ANGLE * 0.98,
      max: MITER_CUTOFF_ANGLE * 1.02,
      noNaN: true,
    }),
    before: fc.double({ min: MIN_SEGMENT_PX, max: 2, noNaN: true }),
    after: fc.double({ min: MIN_SEGMENT_PX, max: 2, noNaN: true }),
    stroke: strokeArbitrary,
  })
  .map(({ at, heading, angle, before, after, stroke }) => ({
    kind: "polyline" as const,
    points: [
      {
        xPx: at.xPx + before * Math.cos(heading),
        yPx: at.yPx + before * Math.sin(heading),
      },
      at,
      {
        xPx: at.xPx + after * Math.cos(heading + angle),
        yPx: at.yPx + after * Math.sin(heading + angle),
      },
    ],
    stroke,
  }));

const strokedArbitrary: fc.Arbitrary<DisplayPrimitive> = fc.oneof(
  acuteJoinArbitrary,
  fc
    .record({
      kind: fc.constant("line" as const),
      x1Px: coordinate,
      y1Px: coordinate,
      x2Px: coordinate,
      y2Px: coordinate,
      stroke: strokeArbitrary,
    })
    .filter((line) =>
      apart(
        { xPx: line.x1Px, yPx: line.y1Px },
        { xPx: line.x2Px, yPx: line.y2Px },
      ),
    ),
  fc
    .record({
      kind: fc.constant("polyline" as const),
      points: fc.array(pointArbitrary, { minLength: 2, maxLength: 5 }),
      stroke: strokeArbitrary,
    })
    .filter(({ points }) =>
      points.slice(1).every((point, index) => {
        const previous = points[index];
        return previous !== undefined && apart(previous, point);
      }),
    ),
  fc.record({
    kind: fc.constant("rect" as const),
    rect: fc.record({
      xPx: coordinate,
      yPx: coordinate,
      widthPx: extent,
      heightPx: extent,
    }),
    stroke: strokeArbitrary,
  }),
);

const boxOf = (points: readonly Point[]): PrimitiveBounds | undefined =>
  points.length === 0
    ? undefined
    : {
        left: Math.min(...points.map(({ x }) => x)),
        right: Math.max(...points.map(({ x }) => x)),
        top: Math.min(...points.map(({ y }) => y)),
        bottom: Math.max(...points.map(({ y }) => y)),
      };

const intersect = (
  a: PrimitiveBounds,
  b: PrimitiveBounds | undefined,
): PrimitiveBounds | undefined => {
  if (!b) return a;
  const box = {
    left: Math.max(a.left, b.left),
    right: Math.min(a.right, b.right),
    top: Math.max(a.top, b.top),
    bottom: Math.min(a.bottom, b.bottom),
  };
  return box.left <= box.right && box.top <= box.bottom ? box : undefined;
};

/** The corners of the butt-ended band a stroke of `reach` paints along a to b. */
const bandCorners = (a: Point, b: Point, reach: number): Point[] => {
  const span = Math.hypot(b.x - a.x, b.y - a.y);
  if (span === 0) return [];
  const nx = (-(b.y - a.y) / span) * reach;
  const ny = ((b.x - a.x) / span) * reach;
  return [
    { x: a.x + nx, y: a.y + ny },
    { x: a.x - nx, y: a.y - ny },
    { x: b.x + nx, y: b.y + ny },
    { x: b.x - nx, y: b.y - ny },
  ];
};

/**
 * The outer corner of a mitred join: where the two segments' outer edges
 * meet, while the miter stays within the limit. A bevel adds no point the
 * bands do not.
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
  if (l1 === 0 || l2 === 0 || Math.abs(cross) < 1e-9 * l1 * l2) {
    return undefined;
  }
  // The outer side is right of a left turn and left of a right turn.
  const side = cross > 0 ? -1 : 1;
  const p1 = {
    x: at.x + (-d1.y / l1) * side * reach,
    y: at.y + (d1.x / l1) * side * reach,
  };
  const p2 = {
    x: at.x + (-d2.y / l2) * side * reach,
    y: at.y + (d2.x / l2) * side * reach,
  };
  // p1 + u * d1 = p2 + v * d2
  const u = ((p2.x - p1.x) * d2.y - (p2.y - p1.y) * d2.x) / cross;
  const corner = { x: p1.x + u * d1.x, y: p1.y + u * d1.y };
  const miterLength = 2 * Math.hypot(corner.x - at.x, corner.y - at.y);
  return miterLength / (2 * reach) <= PDF_MITER_LIMIT ? corner : undefined;
};

type Subpath = { readonly points: Point[]; closed: boolean };

/** What a stroked path paints with a content stream's default caps and joins. */
const strokedPathPoints = (
  subpaths: readonly Subpath[],
  widthPx: number,
): Point[] =>
  subpaths.flatMap(({ points, closed }) => {
    const reach = widthPx / 2;
    const start = points.at(0);
    const ring = closed && start ? [...points, start] : points;
    const bands = ring
      .slice(1)
      .flatMap((point, index) =>
        bandCorners(ring[index] ?? point, point, reach),
      );
    const joins: Point[] = [];
    const vertices: (readonly [Point, Point, Point])[] = [];
    for (let index = 1; index + 1 < ring.length; index++) {
      const [previous, at, next] = [
        ring[index - 1],
        ring[index],
        ring[index + 1],
      ];
      if (previous && at && next) vertices.push([previous, at, next]);
    }
    const second = ring.at(1);
    const beforeStart = ring.at(-2);
    if (closed && start && second && beforeStart) {
      vertices.push([beforeStart, start, second]);
    }
    for (const vertex of vertices) {
      const corner = miterCorner(vertex, reach);
      if (corner) joins.push(corner);
    }
    return [...bands, ...joins];
  });

const pdfOperatorLines = (primitive: DisplayPrimitive): string[] =>
  paintPage({
    page: {
      pageNumber: 1,
      widthPx: 816,
      heightPx: 1056,
      orientation: "portrait",
      primitives: [primitive],
      regions: [],
      links: [],
      comments: [],
    },
    fonts: new Map(),
    images: new Set(),
    pictures: new Map(),
  })
    .flatMap((part) => (part.kind === "literal" ? [part.text] : []))
    .join("")
    .split("\n")
    .filter(Boolean);

type GraphicsState = {
  readonly widthPx: number;
  readonly clip: PrimitiveBounds | undefined;
};

/**
 * The box the PDF backend paints `primitive` in: each stroked path's box cut
 * by the clip in force, read from the operators it writes.
 */
const pdfPainted = (primitive: DisplayPrimitive): Point[] => {
  const stack: GraphicsState[] = [];
  let state: GraphicsState = { widthPx: 1, clip: undefined };
  let subpaths: Subpath[] = [];
  const painted: Point[] = [];
  for (const line of pdfOperatorLines(primitive)) {
    const tokens = line.split(" ");
    const operator = tokens.at(-1);
    const numbers = tokens.slice(0, -1).map(Number);
    const point = (index: number): Point => ({
      x: numbers[index] ?? 0,
      y: numbers[index + 1] ?? 0,
    });
    switch (operator) {
      case "q":
        stack.push(state);
        break;
      case "Q":
        state = stack.pop() ?? state;
        break;
      case "w":
        state = { ...state, widthPx: numbers[0] ?? 1 };
        break;
      case "m":
        subpaths.push({ points: [point(0)], closed: false });
        break;
      case "l":
        subpaths.at(-1)?.points.push(point(0));
        break;
      case "h": {
        const last = subpaths.at(-1);
        if (last) last.closed = true;
        break;
      }
      case "re": {
        const { x, y } = point(0);
        const { x: w, y: h } = point(2);
        subpaths.push({
          points: [
            { x, y },
            { x: x + w, y },
            { x: x + w, y: y + h },
            { x, y: y + h },
          ],
          closed: true,
        });
        break;
      }
      case "S": {
        const box = boxOf(strokedPathPoints(subpaths, state.widthPx));
        const shown = box && intersect(box, state.clip);
        if (shown) {
          painted.push(
            { x: shown.left, y: shown.top },
            { x: shown.right, y: shown.bottom },
          );
        }
        subpaths = [];
        break;
      }
      case "n": {
        if (tokens[0] === "W" || tokens[0] === "W*") {
          const box = boxOf(subpaths.flatMap(({ points }) => points));
          state = { ...state, clip: box && intersect(box, state.clip) };
        }
        subpaths = [];
        break;
      }
      case "f":
      case "f*":
        subpaths = [];
        break;
      default:
        break;
    }
  }
  return painted;
};

/** The boxes the DOM backend paints `primitive` in. */
const domPainted = (primitive: DisplayPrimitive): Point[] => {
  switch (primitive.kind) {
    case "line":
      // One box per segment, as long as it and as tall as the cross extent.
      return bandCorners(
        { x: primitive.x1Px, y: primitive.y1Px },
        { x: primitive.x2Px, y: primitive.y2Px },
        strokeCrossExtentPx(primitive.stroke) / 2,
      );
    case "polyline": {
      const reach = strokeCrossExtentPx(primitive.stroke) / 2;
      const points = primitive.points.map(({ xPx, yPx }) => ({
        x: xPx,
        y: yPx,
      }));
      return points
        .slice(1)
        .flatMap((point, index) =>
          bandCorners(points[index] ?? point, point, reach),
        );
    }
    case "rect": {
      // A border straddling the box, or the four edges' boxes.
      const reach = primitive.stroke
        ? strokeCrossExtentPx(primitive.stroke) / 2
        : 0;
      const { xPx, yPx, widthPx, heightPx } = primitive.rect;
      return [
        { x: xPx - reach, y: yPx - reach },
        { x: xPx + widthPx + reach, y: yPx + heightPx + reach },
      ];
    }
    default:
      return [];
  }
};

const checkBounds = (primitive: DisplayPrimitive): void => {
  const bounds = primitivesBounds([primitive]);
  const painted = boxOf([...pdfPainted(primitive), ...domPainted(primitive)]);
  if (!bounds || !painted) {
    throw new Error(
      `${primitive.kind}: bounds ${JSON.stringify(bounds)}, painted ${JSON.stringify(painted)}`,
    );
  }
  for (const side of ["left", "right", "top", "bottom"] as const) {
    if (Math.abs(bounds[side] - painted[side]) > EPSILON) {
      throw new Error(
        `${primitive.kind} ${side}: bounds ${bounds[side].toFixed(3)}, painted ${painted[side].toFixed(3)}`,
      );
    }
  }
};

describe("primitive bounds", () => {
  test(
    "are the box the backends paint a stroke in",
    async () => {
      await assertProperty(fc.property(strokedArbitrary, checkBounds), {
        numRuns: 300,
        id: "primitive bounds are the box the backends paint a stroke in",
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

  test("a join the PDF writer's rounding turns from a bevel to a miter", () => {
    expect(() => {
      checkBounds({
        kind: "polyline",
        points: [
          { xPx: 0.5, yPx: 0 },
          { xPx: 0, yPx: 0 },
          { xPx: 0.49000989530824784, yPx: 0.09945000000000001 },
        ],
        stroke: { color: BLACK, thicknessPx: 0.25, pattern: "solid" },
      });
    }).not.toThrow();
  });

  test("a wavy rule paints within its band in a PDF", () => {
    expect(() => {
      checkBounds({
        kind: "line",
        x1Px: 10,
        y1Px: 50,
        x2Px: 70,
        y2Px: 50,
        stroke: { color: BLACK, thicknessPx: 4, pattern: "wavy" },
      });
    }).not.toThrow();
  });
});
