/**
 * The outline of a DrawingML shape, as paths in the space the shape is placed
 * in.
 *
 * A shape names a preset (`a:prstGeom`) or carries its own geometry
 * (`a:custGeom`). Both are the same description (ECMA-376 §20.1.9): guides
 * worked out from the shape's size and its adjustments, and paths whose
 * coordinates name those guides. One evaluator reads both.
 */

import { PRESET_GEOMETRIES } from "./presetGeometries";
import type { PresetGeometry } from "./presetGeometries";
import { universalMeasureAs } from "./universalMeasure";
import {
  findChildByLocalName,
  findChildrenByLocalName,
  getAttribute,
  getChildElements,
  getLocalName,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

const ANGLE_UNITS_PER_DEGREE = 60_000;
const QUARTER_TURN = 90 * ANGLE_UNITS_PER_DEGREE;
const FULL_TURN = 4 * QUARTER_TURN;
const RADIANS_PER_UNIT = Math.PI / (180 * ANGLE_UNITS_PER_DEGREE);
const MAX_GUIDES = 10_000;
const MAX_PATH_COMMANDS = 10_000;
const COORDINATE_DECIMALS = 3;

type ShapeBox = { x: number; y: number; width: number; height: number };

export type ShapePath = {
  /** SVG path data of moves, lines, cubic and quadratic curves, and closes. */
  d: string;
  fills: boolean;
  strokes: boolean;
};

type Guide = { name: string; formula: string };

type PathCommand = {
  kind: "move" | "line" | "arc" | "quad" | "cubic" | "close";
  values: readonly string[];
};

type GeometryPath = {
  /** The path's own coordinate space; the shape's size where it states none. */
  width: number | undefined;
  height: number | undefined;
  fills: boolean;
  strokes: boolean;
  commands: readonly PathCommand[];
};

type Geometry = {
  guides: readonly Guide[];
  paths: readonly GeometryPath[];
};

// ============================================================================
// GUIDES
// ============================================================================

const INTEGER = /^[+-]?\d+$/u;

type Formula = (x: number, y: number, z: number) => number;

/** `ST_GeomGuideFormula`, by operator. */
const FORMULAS: ReadonlyMap<string, Formula> = new Map<string, Formula>([
  ["val", (x) => x],
  ["*/", (x, y, z) => (z === 0 ? 0 : (x * y) / z)],
  ["+-", (x, y, z) => x + y - z],
  ["+/", (x, y, z) => (z === 0 ? 0 : (x + y) / z)],
  ["?:", (x, y, z) => (x > 0 ? y : z)],
  ["abs", (x) => Math.abs(x)],
  ["at2", (x, y) => Math.atan2(y, x) / RADIANS_PER_UNIT],
  ["cat2", (x, y, z) => x * Math.cos(Math.atan2(z, y))],
  ["cos", (x, y) => x * Math.cos(y * RADIANS_PER_UNIT)],
  ["max", (x, y) => Math.max(x, y)],
  ["min", (x, y) => Math.min(x, y)],
  ["mod", (x, y, z) => Math.hypot(x, y, z)],
  ["pin", (x, y, z) => Math.min(Math.max(x, y), z)],
  ["sat2", (x, y, z) => x * Math.sin(Math.atan2(z, y))],
  ["sin", (x, y) => x * Math.sin(y * RADIANS_PER_UNIT)],
  ["sqrt", (x) => Math.sqrt(Math.max(0, x))],
  ["tan", (x, y) => x * Math.tan(y * RADIANS_PER_UNIT)],
]);

/** The guides every geometry can name (ECMA-376 §20.1.9.11). */
const builtInGuides = (width: number, height: number): Map<string, number> => {
  const shortSide = Math.min(width, height);
  const guides = new Map<string, number>([
    ["l", 0],
    ["t", 0],
    ["r", width],
    ["b", height],
    ["w", width],
    ["h", height],
    ["hc", width / 2],
    ["vc", height / 2],
    ["ss", shortSide],
    ["ls", Math.max(width, height)],
    ["cd2", 2 * QUARTER_TURN],
    ["cd4", QUARTER_TURN],
    ["cd8", QUARTER_TURN / 2],
    ["3cd4", 3 * QUARTER_TURN],
    ["3cd8", 1.5 * QUARTER_TURN],
    ["5cd8", 2.5 * QUARTER_TURN],
    ["7cd8", 3.5 * QUARTER_TURN],
  ]);
  for (const divisor of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
    guides.set(`wd${divisor}`, width / divisor);
    guides.set(`hd${divisor}`, height / divisor);
    guides.set(`ssd${divisor}`, shortSide / divisor);
  }
  return guides;
};

/** A number or the guide of that name; NaN when neither. */
const valueOf = (
  token: string | undefined,
  guides: ReadonlyMap<string, number>,
): number => {
  if (token === undefined) {
    return Number.NaN;
  }
  return (
    guides.get(token) ?? (INTEGER.test(token) ? Number(token) : Number.NaN)
  );
};

/** An `ST_AdjCoordinate`: a guide, a number, or a length that states its unit. */
const lengthOf = (
  token: string,
  guides: ReadonlyMap<string, number>,
): number => {
  const value = valueOf(token, guides);
  return Number.isNaN(value)
    ? (universalMeasureAs(token, "emu") ?? value)
    : value;
};

const evaluateGuides = (
  { guides }: Geometry,
  { width, height }: ShapeBox,
): ReadonlyMap<string, number> => {
  const values = builtInGuides(width, height);
  for (const { name, formula } of guides) {
    const [operator = "", x, y, z] = formula.trim().split(/\s+/u);
    values.set(
      name,
      FORMULAS.get(operator)?.(
        valueOf(x, values),
        valueOf(y, values),
        valueOf(z, values),
      ) ?? Number.NaN,
    );
  }
  return values;
};

// ============================================================================
// PATHS
// ============================================================================

type Point = { x: number; y: number };

/**
 * The ellipse parameter at a drawing angle. An arc's angles are measured on
 * the page, so on an ellipse they are not the parameter; the two agree at
 * every quarter turn.
 */
const ellipseParameter = (
  angle: number,
  radiusX: number,
  radiusY: number,
): number => {
  const quarters = Math.floor(angle / QUARTER_TURN);
  const radians = (angle - quarters * QUARTER_TURN) * RADIANS_PER_UNIT;
  const [along, across] =
    quarters % 2 === 0 ? [radiusX, radiusY] : [radiusY, radiusX];
  return (
    quarters * (Math.PI / 2) +
    Math.atan2(along * Math.sin(radians), across * Math.cos(radians))
  );
};

type Arc = {
  from: Point;
  radiusX: number;
  radiusY: number;
  startAngle: number;
  sweepAngle: number;
};

/** An `a:arcTo` as cubic curves of at most a quarter turn, controls and end. */
const arcCurves = ({
  from,
  radiusX,
  radiusY,
  startAngle,
  sweepAngle,
}: Arc): Point[] => {
  const sweep = Math.max(-FULL_TURN, Math.min(FULL_TURN, sweepAngle));
  const start = ellipseParameter(startAngle, radiusX, radiusY);
  const total = ellipseParameter(startAngle + sweep, radiusX, radiusY) - start;
  const segments = Math.ceil(Math.abs(total) / (Math.PI / 2) - 1e-9);
  if (!Number.isFinite(total) || segments < 1) {
    return [];
  }
  const center = {
    x: from.x - radiusX * Math.cos(start),
    y: from.y - radiusY * Math.sin(start),
  };
  const step = total / segments;
  const reach = (4 / 3) * Math.tan(step / 4);
  const points: Point[] = [];
  for (let index = 0; index < segments; index += 1) {
    const a = start + index * step;
    const b = a + step;
    points.push(
      {
        x: center.x + radiusX * (Math.cos(a) - reach * Math.sin(a)),
        y: center.y + radiusY * (Math.sin(a) + reach * Math.cos(a)),
      },
      {
        x: center.x + radiusX * (Math.cos(b) + reach * Math.sin(b)),
        y: center.y + radiusY * (Math.sin(b) - reach * Math.cos(b)),
      },
      {
        x: center.x + radiusX * Math.cos(b),
        y: center.y + radiusY * Math.sin(b),
      },
    );
  }
  return points;
};

const pairs = (values: readonly number[]): Point[] => {
  const points: Point[] = [];
  for (let index = 0; index + 1 < values.length; index += 2) {
    // SAFETY: both indices are below the length.
    points.push({ x: values[index]!, y: values[index + 1]! });
  }
  return points;
};

const coordinate = (value: number): string =>
  String(Number(value.toFixed(COORDINATE_DECIMALS)));

/** An arc states its two radii, then its two angles; the rest are coordinates. */
const ARC_RADII = 2;

const LETTERS = { move: "M", line: "L", quad: "Q", cubic: "C" } as const;

/** The path's data, or `undefined` where a coordinate has no value. */
const pathData = (
  path: GeometryPath,
  guides: ReadonlyMap<string, number>,
  box: ShapeBox,
): string | undefined => {
  const scaleX = box.width / (path.width ?? box.width);
  const scaleY = box.height / (path.height ?? box.height);
  const parts: string[] = [];
  let current: Point = { x: 0, y: 0 };
  let start = current;
  for (const { kind, values } of path.commands) {
    if (kind === "close") {
      parts.push("Z");
      current = start;
      continue;
    }
    const numbers = values.map((value, index) =>
      kind === "arc" && index >= ARC_RADII
        ? valueOf(value, guides)
        : lengthOf(value, guides),
    );
    if (!numbers.every(Number.isFinite)) {
      return undefined;
    }
    let points: Point[];
    if (kind === "arc") {
      const [radiusX = 0, radiusY = 0, startAngle = 0, sweepAngle = 0] =
        numbers;
      points = arcCurves({
        from: current,
        radiusX,
        radiusY,
        startAngle,
        sweepAngle,
      });
      if (points.length === 0) {
        continue;
      }
    } else {
      points = pairs(numbers);
    }
    const written = points.map(
      ({ x, y }) =>
        `${coordinate(box.x + x * scaleX)} ${coordinate(box.y + y * scaleY)}`,
    );
    if (kind === "arc") {
      for (let index = 0; index < written.length; index += 3) {
        parts.push(
          `${LETTERS.cubic} ${written.slice(index, index + 3).join(" ")}`,
        );
      }
    } else {
      parts.push(`${LETTERS[kind]} ${written.join(" ")}`);
    }
    current = points.at(-1) ?? current;
    if (kind === "move") {
      start = current;
    }
  }
  return parts.join(" ");
};

// ============================================================================
// READING
// ============================================================================

const readGuides = (list: XmlElement | null): Guide[] =>
  findChildrenByLocalName(list, "gd")
    .slice(0, MAX_GUIDES)
    .flatMap((guide) => {
      const name = getAttribute(guide, null, "name");
      const formula = getAttribute(guide, null, "fmla");
      return name === null || formula === null ? [] : [{ name, formula }];
    });

type CommandReader = {
  kind: PathCommand["kind"];
  points: number;
  attributes: readonly string[];
};

const COMMANDS: ReadonlyMap<string, CommandReader> = new Map<
  string,
  CommandReader
>([
  ["moveTo", { kind: "move", points: 1, attributes: [] }],
  ["lnTo", { kind: "line", points: 1, attributes: [] }],
  [
    "arcTo",
    { kind: "arc", points: 0, attributes: ["wR", "hR", "stAng", "swAng"] },
  ],
  ["quadBezTo", { kind: "quad", points: 2, attributes: [] }],
  ["cubicBezTo", { kind: "cubic", points: 3, attributes: [] }],
  ["close", { kind: "close", points: 0, attributes: [] }],
]);

const readCommand = (element: XmlElement): PathCommand[] => {
  const reader = COMMANDS.get(getLocalName(element.name ?? ""));
  if (reader === undefined) {
    return [];
  }
  const points = findChildrenByLocalName(element, "pt");
  if (points.length < reader.points) {
    return [];
  }
  return [
    {
      kind: reader.kind,
      values: [
        ...reader.attributes.map(
          (name) => getAttribute(element, null, name) ?? "",
        ),
        ...points
          .slice(0, reader.points)
          .flatMap((point) => [
            getAttribute(point, null, "x") ?? "",
            getAttribute(point, null, "y") ?? "",
          ]),
      ],
    },
  ];
};

const positiveAttribute = (
  element: XmlElement,
  name: string,
): number | undefined => {
  const value = Number(getAttribute(element, null, name) ?? 0);
  return value > 0 && Number.isFinite(value) ? value : undefined;
};

const customGeometry = (custGeom: XmlElement): Geometry => ({
  guides: [
    ...readGuides(findChildByLocalName(custGeom, "avLst")),
    ...readGuides(findChildByLocalName(custGeom, "gdLst")),
  ],
  paths: findChildrenByLocalName(
    findChildByLocalName(custGeom, "pathLst"),
    "path",
  ).map((path) => {
    const stroke = getAttribute(path, null, "stroke");
    return {
      width: positiveAttribute(path, "w"),
      height: positiveAttribute(path, "h"),
      fills: getAttribute(path, null, "fill") !== "none",
      strokes: stroke !== "0" && stroke !== "false",
      commands: getChildElements(path)
        .slice(0, MAX_PATH_COMMANDS)
        .flatMap(readCommand),
    };
  }),
});

type PresetCommand = { kind: PathCommand["kind"]; values: number };

const PRESET_COMMANDS: ReadonlyMap<string, PresetCommand> = new Map<
  string,
  PresetCommand
>([
  ["M", { kind: "move", values: 2 }],
  ["L", { kind: "line", values: 2 }],
  ["A", { kind: "arc", values: 4 }],
  ["C", { kind: "cubic", values: 6 }],
  ["Z", { kind: "close", values: 0 }],
]);

const presetPathCommands = (d: string): PathCommand[] => {
  const tokens = d.split(" ");
  const commands: PathCommand[] = [];
  for (let index = 0; index < tokens.length;) {
    const command = PRESET_COMMANDS.get(tokens[index] ?? "");
    if (command === undefined) {
      index += 1;
      continue;
    }
    commands.push({
      kind: command.kind,
      values: tokens.slice(index + 1, index + 1 + command.values),
    });
    index += 1 + command.values;
  }
  return commands;
};

const presetGeometry = (
  { adjustments = {}, guides = {}, paths, space }: PresetGeometry,
  prstGeom: XmlElement,
): Geometry => ({
  guides: [
    ...Object.entries(adjustments).map(([name, value]) => ({
      name,
      formula: `val ${value}`,
    })),
    ...readGuides(findChildByLocalName(prstGeom, "avLst")).filter(
      ({ name }) => name in adjustments,
    ),
    ...Object.entries(guides).map(([name, formula]) => ({ name, formula })),
  ],
  paths: paths.map(({ d, paints = "both" }) => ({
    width: space?.[0],
    height: space?.[1],
    fills: paints !== "stroke",
    strokes: paints !== "fill",
    commands: presetPathCommands(d),
  })),
});

const geometryOf = (spPr: XmlElement | null): Geometry | undefined => {
  const custGeom = findChildByLocalName(spPr, "custGeom");
  if (custGeom) {
    return customGeometry(custGeom);
  }
  const prstGeom = findChildByLocalName(spPr, "prstGeom");
  const preset = PRESET_GEOMETRIES.get(
    getAttribute(prstGeom, null, "prst") ?? "",
  );
  return prstGeom && preset ? presetGeometry(preset, prstGeom) : undefined;
};

/**
 * The paths that draw the shape `spPr` describes in `box`, or `undefined` for
 * a shape that is its box: a rectangle, a shape that states no geometry, a
 * preset without an outline here, or a shape none of whose paths can be read.
 */
export const shapePaths = (
  spPr: XmlElement | null,
  box: ShapeBox,
): ShapePath[] | undefined => {
  const geometry = geometryOf(spPr);
  if (geometry === undefined || geometry.paths.length === 0) {
    return undefined;
  }
  const guides = evaluateGuides(geometry, box);
  const read = geometry.paths.flatMap((path) => {
    const d = pathData(path, guides, box);
    return d === undefined
      ? []
      : [{ d, fills: path.fills, strokes: path.strokes }];
  });
  // A path that draws nothing was read, so it does not turn into the box.
  return read.length === 0 ? undefined : read.filter(({ d }) => d !== "");
};
