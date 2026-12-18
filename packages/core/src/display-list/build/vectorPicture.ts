/**
 * An SVG picture as drawing instructions, for a backend that has no SVG
 * renderer of its own.
 *
 * The pictures are mostly folio's own: grouped shapes, VML shapes and
 * converted metafiles are drawn to SVG at parse. This reads the subset those
 * producers write and refuses any element or attribute outside it, because a
 * picture drawn without part of what its author wrote cannot be told from a
 * right one, and a reported gap can.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import {
  getAttributes,
  getChildElements,
  getLocalName,
  getTextContent,
  parseXmlDocument,
  type XmlElement,
} from "../../docx/xmlParser";
import { pxToPt } from "../../layout-engine/measure/measureHelpers";
import type { FontStyle } from "../../layout-engine/measure/measureTypes";
import { directionOf } from "../../shaping/placeRun";
import type {
  DisplayColor,
  DisplayMatrix,
  DisplayPathCommand,
  DisplayVectorMark,
  DisplayVectorPath,
  DisplayVectorPicture,
  DisplayVectorStroke,
} from "../types";
import type { FontTable } from "./fontTable";
import { buildGlyphs, glyphRunText } from "./glyphs";
import type { ImageTable } from "./imagePrimitives";

const VectorPictureErrorBase: TaggedErrorClass<"VectorPictureError"> =
  TaggedError("VectorPictureError");

export class VectorPictureError extends VectorPictureErrorBase<{
  message: string;
}> {}

const refuse = (message: string): never => {
  throw new VectorPictureError({ message });
};

/**
 * Path commands one picture may come to, clip paths counted once for every
 * mark they clip: a short file can name one long clip path many times.
 */
const MAX_PICTURE_COMMANDS = 400_000;

/** A shorter view box has no digits left for what stands in it. */
const MIN_VIEW_BOX_SIDE = 1e-6;

/** The longer side of every picture's own space, whatever its view box says. */
const PICTURE_SIDE_PX = 1000;

/** A thinner side is lost to the four decimals a PDF writes it with. */
const MIN_PICTURE_SIDE_PX = 0.01;

/** Far outside any picture, and well inside the numbers a backend can write. */
const MAX_COORDINATE_PX = 1e7;

/** A quarter ellipse as one cubic curve. */
const CIRCLE_CURVE_FACTOR = 0.5523;

const IDENTITY: DisplayMatrix = [1, 0, 0, 1, 0, 0];

/** `inner` first, then `outer`: the order nested SVG transforms apply in. */
export const composeMatrix = (
  outer: DisplayMatrix,
  inner: DisplayMatrix,
): DisplayMatrix => [
  outer[0] * inner[0] + outer[2] * inner[1],
  outer[1] * inner[0] + outer[3] * inner[1],
  outer[0] * inner[2] + outer[2] * inner[3],
  outer[1] * inner[2] + outer[3] * inner[3],
  outer[0] * inner[4] + outer[2] * inner[5] + outer[4],
  outer[1] * inner[4] + outer[3] * inner[5] + outer[5],
];

type Point = { readonly xPx: number; readonly yPx: number };

const mapPoint = (
  [a, b, c, d, e, f]: DisplayMatrix,
  x: number,
  y: number,
): Point => ({ xPx: a * x + c * y + e, yPx: b * x + d * y + f });

/** The size a matrix gives a length, whichever way it points. */
const scaleOf = ([a, b, c, d]: DisplayMatrix): number =>
  Math.sqrt(Math.abs(a * d - b * c));

/** Whether a matrix only turns, mirrors, moves and scales alike both ways. */
const keepsProportions = ([a, b, c, d]: DisplayMatrix): boolean => {
  const tolerance = 1e-6 * (a * a + b * b + c * c + d * d);
  return (
    Math.abs(a * c + b * d) <= tolerance &&
    Math.abs(a * a + b * b - c * c - d * d) <= tolerance
  );
};

const NUMBER_SOURCE = String.raw`[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?`;
const NUMBER_PATTERN = new RegExp(`^${NUMBER_SOURCE}$`, "iu");

/** More than any metafile's 32-bit coordinates, and what a backend can write. */
const MAX_SVG_NUMBER = 1e10;

const numberIn = (raw: string): number => {
  const value = NUMBER_PATTERN.test(raw) ? Number(raw) : Number.NaN;
  return Math.abs(value) <= MAX_SVG_NUMBER
    ? value
    : refuse("an SVG length that is not a plain number");
};

const numbersIn = (raw: string): number[] =>
  raw
    .trim()
    .split(/[\s,]+/u)
    .filter((part) => part !== "")
    .map(numberIn);

/** CSS names the producers write. OOXML's highlight names differ: CSS green is dark. */
const CSS_COLORS: ReadonlyMap<string, string> = new Map([
  ["aqua", "00ffff"],
  ["black", "000000"],
  ["blue", "0000ff"],
  ["fuchsia", "ff00ff"],
  ["gray", "808080"],
  ["green", "008000"],
  ["grey", "808080"],
  ["lime", "00ff00"],
  ["maroon", "800000"],
  ["navy", "000080"],
  ["olive", "808000"],
  ["purple", "800080"],
  ["red", "ff0000"],
  ["silver", "c0c0c0"],
  ["teal", "008080"],
  ["white", "ffffff"],
  ["yellow", "ffff00"],
]);

const colorIn = (raw: string): DisplayColor | undefined => {
  const name = raw.trim().toLowerCase();
  if (name === "none") {
    return undefined;
  }
  const hex = CSS_COLORS.get(name) ?? /^#([0-9a-f]+)$/u.exec(name)?.at(1);
  const digits =
    hex?.length === 3 ? [...hex].map((digit) => digit + digit).join("") : hex;
  if (digits?.length !== 6) {
    return refuse(`the SVG colour ${raw} is not supported`);
  }
  const channels = Number.parseInt(digits, 16);
  return {
    r: channels >> 16,
    g: (channels >> 8) & 0xff,
    b: channels & 0xff,
    a: 1,
  };
};

const TRANSFORM_PATTERN = /\s*([a-z]+)\s*\(([^()]*)\)\s*,?/iuy;

const transformStep = (
  name: string,
  values: readonly number[],
): DisplayMatrix => {
  const [p = 0, q, r, s, t, u] = values;
  if (values.length === 0) {
    return refuse(`the SVG transform ${name} has no values`);
  }
  if (name === "translate" && values.length <= 2) {
    return [1, 0, 0, 1, p, q ?? 0];
  }
  if (name === "scale" && values.length <= 2) {
    return [p, 0, 0, q ?? p, 0, 0];
  }
  if (name === "rotate" && (values.length === 1 || values.length === 3)) {
    const radians = (p * Math.PI) / 180;
    const cos = Math.cos(radians);
    const sin = Math.sin(radians);
    const x = q ?? 0;
    const y = r ?? 0;
    return [cos, sin, -sin, cos, x - cos * x + sin * y, y - sin * x - cos * y];
  }
  if (
    name === "matrix" &&
    values.length === 6 &&
    q !== undefined &&
    r !== undefined &&
    s !== undefined &&
    t !== undefined &&
    u !== undefined
  ) {
    return [p, q, r, s, t, u];
  }
  return refuse(`the SVG transform ${name} is not supported`);
};

const transformIn = (raw: string | undefined): DisplayMatrix => {
  let matrix = IDENTITY;
  let offset = 0;
  const text = raw?.trim() ?? "";
  while (offset < text.length) {
    TRANSFORM_PATTERN.lastIndex = offset;
    const match = TRANSFORM_PATTERN.exec(text);
    const name = match?.at(1);
    const values = match?.at(2);
    if (name === undefined || values === undefined) {
      return refuse(`the SVG transform ${text} cannot be read`);
    }
    matrix = composeMatrix(matrix, transformStep(name, numbersIn(values)));
    offset = TRANSFORM_PATTERN.lastIndex;
  }
  return matrix;
};

/** Attributes a shape takes from the elements around it. */
type Paint = {
  readonly fill: DisplayColor | undefined;
  readonly fillRule: DisplayVectorPath["rule"];
  readonly clipRule: DisplayVectorPath["rule"];
  readonly stroke: DisplayColor | undefined;
  readonly strokeWidth: number;
  readonly cap: DisplayVectorStroke["cap"];
  readonly join: DisplayVectorStroke["join"];
  readonly miterLimit: number;
};

const INITIAL_PAINT: Paint = {
  fill: { r: 0, g: 0, b: 0, a: 1 },
  fillRule: "nonzero",
  clipRule: "nonzero",
  stroke: undefined,
  strokeWidth: 1,
  cap: "butt",
  join: "miter",
  miterLimit: 4,
};

const oneOf = <const T extends string>(raw: string, allowed: readonly T[]): T =>
  allowed.find((value) => value === raw) ??
  refuse(`the SVG value ${raw} is not supported`);

const FILL_RULES = ["nonzero", "evenodd"] as const;
const LINE_CAPS = ["butt", "round", "square"] as const;
const LINE_JOINS = ["miter", "round", "bevel"] as const;

const paintAttributes = {
  fill: (raw) => ({ fill: colorIn(raw) }),
  "fill-rule": (raw) => ({ fillRule: oneOf(raw, FILL_RULES) }),
  "clip-rule": (raw) => ({ clipRule: oneOf(raw, FILL_RULES) }),
  stroke: (raw) => ({ stroke: colorIn(raw) }),
  "stroke-width": (raw) => ({ strokeWidth: numberIn(raw) }),
  "stroke-linecap": (raw) => ({ cap: oneOf(raw, LINE_CAPS) }),
  "stroke-linejoin": (raw) => ({ join: oneOf(raw, LINE_JOINS) }),
  "stroke-miterlimit": (raw) => {
    const miterLimit = numberIn(raw);
    return miterLimit >= 1
      ? { miterLimit }
      : refuse(`the SVG miter limit ${raw} is below 1`);
  },
} as const satisfies Record<string, (raw: string) => Partial<Paint>>;

/** The geometry each supported element may state beside its paint. */
const ELEMENT_ATTRIBUTES: Readonly<Record<string, readonly string[]>> = {
  svg: ["viewBox", "width", "height"],
  g: [],
  defs: [],
  clipPath: [],
  path: ["d"],
  rect: ["x", "y", "width", "height", "rx"],
  ellipse: ["cx", "cy", "rx", "ry"],
  line: ["x1", "y1", "x2", "y2"],
  image: ["x", "y", "width", "height", "href", "preserveAspectRatio"],
  text: ["x", "y", "font-family", "font-size"],
};

const SHARED_ATTRIBUTES: ReadonlySet<string> = new Set([
  "id",
  "transform",
  "clip-path",
]);

/** Attributes that say nothing about how a picture looks. */
const isUnpainted = (name: string): boolean =>
  name === "xmlns" || name.startsWith("xmlns:") || name.startsWith("data-");

const checkedAttributes = (
  element: XmlElement,
  name: string,
): Readonly<Record<string, string>> => {
  const allowed =
    ELEMENT_ATTRIBUTES[name] ??
    refuse(`the SVG element ${name} is not supported`);
  const attributes = getAttributes(element);
  for (const attribute of Object.keys(attributes)) {
    if (
      !allowed.includes(attribute) &&
      !SHARED_ATTRIBUTES.has(attribute) &&
      !Object.hasOwn(paintAttributes, attribute) &&
      !isUnpainted(attribute)
    ) {
      refuse(`the SVG attribute ${attribute} is not supported`);
    }
  }
  return attributes;
};

const paintOf = (
  attributes: Readonly<Record<string, string>>,
  inherited: Paint,
): Paint => {
  const own = Object.entries(paintAttributes).flatMap(
    ([name, read]): Partial<Paint>[] => {
      const raw = attributes[name];
      return raw === undefined ? [] : [read(raw)];
    },
  );
  return Object.assign({}, inherited, ...own);
};

const moveTo = (point: Point): DisplayPathCommand => ({ op: "M", ...point });
const lineTo = (point: Point): DisplayPathCommand => ({ op: "L", ...point });

const curveTo = (
  control1: Point,
  control2: Point,
  end: Point,
): DisplayPathCommand => ({
  op: "C",
  x1Px: control1.xPx,
  y1Px: control1.yPx,
  x2Px: control2.xPx,
  y2Px: control2.yPx,
  ...end,
});

const CLOSE: DisplayPathCommand = { op: "Z" };

const PATH_TOKEN_PATTERN = new RegExp(
  String.raw`[\s,]*(?:([MLHVCQZ])|(${NUMBER_SOURCE}))[\s,]*`,
  "iuy",
);

const PATH_ARGUMENTS: ReadonlyMap<string, number> = new Map([
  ["M", 2],
  ["L", 2],
  ["H", 1],
  ["V", 1],
  ["C", 6],
  ["Q", 4],
]);

/** Absolute path data, as every producer writes it. */
const pathCommands = (
  data: string,
  matrix: DisplayMatrix,
): DisplayPathCommand[] => {
  const tokens: (string | number)[] = [];
  let offset = 0;
  while (offset < data.length) {
    PATH_TOKEN_PATTERN.lastIndex = offset;
    const match = PATH_TOKEN_PATTERN.exec(data);
    if (match === null) {
      return refuse("the SVG path data cannot be read");
    }
    tokens.push(match[1] ?? Number(match[2]));
    offset = PATH_TOKEN_PATTERN.lastIndex;
  }

  if (tokens.length > 0 && tokens[0] !== "M") {
    return refuse("SVG path data that does not start with a move");
  }
  const commands: DisplayPathCommand[] = [];
  let command = "";
  let x = 0;
  let y = 0;
  let startX = 0;
  let startY = 0;
  let index = 0;
  while (index < tokens.length) {
    const token = tokens[index];
    if (typeof token === "string") {
      command = token;
      index += 1;
      if (command === "Z") {
        commands.push(CLOSE);
        x = startX;
        y = startY;
        continue;
      }
    }
    const count = PATH_ARGUMENTS.get(command);
    const values = tokens
      .slice(index, index + (count ?? 0))
      .filter((value) => typeof value === "number");
    if (count === undefined || values.length !== count) {
      return refuse(`the SVG path command ${command} is not supported`);
    }
    index += count;
    const [p = 0, q = 0, r = 0, s = 0, t = 0, u = 0] = values;
    switch (command) {
      case "M":
        [x, y] = [p, q];
        [startX, startY] = [p, q];
        commands.push(moveTo(mapPoint(matrix, x, y)));
        // Further pairs after a move are lines.
        command = "L";
        break;
      case "L":
        [x, y] = [p, q];
        commands.push(lineTo(mapPoint(matrix, x, y)));
        break;
      case "H":
        x = p;
        commands.push(lineTo(mapPoint(matrix, x, y)));
        break;
      case "V":
        y = p;
        commands.push(lineTo(mapPoint(matrix, x, y)));
        break;
      case "C":
        commands.push(
          curveTo(
            mapPoint(matrix, p, q),
            mapPoint(matrix, r, s),
            mapPoint(matrix, t, u),
          ),
        );
        [x, y] = [t, u];
        break;
      default:
        // A quadratic curve is the cubic whose controls lie two thirds of the
        // way from each end to its one control.
        commands.push(
          curveTo(
            mapPoint(matrix, x + (2 * (p - x)) / 3, y + (2 * (q - y)) / 3),
            mapPoint(matrix, r + (2 * (p - r)) / 3, s + (2 * (q - s)) / 3),
            mapPoint(matrix, r, s),
          ),
        );
        [x, y] = [r, s];
    }
  }
  return commands;
};

type RoundedBox = {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly rx: number;
  readonly ry: number;
};

/** A box whose corners are quarter ellipses; radii of half its size make an ellipse. */
const roundedBoxCommands = (
  { left, top, right, bottom, rx, ry }: RoundedBox,
  matrix: DisplayMatrix,
): DisplayPathCommand[] => {
  const at = (x: number, y: number) => mapPoint(matrix, x, y);
  if (rx === 0 || ry === 0) {
    return [
      moveTo(at(left, top)),
      lineTo(at(right, top)),
      lineTo(at(right, bottom)),
      lineTo(at(left, bottom)),
      CLOSE,
    ];
  }
  const dx = rx * (1 - CIRCLE_CURVE_FACTOR);
  const dy = ry * (1 - CIRCLE_CURVE_FACTOR);
  return [
    moveTo(at(left + rx, top)),
    lineTo(at(right - rx, top)),
    curveTo(at(right - dx, top), at(right, top + dy), at(right, top + ry)),
    lineTo(at(right, bottom - ry)),
    curveTo(
      at(right, bottom - dy),
      at(right - dx, bottom),
      at(right - rx, bottom),
    ),
    lineTo(at(left + rx, bottom)),
    curveTo(
      at(left + dx, bottom),
      at(left, bottom - dy),
      at(left, bottom - ry),
    ),
    lineTo(at(left, top + ry)),
    curveTo(at(left, top + dy), at(left + dx, top), at(left + rx, top)),
    CLOSE,
  ];
};

const SHAPES = ["path", "rect", "ellipse", "line"] as const;
type Shape = (typeof SHAPES)[number];

const shapeCommands = (
  shape: Shape,
  attributes: Readonly<Record<string, string>>,
  matrix: DisplayMatrix,
): DisplayPathCommand[] => {
  const length = (name: string): number => numberIn(attributes[name] ?? "0");
  switch (shape) {
    case "path":
      return pathCommands(attributes["d"] ?? "", matrix);
    case "line":
      return [
        moveTo(mapPoint(matrix, length("x1"), length("y1"))),
        lineTo(mapPoint(matrix, length("x2"), length("y2"))),
      ];
    case "rect": {
      const width = length("width");
      const height = length("height");
      const radius = Math.max(0, length("rx"));
      return width <= 0 || height <= 0
        ? []
        : roundedBoxCommands(
            {
              left: length("x"),
              top: length("y"),
              right: length("x") + width,
              bottom: length("y") + height,
              rx: Math.min(radius, width / 2),
              ry: Math.min(radius, height / 2),
            },
            matrix,
          );
    }
    case "ellipse": {
      const rx = length("rx");
      const ry = length("ry");
      return rx <= 0 || ry <= 0
        ? []
        : roundedBoxCommands(
            {
              left: length("cx") - rx,
              top: length("cy") - ry,
              right: length("cx") + rx,
              bottom: length("cy") + ry,
              rx,
              ry,
            },
            matrix,
          );
    }
    default:
      shape satisfies never;
      return refuse(`the SVG element ${String(shape)} is not supported`);
  }
};

const CLIP_REFERENCE_PATTERN = /^url\(#([^()]+)\)$/u;

const collectClipPaths = (
  element: XmlElement,
  into: Map<string, XmlElement>,
): void => {
  for (const child of getChildElements(element)) {
    if (getLocalName(child.name) === "clipPath") {
      into.set(getAttributes(child)["id"] ?? "", child);
    } else {
      collectClipPaths(child, into);
    }
  }
};

/** Whether an element holds text outside its child elements. */
const hasOwnText = ({ elements = [] }: XmlElement): boolean =>
  elements.some(({ text, cdata }) => String(text ?? cdata ?? "").trim() !== "");

/** The one shape a clip path holds, which holds nothing itself. */
const clipShapeOf = (
  definition: XmlElement,
): { readonly child: XmlElement; readonly shape: Shape } => {
  const [child, ...others] = getChildElements(definition);
  const shape = SHAPES.find((name) => name === getLocalName(child?.name));
  if (
    child === undefined ||
    shape === undefined ||
    others.length > 0 ||
    getChildElements(child).length > 0
  ) {
    return refuse("an SVG clip path that is not one shape");
  }
  return { child, shape };
};

/** What a mark is drawn under: the space, clips and paint of its ancestors. */
type Scope = {
  readonly matrix: DisplayMatrix;
  readonly clips: readonly DisplayVectorPath[];
  readonly paint: Paint;
};

class PictureReader {
  readonly marks: DisplayVectorMark[] = [];
  /** Each reason once: a picture may hold the same gap many times. */
  readonly omissions = new Set<string>();
  private commandCount = 0;
  private readonly clipPaths: ReadonlyMap<string, XmlElement>;
  private readonly fonts: FontTable;
  private readonly images: ImageTable;

  constructor({
    clipPaths,
    fonts,
    images,
  }: {
    readonly clipPaths: ReadonlyMap<string, XmlElement>;
    readonly fonts: FontTable;
    readonly images: ImageTable;
  }) {
    this.clipPaths = clipPaths;
    this.fonts = fonts;
    this.images = images;
  }

  /** Counts what is read, so that reading stops and not only drawing. */
  private spend(commands: number): void {
    this.commandCount += commands;
    if (this.commandCount > MAX_PICTURE_COMMANDS) {
      refuse("the SVG holds more than one picture may draw");
    }
  }

  private push(mark: DisplayVectorMark): void {
    this.spend(1);
    for (const clip of mark.clips) {
      this.spend(clip.commands.length);
    }
    if (!isWithinReach(mark)) {
      refuse("an SVG shape lies too far outside its picture");
    }
    this.marks.push(mark);
  }

  /** The clip a reference names, its own parents first. */
  private clipsFor(
    reference: string | undefined,
    matrix: DisplayMatrix,
  ): readonly DisplayVectorPath[] {
    return reference === undefined
      ? []
      : this.clipChain(this.clipNamed(reference), matrix);
  }

  private clipNamed(reference: string): XmlElement {
    const id = CLIP_REFERENCE_PATTERN.exec(reference)?.at(1);
    return (
      (id === undefined ? undefined : this.clipPaths.get(id)) ??
      refuse(`the SVG clip path ${reference} cannot be found`)
    );
  }

  /** A clip path's clip, after those of the clip paths it is clipped by. */
  private clipChain(
    first: XmlElement,
    matrix: DisplayMatrix,
  ): DisplayVectorPath[] {
    const clips: DisplayVectorPath[] = [];
    let definition: XmlElement | undefined = first;
    let space = matrix;
    while (definition !== undefined) {
      const own = this.clipOf(definition, space);
      this.spend(own.clip.commands.length + 1);
      clips.unshift(own.clip);
      if (clips.length > this.clipPaths.size) {
        return refuse("an SVG clip path that names itself");
      }
      space = own.space;
      definition = own.next;
    }
    return clips;
  }

  /** One clip path's own clip, and the clip path it is clipped by. */
  private clipOf(
    definition: XmlElement,
    outer: DisplayMatrix,
  ): {
    readonly clip: DisplayVectorPath;
    readonly space: DisplayMatrix;
    readonly next: XmlElement | undefined;
  } {
    const attributes = checkedAttributes(definition, "clipPath");
    const { child, shape } = clipShapeOf(definition);
    const shapeAttributes = checkedAttributes(child, shape);
    if (shapeAttributes["clip-path"] !== undefined) {
      return refuse("an SVG clip path whose shape is clipped itself");
    }
    const space = composeMatrix(outer, transformIn(attributes["transform"]));
    const commands = shapeCommands(
      shape,
      shapeAttributes,
      composeMatrix(space, transformIn(shapeAttributes["transform"])),
    );
    const next = attributes["clip-path"];
    return {
      clip: {
        commands,
        rule: paintOf(shapeAttributes, paintOf(attributes, INITIAL_PAINT))
          .clipRule,
      },
      space,
      next: next === undefined ? undefined : this.clipNamed(next),
    };
  }

  private scopeOf(
    attributes: Readonly<Record<string, string>>,
    outer: Scope,
  ): Scope {
    const matrix = composeMatrix(
      outer.matrix,
      transformIn(attributes["transform"]),
    );
    const own = this.clipsFor(attributes["clip-path"], matrix);
    return {
      matrix,
      clips: own.length === 0 ? outer.clips : [...outer.clips, ...own],
      paint: paintOf(attributes, outer.paint),
    };
  }

  readChildren(container: XmlElement, scope: Scope): void {
    for (const child of getChildElements(container)) {
      this.readElement(child, scope);
    }
  }

  private readElement(element: XmlElement, outer: Scope): void {
    const name = getLocalName(element.name);
    const attributes = checkedAttributes(element, name);
    if (name === "defs" || name === "clipPath") {
      // Clip paths are drawn where they are named, and checked here as well
      // so that one named by nothing cannot hold what the reader refuses.
      const definitions =
        name === "defs" ? getChildElements(element) : [element];
      for (const definition of definitions) {
        if (getLocalName(definition.name) !== "clipPath") {
          refuse("an SVG definition that is not a clip path");
        }
        // Each definition once: a chain is checked link by link, whatever
        // number of clip paths name it.
        this.spend(
          this.clipOf(definition, outer.matrix).clip.commands.length + 1,
        );
      }
      return;
    }
    const scope = this.scopeOf(attributes, outer);
    const shape = SHAPES.find((candidate) => candidate === name);
    if (
      name !== "g" &&
      name !== "text" &&
      getChildElements(element).length > 0
    ) {
      refuse(`an SVG ${name} that holds other elements`);
    }
    if (shape !== undefined) {
      this.readShape(shape, attributes, scope);
    } else if (name === "g") {
      this.readChildren(element, scope);
    } else if (name === "image") {
      this.readImage(attributes, scope);
    } else if (name === "text") {
      this.readText(element, attributes, scope);
    } else {
      refuse(`the SVG element ${name} is not supported here`);
    }
  }

  private readShape(
    shape: Shape,
    attributes: Readonly<Record<string, string>>,
    { matrix, clips, paint }: Scope,
  ): void {
    const commands = shapeCommands(shape, attributes, IDENTITY);
    this.spend(commands.length);
    const fill = shape === "line" ? undefined : paint.fill;
    const stroke =
      paint.stroke === undefined || paint.strokeWidth <= 0
        ? undefined
        : {
            color: paint.stroke,
            widthPx: paint.strokeWidth,
            cap: paint.cap,
            join: paint.join,
            miterLimit: paint.miterLimit,
          };
    // A space pressed flat shows neither the shape nor its outline.
    if (
      commands.length === 0 ||
      scaleOf(matrix) === 0 ||
      (fill === undefined && stroke === undefined)
    ) {
      return;
    }
    this.push(
      placePath(
        {
          kind: "path",
          path: { commands, rule: paint.fillRule },
          clips,
          ...(fill === undefined ? {} : { fill }),
          ...(stroke === undefined ? {} : { stroke }),
        },
        matrix,
      ),
    );
  }

  private readImage(
    attributes: Readonly<Record<string, string>>,
    { matrix, clips }: Scope,
  ): void {
    const { x = "0", y = "0", width = "0", height = "0", href } = attributes;
    if (attributes["preserveAspectRatio"] !== "none" || href === undefined) {
      refuse("an SVG picture that keeps its own proportions");
      return;
    }
    const widthPx = numberIn(width);
    const heightPx = numberIn(height);
    if (widthPx <= 0 || heightPx <= 0 || scaleOf(matrix) === 0) {
      return;
    }
    const ref = this.images.intern(href);
    const source =
      ref === undefined ? undefined : this.images.snapshot().at(ref);
    if (ref === undefined || source === undefined) {
      this.omissions.add(
        this.images.failureFor(href) ?? "a picture could not be decoded",
      );
      return;
    }
    const placed = composeMatrix(matrix, [
      widthPx,
      0,
      0,
      heightPx,
      numberIn(x),
      numberIn(y),
    ]);
    if (source.format !== "svg") {
      this.push({ kind: "image", image: ref, matrix: placed, clips });
      return;
    }
    if (source.vector?.status !== "drawn") {
      this.omissions.add(
        source.vector?.reason ?? "an SVG picture was not read",
      );
      return;
    }
    const { picture } = source.vector;
    for (const omission of picture.omissions) {
      this.omissions.add(omission);
    }
    const nested = composeMatrix(placed, [
      1 / picture.widthPx,
      0,
      0,
      1 / picture.heightPx,
      0,
      0,
    ]);
    const frame: DisplayVectorPath = {
      commands: roundedBoxCommands(
        {
          left: 0,
          top: 0,
          right: picture.widthPx,
          bottom: picture.heightPx,
          rx: 0,
          ry: 0,
        },
        nested,
      ),
      rule: "nonzero",
    };
    const framed = [...clips, frame];
    for (const mark of picture.marks) {
      this.spend(mark.kind === "path" ? mark.path.commands.length : 0);
      this.push(transformMark(mark, nested, framed));
    }
  }

  private readText(
    element: XmlElement,
    attributes: Readonly<Record<string, string>>,
    { matrix, clips, paint }: Scope,
  ): void {
    const scale = scaleOf(matrix);
    const fontSizePx = numberIn(attributes["font-size"] ?? "16") * scale;
    if (paint.stroke !== undefined || hasOwnText(element)) {
      refuse("SVG text that is outlined or not in lines");
    }
    const lines = getChildElements(element).map((line) => {
      const {
        x = attributes["x"] ?? "0",
        dy = "0",
        ...others
      } = getAttributes(line);
      if (
        getLocalName(line.name) !== "tspan" ||
        Object.keys(others).length > 0 ||
        getChildElements(line).length > 0
      ) {
        refuse("SVG text that is not plain lines");
      }
      return { line, x, dy };
    });
    if (paint.fill === undefined || !(fontSizePx > 0)) {
      return;
    }
    const style: FontStyle = {
      fontFamily: attributes["font-family"] ?? "Arial",
      fontSize: pxToPt(fontSizePx),
    };
    let y = numberIn(attributes["y"] ?? "0");
    for (const { line, x, dy } of lines) {
      y += numberIn(dy);
      const text = getTextContent(line).replaceAll(/\s+/gu, " ").trim();
      if (text === "") {
        continue;
      }
      const glyphs = buildGlyphs({
        text,
        style,
        allCaps: false,
        spaceDeltaPx: 0,
        collapsed: false,
      });
      const { xPx, yPx } = mapPoint(matrix, numberIn(x), y);
      const [a, b, c, d] = matrix;
      this.push({
        kind: "text",
        run: {
          kind: "glyphRun",
          font: this.fonts.intern({
            fontFamily: style.fontFamily ?? "Arial",
            measureStyle: style,
          }),
          fontSizePx,
          color: paint.fill,
          xPx: 0,
          baselineYPx: 0,
          ...glyphRunText(glyphs),
          direction: directionOf(text),
        },
        matrix: [a / scale, b / scale, c / scale, d / scale, xPx, yPx],
        clips,
      });
    }
  }
}

const transformCommand = (
  command: DisplayPathCommand,
  matrix: DisplayMatrix,
): DisplayPathCommand => {
  switch (command.op) {
    case "M":
      return moveTo(mapPoint(matrix, command.xPx, command.yPx));
    case "L":
      return lineTo(mapPoint(matrix, command.xPx, command.yPx));
    case "C":
      return curveTo(
        mapPoint(matrix, command.x1Px, command.y1Px),
        mapPoint(matrix, command.x2Px, command.y2Px),
        mapPoint(matrix, command.xPx, command.yPx),
      );
    case "Z":
      return command;
    default:
      command satisfies never;
      return command;
  }
};

const transformPath = (
  { commands, rule }: DisplayVectorPath,
  matrix: DisplayMatrix,
): DisplayVectorPath => ({
  commands: commands.map((command) => transformCommand(command, matrix)),
  rule,
});

type PathMark = Extract<DisplayVectorMark, { kind: "path" }>;

/**
 * A path in the space outside it. A matrix that keeps proportions is worked
 * into the points and the outline's width. One that does not would leave an
 * outline thicker along one axis, so there the path keeps a space of its own,
 * scaled to its size outside.
 */
const placePath = (
  { path, fill, stroke, clips }: PathMark,
  matrix: DisplayMatrix,
): PathMark => {
  const base = {
    kind: "path",
    clips,
    ...(fill === undefined ? {} : { fill }),
  } as const;
  if (stroke === undefined) {
    return { ...base, path: transformPath(path, matrix) };
  }
  const scale = scaleOf(matrix);
  const scaled = { ...stroke, widthPx: stroke.widthPx * scale };
  if (keepsProportions(matrix)) {
    return { ...base, path: transformPath(path, matrix), stroke: scaled };
  }
  const [a, b, c, d, e, f] = matrix;
  return {
    ...base,
    path: transformPath(path, [scale, 0, 0, scale, 0, 0]),
    stroke: scaled,
    matrix: [a / scale, b / scale, c / scale, d / scale, e, f],
  };
};

const isNear = (value: number): boolean => Math.abs(value) <= MAX_COORDINATE_PX;

const isPathNear = ({ commands }: DisplayVectorPath): boolean =>
  commands.every((command) => {
    switch (command.op) {
      case "M":
      case "L":
        return isNear(command.xPx) && isNear(command.yPx);
      case "C":
        return (
          isNear(command.x1Px) &&
          isNear(command.y1Px) &&
          isNear(command.x2Px) &&
          isNear(command.y2Px) &&
          isNear(command.xPx) &&
          isNear(command.yPx)
        );
      case "Z":
        return true;
      default:
        command satisfies never;
        return false;
    }
  });

/** Whether every number of a mark is one a backend can write. NaN is not near. */
const isWithinReach = (mark: DisplayVectorMark): boolean => {
  if (
    !mark.clips.every(isPathNear) ||
    !(mark.matrix ?? IDENTITY).every(isNear)
  ) {
    return false;
  }
  switch (mark.kind) {
    case "path":
      return isPathNear(mark.path) && isNear(mark.stroke?.widthPx ?? 0);
    case "text":
      return isNear(mark.run.fontSizePx);
    case "image":
      return true;
    default:
      mark satisfies never;
      return false;
  }
};

/** A mark of a picture placed inside another, under the other's clips. */
const transformMark = (
  mark: DisplayVectorMark,
  matrix: DisplayMatrix,
  outerClips: readonly DisplayVectorPath[],
): DisplayVectorMark => {
  const clips = [
    ...outerClips,
    ...mark.clips.map((clip) => transformPath(clip, matrix)),
  ];
  switch (mark.kind) {
    case "path":
      return placePath(
        { ...mark, clips },
        composeMatrix(matrix, mark.matrix ?? IDENTITY),
      );
    case "text":
      return {
        kind: "text",
        run: mark.run,
        matrix: composeMatrix(matrix, mark.matrix),
        clips,
      };
    case "image":
      return {
        kind: "image",
        image: mark.image,
        matrix: composeMatrix(matrix, mark.matrix),
        clips,
      };
    default:
      mark satisfies never;
      return mark;
  }
};

export type ReadVectorPictureOptions = {
  readonly svg: string;
  readonly fonts: FontTable;
  readonly images: ImageTable;
};

const readPicture = ({
  svg,
  fonts,
  images,
}: ReadVectorPictureOptions): DisplayVectorPicture => {
  const root = Result.try(() => parseXmlDocument(svg)).unwrapOr(null);
  if (root === null || getLocalName(root.name) !== "svg") {
    return refuse("the SVG cannot be read");
  }
  const attributes = checkedAttributes(root, "svg");
  // The size beside it says nothing here: the box fits where it is placed.
  const [x = 0, y = 0, width = 0, height = 0, ...rest] = numbersIn(
    attributes["viewBox"] ?? "",
  );
  if (Math.min(width, height) < MIN_VIEW_BOX_SIDE || rest.length > 0) {
    return refuse("the SVG has no view box");
  }
  const scale = PICTURE_SIDE_PX / Math.max(width, height);
  if (Math.min(width, height) * scale < MIN_PICTURE_SIDE_PX) {
    return refuse("the SVG view box is too thin to draw");
  }
  // Nothing places the outermost picture but the view box and its frame.
  if (
    attributes["transform"] !== undefined ||
    attributes["clip-path"] !== undefined
  ) {
    return refuse("an SVG that moves or clips its own root");
  }
  const clipPaths = new Map<string, XmlElement>();
  collectClipPaths(root, clipPaths);
  const reader = new PictureReader({ clipPaths, fonts, images });
  reader.readChildren(root, {
    matrix: [scale, 0, 0, scale, -x * scale, -y * scale],
    clips: [],
    paint: paintOf(attributes, INITIAL_PAINT),
  });
  return {
    widthPx: width * scale,
    heightPx: height * scale,
    marks: reader.marks,
    omissions: [...reader.omissions],
  };
};

/** The marks of an SVG picture, or why they cannot hold it. */
export const readVectorPicture = (
  options: ReadVectorPictureOptions,
): Result<DisplayVectorPicture, VectorPictureError> =>
  Result.try({
    try: () => readPicture(options),
    catch: (cause) => {
      if (cause instanceof VectorPictureError) {
        return cause;
      }
      throw cause;
    },
  });

export type VectorPictureReader = typeof readVectorPicture;
