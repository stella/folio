/**
 * The drawings of a copy: pictures, shapes and text boxes. The clipboard's
 * HTML carries what a browser can read of one, so a paste of the editor's own
 * copy takes the rest from the copied node.
 */

import { panic } from "better-result";
import {
  type Attrs,
  Fragment,
  type Node as ProseNode,
  type NodeType,
  Slice,
} from "prosemirror-model";

import { drawnLine } from "../layout-bridge/convert/straightLine";
import {
  expectImageAttrs,
  expectShapeAttrs,
  expectTextBoxAttrs,
} from "../prosemirror/attrs";
import type {
  Document,
  DrawingColorValue,
  LinePreview,
  ShapeFill,
} from "../types/document";
import { outlineAttrForDash } from "../types/documentEnumValues";
import {
  drawingColorFromCss,
  resolveDrawingColor,
} from "../utils/colorResolver";
import type { ClipboardPackage } from "./canonicalClipboardResources";

const DRAWING_NODES = ["image", "shape", "textBox"] as const;
type DrawingNode = (typeof DRAWING_NODES)[number];

const isDrawingNode = (name: string): name is DrawingNode =>
  DRAWING_NODES.some((drawing) => drawing === name);

/** A drawing's attributes that say how it is painted, and name no part. */
const PAINT_ATTRS = [
  "fill",
  "outlineColor",
  "outlineWidth",
  "outlineStyle",
] as const;

/** What stands in a slice for one of its nodes, of the node's type by default. */
type Replacement = { attrs: Attrs; type?: NodeType };

/** `slice` with what `replacementOf` gives for its nodes, asked in document order. */
const withNodes = (
  slice: Slice,
  replacementOf: (node: ProseNode) => Replacement | undefined,
): Slice => {
  const rewritten = (fragment: Fragment): Fragment => {
    const nodes: ProseNode[] = [];
    fragment.forEach((node) => {
      const replacement = replacementOf(node);
      const content = node.isLeaf ? node.content : rewritten(node.content);
      if (replacement !== undefined) {
        const { attrs, type = node.type } = replacement;
        nodes.push(type.create(attrs, content, node.marks));
      } else nodes.push(node.isLeaf ? node : node.copy(content));
    });
    return Fragment.from(nodes);
  };
  return new Slice(rewritten(slice.content), slice.openStart, slice.openEnd);
};

/** The straight line an image node previews, if that is what it is. */
const lineOf = (node: ProseNode): LinePreview | undefined => {
  if (node.type.name !== "image") return undefined;
  const { preview } = expectImageAttrs(node);
  return preview?.kind === "line" ? preview : undefined;
};

/** The kind of drawing the clipboard's HTML holds for `node`. */
const clipboardKind = (node: ProseNode): DrawingNode | undefined => {
  if (lineOf(node) !== undefined) return "shape";
  const { name } = node.type;
  return isDrawingNode(name) ? name : undefined;
};

const drawingsIn = (slice: Slice): Record<DrawingNode, ProseNode[]> => {
  const drawings: Record<DrawingNode, ProseNode[]> = {
    image: [],
    shape: [],
    textBox: [],
  };
  slice.content.descendants((node) => {
    const kind = clipboardKind(node);
    if (kind !== undefined) drawings[kind].push(node);
  });
  return drawings;
};

/**
 * What a paste takes from a copied drawing in place of what the clipboard's
 * HTML held of it. Within its package a drawing pastes as it was copied.
 * Elsewhere one folio keeps as markup does too, since nothing else holds it,
 * and the paste places that markup or leaves it out; a picture pastes from its
 * bytes, and a shape or text box from its model with the copied paint.
 */
const restored = (
  pasted: ProseNode,
  copied: ProseNode,
  sourcePackage: ClipboardPackage,
): Replacement | undefined => {
  if (sourcePackage === "same")
    return { type: copied.type, attrs: copied.attrs };
  if (copied.type.name === "image")
    return expectImageAttrs(copied)._docxRawXmlMode === undefined
      ? undefined
      : { type: copied.type, attrs: copied.attrs };
  return {
    attrs: {
      ...pasted.attrs,
      ...Object.fromEntries(
        PAINT_ATTRS.map((name) => [name, copied.attrs[name]]),
      ),
    },
  };
};

type WithCopiedDrawingsOptions = {
  /** A slice read back from the HTML of `copied`. */
  pasted: Slice;
  copied: Slice;
  sourcePackage: ClipboardPackage;
};

/**
 * `pasted` with each drawing as it was copied, for every kind of which the two
 * slices hold the same drawings.
 */
export const withCopiedDrawings = ({
  pasted,
  copied,
  sourcePackage,
}: WithCopiedDrawingsOptions): Slice => {
  const from = drawingsIn(copied);
  const read = drawingsIn(pasted);
  const queues = new Map<DrawingNode, ProseNode[]>();
  for (const kind of DRAWING_NODES) {
    const drawings = from[kind];
    if (
      drawings.length === read[kind].length &&
      drawings.every(({ type, attrs }, index) => {
        const other = read[kind][index];
        return type !== other?.type || attrs["src"] === other.attrs["src"];
      })
    )
      queues.set(kind, [...drawings]);
  }
  if (queues.size === 0) return pasted;
  return withNodes(pasted, (node) => {
    const kind = clipboardKind(node);
    const original = kind === undefined ? undefined : queues.get(kind)?.shift();
    return original === undefined
      ? undefined
      : restored(node, original, sourcePackage);
  });
};

/**
 * The shape a straight line is without its markup, painted as `source` paints
 * it. HTML holds an image only by its source, which a line has none of.
 */
const lineShape = (
  node: ProseNode,
  line: LinePreview,
  { theme, settings }: Document["package"],
): Replacement => {
  const type =
    node.type.schema.nodes["shape"] ?? panic("The schema has no shape.");
  const { stroke } = drawnLine(line, {
    theme: theme ?? null,
    ...(settings?.clrSchemeMapping === undefined
      ? {}
      : { clrSchemeMapping: settings.clrSchemeMapping }),
  });
  const placed = Object.fromEntries(
    Object.keys(type.spec.attrs ?? {})
      // The authored sizes are for a save of the drawing they were read from.
      .filter((name) => name in node.attrs && name !== "_docxAuthoredEmu")
      .map((name) => [name, node.attrs[name]]),
  );
  return {
    type,
    attrs: {
      ...placed,
      shapeType: "line",
      ...(stroke === undefined
        ? { outlineStyle: "none" }
        : {
            outlineStyle: outlineAttrForDash(stroke.dash),
            outlineWidth: stroke.width,
            outlineColor: drawingColorFromCss(stroke.color),
            outlineCap: line.outline?.cap,
            outlineJoin: line.outline?.join,
            outlineHeadEnd: line.outline?.headEnd,
            outlineTailEnd: line.outline?.tailEnd,
          }),
    },
  };
};

/**
 * `slice` as the clipboard's HTML holds it: a straight line is a shape, and
 * the paint of shapes and text boxes is stated as RGB, as `source` resolves
 * it. The HTML leaves the document, and with it the theme and the color
 * mapping a theme color needs.
 */
export const withStatedDrawingPaint = (
  slice: Slice,
  source: Document,
): Slice => {
  const { theme, settings } = source.package;
  const stated = (color: DrawingColorValue): DrawingColorValue =>
    drawingColorFromCss(
      resolveDrawingColor(color, theme, settings?.clrSchemeMapping),
    ) ?? color;
  const statedFill = ({ type, color, gradient }: ShapeFill): ShapeFill => ({
    type,
    ...(color === undefined ? {} : { color: stated(color) }),
    ...(gradient === undefined
      ? {}
      : {
          gradient: {
            ...gradient,
            stops: gradient.stops.map((stop) => ({
              position: stop.position,
              color: stated(stop.color),
            })),
          },
        }),
  });
  return withNodes(slice, (node) => {
    const line = lineOf(node);
    if (line !== undefined) return lineShape(node, line, source.package);
    let paint: { fill?: ShapeFill; outlineColor?: DrawingColorValue };
    if (node.type.name === "shape") paint = expectShapeAttrs(node);
    else if (node.type.name === "textBox") paint = expectTextBoxAttrs(node);
    else return undefined;
    const { fill, outlineColor } = paint;
    return {
      attrs: {
        ...node.attrs,
        ...(fill === undefined ? {} : { fill: statedFill(fill) }),
        ...(outlineColor === undefined
          ? {}
          : { outlineColor: stated(outlineColor) }),
      },
    };
  });
};
