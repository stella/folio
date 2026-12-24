/**
 * The drawings of a copy: pictures, shapes and text boxes. The clipboard's
 * HTML carries what a browser can read of one, so a paste of the editor's own
 * copy takes the rest from the copied node.
 */

import {
  type Attrs,
  Fragment,
  type Node as ProseNode,
  Slice,
} from "prosemirror-model";

import { expectShapeAttrs, expectTextBoxAttrs } from "../prosemirror/attrs";
import type { Document, DrawingColorValue, ShapeFill } from "../types/document";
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

/** `slice` with the attributes `attrsOf` gives its nodes, asked in document order. */
const withNodeAttrs = (
  slice: Slice,
  attrsOf: (node: ProseNode) => Attrs | undefined,
): Slice => {
  const rewritten = (fragment: Fragment): Fragment => {
    const nodes: ProseNode[] = [];
    fragment.forEach((node) => {
      const attrs = attrsOf(node);
      const content = node.isLeaf ? node.content : rewritten(node.content);
      if (attrs !== undefined)
        nodes.push(node.type.create(attrs, content, node.marks));
      else nodes.push(node.isLeaf ? node : node.copy(content));
    });
    return Fragment.from(nodes);
  };
  return new Slice(rewritten(slice.content), slice.openStart, slice.openEnd);
};

const drawingsIn = (slice: Slice): Record<DrawingNode, ProseNode[]> => {
  const drawings: Record<DrawingNode, ProseNode[]> = {
    image: [],
    shape: [],
    textBox: [],
  };
  slice.content.descendants((node) => {
    if (isDrawingNode(node.type.name)) drawings[node.type.name].push(node);
  });
  return drawings;
};

/** What a paste takes from a copied drawing of each kind. */
type RestoredAttrs = (pasted: ProseNode, copied: ProseNode) => Attrs;

const allAttrs: RestoredAttrs = (_pasted, copied) => copied.attrs;

const paintAttrs: RestoredAttrs = (pasted, copied) => ({
  ...pasted.attrs,
  ...Object.fromEntries(PAINT_ATTRS.map((name) => [name, copied.attrs[name]])),
});

/** Within its package a drawing pastes as it was copied; elsewhere its paint does. */
const DRAWING_RESTORES: Record<
  ClipboardPackage,
  Partial<Record<DrawingNode, RestoredAttrs>>
> = {
  same: { image: allAttrs, shape: allAttrs, textBox: allAttrs },
  other: { shape: paintAttrs, textBox: paintAttrs },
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
  const restores = DRAWING_RESTORES[sourcePackage];
  const from = drawingsIn(copied);
  const read = drawingsIn(pasted);
  const queues = new Map<DrawingNode, ProseNode[]>();
  for (const kind of DRAWING_NODES) {
    const drawings = from[kind];
    if (
      restores[kind] !== undefined &&
      drawings.length === read[kind].length &&
      drawings.every(
        ({ attrs }, index) => attrs["src"] === read[kind][index]?.attrs["src"],
      )
    )
      queues.set(kind, [...drawings]);
  }
  if (queues.size === 0) return pasted;
  return withNodeAttrs(pasted, (node) => {
    const kind = node.type.name;
    if (!isDrawingNode(kind)) return undefined;
    const original = queues.get(kind)?.shift();
    return original === undefined
      ? undefined
      : restores[kind]?.(node, original);
  });
};

/**
 * `slice` with the paint of its shapes and text boxes stated as RGB, as
 * `source` resolves it: the clipboard's HTML leaves the document, and with it
 * the theme and the color mapping a theme color needs.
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
  return withNodeAttrs(slice, (node) => {
    let paint: { fill?: ShapeFill; outlineColor?: DrawingColorValue };
    if (node.type.name === "shape") paint = expectShapeAttrs(node);
    else if (node.type.name === "textBox") paint = expectTextBoxAttrs(node);
    else return undefined;
    const { fill, outlineColor } = paint;
    return {
      ...node.attrs,
      ...(fill === undefined ? {} : { fill: statedFill(fill) }),
      ...(outlineColor === undefined
        ? {}
        : { outlineColor: stated(outlineColor) }),
    };
  });
};
