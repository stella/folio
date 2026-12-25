/**
 * Straight lines: the `line` and `straightConnector1` shapes without text, laid
 * out as an image whose preview is the line, so a line is placed, wrapped and
 * painted by the rules every picture has.
 */

import type { Node as PMNode } from "prosemirror-model";

import { isStraightLine, NO_STYLE_LINE } from "../../docx/shapeParser";
import type { DrawnLine, DrawnPreview } from "../../layout-engine/types";
import { expectImageAttrs, expectShapeAttrs } from "../../prosemirror/attrs";
import type { ImageAttrs, ShapeAttrs } from "../../prosemirror/schema/nodes";
import { shapeLineFromAttrs } from "../../prosemirror/shapeLineAttrs";
import type { LinePreview } from "../../types/document";
import { resolveDrawingColor } from "../../utils/colorResolver";
import { emuToStrokePixels } from "../../utils/units";
import type { ToFlowBlocksOptions } from "./flowConversionShared";

/** `a:ln@w` where neither the shape nor its theme states one: 0.75pt. */
const DEFAULT_LINE_WIDTH_EMU = 9525;

type LineColorSource = Pick<ToFlowBlocksOptions, "theme" | "clrSchemeMapping">;

/** What the shape states of its line itself wins; its style gives the rest. */
const drawnLine = (
  { outline, styleLine }: LinePreview,
  { theme, clrSchemeMapping }: LineColorSource,
): DrawnLine => {
  if (
    (outline === undefined && styleLine === undefined) ||
    (outline?.color === undefined && styleLine?.index === NO_STYLE_LINE)
  ) {
    return { kind: "line" };
  }
  // `a:lnRef@idx` counts the theme's lines from 1.
  const themeLine =
    styleLine === undefined || styleLine.index === NO_STYLE_LINE
      ? undefined
      : theme?.formatScheme?.lines?.[styleLine.index - 1];
  const dash = outline?.dash ?? themeLine?.dash ?? "solid";
  return {
    kind: "line",
    stroke: {
      color:
        resolveDrawingColor(
          outline?.color ?? styleLine?.color,
          theme,
          clrSchemeMapping,
        ) ?? "#000000",
      width: emuToStrokePixels(
        outline?.width ?? themeLine?.width ?? DEFAULT_LINE_WIDTH_EMU,
      ),
      // A token the schema does not declare paints as a plain line.
      dash: typeof dash === "string" ? dash : "solid",
    },
  };
};

const lineAttrs = (attrs: ShapeAttrs): ImageAttrs => {
  const { _docxAuthoredEmu, ...placed } = attrs;
  const { outline, style } = shapeLineFromAttrs(attrs);
  return {
    ...placed,
    src: "",
    width: attrs.width ?? 0,
    height: attrs.height ?? 0,
    preview: {
      kind: "line",
      ...(outline === undefined ? {} : { outline }),
      ...(style?.line === undefined ? {} : { styleLine: style.line }),
    },
  };
};

/** An image node's attributes, its preview ready to paint. */
export type LaidOutImageAttrs = Omit<ImageAttrs, "preview"> & {
  preview?: DrawnPreview;
};

/** What a drawing node is laid out from; `undefined` for a shape folio does not paint. */
export const laidOutImageAttrs = (
  node: PMNode,
  colors: LineColorSource,
): LaidOutImageAttrs | undefined => {
  let attrs: ImageAttrs;
  if (node.type.name === "shape") {
    const shape = expectShapeAttrs(node);
    if (!isStraightLine(shape.shapeType)) return undefined;
    attrs = lineAttrs(shape);
  } else {
    attrs = expectImageAttrs(node);
  }
  const { preview, ...image } = attrs;
  if (preview === undefined) return image;
  return {
    ...image,
    preview: preview.kind === "line" ? drawnLine(preview, colors) : preview,
  };
};
