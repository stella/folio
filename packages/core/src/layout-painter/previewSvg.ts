/**
 * What the DOM painter shows for a drawing with no image data.
 *
 * Its marks come from the display list's own `paintPreview`, so the two painters
 * cannot draw a preview differently. An SVG in an `<img>` runs no script and
 * fetches nothing, and every value written here is a number.
 */

import { panic } from "better-result";

import {
  paintPreview,
  previewBleedPx,
} from "../display-list/build/previewPrimitives";
import { STROKE_DASH_FACTORS } from "../display-list/primitives";
import type {
  DisplayColor,
  DisplayPrimitive,
  DisplayStroke,
} from "../display-list/types";
import { svgPreviewDataUrl } from "../docx/previewBudget";
import type { DrawnLine, DrawnPreview } from "../layout-engine/types";
import type { PreviewDescriptor } from "../types/document";

const cssColor = ({ r, g, b, a }: DisplayColor): string =>
  `rgba(${String(r)},${String(g)},${String(b)},${String(a)})`;

const svgPoints = (
  points: readonly { readonly xPx: number; readonly yPx: number }[],
): string =>
  points.map(({ xPx, yPx }) => `${String(xPx)},${String(yPx)}`).join(" ");

const svgStroke = ({ color, thicknessPx, pattern }: DisplayStroke): string => {
  const factors = STROKE_DASH_FACTORS[pattern];
  const dashes =
    factors === null
      ? ""
      : ` stroke-dasharray="${String(factors.dash * thicknessPx)} ${String(factors.gap * thicknessPx)}"`;
  return `stroke="${cssColor(color)}" stroke-width="${String(thicknessPx)}"${dashes}`;
};

const svgMark = (primitive: DisplayPrimitive): string => {
  switch (primitive.kind) {
    case "rect": {
      const { xPx, yPx, widthPx, heightPx } = primitive.rect;
      const fill = primitive.fill ? cssColor(primitive.fill) : "none";
      return `<rect x="${String(xPx)}" y="${String(yPx)}" width="${String(widthPx)}" height="${String(heightPx)}" fill="${fill}"/>`;
    }
    case "polygon":
      return `<polygon points="${svgPoints(primitive.points)}" fill="${cssColor(primitive.fill)}"/>`;
    case "polyline":
      return `<polyline points="${svgPoints(primitive.points)}" fill="none" ${svgStroke(primitive.stroke)}/>`;
    case "line": {
      const { x1Px, y1Px, x2Px, y2Px, stroke } = primitive;
      return `<line x1="${String(x1Px)}" y1="${String(y1Px)}" x2="${String(x2Px)}" y2="${String(y2Px)}" ${svgStroke(stroke)}/>`;
    }
    default:
      return panic(`a preview does not draw ${primitive.kind}`);
  }
};

const dataUrls = new WeakMap<PreviewDescriptor, string>();

/** `preview` as an `<img>` source that fills whatever box the image has. */
export const previewToSvgDataUrl = (preview: PreviewDescriptor): string => {
  const known = dataUrls.get(preview);
  if (known !== undefined) {
    return known;
  }
  const hasArea = preview.extent.width > 0 && preview.extent.height > 0;
  const widthPx = hasArea ? preview.extent.width : 1;
  const heightPx = hasArea ? preview.extent.height : 1;
  const marks = paintPreview(preview, {
    xPx: 0,
    yPx: 0,
    widthPx,
    heightPx,
  });
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${String(widthPx)} ${String(heightPx)}" width="${String(widthPx)}" height="${String(heightPx)}" preserveAspectRatio="none">${marks.map(svgMark).join("")}</svg>`;
  const url = svgPreviewDataUrl(svg);
  dataUrls.set(preview, url);
  return url;
};

type PaintedImage = {
  readonly src: string;
  readonly preview?: DrawnPreview;
  readonly width: number;
  readonly height: number;
};

type LineBox = Pick<PaintedImage, "width" | "height">;

/** A line in its own box, on a canvas that reaches past it by the line's bleed. */
const lineToSvgDataUrl = (
  line: DrawnLine,
  { width, height }: LineBox,
): string => {
  const bleed = previewBleedPx(line);
  const canvasWidth = String(width + 2 * bleed);
  const canvasHeight = String(height + 2 * bleed);
  const marks = paintPreview(line, {
    xPx: 0,
    yPx: 0,
    widthPx: width,
    heightPx: height,
  });
  return svgPreviewDataUrl(
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${String(-bleed)} ${String(-bleed)} ${canvasWidth} ${canvasHeight}" width="${canvasWidth}" height="${canvasHeight}">${marks.map(svgMark).join("")}</svg>`,
  );
};

/**
 * Give `img` room for what a preview paints past `image`'s box. Its margins
 * take the room back, so the place it has stays the box's.
 */
export const applyPreviewBleed = (
  img: HTMLImageElement,
  { preview, width, height }: Omit<PaintedImage, "src">,
  distances: { top?: number | undefined; bottom?: number | undefined } = {},
): void => {
  const bleed = previewBleedPx(preview);
  if (bleed === 0) return;
  img.style.width = `${width + 2 * bleed}px`;
  img.style.height = `${height + 2 * bleed}px`;
  img.style.maxWidth = "none";
  img.style.maxHeight = "none";
  img.style.aspectRatio = "auto";
  img.style.marginLeft = `${-bleed}px`;
  img.style.marginRight = `${-bleed}px`;
  img.style.marginTop = `${(distances.top ?? 0) - bleed}px`;
  img.style.marginBottom = `${(distances.bottom ?? 0) - bleed}px`;
};

/** The source an image paints from: its bytes, or its drawn preview. */
export const paintedImageSource = (image: PaintedImage): string => {
  const { preview, src } = image;
  if (preview === undefined) return src;
  return preview.kind === "line"
    ? lineToSvgDataUrl(preview, image)
    : previewToSvgDataUrl(preview);
};
