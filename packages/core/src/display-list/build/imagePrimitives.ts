import { Result } from "better-result";
/**
 * Images: the source table, and the primitives an image draws.
 *
 * The display list carries raw bytes plus the format they are already in, so a
 * backend never owns a codec. This module therefore decodes only far enough to
 * fill `pixelWidth`/`pixelHeight` and identify PNG, JPEG, BMP or SVG.
 * It transcodes nothing: WMF, EMF, TIFF and GIF are reported through
 * `unsupported` and paint nothing, because a silently missing picture is worse
 * than a named one.
 */

import type { ImageBlock, ImageFragment } from "../../layout-engine/types";
import {
  hasHorizontalFlip,
  hasVerticalFlip,
  parseRotationDegrees,
} from "../../utils/rotationBoundingBox";
import { sanitizeImageSrc } from "../../utils/sanitizeImageSrc";
import {
  base64ToBytes,
  decodeText,
  encodeUtf8,
} from "../../utils/textEncoding";
import { PICTURE_PLACEHOLDER_MARK } from "../../utils/unpaintableImages";
import type {
  DisplayImagePrimitive,
  DisplayImageRef,
  DisplayImageSource,
  DisplayPrimitive,
  DisplayRasterSource,
  DisplayRect,
  DisplaySvgSource,
  DisplayUnsupportedItem,
} from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import type { BuildContext } from "./buildContext";
import { paintPreview } from "./previewPrimitives";
import { resolveBorderStroke } from "./strokes";
import { unsupportedItem } from "./unsupported";

const DATA_URL_PATTERN = /^data:([^;,]*)(?:;charset=[^;,]*)?(;base64)?,(.*)$/su;

type DecodedImage = {
  readonly format: DisplayRasterSource["format"];
  readonly bytes: Uint8Array;
  readonly pixelWidth: number;
  readonly pixelHeight: number;
};

type DecodeFailure = {
  readonly reason: string;
  readonly formatFailure?: true;
};

export type TiffReaderResult =
  | {
      readonly format: "png";
      readonly bytes: Uint8Array;
      readonly pixelWidth: number;
      readonly pixelHeight: number;
    }
  | { readonly reason: string };

/**
 * Converts supported TIFF bytes into PNG bytes for a backend without a browser
 * TIFF decoder. Returns a reason string when the TIFF is outside the supported
 * subset or malformed.
 */
export type TiffReader = (bytes: Uint8Array) => TiffReaderResult;

/**
 * `undefined` for a payload `atob` rejects: a malformed `data:` URL is a
 * document the builder reports, not an exception that aborts the build.
 */
const decodeBase64 = (encoded: string): Uint8Array | undefined => {
  const decoded = Result.try(() => base64ToBytes(encoded));
  return decoded.isOk() ? decoded.value : undefined;
};

const readUint32BE = (bytes: Uint8Array, offset: number): number =>
  // SAFETY: every caller checks `bytes.length` covers `offset + 4` first.
  (bytes[offset]! << 24) |
  (bytes[offset + 1]! << 16) |
  (bytes[offset + 2]! << 8) |
  bytes[offset + 3]!;

const readUint16BE = (bytes: Uint8Array, offset: number): number =>
  // SAFETY: every caller checks `bytes.length` covers `offset + 2` first.
  (bytes[offset]! << 8) | bytes[offset + 1]!;

const startsWith = (bytes: Uint8Array, signature: readonly number[]): boolean =>
  bytes.length >= signature.length &&
  signature.every((byte, index) => bytes[index] === byte);

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a] as const;
const JPEG_SIGNATURE = [0xff, 0xd8, 0xff] as const;
const BMP_SIGNATURE = [0x42, 0x4d] as const;

/** PNG's IHDR is always the first chunk: 8-byte signature, 8-byte header, then w/h. */
const PNG_WIDTH_OFFSET = 16;

const decodePng = (bytes: Uint8Array): DecodedImage | DecodeFailure => {
  if (bytes.length < PNG_WIDTH_OFFSET + 8) {
    return { reason: "PNG shorter than its IHDR chunk" };
  }
  return {
    format: "png",
    bytes,
    pixelWidth: readUint32BE(bytes, PNG_WIDTH_OFFSET),
    pixelHeight: readUint32BE(bytes, PNG_WIDTH_OFFSET + 4),
  };
};

/**
 * Frame markers that carry the image dimensions. Every other `SOFn` code in the
 * `0xC0..0xCF` block is a table or restart marker, not a frame header.
 */
const JPEG_FRAME_MARKERS = new Set([
  0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf,
]);

const decodeJpeg = (bytes: Uint8Array): DecodedImage | DecodeFailure => {
  let offset = 2;
  while (offset + 9 < bytes.length) {
    if (bytes[offset] !== 0xff) {
      offset += 1;
      continue;
    }
    // SAFETY: `offset + 9 < bytes.length` guarantees these reads are in range.
    const marker = bytes[offset + 1]!;
    if (JPEG_FRAME_MARKERS.has(marker)) {
      return {
        format: "jpeg",
        bytes,
        pixelHeight: readUint16BE(bytes, offset + 5),
        pixelWidth: readUint16BE(bytes, offset + 7),
      };
    }
    const segmentLength = readUint16BE(bytes, offset + 2);
    if (segmentLength < 2) {
      return { reason: "JPEG segment length is degenerate" };
    }
    offset += 2 + segmentLength;
  }
  return { reason: "JPEG carries no frame header" };
};

/** Where the DIB header, which states its own length, starts. */
const BMP_HEADER_OFFSET = 14;
/** Where every DIB header keeps the size. */
const BMP_WIDTH_OFFSET = 18;
/** `BITMAPCOREHEADER`, which keeps the size in two 16-bit fields. */
const BMP_CORE_HEADER_BYTES = 12;

const decodeBmp = (bytes: Uint8Array): DecodedImage | DecodeFailure => {
  if (bytes.length < BMP_WIDTH_OFFSET + 8) {
    return { reason: "BMP shorter than its headers" };
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const core =
    view.getUint32(BMP_HEADER_OFFSET, true) === BMP_CORE_HEADER_BYTES;
  const pixelWidth = core
    ? view.getUint16(BMP_WIDTH_OFFSET, true)
    : view.getInt32(BMP_WIDTH_OFFSET, true);
  // A negative height marks rows stored from the top down.
  const pixelHeight = core
    ? view.getUint16(BMP_WIDTH_OFFSET + 2, true)
    : Math.abs(view.getInt32(BMP_WIDTH_OFFSET + 4, true));
  return pixelWidth > 0 && pixelHeight > 0
    ? { format: "bmp", bytes, pixelWidth, pixelHeight }
    : { reason: "BMP carries no positive size" };
};

const isTiffBytes = (bytes: Uint8Array): boolean =>
  startsWith(bytes, [0x49, 0x49, 0x2a, 0x00]) ||
  startsWith(bytes, [0x4d, 0x4d, 0x00, 0x2a]) ||
  startsWith(bytes, [0x49, 0x49, 0x2b, 0x00]) ||
  startsWith(bytes, [0x4d, 0x4d, 0x00, 0x2b]);

const sniffOtherFormat = (bytes: Uint8Array): string | undefined => {
  if (startsWith(bytes, [0x47, 0x49, 0x46, 0x38])) {
    return "GIF";
  }
  if (isTiffBytes(bytes)) {
    return "TIFF";
  }
  if (
    startsWith(bytes, [0xd7, 0xcd, 0xc6, 0x9a]) ||
    startsWith(bytes, [0x01, 0x00, 0x00, 0x00])
  ) {
    return "WMF/EMF";
  }
  if (
    startsWith(bytes, [0x3c, 0x3f, 0x78, 0x6d]) ||
    startsWith(bytes, [0x3c, 0x73, 0x76, 0x67])
  ) {
    return "SVG";
  }
  return undefined;
};

const decodeImageBytes = (
  bytes: Uint8Array,
  readTiff?: TiffReader,
): DecodedImage | DecodeFailure => {
  if (startsWith(bytes, PNG_SIGNATURE)) {
    return decodePng(bytes);
  }
  if (startsWith(bytes, JPEG_SIGNATURE)) {
    return decodeJpeg(bytes);
  }
  if (startsWith(bytes, BMP_SIGNATURE)) {
    return decodeBmp(bytes);
  }
  if (readTiff !== undefined && isTiffBytes(bytes)) {
    const converted = readTiff(bytes);
    return "reason" in converted
      ? { reason: converted.reason, formatFailure: true }
      : converted;
  }
  const other = sniffOtherFormat(bytes);
  return {
    reason:
      other === undefined
        ? "unrecognised image bytes"
        : `${other} is not PNG or JPEG`,
    ...(other === undefined ? {} : { formatFailure: true as const }),
  };
};

const SVG_MIME_TYPE = "image/svg+xml";

type PictureSize = { readonly widthPx: number; readonly heightPx: number };

/**
 * The root tag of an SVG, past what may stand before it. Each alternative ends
 * at the first place it can, so there is one way to read any prolog and a file
 * without a root cannot make the search try others.
 */
const SVG_TAG_PATTERN =
  /^(?:\s|<\?[^>]*>|<!--(?:(?!-->)[\s\S])*-->|<!DOCTYPE[^>]*>)*(<svg\b[^>]*>)/u;

const isLength = (value: number | undefined): value is number =>
  value !== undefined && Number.isFinite(value) && value > 0;

/** The size an SVG states for itself, or else its view box's. */
const svgSize = (svg: string): PictureSize | undefined => {
  const tag = SVG_TAG_PATTERN.exec(svg)?.at(1) ?? "";
  // XML quotes an attribute either way and allows space around its `=`.
  // Attributes are read in turn, so one's value never passes for another.
  const attributes = new Map(
    Array.from(
      // A name starts only after a space, so a long run without one is
      // tried from its start alone.
      tag.matchAll(/\s([^\s=<>/"']+)\s*=\s*(?:"([^"]*)"|'([^']*)')/gu),
      ([, name = "", double, single]) => [name, double ?? single ?? ""],
    ),
  );
  const valueOf = (name: string): string | undefined => attributes.get(name);
  const lengthOf = (name: string): number =>
    Number(/^\s*([0-9.]+)(?:px)?\s*$/u.exec(valueOf(name) ?? "")?.at(1));
  const [, , boxWidth, boxHeight] =
    valueOf("viewBox")
      ?.trim()
      .split(/[\s,]+/u)
      .map(Number) ?? [];
  const stated = { widthPx: lengthOf("width"), heightPx: lengthOf("height") };
  if (isLength(stated.widthPx) && isLength(stated.heightPx)) {
    return stated;
  }
  return isLength(boxWidth) && isLength(boxHeight)
    ? { widthPx: boxWidth, heightPx: boxHeight }
    : undefined;
};

/** Turns an interned SVG into drawing instructions, for a backend that asks. */
export type SvgReader = (
  svg: string,
) => NonNullable<DisplaySvgSource["vector"]>;

/**
 * Sources interned in first-use order, so two builds of one layout produce the
 * same `DisplayImageRef` for the same picture.
 */
export class ImageTable {
  private readonly sources: DisplayImageSource[] = [];
  private readonly refBySrc = new Map<string, DisplayImageRef | null>();
  private readonly failureBySrc = new Map<string, string>();
  private readonly formatFailureSrcs = new Set<string>();
  private readonly readSvg: SvgReader | undefined;
  private readonly readTiff: TiffReader | undefined;

  constructor(readSvg?: SvgReader, readTiff?: TiffReader) {
    this.readSvg = readSvg;
    this.readTiff = readTiff;
  }

  /** `undefined` means "do not paint"; the reason is available via {@link failureFor}. */
  intern(src: string): DisplayImageRef | undefined {
    const cached = this.refBySrc.get(src);
    if (cached !== undefined) {
      return cached ?? undefined;
    }

    const fail = (reason: string, formatFailure = false): undefined => {
      this.refBySrc.set(src, null);
      this.failureBySrc.set(src, reason);
      if (formatFailure) {
        this.formatFailureSrcs.add(src);
      }
      return undefined;
    };

    // Only the schemes the painter itself paints (`data:` / `blob:`). A `blob:`
    // URL has no bytes without a fetch, and the builder does no I/O.
    const safeSrc = sanitizeImageSrc(src);
    if (safeSrc === undefined) {
      return fail("image source is not a data: or blob: URL");
    }
    const match = DATA_URL_PATTERN.exec(safeSrc);
    if (!match) {
      return fail(
        "image bytes are not inline (blob: URLs need a fetch the builder cannot do)",
      );
    }
    // An SVG keeps its source bytes, so a browser draws the vector picture
    // rather than a resolution-bound copy. Previews are percent-encoded and
    // converted metafiles are base64.
    if (match[1] === SVG_MIME_TYPE) {
      const decoded = Result.try(() =>
        match[2] === undefined
          ? decodeURIComponent(match[3]!)
          : decodeText(base64ToBytes(match[3]!)),
      );
      if (decoded.isErr()) {
        return fail("SVG data: URL payload cannot be decoded");
      }
      if (decoded.value.includes(PICTURE_PLACEHOLDER_MARK)) {
        return fail("the picture's format cannot be drawn");
      }
      const size = svgSize(decoded.value);
      if (size === undefined) {
        return fail("SVG carries no positive numeric size");
      }
      // Read first: the pictures inside it take their places in the table.
      const vector = this.readSvg?.(decoded.value);
      const ref = this.sources.length;
      this.sources.push({
        format: "svg",
        bytes: encodeUtf8(decoded.value),
        pixelWidth: size.widthPx,
        pixelHeight: size.heightPx,
        ...(vector === undefined ? {} : { vector }),
      });
      this.refBySrc.set(src, ref);
      return ref;
    }
    // SAFETY: groups 2 and 3 exist whenever the pattern matched.
    if (match[2] === undefined) {
      return fail("only base64 data: URLs and SVG carry decodable bytes");
    }
    const bytes = decodeBase64(match[3]!);
    if (bytes === undefined) {
      return fail("image data: URL payload is not valid base64");
    }
    if (bytes.length === 0) {
      return fail("image data: URL decoded to no bytes");
    }

    const decoded = decodeImageBytes(bytes, this.readTiff);
    if ("reason" in decoded) {
      return fail(decoded.reason, decoded.formatFailure === true);
    }

    const ref = this.sources.length;
    this.sources.push(decoded);
    this.refBySrc.set(src, ref);
    return ref;
  }

  failureFor(src: string): string | undefined {
    return this.failureBySrc.get(src);
  }

  isFormatFailure(src: string): boolean {
    return this.formatFailureSrcs.has(src);
  }

  /** The entry `src` was interned as; `undefined` if it was not, or could not be. */
  internedAs(src: string): DisplayImageRef | undefined {
    return this.refBySrc.get(src) ?? undefined;
  }

  snapshot(): readonly DisplayImageSource[] {
    return this.sources;
  }
}

type ImageVisualSource = Pick<
  ImageBlock,
  | "src"
  | "preview"
  | "opacity"
  | "brightness"
  | "contrast"
  | "cropTop"
  | "cropRight"
  | "cropBottom"
  | "cropLeft"
  | "borderWidth"
  | "borderColor"
  | "borderStyle"
  | "transform"
>;

const cropOf = (source: ImageVisualSource): DisplayImagePrimitive["crop"] => {
  const l = source.cropLeft ?? 0;
  const t = source.cropTop ?? 0;
  const r = source.cropRight ?? 0;
  const b = source.cropBottom ?? 0;
  if (!(l || t || r || b)) {
    return undefined;
  }
  return { l, t, r, b };
};

export type PaintImageOptions = {
  readonly source: ImageVisualSource;
  readonly rect: DisplayRect;
  readonly context: BuildContext;
  /** Names the construct in an `unsupported` entry, e.g. `"anchored image"`. */
  readonly label: string;
  /** The placed picture a report about it names. */
  readonly item: DisplayUnsupportedItem;
};

const opacityOf = (source: ImageVisualSource): number =>
  source.opacity == null ? 1 : Math.min(1, Math.max(0, source.opacity));

const withOpacity = (
  children: readonly DisplayPrimitive[],
  opacity: number,
): readonly DisplayPrimitive[] =>
  opacity === 1 || children.length === 0
    ? children
    : [{ kind: "opacityGroup", opacity, children }];

/** The bitmap one picture draws, or nothing, with the reason already reported. */
const paintBitmap = ({
  source,
  rect,
  context,
  label,
  item,
}: PaintImageOptions): readonly DisplayPrimitive[] => {
  const ref = context.images.intern(source.src);
  if (ref === undefined) {
    const reason =
      context.images.failureFor(source.src) ?? "image could not be decoded";
    const construct = context.images.isFormatFailure(source.src)
      ? UNSUPPORTED_CONSTRUCT.imageFormat
      : UNSUPPORTED_CONSTRUCT.imageSource;
    context.unsupported.report({
      construct,
      pageIndex: context.pageIndex,
      detail: `${label}: ${reason}`,
      item,
    });
    return [];
  }
  const crop = cropOf(source);
  const image: DisplayImagePrimitive = {
    kind: "image",
    image: ref,
    rect,
    ...(crop === undefined ? {} : { crop }),
    opacity: opacityOf(source),
    ...(source.brightness == null ? {} : { brightness: source.brightness }),
    ...(source.contrast == null ? {} : { contrast: source.contrast }),
  };
  return [image];
};

/**
 * The primitives one picture draws: the bitmap or the drawn preview (rotated,
 * flipped and/or washed as the source asks) followed by its border. Empty when the
 * bytes are unusable, with the reason already reported.
 */
export const paintImage = ({
  source,
  rect,
  context,
  label,
  item,
}: PaintImageOptions): readonly DisplayPrimitive[] => {
  const primitives: DisplayPrimitive[] = [];
  // A drawing with a descriptor has no bytes and needs none: its shapes are
  // rectangles, which both backends draw. Opacity rides on the bitmap's own
  // primitive but has to wrap the drawn shapes, because a rect carries none.
  const drawn =
    source.preview === undefined
      ? paintBitmap({ source, rect, context, label, item })
      : withOpacity(paintPreview(source.preview, rect), opacityOf(source));

  if (drawn.length > 0) {
    const degrees = parseRotationDegrees(source.transform);
    const flipH = hasHorizontalFlip(source.transform);
    const flipV = hasVerticalFlip(source.transform);
    if (degrees === 0 && !flipH && !flipV) {
      primitives.push(...drawn);
    } else {
      // Word turns a picture about its geometric centre, and so does the CSS
      // the painter emits (`transform-origin: center center`).
      primitives.push({
        kind: "rotateGroup",
        degrees,
        originXPx: rect.xPx + rect.widthPx / 2,
        originYPx: rect.yPx + rect.heightPx / 2,
        ...(flipH ? { scaleX: -1 } : {}),
        ...(flipV ? { scaleY: -1 } : {}),
        children: drawn,
        regions: [],
      });
    }
  }

  if (source.borderWidth != null && source.borderWidth > 0) {
    const { stroke, unresolvedColor } = resolveBorderStroke({
      width: source.borderWidth,
      style: source.borderStyle ?? "solid",
      color: source.borderColor ?? "#000000",
    });
    if (unresolvedColor !== undefined) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `${label} border colour ${unresolvedColor}`,
        item,
      });
    }
    if (stroke) {
      // `applyImageBorder` sets `box-sizing: border-box`, so the border paints
      // inside the authored box: the stroke's centre line is inset by half its
      // thickness.
      const inset = stroke.thicknessPx / 2;
      primitives.push({
        kind: "rect",
        rect: {
          xPx: rect.xPx + inset,
          yPx: rect.yPx + inset,
          widthPx: Math.max(0, rect.widthPx - stroke.thicknessPx),
          heightPx: Math.max(0, rect.heightPx - stroke.thicknessPx),
        },
        stroke,
      });
    }
  }

  return primitives;
};

/** An anchored or block image fragment placed by the layout engine. */
export const paintImageFragment = (
  fragment: ImageFragment,
  block: ImageBlock,
  context: BuildContext,
): readonly DisplayPrimitive[] =>
  paintImage({
    source: block,
    rect: {
      xPx: fragment.x,
      yPx: fragment.y,
      widthPx: fragment.width,
      heightPx: fragment.height,
    },
    context,
    label: `image block ${String(fragment.blockId)}`,
    item: unsupportedItem(context, fragment.blockId),
  });
