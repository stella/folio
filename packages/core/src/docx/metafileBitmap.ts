/**
 * Draw an uncompressed device-independent bitmap (DIB) from an EMF or WMF
 * record as an SVG image.
 *
 * The pixels are wrapped in a BMP file, which browsers decode. Only the plain
 * copy of a whole bitmap is supported; a crop, a raster operation that combines
 * pixels, a mirrored destination or a compressed DIB fails closed.
 */

import { bytesToDataUrl } from "../utils/base64";
import { metafileNumberText, type MetafilePoint } from "./metafileSvgShared";

const BITMAP_FILE_HEADER_BYTES = 14;
const BITMAP_INFO_HEADER_BYTES = 40;
const BITMAP_FILE_SIGNATURE = 0x4d42;
const BI_RGB = 0;
const DIB_RGB_COLORS = 0;
const SOURCE_COPY = 0x00cc_0020;
const MAX_BITMAP_DIMENSION = 16_384;

/** Bitmap bytes drawn for one metafile, before base64 encoding. */
export const MAX_METAFILE_BITMAP_BYTES = 4 * 1024 * 1024;

type MetafileRectangle = {
  x: number;
  y: number;
  width: number;
  height: number;
};

type RenderMetafileBitmapOptions = {
  /** Bitmap header and colour table. */
  info: Uint8Array;
  /** Pixel rows; trailing record padding is allowed. */
  pixels: Uint8Array;
  colorUsage: number;
  rasterOperation: number;
  source: MetafileRectangle;
  /** Mapped corners of the destination. */
  topLeft: MetafilePoint;
  bottomRight: MetafilePoint;
  maxBytes: number;
};

type RenderedMetafileBitmap = { element: string; byteLength: number };

/** Byte length of the bitmap header plus colour table, or `undefined`. */
export const metafileBitmapInfoBytes = (
  record: Uint8Array,
): number | undefined => {
  if (record.byteLength < BITMAP_INFO_HEADER_BYTES) {
    return undefined;
  }
  const view = new DataView(
    record.buffer,
    record.byteOffset,
    record.byteLength,
  );
  if (view.getUint32(0, true) !== BITMAP_INFO_HEADER_BYTES) {
    return undefined;
  }
  const bitCount = view.getUint16(14, true);
  const usedColors = view.getUint32(32, true);
  switch (bitCount) {
    case 1:
    case 4:
    case 8: {
      const maxColors = 2 ** bitCount;
      if (usedColors > maxColors) {
        return undefined;
      }
      return BITMAP_INFO_HEADER_BYTES + (usedColors || maxColors) * 4;
    }
    case 24:
    case 32:
      // A colour table here is only a palette hint; no writer needs it.
      return usedColors === 0 ? BITMAP_INFO_HEADER_BYTES : undefined;
    default:
      return undefined;
  }
};

export const renderMetafileBitmap = ({
  info,
  pixels,
  colorUsage,
  rasterOperation,
  source,
  topLeft,
  bottomRight,
  maxBytes,
}: RenderMetafileBitmapOptions): RenderedMetafileBitmap | null => {
  const infoBytes = metafileBitmapInfoBytes(info);
  if (
    infoBytes === undefined ||
    info.byteLength < infoBytes ||
    colorUsage !== DIB_RGB_COLORS ||
    rasterOperation !== SOURCE_COPY
  ) {
    return null;
  }
  const view = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const width = view.getInt32(4, true);
  // A negative height marks rows stored from the top down.
  const height = Math.abs(view.getInt32(8, true));
  const bitCount = view.getUint16(14, true);
  if (
    view.getUint16(12, true) !== 1 ||
    view.getUint32(16, true) !== BI_RGB ||
    width <= 0 ||
    height === 0 ||
    width > MAX_BITMAP_DIMENSION ||
    height > MAX_BITMAP_DIMENSION
  ) {
    return null;
  }
  if (
    source.x !== 0 ||
    source.y !== 0 ||
    source.width !== width ||
    source.height !== height
  ) {
    return null;
  }
  const pixelBytes = Math.ceil((width * bitCount) / 32) * 4 * height;
  const pixelOffset = BITMAP_FILE_HEADER_BYTES + infoBytes;
  const byteLength = pixelOffset + pixelBytes;
  if (pixels.byteLength < pixelBytes || byteLength > maxBytes) {
    return null;
  }
  const targetWidth = bottomRight.x - topLeft.x;
  const targetHeight = bottomRight.y - topLeft.y;
  if (targetWidth <= 0 || targetHeight <= 0) {
    return null;
  }

  const file = new Uint8Array(byteLength);
  const fileView = new DataView(file.buffer);
  fileView.setUint16(0, BITMAP_FILE_SIGNATURE, true);
  fileView.setUint32(2, byteLength, true);
  fileView.setUint32(10, pixelOffset, true);
  file.set(info.subarray(0, infoBytes), BITMAP_FILE_HEADER_BYTES);
  // Optional for an uncompressed bitmap, so writers leave it zero or stale.
  fileView.setUint32(BITMAP_FILE_HEADER_BYTES + 20, pixelBytes, true);
  file.set(pixels.subarray(0, pixelBytes), pixelOffset);
  return {
    element: `<image x="${metafileNumberText(topLeft.x)}" y="${metafileNumberText(topLeft.y)}" width="${metafileNumberText(targetWidth)}" height="${metafileNumberText(targetHeight)}" preserveAspectRatio="none" href="${bytesToDataUrl(file, "image/bmp")}"/>`,
    byteLength,
  };
};
