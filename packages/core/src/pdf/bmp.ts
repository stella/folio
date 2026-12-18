/**
 * Uncompressed Windows bitmaps as RGB samples. PDF has no filter for the
 * format, so its rows, padded, bottom-up and blue first, are rewritten.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";

const BmpErrorBase: TaggedErrorClass<"BmpError"> = TaggedError("BmpError");

export class BmpError extends BmpErrorBase<{ message: string }> {}

export type BmpPixels = {
  readonly widthPx: number;
  readonly heightPx: number;
  /** Eight bits each of red, green and blue, row by row from the top. */
  readonly rgb: Uint8Array;
};

const FILE_HEADER_BYTES = 14;
/** `BITMAPINFOHEADER`; the later headers extend it. */
const MIN_INFO_HEADER_BYTES = 40;
const PALETTE_ENTRY_BYTES = 4;
const COMPRESSION_NONE = 0;
const BIT_COUNTS: ReadonlySet<number> = new Set([1, 4, 8, 16, 24, 32]);
const CHANNELS = 3;
/** The largest value of a 16-bit pixel's five-bit channel. */
const FIVE_BIT_MAX = 31;

const fail = (message: string) => Result.err(new BmpError({ message }));

/** Pixels left to decode, spent before decoding starts. */
export type BmpPixelBudget = { remainingPixels: number };

export type DecodeBmpLimits = {
  readonly budget: BmpPixelBudget;
  /** The most one picture may have, whatever the budget holds. */
  readonly maxPixels: number;
};

/**
 * Decoded pixels as RGB. A picture that fits spends its pixels from the
 * budget before they are decoded, so one that fails late has still spent them.
 */
export const decodeBmp = (
  bytes: Uint8Array,
  { budget, maxPixels }: DecodeBmpLimits,
): Result<BmpPixels, BmpError> => {
  const pixelLimit = Math.min(budget.remainingPixels, maxPixels);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length < FILE_HEADER_BYTES + MIN_INFO_HEADER_BYTES) {
    return fail("BMP is shorter than its headers");
  }
  const pixelOffset = view.getUint32(10, true);
  const infoBytes = view.getUint32(FILE_HEADER_BYTES, true);
  const widthPx = view.getInt32(18, true);
  const storedHeight = view.getInt32(22, true);
  const heightPx = Math.abs(storedHeight);
  const bitCount = view.getUint16(28, true);
  const compression = view.getUint32(30, true);
  if (
    infoBytes < MIN_INFO_HEADER_BYTES ||
    compression !== COMPRESSION_NONE ||
    !BIT_COUNTS.has(bitCount)
  ) {
    return fail(
      `BMP with ${String(bitCount)} bits and compression ${String(compression)} is not supported`,
    );
  }
  if (widthPx <= 0 || heightPx === 0) {
    return fail("BMP has a zero dimension");
  }
  if (widthPx * heightPx > pixelLimit) {
    return fail(
      `BMP is ${String(widthPx)}x${String(heightPx)} pixels, above the ${String(pixelLimit)} pixels allowed`,
    );
  }
  // Every row fills whole 32-bit words.
  const rowBytes = Math.ceil((widthPx * bitCount) / 32) * 4;
  if (pixelOffset + rowBytes * heightPx > bytes.length) {
    return fail("BMP pixel data is truncated");
  }

  const paletteOffset = FILE_HEADER_BYTES + infoBytes;
  const paletteSize =
    bitCount > 8 ? 0 : view.getUint32(46, true) || 1 << bitCount;
  if (paletteOffset + paletteSize * PALETTE_ENTRY_BYTES > pixelOffset) {
    return fail("BMP palette runs into its pixels");
  }

  budget.remainingPixels -= widthPx * heightPx;
  const rgb = new Uint8Array(widthPx * heightPx * CHANNELS);
  let out = 0;
  for (let row = 0; row < heightPx; row += 1) {
    const stored = storedHeight < 0 ? row : heightPx - 1 - row;
    const start = pixelOffset + stored * rowBytes;
    for (let column = 0; column < widthPx; column += 1) {
      if (bitCount === 16) {
        const pixel = view.getUint16(start + column * 2, true);
        for (const shift of [10, 5, 0]) {
          rgb[out] = Math.round(
            (((pixel >> shift) & FIVE_BIT_MAX) * 255) / FIVE_BIT_MAX,
          );
          out += 1;
        }
        continue;
      }
      let blueAt = start + column * (bitCount / 8);
      if (bitCount <= 8) {
        const bit = column * bitCount;
        const packed = view.getUint8(start + (bit >>> 3));
        const index =
          (packed >> (8 - bitCount - (bit & 7))) & ((1 << bitCount) - 1);
        if (index >= paletteSize) {
          return fail("BMP pixel names a colour outside its palette");
        }
        blueAt = paletteOffset + index * PALETTE_ENTRY_BYTES;
      }
      rgb[out] = view.getUint8(blueAt + 2);
      rgb[out + 1] = view.getUint8(blueAt + 1);
      rgb[out + 2] = view.getUint8(blueAt);
      out += CHANNELS;
    }
  }
  return Result.ok({ widthPx, heightPx, rgb });
};
