/**
 * Property: a bitmap reads back as the pixels it was written from, in every
 * depth the format stores without compression and in either row order.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { decodeBmp } from "./bmp";

type Grid = {
  readonly bitCount: 1 | 4 | 8 | 16 | 24 | 32;
  readonly width: number;
  readonly height: number;
  readonly topDown: boolean;
  /** One value per pixel: a palette index, or the pixel as it is stored. */
  readonly pixels: readonly number[];
};

const paletteColor = (index: number): [number, number, number] => [
  (index * 7) & 0xff,
  (index * 13) & 0xff,
  (index * 29) & 0xff,
];

const writeBmp = ({ bitCount, width, height, topDown, pixels }: Grid) => {
  const rowBytes = Math.ceil((width * bitCount) / 32) * 4;
  const paletteSize = bitCount > 8 ? 0 : 1 << bitCount;
  const pixelOffset = 54 + paletteSize * 4;
  const bytes = new Uint8Array(pixelOffset + rowBytes * height);
  const view = new DataView(bytes.buffer);
  bytes.set([0x42, 0x4d]);
  view.setUint32(10, pixelOffset, true);
  view.setUint32(14, 40, true);
  view.setInt32(18, width, true);
  view.setInt32(22, topDown ? -height : height, true);
  view.setUint16(26, 1, true);
  view.setUint16(28, bitCount, true);
  for (let index = 0; index < paletteSize; index += 1) {
    bytes.set(paletteColor(index).toReversed(), 54 + index * 4);
  }
  for (const [index, value] of pixels.entries()) {
    const y = Math.floor(index / width);
    const x = index % width;
    const start = pixelOffset + (topDown ? y : height - 1 - y) * rowBytes;
    if (bitCount <= 8) {
      const bit = x * bitCount;
      const at = start + (bit >> 3);
      bytes[at] = (bytes[at] ?? 0) | (value << (8 - bitCount - (bit & 7)));
    } else {
      for (let part = 0; part < bitCount / 8; part += 1) {
        bytes[start + (x * bitCount) / 8 + part] =
          (value >>> (part * 8)) & 0xff;
      }
    }
  }
  return bytes;
};

const expectedColor = (
  bitCount: Grid["bitCount"],
  value: number,
): [number, number, number] => {
  if (bitCount <= 8) {
    return paletteColor(value);
  }
  if (bitCount === 16) {
    const channel = (shift: number) =>
      Math.round((((value >> shift) & 31) * 255) / 31);
    return [channel(10), channel(5), channel(0)];
  }
  return [(value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff];
};

const gridArbitrary: fc.Arbitrary<Grid> = fc
  .record({
    bitCount: fc.constantFrom(1, 4, 8, 16, 24, 32),
    width: fc.integer({ min: 1, max: 19 }),
    height: fc.integer({ min: 1, max: 5 }),
    topDown: fc.boolean(),
  })
  .chain((shape) =>
    fc
      .array(fc.integer({ min: 0, max: 2 ** shape.bitCount - 1 }), {
        minLength: shape.width * shape.height,
        maxLength: shape.width * shape.height,
      })
      .map((pixels) => {
        const { bitCount, width, height, topDown } = shape;
        return { bitCount, width, height, topDown, pixels };
      }),
  );

const limitsOf = (pixels: number) => ({
  budget: { remainingPixels: pixels },
  maxPixels: pixels,
});

describe("decodeBmp", () => {
  test(
    "gives back every pixel of every depth and row order",
    async () => {
      await assertProperty(
        fc.property(gridArbitrary, (grid) => {
          const decoded = decodeBmp(writeBmp(grid), limitsOf(1000));
          if (decoded.isErr()) {
            throw decoded.error;
          }
          expect([decoded.value.widthPx, decoded.value.heightPx]).toEqual([
            grid.width,
            grid.height,
          ]);
          expect([...decoded.value.rgb]).toEqual(
            grid.pixels.flatMap((value) => expectedColor(grid.bitCount, value)),
          );
        }),
        { id: "BMP pixels survive decoding", numRuns: 300 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test(
    "refuses a file cut short anywhere, without throwing",
    async () => {
      await assertProperty(
        fc.property(
          gridArbitrary,
          fc.integer({ min: 1, max: 400 }),
          (grid, cut) => {
            const bytes = writeBmp(grid);
            const kept = bytes.subarray(0, Math.max(0, bytes.length - cut));
            expect(decodeBmp(kept, limitsOf(1000)).isErr()).toBe(true);
          },
        ),
        { id: "BMP cut short is refused", numRuns: 200 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test("refuses more pixels than it may spend", () => {
    const bytes = writeBmp({
      bitCount: 24,
      width: 4,
      height: 3,
      topDown: false,
      pixels: Array.from({ length: 12 }, () => 0),
    });
    expect(decodeBmp(bytes, limitsOf(11)).isErr()).toBe(true);
    expect(decodeBmp(bytes, limitsOf(12)).isOk()).toBe(true);
  });

  test("spends a picture's pixels even when its last one fails", () => {
    const bytes = writeBmp({
      bitCount: 8,
      width: 4,
      height: 3,
      topDown: true,
      pixels: [...Array.from({ length: 11 }, () => 0), 1],
    });
    // A palette of one colour, which the last pixel names past.
    new DataView(bytes.buffer, bytes.byteOffset).setUint32(46, 1, true);
    const limits = limitsOf(1000);

    const decoded = decodeBmp(bytes, limits);

    expect(decoded.isErr() ? decoded.error.message : "").toContain("palette");
    expect(limits.budget.remainingPixels).toBe(1000 - 12);
  });

  test("spends nothing on a picture refused before decoding", () => {
    const limits = limitsOf(11);
    decodeBmp(
      writeBmp({
        bitCount: 24,
        width: 4,
        height: 3,
        topDown: false,
        pixels: Array.from({ length: 12 }, () => 0),
      }),
      limits,
    );

    expect(limits.budget.remainingPixels).toBe(11);
  });
});
