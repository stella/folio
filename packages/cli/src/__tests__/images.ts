/** Synthetic PNG and JPEG files for image tests. */

import { deflateSync } from "node:zlib";

const CRC_TABLE = Array.from({ length: 256 }, (_, index) => {
  let value = index;
  for (let bit = 0; bit < 8; bit += 1)
    value = value & 1 ? 0xed_b8_83_20 ^ (value >>> 1) : value >>> 1;
  return value >>> 0;
});

const crc32 = (bytes: Uint8Array): number => {
  let crc = 0xff_ff_ff_ff;
  for (const byte of bytes)
    crc = (CRC_TABLE[(crc ^ byte) & 0xff] ?? 0) ^ (crc >>> 8);
  return (crc ^ 0xff_ff_ff_ff) >>> 0;
};

const u32 = (value: number): number[] => [
  (value >>> 24) & 0xff,
  (value >>> 16) & 0xff,
  (value >>> 8) & 0xff,
  value & 0xff,
];

const chunk = (type: string, data: Uint8Array): number[] => {
  const typed = new Uint8Array([
    ...[...type].map((char) => char.charCodeAt(0)),
    ...data,
  ]);
  return [...u32(data.length), ...typed, ...u32(crc32(typed))];
};

type PngOptions = {
  width: number;
  height: number;
  /** Dots per inch written as a pHYs chunk; none when absent. */
  dpi?: number;
};

/** A valid grey PNG of the given size. */
export const makePng = ({ width, height, dpi }: PngOptions): Uint8Array => {
  const header = new Uint8Array([...u32(width), ...u32(height), 8, 0, 0, 0, 0]);
  // One filter byte and `width` grey samples per row.
  const rows = new Uint8Array((width + 1) * height).fill(0x80);
  for (let row = 0; row < height; row += 1) rows[row * (width + 1)] = 0;
  const physical =
    dpi === undefined
      ? []
      : chunk(
          "pHYs",
          new Uint8Array([
            ...u32(Math.round(dpi / 0.0254)),
            ...u32(Math.round(dpi / 0.0254)),
            1,
          ]),
        );
  return new Uint8Array([
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    ...chunk("IHDR", header),
    ...physical,
    ...chunk("IDAT", deflateSync(rows)),
    ...chunk("IEND", new Uint8Array()),
  ]);
};

/** The header segments of a JPEG (JFIF density and a baseline frame); enough to size it. */
export const makeJpegHeader = ({
  width,
  height,
  dpi,
}: Required<PngOptions>): Uint8Array =>
  new Uint8Array([
    0xff,
    0xd8,
    // APP0 JFIF, density in dots per inch.
    0xff,
    0xe0,
    0x00,
    0x10,
    0x4a,
    0x46,
    0x49,
    0x46,
    0x00,
    0x01,
    0x01,
    0x01,
    dpi >> 8,
    dpi & 0xff,
    dpi >> 8,
    dpi & 0xff,
    0x00,
    0x00,
    // SOF0: precision, height, width, one component.
    0xff,
    0xc0,
    0x00,
    0x0b,
    0x08,
    height >> 8,
    height & 0xff,
    width >> 8,
    width & 0xff,
    0x01,
    0x01,
    0x11,
    0x00,
    0xff,
    0xd9,
  ]);
