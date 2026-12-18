import { describe, expect, test } from "bun:test";

import { decodeImage, MAX_PDF_PNG_PIXELS } from "./images";
import { convertTiffToPng } from "./tiff";

type TiffTagSpec = {
  readonly tag: number;
  readonly type: number;
  readonly values: readonly number[];
  readonly countOverride?: number;
  readonly offsetOverride?: number;
};

type BuildSyntheticTiffOptions = {
  readonly littleEndian?: boolean;
  readonly version?: number;
  readonly width: number;
  readonly height: number;
  readonly channels: 3 | 4;
  readonly rowsPerStrip?: number;
  readonly stripOffsetType?: 3 | 4;
  readonly stripByteCountType?: 3 | 4;
  readonly pixels?: Uint8Array;
  readonly stripPaddingBytes?: number;
  readonly extraSamples?: readonly number[] | null;
  readonly nextIfdOffset?: number;
  readonly extraTags?: readonly TiffTagSpec[];
  readonly omitTags?: ReadonlySet<number>;
  readonly overrideTags?: ReadonlyMap<number, TiffTagSpec>;
};

const TYPE_SHORT = 3;
const TYPE_LONG = 4;

const typeSize = (type: number): number => (type === TYPE_SHORT ? 2 : 4);

/**
 * Independent synthetic classic-TIFF builder for tests. Supports both byte
 * orders, SHORT/LONG strip arrays, multi-strip layouts, and deliberate tag
 * mutations to exercise every rejection path.
 */
const buildSyntheticTiff = ({
  littleEndian = true,
  version = 42,
  width,
  height,
  channels,
  rowsPerStrip = height,
  stripOffsetType = TYPE_LONG,
  stripByteCountType = TYPE_LONG,
  pixels,
  stripPaddingBytes = 0,
  extraSamples = channels === 4 ? [2] : null,
  nextIfdOffset = 0,
  extraTags = [],
  omitTags = new Set<number>(),
  overrideTags = new Map<number, TiffTagSpec>(),
}: BuildSyntheticTiffOptions): Uint8Array => {
  const rowBytes = width * channels;
  const effectiveRowsPerStrip = Math.max(1, Math.min(rowsPerStrip, height));
  const stripCount = Math.ceil(height / effectiveRowsPerStrip);
  const pixelBytes =
    pixels ??
    Uint8Array.from(
      { length: width * height * channels },
      (_, index) => (index * 37 + 13) & 0xff,
    );

  const strips: Uint8Array[] = [];
  let rowCursor = 0;
  for (let stripIndex = 0; stripIndex < stripCount; stripIndex += 1) {
    const rowsInStrip = Math.min(effectiveRowsPerStrip, height - rowCursor);
    const slice = pixelBytes.subarray(
      rowCursor * rowBytes,
      (rowCursor + rowsInStrip) * rowBytes,
    );
    if (stripPaddingBytes > 0 && stripIndex === stripCount - 1) {
      const padded = new Uint8Array(slice.length + stripPaddingBytes);
      padded.set(slice);
      strips.push(padded);
    } else {
      strips.push(slice);
    }
    rowCursor += rowsInStrip;
  }

  const baseTags: TiffTagSpec[] = [
    { tag: 256, type: TYPE_LONG, values: [width] },
    { tag: 257, type: TYPE_LONG, values: [height] },
    {
      tag: 258,
      type: TYPE_SHORT,
      values: Array.from({ length: channels }, () => 8),
    },
    { tag: 259, type: TYPE_SHORT, values: [1] },
    { tag: 262, type: TYPE_SHORT, values: [2] },
    // Placeholder strip offsets; filled once layout offsets are known.
    {
      tag: 273,
      type: stripOffsetType,
      values: strips.map(() => 0),
    },
    { tag: 274, type: TYPE_SHORT, values: [1] },
    { tag: 277, type: TYPE_SHORT, values: [channels] },
    { tag: 278, type: TYPE_LONG, values: [rowsPerStrip] },
    {
      tag: 279,
      type: stripByteCountType,
      values: strips.map((strip) => strip.length),
    },
    { tag: 284, type: TYPE_SHORT, values: [1] },
    ...(extraSamples === null
      ? []
      : [{ tag: 338, type: TYPE_SHORT, values: extraSamples }]),
  ];

  const tags: TiffTagSpec[] = [];
  for (const spec of baseTags) {
    if (omitTags.has(spec.tag)) {
      continue;
    }
    tags.push(overrideTags.get(spec.tag) ?? spec);
  }
  for (const extra of extraTags) {
    tags.push(extra);
  }
  tags.sort((left, right) => left.tag - right.tag);

  const ifdOffset = 8;
  const ifdSize = 2 + tags.length * 12 + 4;
  let dataCursor = ifdOffset + ifdSize;

  const outOfLineOffsets = new Map<TiffTagSpec, number>();
  for (const spec of tags) {
    const count = spec.countOverride ?? spec.values.length;
    const byteLength = count * typeSize(spec.type);
    if (byteLength > 4 && spec.offsetOverride === undefined) {
      outOfLineOffsets.set(spec, dataCursor);
      dataCursor += spec.values.length * typeSize(spec.type);
    }
  }

  const stripOffsets: number[] = [];
  for (const strip of strips) {
    stripOffsets.push(dataCursor);
    dataCursor += strip.length;
  }

  const out = new Uint8Array(dataCursor);
  const view = new DataView(out.buffer);
  out[0] = littleEndian ? 0x49 : 0x4d;
  out[1] = littleEndian ? 0x49 : 0x4d;
  view.setUint16(2, version, littleEndian);
  view.setUint32(4, ifdOffset, littleEndian);
  view.setUint16(ifdOffset, tags.length, littleEndian);

  const writeValues = (
    offset: number,
    type: number,
    values: readonly number[],
  ): void => {
    const size = typeSize(type);
    for (const [index, value] of values.entries()) {
      if (size === 2) {
        view.setUint16(offset + index * 2, value, littleEndian);
      } else {
        view.setUint32(offset + index * 4, value, littleEndian);
      }
    }
  };

  for (const [index, spec] of tags.entries()) {
    const entryPos = ifdOffset + 2 + index * 12;
    const values =
      spec.tag === 273 && !overrideTags.has(273) ? stripOffsets : spec.values;
    const count = spec.countOverride ?? values.length;
    const byteLength = count * typeSize(spec.type);

    view.setUint16(entryPos, spec.tag, littleEndian);
    view.setUint16(entryPos + 2, spec.type, littleEndian);
    view.setUint32(entryPos + 4, count, littleEndian);

    if (byteLength <= 4) {
      writeValues(entryPos + 8, spec.type, values);
    } else {
      const valueOffset =
        spec.offsetOverride ?? outOfLineOffsets.get(spec) ?? 0;
      view.setUint32(entryPos + 8, valueOffset, littleEndian);
      if (spec.offsetOverride === undefined) {
        writeValues(valueOffset, spec.type, values);
      }
    }
  }

  view.setUint32(ifdOffset + 2 + tags.length * 12, nextIfdOffset, littleEndian);

  for (const [index, strip] of strips.entries()) {
    const stripOffset = stripOffsets[index];
    if (stripOffset !== undefined) {
      out.set(strip, stripOffset);
    }
  }

  return out;
};

const defaultLimits = () => ({
  budget: { remainingPixels: 1_000_000 },
  maxPixels: MAX_PDF_PNG_PIXELS,
});

describe("uncompressed classic TIFF RGB/RGBA decoding", () => {
  test.each([
    {
      name: "little-endian single-strip LONG",
      littleEndian: true,
      rowsPerStrip: 3,
      offsetType: TYPE_LONG as const,
    },
    {
      name: "big-endian single-strip SHORT",
      littleEndian: false,
      rowsPerStrip: 3,
      offsetType: TYPE_SHORT as const,
    },
    {
      name: "little-endian multi-strip SHORT",
      littleEndian: true,
      rowsPerStrip: 1,
      offsetType: TYPE_SHORT as const,
    },
    {
      name: "big-endian multi-strip LONG",
      littleEndian: false,
      rowsPerStrip: 2,
      offsetType: TYPE_LONG as const,
    },
  ])(
    "decodes RGB ($name) and round-trips through PDF PNG decoding",
    ({ littleEndian, rowsPerStrip, offsetType }) => {
      const width = 4;
      const height = 3;
      const pixels = Uint8Array.from(
        { length: width * height * 3 },
        (_, index) => (index * 23 + 7) & 0xff,
      );
      const tiff = buildSyntheticTiff({
        littleEndian,
        width,
        height,
        channels: 3,
        rowsPerStrip,
        stripOffsetType: offsetType,
        stripByteCountType: offsetType,
        pixels,
      });

      const converted = convertTiffToPng(tiff, defaultLimits());
      expect(converted.isOk()).toBe(true);
      if (converted.isErr()) {
        return;
      }
      const pdfImage = decodeImage({
        format: "png",
        bytes: converted.value.bytes,
        pixelWidth: converted.value.pixelWidth,
        pixelHeight: converted.value.pixelHeight,
      });
      expect(pdfImage.isOk()).toBe(true);
      if (pdfImage.isErr()) {
        return;
      }
      expect(pdfImage.value.widthPx).toBe(width);
      expect(pdfImage.value.heightPx).toBe(height);
      expect(pdfImage.value.alpha).toBeUndefined();
      expect([...pdfImage.value.data]).toEqual([...pixels]);
    },
  );

  test.each([true, false])(
    "decodes straight-alpha RGBA (littleEndian=%s) into RGB + soft mask",
    (littleEndian) => {
      const width = 3;
      const height = 2;
      const pixels = Uint8Array.from([
        255, 0, 0, 255, 0, 255, 0, 128, 0, 0, 255, 0, 10, 20, 30, 64, 40, 50,
        60, 192, 70, 80, 90, 255,
      ]);
      const tiff = buildSyntheticTiff({
        littleEndian,
        width,
        height,
        channels: 4,
        rowsPerStrip: 1,
        extraSamples: [2],
        pixels,
      });

      const converted = convertTiffToPng(tiff, defaultLimits());
      expect(converted.isOk()).toBe(true);
      if (converted.isErr()) {
        return;
      }

      const pdfImage = decodeImage({
        format: "png",
        bytes: converted.value.bytes,
        pixelWidth: converted.value.pixelWidth,
        pixelHeight: converted.value.pixelHeight,
      });
      expect(pdfImage.isOk()).toBe(true);
      if (pdfImage.isErr()) {
        return;
      }
      expect([...pdfImage.value.data]).toEqual([
        255, 0, 0, 0, 255, 0, 0, 0, 255, 10, 20, 30, 40, 50, 60, 70, 80, 90,
      ]);
      expect([...(pdfImage.value.alpha?.data ?? [])]).toEqual([
        255, 128, 0, 64, 192, 255,
      ]);
    },
  );

  test("accepts omitted optional tags, valid SubfileType/SampleFormat, and padded final strip", () => {
    const pixels = Uint8Array.from([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    const tiff = buildSyntheticTiff({
      width: 2,
      height: 2,
      channels: 3,
      stripPaddingBytes: 6,
      omitTags: new Set([259, 274, 278, 284]),
      extraTags: [
        { tag: 254, type: TYPE_LONG, values: [0] },
        { tag: 255, type: TYPE_SHORT, values: [1] },
        { tag: 266, type: TYPE_SHORT, values: [1] },
        { tag: 317, type: TYPE_SHORT, values: [1] },
        { tag: 339, type: TYPE_SHORT, values: [1, 1, 1] },
      ],
      pixels,
    });

    const decoded = convertTiffToPng(tiff, defaultLimits());
    expect(decoded.isOk()).toBe(true);
    if (decoded.isOk()) {
      const image = decodeImage({ format: "png", ...decoded.value });
      if (image.isErr()) throw image.error;
      expect([...image.value.data]).toEqual([...pixels]);
    }
  });

  test("produces deterministic PNG bytes across repeated conversions", () => {
    const tiff = buildSyntheticTiff({ width: 3, height: 3, channels: 4 });
    const first = convertTiffToPng(tiff, defaultLimits());
    const second = convertTiffToPng(tiff, defaultLimits());
    expect(first.isOk() && second.isOk()).toBe(true);
    if (first.isOk() && second.isOk()) {
      expect(
        Buffer.from(first.value.bytes).equals(Buffer.from(second.value.bytes)),
      ).toBe(true);
    }
  });
});

describe("pixel budget and per-image limit enforcement", () => {
  test("rejects an image above maxPixels before allocating or spending budget", () => {
    // Declared 10_000 x 10_000 (100 MP) in tiny header-only bytes: must fail
    // on the pixel limit without allocating a 300 MB buffer.
    const tiff = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [256, { tag: 256, type: TYPE_LONG, values: [10_000] }],
        [257, { tag: 257, type: TYPE_LONG, values: [10_000] }],
      ]),
    });
    const budget = { remainingPixels: 256_000_000 };
    const result = convertTiffToPng(tiff, {
      budget,
      maxPixels: MAX_PDF_PNG_PIXELS,
    });
    expect(result.isErr()).toBe(true);
    if (result.isErr()) {
      expect(result.error.message).toContain("pixels allowed");
    }
    expect(budget.remainingPixels).toBe(256_000_000);
  });

  test("enforces a shared budget across multiple TIFFs and preserves remaining budget on failure", () => {
    const tiff = buildSyntheticTiff({ width: 3, height: 2, channels: 3 });
    const budget = { remainingPixels: 10 };

    const first = convertTiffToPng(tiff, { budget, maxPixels: 100 });
    expect(first.isOk()).toBe(true);
    expect(budget.remainingPixels).toBe(4);

    const second = convertTiffToPng(tiff, { budget, maxPixels: 100 });
    expect(second.isErr()).toBe(true);
    if (second.isErr()) {
      expect(second.error.message).toContain("above the 4 pixels allowed");
    }
    expect(budget.remainingPixels).toBe(4);
  });
});

describe("strict rejections for unsupported or malformed TIFFs", () => {
  test("rejects short header, bad byte order, BigTIFF, and invalid version", () => {
    expect(
      convertTiffToPng(
        new Uint8Array([0x49, 0x49, 42, 0]),
        defaultLimits(),
      ).isErr(),
    ).toBe(true);
    expect(
      convertTiffToPng(
        new Uint8Array([0x49, 0x4d, 42, 0, 8, 0, 0, 0]),
        defaultLimits(),
      ).isErr(),
    ).toBe(true);
    for (const littleEndian of [true, false]) {
      const bigTiff = buildSyntheticTiff({
        littleEndian,
        version: 43,
        width: 1,
        height: 1,
        channels: 3,
      });
      const result = convertTiffToPng(bigTiff, defaultLimits());
      expect(result.isErr()).toBe(true);
      if (result.isErr()) {
        expect(result.error.message).toContain("BigTIFF");
      }
    }
    const badVersion = buildSyntheticTiff({
      version: 99,
      width: 1,
      height: 1,
      channels: 3,
    });
    expect(convertTiffToPng(badVersion, defaultLimits()).isErr()).toBe(true);
  });

  test("rejects multiple IFDs and SubIFDs", () => {
    const multiIfd = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      nextIfdOffset: 8,
    });
    const multiResult = convertTiffToPng(multiIfd, defaultLimits());
    expect(multiResult.isErr()).toBe(true);
    if (multiResult.isErr()) {
      expect(multiResult.error.message).toContain("multi-image");
    }

    const subIfd = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 330, type: TYPE_LONG, values: [8] }],
    });
    const subResult = convertTiffToPng(subIfd, defaultLimits());
    expect(subResult.isErr()).toBe(true);
    if (subResult.isErr()) {
      expect(subResult.error.message).toContain("SubIFD");
    }
  });

  test("rejects duplicate tags", () => {
    const duplicate = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 259, type: TYPE_SHORT, values: [1] }],
    });
    const result = convertTiffToPng(duplicate, defaultLimits());
    expect(result.isErr()).toBe(true);
    if (result.isErr()) {
      expect(result.error.message).toContain("duplicate TIFF tag 259");
    }
  });

  test("rejects excessive IFD entry count", () => {
    const bytes = new Uint8Array(16);
    const view = new DataView(bytes.buffer);
    bytes[0] = 0x49;
    bytes[1] = 0x49;
    view.setUint16(2, 42, true);
    view.setUint32(4, 8, true);
    view.setUint16(8, 600, true);
    const result = convertTiffToPng(bytes, defaultLimits());
    expect(result.isErr()).toBe(true);
    if (result.isErr()) {
      expect(result.error.message).toContain("above the");
    }
  });

  test.each([
    { name: "LZW compression", tag: 259, value: 5 },
    { name: "Deflate compression", tag: 259, value: 8 },
    { name: "PackBits compression", tag: 259, value: 32_773 },
    { name: "grayscale photometric", tag: 262, value: 1 },
    { name: "palette photometric", tag: 262, value: 3 },
    { name: "CMYK photometric", tag: 262, value: 5 },
    { name: "rotated orientation 6", tag: 274, value: 6 },
    { name: "flipped orientation 3", tag: 274, value: 3 },
    { name: "planar configuration 2", tag: 284, value: 2 },
  ])("rejects $name", ({ tag, value }) => {
    const tiff = buildSyntheticTiff({
      width: 2,
      height: 2,
      channels: 3,
      overrideTags: new Map([
        [tag, { tag, type: TYPE_SHORT, values: [value] }],
      ]),
    });
    expect(convertTiffToPng(tiff, defaultLimits()).isErr()).toBe(true);
  });

  test("rejects predictor, fill order, non-8-bit depth, non-unsigned sample format, and tiled tags", () => {
    const predictor = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 317, type: TYPE_SHORT, values: [2] }],
    });
    expect(convertTiffToPng(predictor, defaultLimits()).isErr()).toBe(true);

    const fillOrder = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 266, type: TYPE_SHORT, values: [2] }],
    });
    expect(convertTiffToPng(fillOrder, defaultLimits()).isErr()).toBe(true);

    const sixteenBit = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [258, { tag: 258, type: TYPE_SHORT, values: [16, 16, 16] }],
      ]),
    });
    expect(convertTiffToPng(sixteenBit, defaultLimits()).isErr()).toBe(true);

    const floatSample = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 339, type: TYPE_SHORT, values: [3, 3, 3] }],
    });
    expect(convertTiffToPng(floatSample, defaultLimits()).isErr()).toBe(true);

    const tiled = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 322, type: TYPE_SHORT, values: [16] }],
    });
    expect(convertTiffToPng(tiled, defaultLimits()).isErr()).toBe(true);
  });

  test("rejects ambiguous or premultiplied alpha and unexpected ExtraSamples on RGB", () => {
    const missingExtra = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 4,
      extraSamples: null,
    });
    const missingResult = convertTiffToPng(missingExtra, defaultLimits());
    expect(missingResult.isErr()).toBe(true);
    if (missingResult.isErr()) {
      expect(missingResult.error.message).toContain("ambiguous alpha");
    }

    for (const extraValue of [0, 1, 3]) {
      const badAlpha = buildSyntheticTiff({
        width: 1,
        height: 1,
        channels: 4,
        extraSamples: [extraValue],
      });
      expect(convertTiffToPng(badAlpha, defaultLimits()).isErr()).toBe(true);
    }

    const rgbWithExtra = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraSamples: [2],
    });
    expect(convertTiffToPng(rgbWithExtra, defaultLimits()).isErr()).toBe(true);
  });

  test("rejects truncated strip rows, bad strip offsets/counts, zero RowsPerStrip, and excessive strip count", () => {
    const truncatedRows = buildSyntheticTiff({
      width: 2,
      height: 2,
      channels: 3,
      overrideTags: new Map([
        [279, { tag: 279, type: TYPE_LONG, values: [11] }],
      ]),
    });
    expect(convertTiffToPng(truncatedRows, defaultLimits()).isErr()).toBe(true);

    const headerOverlap = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [273, { tag: 273, type: TYPE_LONG, values: [4] }],
      ]),
    });
    expect(convertTiffToPng(headerOverlap, defaultLimits()).isErr()).toBe(true);

    const pastEof = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [273, { tag: 273, type: TYPE_LONG, values: [9999] }],
      ]),
    });
    expect(convertTiffToPng(pastEof, defaultLimits()).isErr()).toBe(true);

    const countMismatch = buildSyntheticTiff({
      width: 2,
      height: 2,
      channels: 3,
      rowsPerStrip: 1,
      overrideTags: new Map([
        [279, { tag: 279, type: TYPE_LONG, values: [6] }],
      ]),
    });
    expect(convertTiffToPng(countMismatch, defaultLimits()).isErr()).toBe(true);

    const zeroRowsPerStrip = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [278, { tag: 278, type: TYPE_LONG, values: [0] }],
      ]),
    });
    expect(convertTiffToPng(zeroRowsPerStrip, defaultLimits()).isErr()).toBe(
      true,
    );

    const excessiveStrips = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [257, { tag: 257, type: TYPE_LONG, values: [70_000] }],
        [278, { tag: 278, type: TYPE_LONG, values: [1] }],
      ]),
    });
    const excessiveResult = convertTiffToPng(excessiveStrips, defaultLimits());
    expect(excessiveResult.isErr()).toBe(true);
    if (excessiveResult.isErr()) {
      expect(excessiveResult.error.message).toContain("strips");
    }

    const badOutOfLineTagOffset = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      overrideTags: new Map([
        [
          258,
          {
            tag: 258,
            type: TYPE_SHORT,
            values: [8, 8, 8],
            offsetOverride: 9999,
          },
        ],
      ]),
    });
    expect(
      convertTiffToPng(badOutOfLineTagOffset, defaultLimits()).isErr(),
    ).toBe(true);
  });

  test("rejects overlapping pixel strips before spending the budget", () => {
    const tiff = buildSyntheticTiff({
      width: 2,
      height: 2,
      channels: 3,
      rowsPerStrip: 1,
    });
    const view = new DataView(tiff.buffer);
    const count = view.getUint16(8, true);
    for (let i = 0; i < count; i++) {
      const tag = 10 + i * 12;
      if (view.getUint16(tag, true) !== 273) continue;
      const offsets = view.getUint32(tag + 8, true);
      view.setUint32(offsets + 4, view.getUint32(offsets, true), true);
    }
    const limits = defaultLimits();
    const before = limits.budget.remainingPixels;
    const result = convertTiffToPng(tiff, limits);
    expect(result.isErr()).toBe(true);
    expect(limits.budget.remainingPixels).toBe(before);
  });

  test("rejects non-full-resolution NewSubfileType and SubfileType", () => {
    const thumbnail = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 254, type: TYPE_LONG, values: [1] }],
    });
    expect(convertTiffToPng(thumbnail, defaultLimits()).isErr()).toBe(true);

    const reduced = buildSyntheticTiff({
      width: 1,
      height: 1,
      channels: 3,
      extraTags: [{ tag: 255, type: TYPE_SHORT, values: [2] }],
    });
    expect(convertTiffToPng(reduced, defaultLimits()).isErr()).toBe(true);
  });
});
