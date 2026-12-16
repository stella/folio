import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { MAX_METAFILE_BITMAP_BYTES } from "./metafileBitmap";
import { renderEmfSvg } from "./metafileSvg";
import { renderWmfSvg } from "./wmfSvg";

setDefaultTimeout(propertyTestTimeout(30_000));

const SOURCE_COPY = 0x00cc_0020;
const SOURCE_AND = 0x0088_00c6;

const concat = (parts: readonly Uint8Array[]): Uint8Array => {
  const bytes = new Uint8Array(
    parts.reduce((sum, part) => sum + part.byteLength, 0),
  );
  let offset = 0;
  for (const part of parts) {
    bytes.set(part, offset);
    offset += part.byteLength;
  }
  return bytes;
};

const int32Bytes = (values: readonly number[]): Uint8Array => {
  const bytes = new Uint8Array(values.length * 4);
  const view = new DataView(bytes.buffer);
  for (const [index, value] of values.entries()) {
    view.setInt32(index * 4, value, true);
  }
  return bytes;
};

const int16Bytes = (values: readonly number[]): Uint8Array => {
  const bytes = new Uint8Array(values.length * 2);
  const view = new DataView(bytes.buffer);
  for (const [index, value] of values.entries()) {
    view.setInt16(index * 2, value, true);
  }
  return bytes;
};

const emfRecord = (
  type: number,
  ...payload: readonly Uint8Array[]
): Uint8Array => {
  const body = concat(payload);
  return concat([int32Bytes([type, 8 + body.byteLength]), body]);
};

const emfFile = (records: readonly Uint8Array[]): Uint8Array => {
  const body = concat([...records, emfRecord(14, int32Bytes([0, 16, 20]))]);
  const header = new Uint8Array(88);
  const view = new DataView(header.buffer);
  view.setUint32(0, 1, true);
  view.setUint32(4, 88, true);
  view.setInt32(16, 100, true);
  view.setInt32(20, 100, true);
  view.setUint32(40, 0x464d_4520, true);
  view.setUint32(44, 0x0001_0000, true);
  view.setUint32(48, 88 + body.byteLength, true);
  view.setUint32(52, records.length + 2, true);
  return concat([header, body]);
};

/** A filled triangle, written one drawing step per record. */
const EMF_TRIANGLE = [
  emfRecord(39, int32Bytes([1, 0, 0x0033_2211, 0])),
  emfRecord(37, int32Bytes([1])),
  emfRecord(
    91,
    int32Bytes([0, 0, 100, 100, 1, 3, 3]),
    int16Bytes([10, 10, 90, 10, 50, 90]),
  ),
  emfRecord(40, int32Bytes([1])),
];

const wmfRecord = (
  fn: number,
  ...payload: readonly Uint8Array[]
): Uint8Array => {
  const body = concat(payload);
  return concat([
    int32Bytes([(6 + body.byteLength) / 2]),
    int16Bytes([fn]),
    body,
  ]);
};

const wmfFile = (records: readonly Uint8Array[]): Uint8Array => {
  const all = [...records, wmfRecord(0)];
  const body = concat(all);
  const header = new Uint8Array(18);
  const view = new DataView(header.buffer);
  view.setUint16(0, 1, true);
  view.setUint16(2, 9, true);
  view.setUint16(4, 0x0300, true);
  view.setUint32(6, (18 + body.byteLength) / 2, true);
  view.setUint16(10, 4, true);
  view.setUint32(
    12,
    Math.max(...all.map((record) => record.byteLength / 2)),
    true,
  );
  return concat([header, body]);
};

const WMF_EXTENT = wmfRecord(0x020c, int16Bytes([100, 100]));
const WMF_TRIANGLE = [
  WMF_EXTENT,
  wmfRecord(0x02fc, int16Bytes([0, 0x2211, 0x0033, 0])),
  wmfRecord(0x012d, int16Bytes([0])),
  wmfRecord(0x0324, int16Bytes([3, 10, 10, 90, 10, 50, 90])),
];

const EMF_PLUS = int32Bytes([0x2b46_4d45]);
const emfPlusComment = (type: number, flags: number): Uint8Array =>
  emfRecord(
    70,
    int32Bytes([16]),
    EMF_PLUS,
    int16Bytes([type, flags]),
    int32Bytes([12, 0]),
  );

const EMF_STATE_RECORDS = {
  "brush origin": emfRecord(13, int32Bytes([3, 4])),
  "mapper flags": emfRecord(16, int32Bytes([1])),
  "background mode": emfRecord(18, int32Bytes([1])),
  "copy raster operation": emfRecord(20, int32Bytes([13])),
  "stretch mode": emfRecord(21, int32Bytes([4])),
  "text alignment": emfRecord(22, int32Bytes([24])),
  "text color": emfRecord(24, int32Bytes([0x00ff_0000])),
  "background color": emfRecord(25, int32Bytes([0x0000_ff00])),
  "miter limit": emfRecord(58, int32Bytes([10])),
  "private comment": emfRecord(70, int32Bytes([4, 0x1234_5678])),
  "dual EMF+ header": emfPlusComment(0x4001, 1),
  "EMF+ drawing record": emfPlusComment(0x4014, 0),
  "clip reset": emfRecord(75, int32Bytes([0, 5])),
  "color management mode": emfRecord(98, int32Bytes([1])),
} as const;

const WMF_STATE_RECORDS = {
  "copy raster operation": wmfRecord(0x0104, int16Bytes([13])),
  "stretch mode": wmfRecord(0x0107, int16Bytes([3])),
  "character spacing": wmfRecord(0x0108, int16Bytes([0])),
  "text alignment": wmfRecord(0x012e, int16Bytes([24])),
  "background color": wmfRecord(0x0201, int32Bytes([0x00ff_ffff])),
  "text color": wmfRecord(0x0209, int32Bytes([0])),
  "mapper flags": wmfRecord(0x0231, int32Bytes([1])),
  "comment escape": wmfRecord(0x0626, int16Bytes([15, 2, 0])),
} as const;

const insertions = (records: readonly Uint8Array[], length: number) =>
  fc.array(
    fc.record({
      record: fc.constantFrom(...records),
      at: fc.nat({ max: length }),
    }),
    { minLength: 1, maxLength: 12 },
  );

const withInsertions = (
  drawing: readonly Uint8Array[],
  inserted: readonly { record: Uint8Array; at: number }[],
): Uint8Array[] => {
  const records: Uint8Array[] = [];
  for (let index = 0; index <= drawing.length; index += 1) {
    for (const { record, at } of inserted) {
      if (at === index) {
        records.push(record);
      }
    }
    const drawn = drawing[index];
    if (drawn) {
      records.push(drawn);
    }
  }
  return records;
};

describe("metafile records that draw nothing", () => {
  test("leave the EMF preview unchanged wherever they appear", () => {
    const plain = renderEmfSvg(emfFile(EMF_TRIANGLE));
    expect(plain).toContain('fill="#112233"');
    fc.assert(
      fc.property(
        insertions(Object.values(EMF_STATE_RECORDS), EMF_TRIANGLE.length),
        (inserted) => {
          expect(
            renderEmfSvg(emfFile(withInsertions(EMF_TRIANGLE, inserted))),
          ).toBe(plain);
        },
      ),
      propertyConfig(),
    );
  });

  test("leave the WMF preview unchanged wherever they appear", () => {
    const plain = renderWmfSvg(wmfFile(WMF_TRIANGLE));
    expect(plain).toContain('fill="#112233"');
    fc.assert(
      fc.property(
        insertions(Object.values(WMF_STATE_RECORDS), WMF_TRIANGLE.length),
        (inserted) => {
          expect(
            renderWmfSvg(wmfFile(withInsertions(WMF_TRIANGLE, inserted))),
          ).toBe(plain);
        },
      ),
      propertyConfig(),
    );
  });

  test.each([
    ["a combining raster operation", emfRecord(20, int32Bytes([7]))],
    ["a clip region", emfRecord(75, int32Bytes([32, 5]), new Uint8Array(32))],
    ["a clip intersection", emfRecord(75, int32Bytes([0, 1]))],
    ["an EMF+ stream without an EMF fallback", emfPlusComment(0x4001, 0)],
  ])("fail closed for %s in an EMF", (_name, record) => {
    expect(renderEmfSvg(emfFile([record, ...EMF_TRIANGLE]))).toBeNull();
  });

  test.each([
    ["a combining raster operation", wmfRecord(0x0104, int16Bytes([7]))],
    ["a printer escape", wmfRecord(0x0626, int16Bytes([1, 0]))],
  ])("fail closed for %s in a WMF", (_name, record) => {
    expect(renderWmfSvg(wmfFile([record, ...WMF_TRIANGLE]))).toBeNull();
  });
});

type Bitmap = {
  width: number;
  height: number;
  bitCount: 1 | 4 | 8 | 24 | 32;
  compression?: number;
  headerBytes?: number;
};

const bitmapParts = ({
  width,
  height,
  bitCount,
  compression = 0,
  headerBytes = 40,
}: Bitmap): { info: Uint8Array; pixels: Uint8Array } => {
  const colors = bitCount <= 8 ? 2 ** bitCount : 0;
  const pixels = new Uint8Array(
    Math.ceil((width * bitCount) / 32) * 4 * Math.abs(height),
  ).map((_, index) => (index * 31 + 7) % 256);
  return {
    info: concat([
      int32Bytes([headerBytes, width, height]),
      int16Bytes([1, bitCount]),
      int32Bytes([compression, 0, 0, 0, 0, 0]),
      int32Bytes(Array.from({ length: colors }, (_, index) => index * 0x0102)),
    ]),
    pixels,
  };
};

type Placement = {
  x: number;
  y: number;
  width: number;
  height: number;
  source?: { x: number; y: number; width: number; height: number };
  rasterOperation?: number;
};

const bitmapEmf = (bitmap: Bitmap, placement: Placement): Uint8Array => {
  const { info, pixels } = bitmapParts(bitmap);
  const source = placement.source ?? {
    x: 0,
    y: 0,
    width: bitmap.width,
    height: Math.abs(bitmap.height),
  };
  return emfFile([
    emfRecord(
      81,
      int32Bytes([0, 0, 100, 100, placement.x, placement.y]),
      int32Bytes([source.x, source.y, source.width, source.height]),
      int32Bytes([80, info.byteLength]),
      int32Bytes([80 + info.byteLength, pixels.byteLength, 0]),
      int32Bytes([placement.rasterOperation ?? SOURCE_COPY]),
      int32Bytes([placement.width, placement.height]),
      info,
      pixels,
    ),
  ]);
};

const bitmapWmf = (bitmap: Bitmap, placement: Placement): Uint8Array => {
  const { info, pixels } = bitmapParts(bitmap);
  const source = placement.source ?? {
    x: 0,
    y: 0,
    width: bitmap.width,
    height: Math.abs(bitmap.height),
  };
  return wmfFile([
    WMF_EXTENT,
    wmfRecord(
      0x0f43,
      int32Bytes([placement.rasterOperation ?? SOURCE_COPY]),
      int16Bytes([0, source.height, source.width, source.y, source.x]),
      int16Bytes([placement.height, placement.width, placement.y, placement.x]),
      info,
      pixels,
    ),
  ]);
};

const RENDERERS = [
  [
    "EMF",
    (...args: Parameters<typeof bitmapEmf>) => renderEmfSvg(bitmapEmf(...args)),
  ],
  [
    "WMF",
    (...args: Parameters<typeof bitmapWmf>) => renderWmfSvg(bitmapWmf(...args)),
  ],
] as const;

const PLACEMENT = { x: 5, y: 10, width: 60, height: 40 };
const BITMAP = { width: 7, height: 5, bitCount: 24 } as const;

const embeddedBmp = (svg: string): Uint8Array => {
  const encoded = /href="data:image\/bmp;base64,([^"]+)"/u.exec(svg)?.[1];
  return Uint8Array.from(atob(encoded ?? ""), (char) => char.charCodeAt(0));
};

describe.each(RENDERERS)("a bitmap wrapped in a %s", (_name, render) => {
  test("keeps its colour table, pixels and placement", () => {
    fc.assert(
      fc.property(
        fc.record({
          width: fc.integer({ min: 1, max: 40 }),
          height: fc.integer({ min: -40, max: 40 }).filter((n) => n !== 0),
          bitCount: fc.constantFrom(1, 4, 8, 24, 32),
        }),
        (bitmap) => {
          const svg = render(bitmap, PLACEMENT);
          if (!svg) {
            throw new Error("expected a preview");
          }
          expect(svg).toContain(
            '<image x="5" y="10" width="60" height="40" preserveAspectRatio="none"',
          );
          const { info, pixels } = bitmapParts(bitmap);
          const bmp = embeddedBmp(svg);
          const view = new DataView(bmp.buffer);
          expect(String.fromCharCode(...bmp.subarray(0, 2))).toBe("BM");
          expect(view.getUint32(2, true)).toBe(bmp.byteLength);
          expect(view.getInt32(18, true)).toBe(bitmap.width);
          expect(view.getInt32(22, true)).toBe(bitmap.height);
          expect(bmp.subarray(54, view.getUint32(10, true))).toEqual(
            info.subarray(40),
          );
          expect(bmp.subarray(view.getUint32(10, true))).toEqual(pixels);
        },
      ),
      propertyConfig(),
    );
  });

  test.each([
    ["a combining raster operation", BITMAP, { rasterOperation: SOURCE_AND }],
    ["a crop", BITMAP, { source: { x: 1, y: 0, width: 6, height: 5 } }],
    ["a mirrored destination", BITMAP, { width: -60 }],
    ["a compressed bitmap", { ...BITMAP, compression: 1 }, {}],
    ["an unknown bitmap header", { ...BITMAP, headerBytes: 12 }, {}],
  ])("fails closed for %s", (_case, bitmap, placement) => {
    expect(render(bitmap, { ...PLACEMENT, ...placement })).toBeNull();
  });

  test("fails closed above the bitmap budget", () => {
    const width = 1_024;
    const height = MAX_METAFILE_BITMAP_BYTES / (width * 4);
    expect(
      render({ width, height: height - 1, bitCount: 32 }, PLACEMENT),
    ).not.toBeNull();
    expect(render({ width, height, bitCount: 32 }, PLACEMENT)).toBeNull();
  });
});

test("fails closed when a bitmap record points past its own end", () => {
  const emf = bitmapEmf(BITMAP, PLACEMENT);
  const view = new DataView(emf.buffer);
  const lengthOffset = 88 + 60;
  view.setUint32(lengthOffset, view.getUint32(lengthOffset, true) + 4, true);
  expect(renderEmfSvg(emf)).toBeNull();
});
