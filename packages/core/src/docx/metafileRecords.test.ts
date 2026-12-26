import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { drawable } from "./__tests__/drawableSvg";
import { MAX_METAFILE_BITMAP_BYTES } from "./metafileBitmap";
import { renderEmfSvg as produceEmfSvg } from "./metafileSvg";
import { metafileNumberText } from "./metafileSvgShared";
import { renderWmfSvg as produceWmfSvg } from "./wmfSvg";

const renderEmfSvg = drawable(produceEmfSvg);
const renderWmfSvg = drawable(produceWmfSvg);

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

const emfFile = (
  records: readonly Uint8Array[],
  origin = { x: 0, y: 0 },
): Uint8Array => {
  const body = concat([...records, emfRecord(14, int32Bytes([0, 16, 20]))]);
  const header = new Uint8Array(88);
  const view = new DataView(header.buffer);
  view.setUint32(0, 1, true);
  view.setUint32(4, 88, true);
  view.setInt32(8, origin.x, true);
  view.setInt32(12, origin.y, true);
  view.setInt32(16, origin.x + 100, true);
  view.setInt32(20, origin.y + 100, true);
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
  "float miter limit": emfRecord(58, int32Bytes([0x4080_0000])),
  "stock font": emfRecord(37, int32Bytes([0x8000_000d])),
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
  test("leave the EMF preview unchanged wherever they appear", async () => {
    const plain = renderEmfSvg(emfFile(EMF_TRIANGLE));
    expect(plain).toContain('fill="#112233"');
    await fc.assert(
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

  test("leave the WMF preview unchanged wherever they appear", async () => {
    const plain = renderWmfSvg(wmfFile(WMF_TRIANGLE));
    expect(plain).toContain('fill="#112233"');
    await fc.assert(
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
    ["a dashed pen", wmfRecord(0x02fa, int16Bytes([1, 1, 0, 0, 0]))],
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
  test("keeps its colour table, pixels and placement", async () => {
    await fc.assert(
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

const RGN_AND = 1;
const RGN_COPY = 5;
const PS_GEOMETRIC = 0x0001_0000;
const STOCK = {
  whiteBrush: 0x8000_0000,
  blackBrush: 0x8000_0004,
  nullBrush: 0x8000_0005,
  whitePen: 0x8000_0006,
  blackPen: 0x8000_0007,
  nullPen: 0x8000_0008,
  systemFont: 0x8000_000d,
  defaultPalette: 0x8000_000f,
  dcBrush: 0x8000_0012,
  dcPen: 0x8000_0013,
} as const;
const CAPS = { round: 0, square: 0x0100, butt: 0x0200 } as const;
const JOINS = { round: 0, bevel: 0x1000, miter: 0x2000 } as const;

type Point = readonly [number, number];
type Rectangle = readonly [number, number, number, number];

const NO_BOUNDS = int32Bytes([0, 0, 0, 0]);
const BEGIN_PATH = emfRecord(59);
const END_PATH = emfRecord(60);
const CLOSE_FIGURE = emfRecord(61);
const FILL_PATH = emfRecord(62, NO_BOUNDS);
const STROKE_AND_FILL_PATH = emfRecord(63, NO_BOUNDS);
const STROKE_PATH = emfRecord(64, NO_BOUNDS);
const SAVE_DC = emfRecord(33);
const RESTORE_DC = emfRecord(34, int32Bytes([-1]));
const CLIP_RESET = emfRecord(75, int32Bytes([0, RGN_COPY]));

const float32Bytes = (value: number): Uint8Array => {
  const bytes = new Uint8Array(4);
  new DataView(bytes.buffer).setFloat32(0, value, true);
  return bytes;
};
const points16 = (points: readonly Point[]): Uint8Array =>
  int16Bytes(points.flat());
const polylineTo16 = (points: readonly Point[]): Uint8Array =>
  emfRecord(89, NO_BOUNDS, int32Bytes([points.length]), points16(points));
const polyBezierTo16 = (points: readonly Point[]): Uint8Array =>
  emfRecord(88, NO_BOUNDS, int32Bytes([points.length]), points16(points));
const moveTo = ([x, y]: Point): Uint8Array => emfRecord(27, int32Bytes([x, y]));
const select = (handle: number): Uint8Array =>
  emfRecord(37, int32Bytes([handle]));
const createBrush = (handle: number, color: number): Uint8Array =>
  emfRecord(39, int32Bytes([handle, 0, color, 0]));
const polyFillMode = (mode: 1 | 2): Uint8Array =>
  emfRecord(19, int32Bytes([mode]));
const selectClipPath = (mode: number): Uint8Array =>
  emfRecord(67, int32Bytes([mode]));
const miterLimit = (value: Uint8Array): Uint8Array => emfRecord(58, value);

type ExtPen = {
  style: number;
  width: number;
  brushStyle?: number;
  color?: number;
};
const extCreatePen = (
  handle: number,
  { style, width, brushStyle = 0, color = 0x00ff_0000 }: ExtPen,
): Uint8Array =>
  emfRecord(
    95,
    int32Bytes([handle, 0, 0, 0, 0, style, width, brushStyle, color, 0, 0]),
  );
const createPen = (handle: number, style: number, width: number) =>
  emfRecord(38, int32Bytes([handle, style, width, 0, 0x0000_ff00]));

const clipRegion = (
  mode: number,
  rectangles: readonly Rectangle[],
  header: { type?: number; count?: number } = {},
): Uint8Array => {
  const data = concat([
    int32Bytes([
      32,
      header.type ?? 1,
      header.count ?? rectangles.length,
      rectangles.length * 16,
      0,
      0,
      0,
      0,
    ]),
    int32Bytes(rectangles.flat()),
  ]);
  return emfRecord(75, int32Bytes([data.byteLength, mode]), data);
};

/** An anisotropic map ten logical units to one device unit. */
const SCALED = [
  emfRecord(17, int32Bytes([8])),
  emfRecord(9, int32Bytes([1_000, 1_000])),
  emfRecord(11, int32Bytes([100, 100])),
];
const figure = (first: Point, rest: readonly Point[]): Uint8Array[] => [
  BEGIN_PATH,
  moveTo(first),
  polylineTo16(rest),
  CLOSE_FIGURE,
  END_PATH,
];
const SQUARE = figure(
  [100, 100],
  [
    [900, 100],
    [900, 900],
    [100, 900],
  ],
);
const SQUARE_D = "M10 10 L90 10 L90 90 L10 90 Z";
const TRIANGLE = figure(
  [500, 100],
  [
    [900, 900],
    [100, 900],
  ],
);
const TRIANGLE_D = "M50 10 L90 90 L10 90 Z";
const RED_BRUSH = [createBrush(1, 0x0000_00ff), select(1)];
const RED_SQUARE = `<path d="${SQUARE_D}" fill="#ff0000" fill-rule="nonzero"/>`;

const svgOf = (elements: string): string =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">${elements}</svg>`;

const recordTypes = (emf: Uint8Array): number[] => {
  const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
  const types = new Set<number>();
  for (let offset = 0; offset < emf.byteLength;) {
    types.add(view.getUint32(offset, true));
    offset += view.getUint32(offset + 4, true);
  }
  return [...types].toSorted((first, second) => first - second);
};

const histogramTypes = (histogram: string): number[] =>
  histogram
    .split(" ")
    .map((entry) => Number(entry.split("x")[0]))
    .toSorted((first, second) => first - second);

/**
 * A logo as a drawing program exports it: one path per shape, filled,
 * stroked or selected as the clip, with stock objects reselected between.
 */
const logoEmf = (outline: "stroked" | "filled only"): Uint8Array => {
  const stroked = outline === "stroked";
  return emfFile([
    emfRecord(70, int32Bytes([4, 0x1234_5678])),
    CLIP_RESET,
    emfRecord(17, int32Bytes([8])),
    emfRecord(9, int32Bytes([1_000, 1_000])),
    emfRecord(10, int32Bytes([0, 0])),
    emfRecord(11, int32Bytes([100, 100])),
    emfRecord(12, int32Bytes([0, 0])),
    emfRecord(13, int32Bytes([0, 0])),
    emfRecord(18, int32Bytes([1])),
    emfRecord(21, int32Bytes([4])),
    emfRecord(22, int32Bytes([24])),
    ...(stroked ? [miterLimit(float32Bytes(4))] : []),
    createBrush(1, 0x00cc_6633),
    ...(stroked
      ? [
          createBrush(2, 0x0000_99ff),
          createBrush(3, 0),
          extCreatePen(4, {
            style: PS_GEOMETRIC | CAPS.butt | JOINS.miter,
            width: 40,
            color: 0x0033_3333,
          }),
        ]
      : []),
    select(STOCK.nullPen),
    polyFillMode(2),
    BEGIN_PATH,
    moveTo([900, 500]),
    polyBezierTo16([
      [900, 721],
      [721, 900],
      [500, 900],
      [279, 900],
      [100, 721],
      [100, 500],
      [100, 279],
      [279, 100],
      [500, 100],
      [721, 100],
      [900, 279],
      [900, 500],
    ]),
    CLOSE_FIGURE,
    END_PATH,
    selectClipPath(RGN_COPY),
    select(1),
    polyFillMode(1),
    BEGIN_PATH,
    moveTo([50, 50]),
    polylineTo16([
      [950, 50],
      [950, 950],
      [50, 950],
    ]),
    CLOSE_FIGURE,
    moveTo([300, 300]),
    polylineTo16([
      [700, 300],
      [700, 700],
      [300, 700],
    ]),
    CLOSE_FIGURE,
    END_PATH,
    FILL_PATH,
    select(stroked ? 2 : STOCK.blackBrush),
    polyFillMode(2),
    BEGIN_PATH,
    moveTo([350, 650]),
    polyBezierTo16([
      [350, 400],
      [650, 400],
      [650, 650],
    ]),
    polylineTo16([[500, 550]]),
    CLOSE_FIGURE,
    END_PATH,
    FILL_PATH,
    ...(stroked
      ? [
          select(STOCK.nullBrush),
          select(4),
          BEGIN_PATH,
          moveTo([150, 800]),
          polylineTo16([
            [500, 250],
            [850, 800],
          ]),
          END_PATH,
          STROKE_PATH,
        ]
      : []),
    select(STOCK.whiteBrush),
    select(STOCK.blackPen),
    emfRecord(40, int32Bytes([1])),
    ...(stroked
      ? [2, 3, 4].map((handle) => emfRecord(40, int32Bytes([handle])))
      : []),
  ]);
};

describe("EMF paths, clips and outlines", () => {
  test.each([
    [
      "stroked",
      "1x1 9x1 10x1 11x1 12x1 13x1 14x1 17x1 18x1 19x27 21x1 22x1 27x43 37x56 39x3 40x4 58x1 59x31 60x31 61x39 62x27 64x1 67x3 70x1 75x1 88x38 89x70 95x1",
    ],
    [
      "filled only",
      "1x1 9x1 10x1 11x1 12x1 13x1 14x1 17x1 18x1 19x27 21x1 22x1 27x42 37x54 39x1 40x1 59x30 60x30 61x39 62x27 67x3 70x1 75x1 88x38 89x69",
    ],
  ] as const)(
    "draw a %s logo made of exactly its record types",
    (outline, histogram) => {
      const emf = logoEmf(outline);
      expect(recordTypes(emf)).toEqual(histogramTypes(histogram));
      const svg = renderEmfSvg(emf);
      expect(svg).toContain('<clipPath id="emf-clip-0">');
      expect(svg?.match(/<g clip-path="url\(#emf-clip-0\)">/gu)).toHaveLength(
        outline === "stroked" ? 3 : 2,
      );
    },
  );

  test("draw polyline points from the current point", async () => {
    const point = fc.tuple(
      fc.integer({ min: -30_000, max: 30_000 }),
      fc.integer({ min: -30_000, max: 30_000 }),
    );
    await fc.assert(
      fc.property(
        point,
        fc.array(point, { minLength: 1, maxLength: 20 }),
        (first, rest) => {
          const svg = renderEmfSvg(
            emfFile([
              ...SCALED,
              ...RED_BRUSH,
              BEGIN_PATH,
              moveTo(first),
              polylineTo16(rest),
              END_PATH,
              FILL_PATH,
              BEGIN_PATH,
              polylineTo16([[0, 0]]),
              END_PATH,
              FILL_PATH,
            ]),
          );
          const text = ([x, y]: Point) =>
            `${metafileNumberText(x / 10)} ${metafileNumberText(y / 10)}`;
          const last = rest.at(-1) ?? first;
          expect(svg).toBe(
            svgOf(
              `<path d="M${text(first)} ${rest.map((each) => `L${text(each)}`).join(" ")}" fill="#ff0000" fill-rule="nonzero"/>` +
                `<path d="M${text(last)} L0 0" fill="#ff0000" fill-rule="nonzero"/>`,
            ),
          );
        },
      ),
      propertyConfig(),
    );
  });

  test("intersect an and-clip with the clip it replaces, and copy a new one", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...SCALED,
          ...RED_BRUSH,
          ...SQUARE,
          selectClipPath(RGN_COPY),
          polyFillMode(1),
          ...TRIANGLE,
          selectClipPath(RGN_AND),
          ...SQUARE,
          FILL_PATH,
          ...TRIANGLE,
          selectClipPath(RGN_COPY),
          ...SQUARE,
          FILL_PATH,
        ]),
      ),
    ).toBe(
      svgOf(
        "<defs>" +
          `<clipPath id="emf-clip-0"><path d="${SQUARE_D}" clip-rule="nonzero"/></clipPath>` +
          `<clipPath id="emf-clip-1" clip-path="url(#emf-clip-0)"><path d="${TRIANGLE_D}" clip-rule="evenodd"/></clipPath>` +
          `<clipPath id="emf-clip-2"><path d="${TRIANGLE_D}" clip-rule="evenodd"/></clipPath>` +
          "</defs>" +
          `<g clip-path="url(#emf-clip-1)">${RED_SQUARE.replace("nonzero", "evenodd")}</g>` +
          `<g clip-path="url(#emf-clip-2)">${RED_SQUARE.replace("nonzero", "evenodd")}</g>`,
      ),
    );
  });

  test("restore the saved clip and emit only clips that are drawn through", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...SCALED,
          ...RED_BRUSH,
          ...SQUARE,
          selectClipPath(RGN_COPY),
          SAVE_DC,
          ...TRIANGLE,
          selectClipPath(RGN_AND),
          RESTORE_DC,
          ...SQUARE,
          FILL_PATH,
        ]),
      ),
    ).toBe(
      svgOf(
        `<defs><clipPath id="emf-clip-0"><path d="${SQUARE_D}" clip-rule="nonzero"/></clipPath></defs>` +
          `<g clip-path="url(#emf-clip-0)">${RED_SQUARE}</g>`,
      ),
    );
  });

  test("remove the clip when no region is copied", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...SCALED,
          ...RED_BRUSH,
          ...TRIANGLE,
          selectClipPath(RGN_COPY),
          CLIP_RESET,
          ...SQUARE,
          FILL_PATH,
        ]),
      ),
    ).toBe(svgOf(RED_SQUARE));
  });

  test("place region rectangles in device units under a scaled map", () => {
    const origin = { x: 50, y: 20 };
    // Logical 500..1300 is device 50..130, so the square lands at 0..80.
    const square = figure(
      [500, 200],
      [
        [1_300, 200],
        [1_300, 1_000],
        [500, 1_000],
      ],
    );
    const region: Rectangle[] = [
      [60, 30, 110, 80],
      [110, 40, 120, 50],
    ];
    const regionD = "M10 10H60V60H10Z M60 20H70V30H60Z";
    const draw = `<path d="M0 0 L80 0 L80 80 L0 80 Z" fill="#ff0000" fill-rule="nonzero"/>`;
    expect(
      renderEmfSvg(
        emfFile(
          [
            ...SCALED,
            ...RED_BRUSH,
            ...square,
            selectClipPath(RGN_COPY),
            clipRegion(RGN_AND, region),
            ...square,
            FILL_PATH,
            clipRegion(RGN_COPY, region),
            ...square,
            FILL_PATH,
          ],
          origin,
        ),
      ),
    ).toBe(
      svgOf(
        "<defs>" +
          '<clipPath id="emf-clip-0"><path d="M0 0 L80 0 L80 80 L0 80 Z" clip-rule="nonzero"/></clipPath>' +
          `<clipPath id="emf-clip-1" clip-path="url(#emf-clip-0)"><path d="${regionD}"/></clipPath>` +
          `<clipPath id="emf-clip-2"><path d="${regionD}"/></clipPath>` +
          "</defs>" +
          `<g clip-path="url(#emf-clip-1)">${draw}</g>` +
          `<g clip-path="url(#emf-clip-2)">${draw}</g>`,
      ),
    );
  });

  test("stroke with the pen's colour, mapped width, ends, joins and miter limit", async () => {
    // The two axes scale by 0.1 and 0.05, so one width scales by 0.075.
    const anisotropic = [
      emfRecord(17, int32Bytes([8])),
      emfRecord(9, int32Bytes([1_000, 1_000])),
      emfRecord(11, int32Bytes([100, 50])),
    ];
    await fc.assert(
      fc.property(
        fc.constantFrom(...(Object.keys(CAPS) as (keyof typeof CAPS)[])),
        fc.constantFrom(...(Object.keys(JOINS) as (keyof typeof JOINS)[])),
        fc.integer({ min: 1, max: 1_000 }),
        fc.oneof(
          fc
            .integer({ min: 1, max: 1_000 })
            .map((limit) => ({ limit, bytes: int32Bytes([limit]) })),
          fc
            .float({ min: 1, max: 1_000, noNaN: true })
            .map((limit) => ({ limit, bytes: float32Bytes(limit) })),
        ),
        (cap, join, width, limit) => {
          const svg = renderEmfSvg(
            emfFile([
              ...anisotropic,
              miterLimit(limit.bytes),
              extCreatePen(1, {
                style: PS_GEOMETRIC | CAPS[cap] | JOINS[join],
                width,
              }),
              select(1),
              ...SQUARE,
              STROKE_PATH,
            ]),
          );
          const miter =
            join === "miter"
              ? ` stroke-miterlimit="${metafileNumberText(limit.limit)}"`
              : "";
          expect(svg).toContain(
            `fill="none" stroke="#0000ff" stroke-width="${metafileNumberText(width * 0.075)}" stroke-linecap="${cap}" stroke-linejoin="${join}"${miter}/>`,
          );
        },
      ),
      propertyConfig(),
    );
  });

  test("read a solid pen with an unused style entry like one without", () => {
    const pen = extCreatePen(1, { style: 0x0001_2200, width: 20 });
    const padded = emfRecord(95, pen.subarray(8), new Uint8Array(4));
    const [plain, withEntry] = [pen, padded].map((record) =>
      renderEmfSvg(
        emfFile([
          record,
          emfRecord(37, int32Bytes([1])),
          emfRecord(59),
          emfRecord(27, int32Bytes([10, 10])),
          emfRecord(89, int32Bytes([0, 0, 100, 100, 1]), int16Bytes([90, 90])),
          emfRecord(60),
          emfRecord(64, int32Bytes([0, 0, 100, 100])),
        ]),
      ),
    );
    expect(plain).toContain('stroke-width="20"');
    expect(withEntry).toBe(plain);
  });

  test("read an integer and a float miter limit alike", async () => {
    await fc.assert(
      fc.property(fc.integer({ min: 1, max: 1_000 }), (limit) => {
        const render = (bytes: Uint8Array) =>
          renderEmfSvg(
            emfFile([
              miterLimit(bytes),
              extCreatePen(1, {
                style: PS_GEOMETRIC | JOINS.miter,
                width: 4,
              }),
              select(1),
              ...SQUARE,
              STROKE_PATH,
            ]),
          );
        const svg = render(int32Bytes([limit]));
        expect(svg).toContain(`stroke-miterlimit="${limit}"`);
        expect(render(float32Bytes(limit))).toBe(svg);
      }),
      propertyConfig(),
    );
  });

  test.each([
    [
      "a cosmetic pen",
      [extCreatePen(1, { style: 0, width: 1 }), select(1)],
      "#0000ff",
      1,
    ],
    ["a CreatePen pen", [createPen(1, 0, 30), select(1)], "#00ff00", 3],
    ["a hairline CreatePen pen", [createPen(1, 0, 0), select(1)], "#00ff00", 1],
    ["the stock white pen", [select(STOCK.whitePen)], "#ffffff", 1],
    ["the stock black pen", [select(STOCK.blackPen)], "#000000", 1],
    ["the DC pen", [select(STOCK.dcPen)], "#000000", 1],
  ])("stroke with %s", (_name, pen, color, width) => {
    expect(
      renderEmfSvg(emfFile([...SCALED, ...pen, ...SQUARE, STROKE_PATH])),
    ).toBe(
      svgOf(
        `<path d="${SQUARE_D}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`,
      ),
    );
  });

  test("close each open figure for stroke and fill alone", () => {
    const render = (operation: Uint8Array) =>
      renderEmfSvg(
        emfFile([
          ...SCALED,
          select(STOCK.dcBrush),
          select(STOCK.blackPen),
          BEGIN_PATH,
          moveTo([500, 100]),
          polylineTo16([
            [900, 900],
            [100, 900],
          ]),
          moveTo([100, 100]),
          polylineTo16([
            [900, 100],
            [900, 900],
            [100, 900],
          ]),
          CLOSE_FIGURE,
          moveTo([100, 200]),
          polyBezierTo16([
            [300, 400],
            [500, 600],
            [700, 800],
          ]),
          END_PATH,
          operation,
        ]),
      );
    const curve = "M10 20 C30 40 50 60 70 80";
    expect(render(STROKE_AND_FILL_PATH)).toContain(
      `<path d="${TRIANGLE_D} ${SQUARE_D} ${curve} Z" fill="#ffffff" fill-rule="nonzero" stroke="#000000"`,
    );
    expect(render(STROKE_PATH)).toContain(
      `<path d="M50 10 L90 90 L10 90 ${SQUARE_D} ${curve}" fill="none" stroke="#000000"`,
    );
  });

  test("fill and stroke one path, and fill with the DC brush", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...SCALED,
          select(STOCK.dcBrush),
          select(STOCK.blackPen),
          ...SQUARE,
          STROKE_AND_FILL_PATH,
        ]),
      ),
    ).toBe(
      svgOf(
        `<path d="${SQUARE_D}" fill="#ffffff" fill-rule="nonzero" stroke="#000000" stroke-width="1" stroke-linecap="round" stroke-linejoin="round"/>`,
      ),
    );
  });

  test("use up a path without drawing for a null pen or brush", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...SCALED,
          select(STOCK.nullPen),
          ...TRIANGLE,
          STROKE_PATH,
          select(STOCK.nullBrush),
          ...TRIANGLE,
          FILL_PATH,
          ...RED_BRUSH,
          ...SQUARE,
          STROKE_AND_FILL_PATH,
        ]),
      ),
    ).toBe(svgOf(RED_SQUARE));
  });

  test("outline a polygon drawn outside a path with the selected pen", () => {
    expect(
      renderEmfSvg(
        emfFile([
          ...EMF_TRIANGLE.slice(0, 2),
          select(STOCK.blackPen),
          ...EMF_TRIANGLE.slice(2),
        ]),
      ),
    ).toContain(
      'fill="#112233" fill-rule="nonzero" stroke="#000000" stroke-width="1"',
    );
  });

  test("bound clip nesting by the state depth", () => {
    const nested = (depth: number) =>
      renderEmfSvg(
        emfFile([
          ...RED_BRUSH,
          ...Array.from({ length: depth }, () => [
            ...SQUARE,
            selectClipPath(RGN_AND),
          ]).flat(),
          ...SQUARE,
          FILL_PATH,
        ]),
      );
    expect(nested(256)).not.toBeNull();
    expect(nested(257)).toBeNull();
  });

  test("bound region rectangles by the point budget", () => {
    const withRegion = (count: number) =>
      renderEmfSvg(
        emfFile([
          clipRegion(
            RGN_COPY,
            Array.from({ length: count }, (_, index): Rectangle => [
              index % 100,
              0,
              (index % 100) + 1,
              Math.floor(index / 100) + 1,
            ]),
          ),
          ...RED_BRUSH,
          ...SQUARE,
          FILL_PATH,
        ]),
      );
    expect(withRegion(4_999)).not.toBeNull();
    expect(withRegion(5_001)).toBeNull();
  });

  test.each([
    ["a dashed pen", [extCreatePen(9, { style: PS_GEOMETRIC | 1, width: 10 })]],
    ["an alternate pen", [extCreatePen(9, { style: 8, width: 1 })]],
    [
      "a hatched pen brush",
      [extCreatePen(9, { style: PS_GEOMETRIC, width: 10, brushStyle: 2 })],
    ],
    ["a wide cosmetic pen", [extCreatePen(9, { style: 0, width: 2 })]],
    [
      "an unknown end cap",
      [extCreatePen(9, { style: PS_GEOMETRIC | 0x0300, width: 10 })],
    ],
    [
      "an unknown join",
      [extCreatePen(9, { style: PS_GEOMETRIC | 0x3000, width: 10 })],
    ],
    [
      "an unknown pen type",
      [extCreatePen(9, { style: 0x0002_0000, width: 10 })],
    ],
    ["a dashed CreatePen pen", [createPen(9, 1, 10)]],
    [
      "a stroke wider than the picture",
      [
        extCreatePen(9, { style: PS_GEOMETRIC, width: 2_000_000 }),
        select(9),
        ...SQUARE,
        STROKE_PATH,
      ],
    ],
    ["a stroke with no pen selected", [...SQUARE, STROKE_PATH]],
    ["a zero miter limit", [miterLimit(int32Bytes([0]))]],
    ["a miter limit below one", [miterLimit(float32Bytes(0.5))]],
    [
      "a miter limit that is not a number",
      [miterLimit(float32Bytes(Number.NaN))],
    ],
    [
      "an infinite miter limit",
      [miterLimit(float32Bytes(Number.POSITIVE_INFINITY))],
    ],
    ["a union clip path", [...SQUARE, selectClipPath(2)]],
    ["a clip path with no completed path", [selectClipPath(RGN_COPY)]],
    ["a difference clip region", [clipRegion(4, [[0, 0, 10, 10]])]],
    [
      "a clip region of another kind",
      [clipRegion(RGN_COPY, [[0, 0, 10, 10]], { type: 2 })],
    ],
    ["a clip region with no rectangles", [clipRegion(RGN_COPY, [])]],
    ["an empty clip rectangle", [clipRegion(RGN_COPY, [[10, 10, 10, 20]])]],
    [
      "a clip region counting past its data",
      [clipRegion(RGN_COPY, [[0, 0, 10, 10]], { count: 2 })],
    ],
    ["a polyline outside a path", [polylineTo16([[1, 1]])]],
    [
      "a polyline counting past its points",
      [
        BEGIN_PATH,
        moveTo([0, 0]),
        emfRecord(89, NO_BOUNDS, int32Bytes([2]), points16([[1, 1]])),
        END_PATH,
        FILL_PATH,
      ],
    ],
    ["a selected palette", [select(STOCK.defaultPalette)]],
  ])("fail closed for %s", (_name, records) => {
    const drawing = [...SCALED, ...RED_BRUSH, ...SQUARE, FILL_PATH];
    expect(renderEmfSvg(emfFile(drawing))).not.toBeNull();
    expect(renderEmfSvg(emfFile([...drawing, ...records]))).toBeNull();
  });
});

describe("EMF+ artwork without a plain drawing", () => {
  const record = (type: number, flags: number, ...parts: Uint8Array[]) => {
    const data = concat(parts);
    return concat([
      int16Bytes([type, flags]),
      int32Bytes([12 + data.length, data.length]),
      data,
    ]);
  };
  const comment = (...records: Uint8Array[]) => {
    const data = concat([EMF_PLUS, ...records]);
    return emfRecord(70, int32Bytes([data.length]), data);
  };
  const header = (flags: number) =>
    record(0x4001, flags, int32Bytes([0xdbc0_1002, 1, 96, 96]));
  const end = record(0x4002, 0);
  const color = 0xff12_3456;
  const boxes = [10, 20, 30, 40, 50, 60, 10, 20];
  const ellipse = record(
    0x400e,
    0x8000,
    int32Bytes([color]),
    ...[10, 20, 30, 40].map(float32Bytes),
  );
  const rects = record(
    0x400a,
    0xc000,
    int32Bytes([color, 2]),
    int16Bytes(boxes),
  );

  test("record grouping, header mode and coordinate encoding preserve the drawing", () => {
    const origin = { x: 5, y: 7 };
    const svg = renderEmfSvg(
      emfFile([comment(header(0), rects, ellipse, end)], origin),
    );
    expect(svg).toContain(
      '<rect x="5" y="13" width="30" height="40" fill="#123456"/>',
    );
    expect(svg).toContain(
      '<rect x="45" y="53" width="10" height="20" fill="#123456"/>',
    );
    expect(svg).toContain(
      '<ellipse cx="20" cy="33" rx="15" ry="20" fill="#123456"/>',
    );
    const floats = record(
      0x400a,
      0x8000,
      int32Bytes([color, 2]),
      ...boxes.map(float32Bytes),
    );
    const compact = record(
      0x400e,
      0xc000,
      int32Bytes([color]),
      int16Bytes([10, 20, 30, 40]),
    );
    for (const flags of [0, 1])
      expect(
        renderEmfSvg(
          emfFile(
            [comment(header(flags)), comment(floats, compact), comment(end)],
            origin,
          ),
        ),
      ).toBe(svg);
  });

  test("a prefix of a drawing never stands in for the whole picture", () => {
    for (const tail of [
      [],
      [end, ellipse],
      [record(0x402a, 0), end],
      [record(0x400e, 0x4000, int32Bytes([1]), int16Bytes([1, 2, 3, 4])), end],
      [record(0x400a, 0xc000, int32Bytes([color, 3]), int16Bytes(boxes)), end],
      [
        record(
          0x400e,
          0x8000,
          int32Bytes([color]),
          ...[0, 0, Number.NaN, 4].map(float32Bytes),
        ),
        end,
      ],
    ])
      expect(
        renderEmfSvg(emfFile([comment(header(0), rects, ...tail)])),
      ).toBeNull();
  });
});
