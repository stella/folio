import { describe, expect, setDefaultTimeout, test } from "bun:test";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { inflateSync } from "node:zlib";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../../../../test/subprocess";
import { UNDERLINE_STROKES } from "../display-list/build/strokes";
import { underlineThicknessPx } from "../display-list/build/textDecorations";
import { BLACK, DISPLAY_PRIMITIVE_KINDS } from "../display-list/primitives";
import type {
  DisplayFontFace,
  DisplayImageSource,
  DisplayList,
  DisplayPrimitive,
  DisplayVectorPicture,
} from "../display-list/types";
import { formatNumber } from "./objects";
import { displayPointToPdf } from "./pageSpace";
import { type PdfFontSource, writePdf } from "./writePdf";

setDefaultTimeout(subprocessTestTimeout());

const TIMESTAMP = "2026-01-02T03:04:05Z";

const latin1 = (bytes: Uint8Array): string =>
  new TextDecoder("latin1").decode(bytes);

const FACE: DisplayFontFace = {
  family: "Helvetica",
  weight: 400,
  italic: false,
  generic: "sans-serif",
  fallbacks: [],
  fontBoxAscentRatio: 0.9,
  fontBoxDescentRatio: 0.2,
};

const NO_FONTS: PdfFontSource = { load: () => [] };

const PAGE_WIDTH_PX = 816;
const PAGE_HEIGHT_PX = 1056;

const listWith = (primitives: readonly DisplayPrimitive[]): DisplayList => ({
  pages: [
    {
      pageNumber: 1,
      widthPx: PAGE_WIDTH_PX,
      heightPx: PAGE_HEIGHT_PX,
      orientation: "portrait",
      regions: [],
      primitives,
      links: [
        {
          rect: { xPx: 72, yPx: 90, widthPx: 100, heightPx: 20 },
          target: { kind: "external", href: "https://example.com/a?b=1" },
          tooltip: "Example",
        },
        {
          rect: { xPx: 72, yPx: 120, widthPx: 100, heightPx: 20 },
          target: { kind: "page", pageIndex: 0, yPx: 400 },
        },
      ],
      comments: [],
    },
  ],
  fonts: [FACE],
  images: [],
  outline: [
    { title: "One", level: 0, pageIndex: 0, yPx: 100 },
    { title: "One.a", level: 1, pageIndex: 0, yPx: 200 },
    { title: "Two", level: 0, pageIndex: 0, yPx: 300 },
  ],
  metadata: { title: "Fixture", author: "folio" },
  unsupported: [],
});

const textRun = (text: string): DisplayPrimitive => ({
  kind: "glyphRun",
  font: 0,
  fontSizePx: 16,
  color: BLACK,
  xPx: 72,
  baselineYPx: 100,
  text,
  advancesPx: [...text].map(() => 9),
  direction: "ltr",
  kerning: false,
  smallCaps: false,
});

const FIXTURE = listWith([
  {
    kind: "rect",
    rect: { xPx: 10, yPx: 20, widthPx: 100, heightPx: 30 },
    fill: BLACK,
  },
  {
    kind: "line",
    x1Px: 10,
    y1Px: 200,
    x2Px: 300,
    y2Px: 200,
    stroke: { color: BLACK, thicknessPx: 2, pattern: "wavy" },
  },
  textRun("Hello PDF"),
]);

const write = async (list: DisplayList, timestamp = TIMESTAMP) => {
  const result = await writePdf(list, { fonts: NO_FONTS, timestamp });
  if (result.isErr()) {
    throw result.error;
  }
  return result.value;
};

/**
 * Every text stream in the file, decompressed. Image and font-program
 * streams are skipped: their dictionaries name a payload that is not text.
 */
const textStreams = (bytes: Uint8Array): readonly string[] => {
  const text = latin1(bytes);
  const out: string[] = [];
  // The dictionary capture must not run back through an earlier `<<`, or it
  // picks up keys from the objects before this one.
  const pattern = /<<((?:(?!<<)[^])*?)\/Length (\d+)>>\nstream\n/g;
  let match = pattern.exec(text);
  while (match !== null) {
    const [, dict = "", length = "0"] = match;
    const start = match.index + match[0].length;
    if (
      dict.includes("/FlateDecode") &&
      !dict.includes("/Subtype") &&
      !dict.includes("/Length1")
    ) {
      out.push(
        latin1(inflateSync(bytes.subarray(start, start + Number(length)))),
      );
    }
    match = pattern.exec(text);
  }
  return out;
};

/** The page's own stream, told apart by the base matrix it opens with. */
const contentStreamOf = (bytes: Uint8Array): string =>
  textStreams(bytes).find((stream) => stream.includes(" cm\n")) ?? "";

describe("determinism", () => {
  test("two runs with the same timestamp produce identical bytes", async () => {
    const first = await write(FIXTURE);
    const second = await write(FIXTURE);
    expect(first.bytes.length).toBe(second.bytes.length);
    expect(Buffer.from(first.bytes).equals(Buffer.from(second.bytes))).toBe(
      true,
    );
  });

  test("a different timestamp changes the bytes", async () => {
    const first = await write(FIXTURE);
    const second = await write(FIXTURE, "2026-01-02T03:04:06Z");
    expect(Buffer.from(first.bytes).equals(Buffer.from(second.bytes))).toBe(
      false,
    );
  });

  test("stamps the timestamp as a PDF date in UTC", async () => {
    expect(latin1((await write(FIXTURE)).bytes)).toContain(
      "/CreationDate (D:20260102030405+00'00')",
    );
  });

  test("an offset timestamp and the same instant in Z agree byte for byte", async () => {
    const zulu = await write(FIXTURE, "2026-01-02T03:04:05Z");
    const offset = await write(FIXTURE, "2026-01-02T05:04:05+02:00");
    expect(Buffer.from(zulu.bytes).equals(Buffer.from(offset.bytes))).toBe(
      true,
    );
  });

  test("refuses a timestamp that is not an instant", async () => {
    const result = await writePdf(FIXTURE, {
      fonts: NO_FONTS,
      timestamp: "not a date",
    });
    expect(result.isErr()).toBe(true);
  });
});

describe("file structure", async () => {
  const bytes = (await write(FIXTURE)).bytes;
  const text = latin1(bytes);

  test("starts with a 1.7 header and a binary marker", () => {
    expect(text.startsWith("%PDF-1.7\n%")).toBe(true);
    expect(bytes[10]).toBeGreaterThan(127);
  });

  test("ends with startxref and %%EOF", () => {
    expect(text.endsWith("\n%%EOF\n")).toBe(true);
  });

  test("every xref offset resolves to the object it numbers", () => {
    const startxrefAt = text.lastIndexOf("startxref\n");
    expect(startxrefAt).toBeGreaterThan(0);
    const xrefOffset = Number.parseInt(
      text.slice(startxrefAt + "startxref\n".length),
      10,
    );
    expect(text.slice(xrefOffset, xrefOffset + 4)).toBe("xref");

    const headerAt = xrefOffset + "xref\n".length;
    const headerEnd = text.indexOf("\n", headerAt);
    const [, countText = "0"] = text.slice(headerAt, headerEnd).split(" ");
    const count = Number(countText);
    expect(count).toBeGreaterThan(1);

    const entriesStart = headerEnd + 1;
    const ENTRY_BYTES = 20;
    for (let id = 1; id < count; id += 1) {
      const entry = text.slice(
        entriesStart + id * ENTRY_BYTES,
        entriesStart + (id + 1) * ENTRY_BYTES,
      );
      expect(entry.endsWith(" n \n")).toBe(true);
      const offset = Number.parseInt(entry.slice(0, 10), 10);
      expect(text.slice(offset, offset + `${id} 0 obj`.length)).toBe(
        `${id} 0 obj`,
      );
    }
    expect(text.slice(entriesStart, entriesStart + ENTRY_BYTES)).toBe(
      "0000000000 65535 f \n",
    );
  });

  test("the trailer names the catalog, the info dictionary and an /ID", () => {
    expect(text).toContain("/Size ");
    expect(text).toMatch(/\/Root \d+ 0 R/u);
    expect(text).toMatch(/\/Info \d+ 0 R/u);
    expect(text).toMatch(/\/ID \[<[0-9A-F]{64}> <[0-9A-F]{64}>\]/u);
  });

  test("writes the page box in points", () => {
    expect(text).toContain(
      `/MediaBox [0 0 ${PAGE_WIDTH_PX * 0.75} ${PAGE_HEIGHT_PX * 0.75}]`,
    );
  });
});

describe("the y flip", () => {
  test("puts a display-list point at the matching PDF-space point", () => {
    const pageHeightPx = 200;
    expect(displayPointToPdf(pageHeightPx, 0, 0)).toEqual({ x: 0, y: 150 });
    expect(displayPointToPdf(pageHeightPx, 100, 200)).toEqual({ x: 75, y: 0 });
    expect(displayPointToPdf(pageHeightPx, 40, 80)).toEqual({ x: 30, y: 90 });
  });

  test("opens the content stream with the one base matrix and paints in px", async () => {
    const content = contentStreamOf((await write(FIXTURE)).bytes);
    expect(
      content.startsWith(`0.75 0 0 -0.75 0 ${PAGE_HEIGHT_PX * 0.75} cm\n`),
    ).toBe(true);
    // The rect keeps its display-list coordinates: nothing below the base
    // matrix does arithmetic on the page height.
    expect(content).toContain("10 20 100 30 re");
  });

  test("places a link annotation in default user space, not content space", async () => {
    const text = latin1((await write(FIXTURE)).bytes);
    const top = displayPointToPdf(PAGE_HEIGHT_PX, 72, 90);
    const bottom = displayPointToPdf(PAGE_HEIGHT_PX, 172, 110);
    expect(text).toContain(`/Rect [${top.x} ${bottom.y} ${bottom.x} ${top.y}]`);
  });
});

describe("annotations and outline", async () => {
  const text = latin1((await write(FIXTURE)).bytes);

  test("writes an external link as a URI action with no border", () => {
    expect(text).toContain("/Subtype /Link");
    expect(text).toContain("/Border [0 0 0]");
    expect(text).toContain("/S /URI /URI (https://example.com/a?b=1)");
  });

  test("writes a page link as a destination", () => {
    expect(text).toMatch(/\/Dest \[\d+ 0 R \/XYZ null 492 null\]/u);
  });

  test("writes a Unicode DOCX comment beside link annotations", async () => {
    const page = FIXTURE.pages[0]!;
    const commented: DisplayList = {
      ...FIXTURE,
      pages: [
        {
          ...page,
          comments: [
            {
              commentId: 7,
              rects: [{ xPx: 72, yPx: 150, widthPx: 45, heightPx: 16 }],
              contents: "Besøk ✓",
              author: "Åsa",
            },
          ],
        },
      ],
    };
    const pdf = latin1((await write(commented)).bytes);

    expect(pdf).toContain("/Subtype /Link");
    expect(pdf).toContain("/Subtype /Text");
    expect(pdf).toContain("/Contents <FEFF00420065007300F8006B00202713>");
    expect(pdf).toContain("/T <FEFF00C500730061>");
    expect(pdf).toContain("/Name /Comment");
    expect(pdf).toContain("/NM (folio-comment-7)");
  });

  test("nests the outline by level and counts every open node", () => {
    expect(text).toContain("/Type /Outlines");
    // Two roots and one child: the root count is the whole open subtree.
    expect(text).toMatch(/\/Type \/Outlines[^>]*\/Count 3/u);
    expect(text).toMatch(/\/Title <FEFF004F006E0065>[^>]*\/Count 1/u);
  });
});

describe("substitution", () => {
  test("reports a face the source cannot supply instead of throwing", async () => {
    const result = await write(FIXTURE);
    expect(result.substitutions).toEqual([
      {
        family: "Helvetica",
        weight: 400,
        italic: false,
        reason: "the font source supplied no bytes for this face",
      },
    ]);
    expect(latin1(result.bytes)).toContain("/BaseFont /Helvetica");
  });

  test("reports a face whose bytes will not parse", async () => {
    const result = await writePdf(FIXTURE, {
      fonts: { load: () => [new Uint8Array([1, 2, 3, 4])] },
      timestamp: TIMESTAMP,
    });
    if (result.isErr()) {
      throw result.error;
    }
    expect(result.value.substitutions).toHaveLength(1);
    expect(result.value.substitutions[0]?.reason).toContain(
      "font parsing failed",
    );
  });

  test("does not report a face nothing paints", async () => {
    const unused: DisplayList = {
      ...FIXTURE,
      pages: [{ ...FIXTURE.pages[0]!, primitives: [], links: [] }],
    };
    expect((await write(unused)).substitutions).toEqual([]);
  });

  test("chooses the base-14 face from the generic category", async () => {
    const serif: DisplayList = {
      ...FIXTURE,
      fonts: [{ ...FACE, generic: "serif", weight: 700, italic: true }],
    };
    expect(latin1((await write(serif)).bytes)).toContain(
      "/BaseFont /Times-BoldItalic",
    );
  });
});

describe("malformed display lists", () => {
  test("refuses a run whose advances do not match its code points", async () => {
    const broken = listWith([
      {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 12,
        color: BLACK,
        xPx: 0,
        baselineYPx: 0,
        text: "abc",
        advancesPx: [1, 2],
        direction: "ltr",
        kerning: false,
        smallCaps: false,
      },
    ]);
    expect(
      (
        await writePdf(broken, { fonts: NO_FONTS, timestamp: TIMESTAMP })
      ).isErr(),
    ).toBe(true);
  });

  test("refuses a run that names a font outside the table", async () => {
    const broken = listWith([{ ...textRun("x"), font: 7 }]);
    expect(
      (
        await writePdf(broken, { fonts: NO_FONTS, timestamp: TIMESTAMP })
      ).isErr(),
    ).toBe(true);
  });

  test("refuses a document with no pages", async () => {
    expect(
      (
        await writePdf(
          { ...FIXTURE, pages: [] },
          { fonts: NO_FONTS, timestamp: TIMESTAMP },
        )
      ).isErr(),
    ).toBe(true);
  });
});

describe("graphics state", () => {
  test("names one ExtGState per distinct alpha, sorted", async () => {
    const translucent = listWith([
      {
        kind: "rect",
        rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
        fill: { r: 0, g: 0, b: 0, a: 0.5 },
      },
      {
        kind: "opacityGroup",
        opacity: 0.5,
        children: [
          {
            kind: "rect",
            rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
            fill: { r: 0, g: 0, b: 0, a: 0.5 },
          },
        ],
      },
    ]);
    const bytes = (await write(translucent)).bytes;
    const text = latin1(bytes);
    // 0.25 from the nested pair and 0.5 from both the group and the plain
    // fill: the group's alpha multiplies down rather than replacing.
    expect(text).toContain("/GS1 <</Type /ExtGState /ca 0.25 /CA 0.25>>");
    expect(text).toContain("/GS2 <</Type /ExtGState /ca 0.5 /CA 0.5>>");
    expect(text).not.toContain("/GS3");
  });

  test("sets the line width a heavy underline was stroked at", async () => {
    const FONT_SIZE_PX = 16;
    const plainPx = underlineThicknessPx(FONT_SIZE_PX);
    const heavyPx = plainPx * UNDERLINE_STROKES.thick.weight;
    const underline = (thicknessPx: number): DisplayPrimitive => ({
      kind: "line",
      x1Px: 72,
      y1Px: 100,
      x2Px: 172,
      y2Px: 100,
      stroke: { color: BLACK, thicknessPx, pattern: "solid" },
    });

    const heavy = contentStreamOf(
      (await write(listWith([underline(heavyPx)]))).bytes,
    );
    expect(heavy).toContain(`${formatNumber(heavyPx)} w`);
    const plain = contentStreamOf(
      (await write(listWith([underline(plainPx)]))).bytes,
    );
    expect(plain).toContain(`${formatNumber(plainPx)} w`);
    expect(plain).not.toContain(`${formatNumber(heavyPx)} w`);
  });
});

describe("right-to-left runs", () => {
  test("places the first logical code point at the run's right end", async () => {
    const rtl = listWith([
      {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 12,
        color: BLACK,
        xPx: 100,
        baselineYPx: 50,
        text: "abc",
        advancesPx: [10, 20, 30],
        direction: "rtl",
        kerning: false,
        smallCaps: false,
      },
    ]);
    const content = contentStreamOf((await write(rtl)).bytes);
    // The run occupies [100, 160]; logical "a" ends at 160, "b" at 150 and
    // "c" at 130, so their left edges are 150, 130 and 100.
    expect(content).toContain("1 0 0 -1 150 50 Tm");
    expect(content).toContain("1 0 0 -1 130 50 Tm");
    expect(content).toContain("1 0 0 -1 100 50 Tm");
  });

  test("mirrors brackets a stand-in face paints", async () => {
    const bracketed = (direction: "ltr" | "rtl") =>
      listWith([
        {
          kind: "glyphRun",
          font: 0,
          fontSizePx: 12,
          color: BLACK,
          xPx: 100,
          baselineYPx: 50,
          text: "[",
          advancesPx: [10],
          direction,
          kerning: false,
          smallCaps: false,
        },
      ]);
    const shown = async (direction: "ltr" | "rtl") =>
      contentStreamOf((await write(bracketed(direction))).bytes).match(
        /\((.+)\) Tj/u,
      )?.[1];
    expect(await shown("ltr")).toBe("[");
    expect(await shown("rtl")).toBe("]");
  });
});

describe("literal tab handling", () => {
  test("preserves tab spacing and following positions without reporting U+0009 as unencodable", async () => {
    const tabbed = listWith([
      {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 16,
        color: BLACK,
        xPx: 72,
        baselineYPx: 100,
        text: "A\tB",
        advancesPx: [10, 48, 12],
        direction: "ltr",
        kerning: false,
        smallCaps: false,
      },
    ]);
    const result = await write(tabbed);
    expect(result.unencodable).toEqual([]);
    const content = contentStreamOf(result.bytes);
    expect(content).toContain("1 0 0 -1 72 100 Tm\n(A) Tj");
    expect(content).toContain("1 0 0 -1 130 100 Tm\n(B) Tj");
    expect(content).not.toContain("\\011");
  });

  test("keeps real unencodable characters reported alongside a literal tab", async () => {
    const mixed = listWith([
      {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 16,
        color: BLACK,
        xPx: 72,
        baselineYPx: 100,
        text: "A\tř",
        advancesPx: [10, 48, 12],
        direction: "ltr",
        kerning: false,
        smallCaps: false,
      },
    ]);
    const result = await write(mixed);
    expect(result.unencodable.map(({ codePoint }) => codePoint)).toEqual([
      0x159,
    ]);
  });

  test("skips a tab-only run without reporting a font substitution or emitting text operators", async () => {
    const tabOnly = listWith([
      {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 16,
        color: BLACK,
        xPx: 72,
        baselineYPx: 100,
        text: "\t\t",
        advancesPx: [24, 24],
        direction: "ltr",
        kerning: false,
        smallCaps: false,
      },
    ]);
    const result = await write(tabOnly);
    expect(result.substitutions).toEqual([]);
    expect(result.unencodable).toEqual([]);
    expect(contentStreamOf(result.bytes)).not.toContain("BT");
  });
});

/** SOI, a baseline frame header for a 96x64 RGB image, then a scan marker. */
const TINY_JPEG = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x00, 0x40, 0x00, 0x60, 0x03, 0x01,
  0x11, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01, 0xff, 0xda, 0x00, 0x02,
]);

const SAMPLE_BY_KIND = {
  glyphRun: textRun("a"),
  rect: {
    kind: "rect",
    rect: { xPx: 1, yPx: 2, widthPx: 3, heightPx: 4 },
    fill: BLACK,
  },
  line: {
    kind: "line",
    x1Px: 0,
    y1Px: 0,
    x2Px: 10,
    y2Px: 10,
    stroke: { color: BLACK, thicknessPx: 1, pattern: "double" },
  },
  image: {
    kind: "image",
    image: 0,
    rect: { xPx: 5, yPx: 6, widthPx: 20, heightPx: 10 },
    crop: { l: 0.1, t: 0.1, r: 0.1, b: 0.1 },
    opacity: 0.5,
  },
  clipGroup: {
    kind: "clipGroup",
    rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
    regions: [],
    children: [
      {
        kind: "rect",
        rect: { xPx: 1, yPx: 1, widthPx: 2, heightPx: 2 },
        fill: BLACK,
      },
    ],
  },
  rotateGroup: {
    kind: "rotateGroup",
    degrees: 90,
    originXPx: 10,
    originYPx: 20,
    children: [
      {
        kind: "rect",
        rect: { xPx: 1, yPx: 1, widthPx: 2, heightPx: 2 },
        fill: BLACK,
      },
    ],
    regions: [],
  },
  opacityGroup: {
    kind: "opacityGroup",
    opacity: 0.5,
    children: [
      {
        kind: "rect",
        rect: { xPx: 1, yPx: 1, widthPx: 2, heightPx: 2 },
        fill: BLACK,
      },
    ],
  },
  polygon: {
    kind: "polygon",
    points: [
      { xPx: 10, yPx: 20 },
      { xPx: 40, yPx: 20 },
      { xPx: 25, yPx: 50 },
    ],
    fill: BLACK,
  },
  polyline: {
    kind: "polyline",
    points: [
      { xPx: 10, yPx: 20 },
      { xPx: 25, yPx: 50 },
      { xPx: 40, yPx: 20 },
    ],
    stroke: { color: BLACK, thicknessPx: 1, pattern: "solid" },
  },
} as const satisfies Record<DisplayPrimitive["kind"], DisplayPrimitive>;

describe("primitive coverage", () => {
  // Total over the display list's own list of kinds: a kind added there and
  // not painted here fails to compile rather than silently painting nothing.
  test.each(DISPLAY_PRIMITIVE_KINDS)("paints a %s", async (kind) => {
    const list: DisplayList = {
      ...listWith([SAMPLE_BY_KIND[kind]]),
      images: [
        { format: "jpeg", bytes: TINY_JPEG, pixelWidth: 96, pixelHeight: 64 },
      ],
    };
    const content = contentStreamOf((await write(list)).bytes);
    const operators = content.trimEnd().split("\n");
    // More than the base matrix: the primitive reached the page.
    expect(operators.length).toBeGreaterThan(1);
  });

  test("rotates about the given origin", async () => {
    const content = contentStreamOf(
      (await write(listWith([SAMPLE_BY_KIND.rotateGroup]))).bytes,
    );
    expect(content).toContain("0 1 -1 0 30 10 cm");
  });

  test("reflects around the same origin before rotating", async () => {
    const content = contentStreamOf(
      (
        await write(
          listWith([
            {
              ...SAMPLE_BY_KIND.rotateGroup,
              degrees: 0,
              scaleX: -1,
            },
          ]),
        )
      ).bytes,
    );
    expect(content).toContain("-1 0 0 1 20 0 cm");
  });

  test("clips a cropped image and scales it past the destination box", async () => {
    const list: DisplayList = {
      ...listWith([SAMPLE_BY_KIND.image]),
      images: [
        { format: "jpeg", bytes: TINY_JPEG, pixelWidth: 96, pixelHeight: 64 },
      ],
    };
    const content = contentStreamOf((await write(list)).bytes);
    expect(content).toContain("5 6 20 10 re\nW n");
    // A 10% crop on each side scales the full image to 25x12.5 px and puts
    // its top-left at (2.5, 4.75), so the kept region fills the 20x10 box.
    expect(content).toContain("25 0 0 -12.5 2.5 17.25 cm");
    expect(content).toContain("/Im1 Do");
  });
});

describe("images the file cannot represent", () => {
  const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  const UNDRAWABLE = {
    svg: {
      format: "svg",
      bytes: new TextEncoder().encode("<svg/>"),
      pixelWidth: 10,
      pixelHeight: 10,
    },
    png: {
      format: "png",
      bytes: Uint8Array.from(PNG_SIGNATURE),
      pixelWidth: 10,
      pixelHeight: 10,
    },
    jpeg: {
      format: "jpeg",
      bytes: Uint8Array.from([0xff, 0xd8, 0xff, 0xd9]),
      pixelWidth: 10,
      pixelHeight: 10,
    },
    bmp: {
      format: "bmp",
      bytes: Uint8Array.from([0x42, 0x4d]),
      pixelWidth: 10,
      pixelHeight: 10,
    },
  } as const satisfies {
    [Format in DisplayImageSource["format"]]: DisplayImageSource & {
      readonly format: Format;
    };
  };
  const imageAt = (image: number): DisplayPrimitive => ({
    kind: "image",
    image,
    rect: { xPx: 5, yPx: 6, widthPx: 20, heightPx: 10 },
    opacity: 1,
  });

  test.each(Object.values(UNDRAWABLE))(
    "reports a $format it cannot draw on every page that has it and writes the rest",
    async (undrawable) => {
      const base = listWith([]);
      const page = base.pages[0]!;
      const list: DisplayList = {
        ...base,
        images: [
          undrawable,
          { format: "jpeg", bytes: TINY_JPEG, pixelWidth: 96, pixelHeight: 64 },
        ],
        pages: [
          { ...page, primitives: [imageAt(0), textRun("one"), imageAt(1)] },
          { ...page, primitives: [imageAt(1), textRun("two")] },
          {
            ...page,
            primitives: [
              {
                kind: "opacityGroup",
                opacity: 0.5,
                children: [imageAt(0), imageAt(0)],
              },
              textRun("three"),
            ],
          },
        ],
      };

      const { bytes, unsupported } = await write(list);

      const detail = expect.stringMatching(/^image 0: .+/u);
      expect(unsupported).toEqual([
        { construct: "imageFormat", pageIndex: 0, detail },
        { construct: "imageFormat", pageIndex: 2, detail },
      ]);
      // Only the picture that can be drawn is named, so no page refers to an
      // object the file does not hold.
      const drawn = textStreams(bytes).map(
        (stream) => [...stream.matchAll(/\/Im\d+ Do/gu)].length,
      );
      expect(drawn).toEqual([1, 1, 0]);
      expect(textStreams(bytes).every((stream) => stream.includes("BT"))).toBe(
        true,
      );
      expect(latin1(bytes)).not.toContain("undefined");
    },
  );

  test("leaves the graphics state balanced around a picture left out of a group", async () => {
    const image = {
      kind: "image",
      image: 0,
      rect: { xPx: 5, yPx: 6, widthPx: 20, heightPx: 10 },
      crop: { l: 0.1, t: 0.1, r: 0.1, b: 0.1 },
      opacity: 0.5,
    } as const satisfies DisplayPrimitive;
    const { bytes } = await write({
      ...listWith([
        { ...SAMPLE_BY_KIND.clipGroup, children: [image] },
        { ...SAMPLE_BY_KIND.rotateGroup, children: [image] },
        { ...SAMPLE_BY_KIND.opacityGroup, children: [image] },
      ]),
      images: [UNDRAWABLE.svg],
    });
    const operators = contentStreamOf(bytes).split("\n");
    expect(operators.filter((operator) => operator === "q").length).toBe(
      operators.filter((operator) => operator === "Q").length,
    );
    expect(contentStreamOf(bytes)).not.toContain(" Do");
  });

  test("says nothing about an image no page draws", async () => {
    const { unsupported } = await write({
      ...listWith([textRun("a")]),
      images: [UNDRAWABLE.svg],
    });
    expect(unsupported).toEqual([]);
  });
});

const RED = { r: 255, g: 0, b: 0, a: 1 } as const;

/**
 * A picture 40 by 20: a red box over its top left quarter, a word, and a
 * raster, the second image of the table, over its bottom right quarter.
 */
const PICTURE: DisplayVectorPicture = {
  widthPx: 40,
  heightPx: 20,
  marks: [
    {
      kind: "path",
      path: {
        commands: [
          { op: "M", xPx: 0, yPx: 0 },
          { op: "L", xPx: 40, yPx: 0 },
          { op: "L", xPx: 40, yPx: 20 },
          { op: "L", xPx: 0, yPx: 20 },
          { op: "Z" },
        ],
        rule: "evenodd",
      },
      fill: RED,
      clips: [
        {
          commands: [
            { op: "M", xPx: 0, yPx: 0 },
            { op: "L", xPx: 20, yPx: 0 },
            { op: "L", xPx: 20, yPx: 10 },
            { op: "L", xPx: 0, yPx: 10 },
            { op: "Z" },
          ],
          rule: "nonzero",
        },
      ],
    },
    {
      kind: "text",
      run: {
        kind: "glyphRun",
        font: 0,
        fontSizePx: 4,
        color: BLACK,
        xPx: 0,
        baselineYPx: 0,
        text: "word",
        advancesPx: [2, 2, 2, 2],
        direction: "ltr",
        kerning: false,
        smallCaps: false,
      },
      matrix: [1, 0, 0, 1, 2, 18],
      clips: [],
    },
    { kind: "image", image: 1, matrix: [20, 0, 0, 10, 20, 10], clips: [] },
  ],
  omissions: [],
};

/** One pixel wide and two high: blue above green. */
const BLUE_OVER_GREEN = Uint8Array.from([
  0x42, 0x4d, 62, 0, 0, 0, 0, 0, 0, 0, 54, 0, 0, 0, 40, 0, 0, 0, 1, 0, 0, 0, 2,
  0, 0, 0, 1, 0, 24, 0, 0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
  0, 0, 0, 0, 0, 0, 255, 0, 0, 255, 0, 0, 0,
]);

const pictureList = (picture: DisplayVectorPicture): DisplayList => {
  const base = listWith([]);
  const page = base.pages[0]!;
  const image: DisplayPrimitive = {
    kind: "image",
    image: 0,
    // Wider than the picture, which keeps its proportions in the middle.
    rect: { xPx: 100, yPx: 200, widthPx: 600, heightPx: 200 },
    opacity: 1,
  };
  return {
    ...base,
    images: [
      {
        format: "svg",
        bytes: new Uint8Array(),
        pixelWidth: 40,
        pixelHeight: 20,
        vector: { status: "drawn", picture },
      },
      {
        format: "bmp",
        bytes: BLUE_OVER_GREEN,
        pixelWidth: 1,
        pixelHeight: 2,
      },
    ],
    pages: [
      { ...page, primitives: [image] },
      { ...page, primitives: [image, { ...image, opacity: 0.5 }] },
    ],
  };
};

describe("vector pictures", () => {
  test("a picture is written once for every page that draws it", async () => {
    const { bytes, unsupported } = await write(pictureList(PICTURE));
    const file = latin1(bytes);

    expect(unsupported).toEqual([]);
    expect(file.match(/\/Subtype \/Form/gu)).toHaveLength(1);
    expect(file.match(/\/Subtype \/Image/gu)).toHaveLength(1);
    const [content = "", ...pages] = textStreams(bytes);
    expect(pages.map((page) => page.match(/\/Im1 Do/gu)?.length)).toEqual([
      1, 2,
    ]);
    expect(content).toContain("W n");
    expect(content).toContain("f*");
    expect(content).toContain("BT");
    expect(content.match(/^q$/gmu)?.length).toBe(
      content.match(/^Q$/gmu)?.length ?? 0,
    );
  });

  test("a mark's own alpha is painted, fill and outline apart", async () => {
    const [box] = PICTURE.marks;
    if (box?.kind !== "path") {
      throw new Error("expected the picture to start with its box");
    }
    const { bytes } = await write(
      pictureList({
        ...PICTURE,
        marks: [
          {
            ...box,
            fill: { ...RED, a: 0.5 },
            stroke: {
              color: { ...RED, a: 0.25 },
              widthPx: 1,
              cap: "butt",
              join: "miter",
              miterLimit: 4,
            },
          },
        ],
      }),
    );
    const file = latin1(bytes);
    const [content = ""] = textStreams(bytes);

    expect(file).toContain("/ca 0.5 /CA 0.5");
    expect(file).toContain("/ca 0.25 /CA 0.25");
    expect(content.match(/ gs$/gmu)).toHaveLength(2);
  });

  test("what a picture leaves out is reported on every page that draws it", async () => {
    const { unsupported } = await write(
      pictureList({ ...PICTURE, omissions: ["GIF is not PNG or JPEG"] }),
    );
    const detail = "image 0: GIF is not PNG or JPEG";
    expect(unsupported).toEqual([
      { construct: "pictureOmission", pageIndex: 0, detail },
      { construct: "pictureOmission", pageIndex: 1, detail },
    ]);
  });
});

const mutool = Bun.which("mutool");

describe.skipIf(mutool === null)("mutool", () => {
  test("extracts the text of a glyph run painted with a base-14 stand-in", async () => {
    const directory = mkdtempSync(join(tmpdir(), "folio-pdf-"));
    const file = join(directory, "out.pdf");
    await Bun.write(file, (await write(FIXTURE)).bytes);
    const extraction = expectExited(
      runChild([
        mutool ?? "mutool",
        "draw",
        "-F",
        "stext",
        "-o",
        join(directory, "out.xml"),
        file,
      ]),
    );
    expect(extraction.exitCode).toBe(0);
    expect(extraction.stderr).not.toContain("error");
    const extracted = await Bun.file(join(directory, "out.xml")).text();
    const characters = [...extracted.matchAll(/<char c="(.)"/gu)].map(
      ([, character]) => character,
    );
    // A base-14 stand-in is positioned per code point, so the extractor
    // inserts synthetic spaces where the measurer's advances are wider than
    // the stand-in's: the characters and their order are what survive.
    expect(characters.join("").replace(/\s/gu, "")).toBe("HelloPDF");
  });

  test("draws a picture and the raster in it the right way up, in place", async () => {
    const directory = mkdtempSync(join(tmpdir(), "folio-pdf-"));
    const file = join(directory, "out.pdf");
    const raster = join(directory, "out.ppm");
    await Bun.write(file, (await write(pictureList(PICTURE))).bytes);
    const drawn = expectExited(
      // 96 dots to the inch: one pixel of the raster per CSS pixel.
      runChild([
        mutool ?? "mutool",
        "draw",
        "-F",
        "ppm",
        "-r",
        "96",
        "-o",
        raster,
        file,
        "1",
      ]),
    );
    expect(drawn.exitCode).toBe(0);
    const bytes = await Bun.file(raster).bytes();
    const pixelsFrom = bytes.length - PAGE_WIDTH_PX * PAGE_HEIGHT_PX * 3;
    const colorAt = (x: number, y: number) => [
      ...bytes.subarray(
        pixelsFrom + (y * PAGE_WIDTH_PX + x) * 3,
        pixelsFrom + (y * PAGE_WIDTH_PX + x) * 3 + 3,
      ),
    ];

    // The picture is 400 by 200, centred in a box 600 wide from 100: 200 to 600.
    expect(colorAt(190, 250)).toEqual([255, 255, 255]);
    expect(colorAt(210, 250)).toEqual([255, 0, 0]);
    expect(colorAt(410, 250)).toEqual([255, 255, 255]);
    expect(colorAt(500, 310)).toEqual([0, 0, 255]);
    expect(colorAt(500, 390)).toEqual([0, 255, 0]);
    expect(colorAt(610, 350)).toEqual([255, 255, 255]);
  });
});
