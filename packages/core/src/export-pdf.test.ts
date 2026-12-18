/**
 * The export's handling of the one piece of process-wide state it touches.
 *
 * `MeasureProvider` is ambient: an export installs its own fonts and must give
 * the caller's provider back, on every exit path and without two overlapping
 * exports being able to see each other's fonts. Neither property is visible in
 * an export's output, so nothing else in the suite would notice them breaking.
 */

import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";
import { encodeUtf8 } from "@stll/utf8-boundaries";

import { buildDocxDisplayList, exportDocxToPdf } from "./export-pdf";
import { DEFAULT_FIELD_CLOCK } from "./fields/fieldClock";
import { createFontsourceFaces } from "./fonts/fontsourceFaces";
import type {
  HeadlessFontRequest,
  HeadlessFontSource,
} from "./fonts/headlessMeasure";
import {
  readTestFont,
  TEST_FONTS_INSTALLED,
  TEST_FONTS_SKIP_REASON,
} from "./fonts/sfnt/__tests__/testFonts";
import { canvasMeasureProvider } from "./layout-engine/measure/measureContainer";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "./layout-engine/measure/measureProvider";
import type { MeasureProvider } from "./layout-engine/measure/measureProvider";

const FIXTURE = new URL(
  "../../../tests/visual/fixtures/sample.docx",
  import.meta.url,
);
const COMMENTS_FIXTURE = new URL(
  "../../../tests/visual/fixtures/docx-editor-demo.docx",
  import.meta.url,
);

const NO_FONTS: HeadlessFontSource = { load: () => [] };

beforeEach(() => {
  expect(getMeasureProvider()).toBe(canvasMeasureProvider);
});

afterEach(() => {
  setMeasureProvider(canvasMeasureProvider);
});

/** A provider that is recognisable by identity and never actually measures. */
const markerProvider = (): MeasureProvider => ({
  getFontMetrics: () => ({
    fontSize: 11,
    ascent: 1,
    descent: 1,
    fontBoxAscent: 1,
    fontBoxDescent: 1,
    lineHeight: 1,
    fontFamily: "marker",
    singleLineRatio: 1,
  }),
  measureTextWidth: () => 0,
  measureText: () => ({ width: 0, height: 0, ascent: 1, descent: 1 }),
  measureRun: (text) => ({
    width: 0,
    charWidths: [...text].map(() => 0),
    metrics: {
      fontSize: 11,
      ascent: 1,
      descent: 1,
      fontBoxAscent: 1,
      fontBoxDescent: 1,
      lineHeight: 1,
      fontFamily: "marker",
      singleLineRatio: 1,
    },
  }),
});

describe("exportDocxToPdf and the ambient measurement provider", () => {
  test("preserves editable DOCX comments as native PDF text annotations", async () => {
    const result = await exportDocxToPdf(
      await Bun.file(COMMENTS_FIXTURE).arrayBuffer(),
      {
        fonts: NO_FONTS,
        timestamp: "2026-01-01T00:00:00.000Z",
      },
    );

    expect(result.isErr()).toBe(false);
    if (!result.isErr()) {
      const pdf = new TextDecoder("latin1").decode(result.value.bytes);
      expect(pdf).toContain("/Subtype /Text");
      expect(pdf).toContain("/Name /Comment");
    }
  });

  test("gives the caller's provider back after a successful export", async () => {
    const caller = markerProvider();
    setMeasureProvider(caller);

    await exportDocxToPdf(await Bun.file(FIXTURE).arrayBuffer(), {
      fonts: NO_FONTS,
      timestamp: "2026-01-01T00:00:00.000Z",
    });

    expect(getMeasureProvider()).toBe(caller);
  });

  test("gives it back when the input cannot be parsed", async () => {
    const caller = markerProvider();
    setMeasureProvider(caller);

    const result = await exportDocxToPdf(new Uint8Array([1, 2, 3]).buffer, {
      fonts: NO_FONTS,
      timestamp: "2026-01-01T00:00:00.000Z",
    });

    expect(result.isErr()).toBe(true);
    expect(getMeasureProvider()).toBe(caller);
  });

  test("two overlapping exports do not observe each other's provider", async () => {
    const caller = markerProvider();
    setMeasureProvider(caller);
    const bytes = await Bun.file(FIXTURE).arrayBuffer();

    // Started together and awaited together: without serialisation the second
    // export replaces the first's provider mid-flight, and the first restores
    // while the second is still measuring.
    const [first, second] = await Promise.all([
      exportDocxToPdf(bytes, {
        fonts: NO_FONTS,
        timestamp: "2026-01-01T00:00:00.000Z",
      }),
      exportDocxToPdf(bytes, {
        fonts: NO_FONTS,
        timestamp: "2026-01-01T00:00:00.000Z",
      }),
    ]);

    expect(first.isErr()).toBe(false);
    expect(second.isErr()).toBe(false);
    // Both ran against the same empty source, so identical input must give
    // identical bytes; a provider swapped mid-flight would not.
    if (!first.isErr() && !second.isErr()) {
      expect(
        Buffer.from(second.value.bytes).equals(Buffer.from(first.value.bytes)),
      ).toBe(true);
    }
    expect(getMeasureProvider()).toBe(caller);
  });
});

const PACKAGE_PARTS = {
  "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
};

test.each([
  { name: "an empty header is not reported", root: "hdr", reports: 0 },
  { name: "a part that is no header is", root: "ftr", reports: 1 },
])("$name", async ({ root, reports }) => {
  const main = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
  const zip = new ZipArchive();
  for (const [path, xml] of Object.entries(PACKAGE_PARTS)) {
    zip.set(path, xml);
  }
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>`,
  );
  zip.set("word/header1.xml", `<w:${root} ${main}></w:${root}>`);
  zip.set(
    "word/document.xml",
    `<w:document ${main}><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId7"/></w:sectPr></w:body></w:document>`,
  );

  const result = await exportDocxToPdf((await zip.generate()).buffer, {
    fonts: NO_FONTS,
    timestamp: "2026-01-01T00:00:00.000Z",
  });

  if (result.isErr()) {
    throw result.error;
  }
  expect(result.value.unsupported).toHaveLength(reports);
});

/** A shape group, holding a picture of a format PDF has no image for or not. */
const groupRun = (picture: string): string =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="2000000" cy="1000000"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="500000"/></a:xfrm><a:solidFill><a:srgbClr val="70AD47"/></a:solidFill></wps:spPr></wps:wsp>${picture}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

const GIF_PICTURE = `<pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="500000"/><a:ext cx="500000" cy="500000"/></a:xfrm></pic:spPr></pic:pic>`;

const PAGE_BREAK = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;

/** A three-page document with a shape group on its first and third page. */
const groupedDrawingDocx = async (picture = ""): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.gif"/></Relationships>`,
  );
  zip.set("word/media/image1.gif", encodeUtf8("GIF89a"));
  for (const [path, xml] of Object.entries(PACKAGE_PARTS)) {
    zip.set(path, xml);
  }
  const drawing = `<w:p>${groupRun(picture)}</w:p>`;
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>${drawing}${PAGE_BREAK}<w:p/>${PAGE_BREAK}${drawing}</w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

type MinimalTiffOptions = {
  readonly littleEndian: boolean;
  readonly channels: 3 | 4;
  readonly compression?: number;
};

/** Minimal 2x1 classic TIFF built from scratch for headless PDF export tests. */
const minimalTiff = ({
  littleEndian,
  channels,
  compression = 1,
}: MinimalTiffOptions): Uint8Array => {
  const width = 2;
  const height = 1;
  const entries: { tag: number; type: number; values: number[] }[] = [
    { tag: 256, type: 4, values: [width] },
    { tag: 257, type: 4, values: [height] },
    { tag: 258, type: 3, values: Array.from({ length: channels }, () => 8) },
    { tag: 259, type: 3, values: [compression] },
    { tag: 262, type: 3, values: [2] },
    { tag: 273, type: 4, values: [0] },
    { tag: 274, type: 3, values: [1] },
    { tag: 277, type: 3, values: [channels] },
    { tag: 278, type: 4, values: [height] },
    { tag: 279, type: 4, values: [width * height * channels] },
    { tag: 284, type: 3, values: [1] },
    ...(channels === 4 ? [{ tag: 338, type: 3, values: [2] }] : []),
  ];
  const ifdOffset = 8;
  const bitsOffset = ifdOffset + 2 + entries.length * 12 + 4;
  const pixelOffset = bitsOffset + channels * 2;
  const pixelBytes =
    channels === 4
      ? Uint8Array.from([255, 0, 0, 255, 0, 0, 255, 128])
      : Uint8Array.from([255, 0, 0, 0, 0, 255]);
  const out = new Uint8Array(pixelOffset + pixelBytes.length);
  const view = new DataView(out.buffer);
  out[0] = littleEndian ? 0x49 : 0x4d;
  out[1] = littleEndian ? 0x49 : 0x4d;
  view.setUint16(2, 42, littleEndian);
  view.setUint32(4, ifdOffset, littleEndian);
  view.setUint16(ifdOffset, entries.length, littleEndian);

  for (const [index, entry] of entries.entries()) {
    const pos = ifdOffset + 2 + index * 12;
    view.setUint16(pos, entry.tag, littleEndian);
    view.setUint16(pos + 2, entry.type, littleEndian);
    view.setUint32(pos + 4, entry.values.length, littleEndian);
    if (entry.tag === 258) {
      view.setUint32(pos + 8, bitsOffset, littleEndian);
      for (let channel = 0; channel < channels; channel += 1) {
        view.setUint16(bitsOffset + channel * 2, 8, littleEndian);
      }
    } else if (entry.tag === 273) {
      view.setUint32(pos + 8, pixelOffset, littleEndian);
    } else if (entry.type === 3) {
      view.setUint16(pos + 8, entry.values[0] ?? 0, littleEndian);
    } else {
      view.setUint32(pos + 8, entry.values[0] ?? 0, littleEndian);
    }
  }
  out.set(pixelBytes, pixelOffset);
  return out;
};

const tiffInlineDocx = async (tiffBytes: Uint8Array): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="tif" ContentType="image/tiff"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set("_rels/.rels", PACKAGE_PARTS["_rels/.rels"]);
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.tif"/></Relationships>`,
  );
  zip.set("word/media/image1.tif", tiffBytes);
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="TIFF"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="image1.tif"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

describe("exportDocxToPdf with uncompressed classic TIFF images", () => {
  test.each([true, false])(
    "embeds uncompressed RGB TIFF (littleEndian=%s) without unsupported reports",
    async (littleEndian) => {
      const docx = await tiffInlineDocx(
        minimalTiff({ littleEndian, channels: 3 }),
      );
      const result = await exportDocxToPdf(docx, {
        fonts: NO_FONTS,
        timestamp: "2026-01-01T00:00:00.000Z",
      });
      if (result.isErr()) {
        throw result.error;
      }
      expect(result.value.unsupported).toEqual([]);
      const pdf = new TextDecoder("latin1").decode(result.value.bytes);
      expect(pdf).toContain("/Subtype /Image");
      expect(pdf).toContain("/ColorSpace /DeviceRGB");
      expect(pdf).not.toContain("/SMask");
    },
  );

  test("embeds straight-alpha RGBA TIFF with an /SMask soft mask", async () => {
    const docx = await tiffInlineDocx(
      minimalTiff({ littleEndian: false, channels: 4 }),
    );
    const result = await exportDocxToPdf(docx, {
      fonts: NO_FONTS,
      timestamp: "2026-01-01T00:00:00.000Z",
    });
    if (result.isErr()) {
      throw result.error;
    }
    expect(result.value.unsupported).toEqual([]);
    const pdf = new TextDecoder("latin1").decode(result.value.bytes);
    expect(pdf).toContain("/Subtype /Image");
    expect(pdf).toContain("/ColorSpace /DeviceRGB");
    expect(pdf).toContain("/SMask");
    expect(pdf).toContain("/ColorSpace /DeviceGray");
  });

  test("reports an unsupported compressed TIFF as imageFormat without failing export", async () => {
    const docx = await tiffInlineDocx(
      minimalTiff({ littleEndian: true, channels: 3, compression: 5 }),
    );
    const result = await exportDocxToPdf(docx, {
      fonts: NO_FONTS,
      timestamp: "2026-01-01T00:00:00.000Z",
    });
    if (result.isErr()) {
      throw result.error;
    }
    expect(
      result.value.unsupported.map(({ construct, pageIndex }) => ({
        construct,
        pageIndex,
      })),
    ).toEqual([{ construct: "imageFormat", pageIndex: 0 }]);
  });
});

describe("exportDocxToPdf and a picture PDF cannot represent", () => {
  test("a shape group is drawn, once for both pages that show it", async () => {
    const result = await exportDocxToPdf(await groupedDrawingDocx(), {
      fonts: NO_FONTS,
      timestamp: "2026-01-01T00:00:00.000Z",
    });

    if (result.isErr()) {
      throw result.error;
    }
    expect(result.value.unsupported).toEqual([]);
    const pdf = new TextDecoder("latin1").decode(result.value.bytes);
    expect(pdf.match(/\/Subtype \/Form/gu)).toHaveLength(1);
  });

  test.each([
    { name: "every page", pages: undefined, reported: [0, 2] },
    { name: "the last page alone", pages: [2], reported: [0] },
    { name: "reordered pages", pages: [2, 1, 0], reported: [0, 2] },
    { name: "a page without one", pages: [1], reported: [] },
  ])("reports it by the written page: $name", async ({ pages, reported }) => {
    const result = await exportDocxToPdf(
      await groupedDrawingDocx(GIF_PICTURE),
      {
        fonts: NO_FONTS,
        timestamp: "2026-01-01T00:00:00.000Z",
        ...(pages === undefined ? {} : { pages }),
      },
    );

    if (result.isErr()) {
      throw result.error;
    }
    expect(result.value.pageCount).toBe(pages?.length ?? 3);
    expect(
      result.value.unsupported.map(({ construct, pageIndex }) => ({
        construct,
        pageIndex,
      })),
    ).toEqual(
      reported.map((pageIndex) => ({
        construct: "pictureOmission",
        pageIndex,
      })),
    );
  });
});

type FontTableDocxOptions = {
  readonly fontFamily: string;
  readonly altName?: string;
  readonly familyClass?: "roman" | "swiss" | "modern";
};

const fontTableDocx = async ({
  fontFamily,
  altName,
  familyClass,
}: FontTableDocxOptions): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/></Types>`,
  );
  zip.set("_rels/.rels", PACKAGE_PARTS["_rels/.rels"]);
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>`,
  );
  zip.set(
    "word/fontTable.xml",
    `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:font w:name="${fontFamily}">${altName === undefined ? "" : `<w:altName w:val="${altName}"/>`}${familyClass === undefined ? "" : `<w:family w:val="${familyClass}"/>`}</w:font></w:fonts>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="${fontFamily}" w:hAnsi="${fontFamily}"/><w:sz w:val="22"/></w:rPr><w:t>Hamburgefonstiv</w:t></w:r></w:p></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

describe("exportDocxToPdf and authored w:altName fallbacks", () => {
  test("forwards w:altName fallbacks to both measurement and PDF font selection", async () => {
    const requests: HeadlessFontRequest[] = [];
    const result = await exportDocxToPdf(
      await fontTableDocx({
        fontFamily: "UnavailableSans",
        altName: "Calibri",
      }),
      {
        fonts: {
          load: (request) => {
            requests.push(request);
            return [];
          },
        },
        timestamp: "2026-01-01T00:00:00.000Z",
      },
    );

    if (result.isErr()) {
      throw result.error;
    }
    const matching = requests.filter(
      (request) => request.family === "UnavailableSans",
    );
    // At least one request during headless measurement and one during PDF font selection.
    expect(matching.length).toBeGreaterThanOrEqual(2);
    for (const request of matching) {
      expect(request.fallbacks?.at(0)).toBe("Calibri");
    }
  });

  describe.skipIf(!TEST_FONTS_INSTALLED)(
    `embedded font selection (${TEST_FONTS_SKIP_REASON})`,
    () => {
      test("honors w:altName in measurement and PDF embedding, preserves primary precedence, and avoids cross-document cache bleed", async () => {
        const [arimoWoff, carlitoWoff, tinosWoff] = await Promise.all([
          readTestFont({ family: "arimo", subset: "latin" }),
          readTestFont({ family: "carlito", subset: "latin" }),
          readTestFont({ family: "tinos", subset: "latin" }),
        ]);
        const files = new Map<string, Uint8Array>([
          ["arimo/files/arimo-latin-400-normal.woff", arimoWoff],
          ["carlito/files/carlito-latin-400-normal.woff", carlitoWoff],
          ["tinos/files/tinos-latin-400-normal.woff", tinosWoff],
        ]);
        const faces = createFontsourceFaces({
          read: (pkg, rel) => files.get(`${pkg}/${rel}`) ?? null,
        });
        const timestamp = "2026-01-01T00:00:00.000Z";

        const [
          docWithAlt,
          docCalibri,
          docWithoutAlt,
          docPrimaryWithAlt,
          docArial,
        ] = await Promise.all([
          fontTableDocx({
            fontFamily: "UnavailableSans",
            altName: "Calibri",
            familyClass: "swiss",
          }),
          fontTableDocx({ fontFamily: "Calibri" }),
          fontTableDocx({
            fontFamily: "UnavailableSans",
            familyClass: "swiss",
          }),
          fontTableDocx({ fontFamily: "Arial", altName: "Calibri" }),
          fontTableDocx({ fontFamily: "Arial" }),
        ]);

        // Verify display-list advances match Calibri when w:altName="Calibri" is present.
        const [listWithAlt, listCalibri, listWithoutAlt] = await Promise.all([
          buildDocxDisplayList(docWithAlt, {
            fonts: faces.source,
            clock: DEFAULT_FIELD_CLOCK,
          }),
          buildDocxDisplayList(docCalibri, {
            fonts: faces.source,
            clock: DEFAULT_FIELD_CLOCK,
          }),
          buildDocxDisplayList(docWithoutAlt, {
            fonts: faces.source,
            clock: DEFAULT_FIELD_CLOCK,
          }),
        ]);
        if (
          listWithAlt.isErr() ||
          listCalibri.isErr() ||
          listWithoutAlt.isErr()
        ) {
          throw new Error("Expected headless display list builds to succeed");
        }
        const runAdvancesOf = (list: typeof listWithAlt.value.list) =>
          list.pages
            .at(0)
            ?.primitives.flatMap((primitive) =>
              primitive.kind === "glyphRun" ? [primitive.advancesPx] : [],
            )
            .at(0);
        expect(runAdvancesOf(listWithAlt.value.list)).toEqual(
          runAdvancesOf(listCalibri.value.list),
        );
        expect(runAdvancesOf(listWithAlt.value.list)).not.toEqual(
          runAdvancesOf(listWithoutAlt.value.list),
        );

        // Run all exports against the same FontsourceFaces instance to verify no cache bleed.
        const withAlt = await exportDocxToPdf(docWithAlt, {
          fonts: faces.source,
          timestamp,
        });
        const calibri = await exportDocxToPdf(docCalibri, {
          fonts: faces.source,
          timestamp,
        });
        const withoutAlt = await exportDocxToPdf(docWithoutAlt, {
          fonts: faces.source,
          timestamp,
        });
        const primaryWithAlt = await exportDocxToPdf(docPrimaryWithAlt, {
          fonts: faces.source,
          timestamp,
        });
        const arial = await exportDocxToPdf(docArial, {
          fonts: faces.source,
          timestamp,
        });

        if (
          withAlt.isErr() ||
          calibri.isErr() ||
          withoutAlt.isErr() ||
          primaryWithAlt.isErr() ||
          arial.isErr()
        ) {
          throw new Error("Expected PDF exports to succeed");
        }

        expect(withAlt.value.measurementSubstitutions).toEqual([]);
        expect(withAlt.value.embeddingSubstitutions).toEqual([]);
        expect(withoutAlt.value.measurementSubstitutions).toEqual([]);
        expect(withoutAlt.value.embeddingSubstitutions).toEqual([]);
        expect(primaryWithAlt.value.measurementSubstitutions).toEqual([]);
        expect(primaryWithAlt.value.embeddingSubstitutions).toEqual([]);

        const decode = (bytes: Uint8Array) =>
          new TextDecoder("latin1").decode(bytes);
        const withAltPdf = decode(withAlt.value.bytes);
        const withoutAltPdf = decode(withoutAlt.value.bytes);
        const primaryWithAltPdf = decode(primaryWithAlt.value.bytes);

        // Unavailable primary with w:altName="Calibri" embeds Carlito, matching direct Calibri output.
        expect(withAltPdf).toMatch(/\/BaseFont \/[A-Z]{6}\+Carlito/u);
        expect(withAltPdf).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Arimo/u);
        expect(
          Buffer.from(withAlt.value.bytes).equals(
            Buffer.from(calibri.value.bytes),
          ),
        ).toBe(true);

        // Same unavailable primary without w:altName embeds Arimo, proving no cross-document bleed.
        expect(withoutAltPdf).toMatch(/\/BaseFont \/[A-Z]{6}\+Arimo/u);
        expect(withoutAltPdf).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Carlito/u);

        // Available primary ("Arial") keeps precedence over w:altName="Calibri".
        expect(primaryWithAltPdf).toMatch(/\/BaseFont \/[A-Z]{6}\+Arimo/u);
        expect(primaryWithAltPdf).not.toMatch(
          /\/BaseFont \/[A-Z]{6}\+Carlito/u,
        );
        expect(
          Buffer.from(primaryWithAlt.value.bytes).equals(
            Buffer.from(arial.value.bytes),
          ),
        ).toBe(true);
      });
    },
  );
});
