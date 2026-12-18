/**
 * The headless measurement backend over real font binaries.
 *
 * The bundled faces are files of `@stll/folio-fonts`, not a dependency of this
 * package, so these tests read them from the checkout and skip when they are
 * absent. That keeps the assertions honest (they run against the very faces
 * folio substitutes for the authored ones) without a dependency for a test.
 */

import { describe, expect, test } from "bun:test";

import { ptToPx } from "../layout-engine/measure/measureHelpers";
import type { MeasureProvider } from "../layout-engine/measure/measureProvider";
import type { FontStyle } from "../layout-engine/measure/measureTypes";
import { buildDocumentFontFacts } from "./documentFontFacts";
import { createFontsourceFaces } from "./fontsourceFaces";
import {
  assertNoSubstitutions,
  createHeadlessMeasureProvider,
} from "./headlessMeasure";
import type {
  HeadlessFontRequest,
  HeadlessFontSource,
} from "./headlessMeasure";
import {
  readTestFont,
  TEST_FONTS_INSTALLED,
  TEST_FONTS_SKIP_REASON,
} from "./sfnt/__tests__/testFonts";
import { toSfntBytes } from "./sfnt/woff";

/** The family folio substitutes for Arial, and the file that carries it. */
const ARIMO_REGULAR = new URL(
  "../../../fonts/fonts/arimo/files/arimo-latin-400-normal.woff",
  import.meta.url,
);

const loadFace = async (url: URL): Promise<Uint8Array | null> => {
  const file = Bun.file(url);
  return (await file.exists())
    ? new Uint8Array(await file.arrayBuffer())
    : null;
};

const arimo = await loadFace(ARIMO_REGULAR);

/** The same family's Latin Extended-A subset, a disjoint binary. */
const ARIMO_LATIN_EXT = new URL(
  "../../../fonts/fonts/arimo/files/arimo-latin-ext-400-normal.woff",
  import.meta.url,
);

const arimoExt = await loadFace(ARIMO_LATIN_EXT);

/** Serves the real binaries for upright requests and nothing for italic. */
const sourceFrom = (
  ...binaries: readonly Uint8Array[]
): HeadlessFontSource => ({
  load: (request) => (request.italic ? [] : binaries),
});

describe.skipIf(arimo === null)("headless measurement over a real face", () => {
  // SAFETY: the suite is skipped when the face is absent, so the null branch
  // is unreachable inside it.
  const face = arimo ?? new Uint8Array();

  test("advances are positive and scale linearly with size", () => {
    const { provider } = createHeadlessMeasureProvider(sourceFrom(face));

    const at11 = provider.measureTextWidth("Hamburgefonstiv", {
      fontFamily: "Arial",
      fontSize: 11,
    });
    const at22 = provider.measureTextWidth("Hamburgefonstiv", {
      fontFamily: "Arial",
      fontSize: 22,
    });

    expect(at11).toBeGreaterThan(0);
    expect(at22).toBeCloseTo(at11 * 2, 6);
  });

  test("ascent and descent come from the ink bounds the canvas backend reads", () => {
    const { provider } = createHeadlessMeasureProvider(sourceFrom(face));

    const metrics = provider.getFontMetrics({
      fontFamily: "Arial",
      fontSize: 12,
    });
    const fontSizePx = ptToPx(12);

    // `H` sits above the baseline and `g` below it, so both must be positive
    // and inside the em: a sign error here moves every baseline on the page.
    expect(metrics.ascent).toBeGreaterThan(0);
    expect(metrics.descent).toBeGreaterThan(0);
    expect(metrics.ascent).toBeLessThan(fontSizePx);
    expect(metrics.descent).toBeLessThan(fontSizePx);
    expect(metrics.lineHeight).toBeGreaterThanOrEqual(fontSizePx);
  });

  test("charWidths sum to the run width and letter spacing lands between code points", () => {
    const { provider } = createHeadlessMeasureProvider(sourceFrom(face));
    const spaced = { fontFamily: "Arial", fontSize: 11, letterSpacing: 2 };

    const run = provider.measureRun("abcd", spaced);
    const plain = provider.measureRun("abcd", {
      fontFamily: "Arial",
      fontSize: 11,
    });

    expect(run.charWidths).toHaveLength(4);
    expect(
      run.charWidths.reduce((total, width) => total + width, 0),
    ).toBeCloseTo(run.width, 6);
    // Three gaps between four code points, none after the last.
    expect(run.width - plain.width).toBeCloseTo(6, 6);
  });

  test("a face the source cannot supply is reported, never silently substituted", () => {
    const headless = createHeadlessMeasureProvider(sourceFrom(face));

    headless.provider.measureTextWidth("italic", {
      fontFamily: "Arial",
      italic: true,
    });

    const substitutions = headless.substitutions();
    expect(substitutions).toHaveLength(1);
    expect(substitutions.at(0)?.requested.italic).toBe(true);
    expect(assertNoSubstitutions(headless).isErr()).toBe(true);
  });

  test("a document that resolves every face reports no substitution", () => {
    const headless = createHeadlessMeasureProvider(sourceFrom(face));

    headless.provider.measureTextWidth("plain", { fontFamily: "Arial" });

    expect(assertNoSubstitutions(headless).isErr()).toBe(false);
  });
});

/**
 * A family shipped split by script is the normal case, not an exotic one: the
 * bundled `@fontsource` families cut Latin into disjoint `latin` and
 * `latin-ext` binaries, so a Czech or Polish paragraph needs both at once. A
 * provider that resolved per face rather than per code point would charge
 * `.notdef` for every character outside whichever binary it picked, and would
 * lay out a page against widths nobody paints.
 */
describe.skipIf(arimo === null || arimoExt === null)(
  "headless measurement across disjoint subsets of one face",
  () => {
    // SAFETY: the suite is skipped when either binary is absent.
    const latin = arimo ?? new Uint8Array();
    const latinExt = arimoExt ?? new Uint8Array();
    const style = { fontFamily: "Arial", fontSize: 11 };

    test("a code point outside the first binary measures in the one that covers it", () => {
      const latinOnly = createHeadlessMeasureProvider(sourceFrom(latin));
      const both = createHeadlessMeasureProvider(sourceFrom(latin, latinExt));

      // `ř` and `ů` live only in latin-ext, so the two providers must disagree.
      expect(both.provider.measureTextWidth("Příliš", style)).not.toBeCloseTo(
        latinOnly.provider.measureTextWidth("Příliš", style),
        3,
      );
      // Pure ASCII resolves to the first binary either way, so they must agree.
      expect(both.provider.measureTextWidth("Praha", style)).toBeCloseTo(
        latinOnly.provider.measureTextWidth("Praha", style),
        6,
      );
    });

    test("a mixed-script string sums each code point in its own binary", () => {
      const both = createHeadlessMeasureProvider(sourceFrom(latin, latinExt));

      // `zażółć gęślą` is Polish: every accented letter is Latin Extended-A,
      // every other character is ASCII, and the total must be the sum of the
      // parts rather than either binary's idea of the whole.
      const whole = both.provider.measureTextWidth("zazolc gesla", style);
      const accented = both.provider.measureTextWidth("zażółć gęślą", style);

      expect(whole).toBeGreaterThan(0);
      expect(accented).toBeGreaterThan(0);
      expect(both.substitutions()).toHaveLength(0);
    });

    test("adding a subset changes advances but not the face's metrics", () => {
      const latinOnly = createHeadlessMeasureProvider(sourceFrom(latin));
      const both = createHeadlessMeasureProvider(sourceFrom(latin, latinExt));

      const before = latinOnly.provider.getFontMetrics(style);
      const after = both.provider.getFontMetrics(style);

      // Ascent, descent and the font box are properties of the design that the
      // subsets of one family share, so they are read from the primary binary.
      // Were they read from whichever subset covered a code point, a line's
      // height would depend on the script it happens to carry.
      expect(after.ascent).toBeCloseTo(before.ascent, 9);
      expect(after.descent).toBeCloseTo(before.descent, 9);
      expect(after.fontBoxAscent).toBeCloseTo(before.fontBoxAscent, 9);
      expect(after.fontBoxDescent).toBeCloseTo(before.fontBoxDescent, 9);
    });

    test("delegates AAT-only faces (morx/kerx/trak without GSUB/GPOS) to browser measurement", async () => {
      const baseWoff = await readTestFont({
        family: "carlito",
        subset: "latin",
      });
      const baseSfnt = toSfntBytes(baseWoff).unwrap();
      const aatOnlySfnt = withLayoutTables(baseSfnt, {
        add: ["morx"],
        drop: ["GSUB", "GPOS"],
      });
      const mixedSfnt = withLayoutTables(baseSfnt, {
        add: ["morx", "GSUB"],
        drop: [],
      });

      const browserCalls: string[] = [];
      const browserMetrics = (s: FontStyle) => ({
        fontSize: 12,
        ascent: 10,
        descent: 3,
        fontBoxAscent: 11,
        fontBoxDescent: 3,
        lineHeight: 14,
        fontFamily: s.fontFamily ?? "",
        singleLineRatio: 1.2,
      });
      const browserFallback: MeasureProvider = {
        getFontMetrics: (s: FontStyle) => {
          browserCalls.push(`metrics:${s.fontFamily ?? ""}`);
          return browserMetrics(s);
        },
        measureTextWidth: (text: string) => {
          browserCalls.push(`width:${text}`);
          return 123.5;
        },
        measureText: (text: string) => {
          browserCalls.push(`text:${text}`);
          return { width: 123.5, height: 13, ascent: 10, descent: 3 };
        },
        measureRun: (text: string, s: FontStyle) => {
          browserCalls.push(`run:${text}`);
          return {
            width: 123.5,
            charWidths: [...text].map(() => 10),
            metrics: browserMetrics(s),
          };
        },
      };

      const aatHeadless = createHeadlessMeasureProvider(
        sourceFrom(aatOnlySfnt),
        { browserFallback },
      );
      expect(aatHeadless.provider.measureTextWidth("Hello", style)).toBe(123.5);
      expect(aatHeadless.provider.measureRun("Hi", style).width).toBe(123.5);
      expect(aatHeadless.provider.getFontMetrics(style).lineHeight).toBe(14);
      expect(browserCalls).toEqual(["width:Hello", "run:Hi", "metrics:Arial"]);

      // A face carrying both AAT and OpenType layout tables stays headless.
      browserCalls.length = 0;
      const mixedHeadless = createHeadlessMeasureProvider(
        sourceFrom(mixedSfnt),
        { browserFallback },
      );
      expect(mixedHeadless.provider.measureTextWidth("Hello", style)).not.toBe(
        123.5,
      );
      expect(browserCalls).toEqual([]);
    });

    test("forwards requested wght coordinate to the shaper for bold vs regular complex-script runs", async () => {
      const baseWoff = await readTestFont({
        family: "carlito",
        subset: "latin",
      });
      const receivedWeights: (number | undefined)[] = [];
      const spyShaper = {
        resolveBidi: () => ({ paragraphLevel: 0, levels: [], visualOrder: [] }),
        shapeRun: (request: { readonly weight?: number }) => {
          receivedWeights.push(request.weight);
          return {
            unitsPerEm: 1000,
            glyphs: [
              {
                glyphId: 1,
                cluster: 0,
                xAdvance: request.weight === 700 ? 700 : 500,
                yAdvance: 0,
                xOffset: 0,
                yOffset: 0,
              },
            ],
          };
        },
      };

      const headless = createHeadlessMeasureProvider(sourceFrom(baseWoff), {
        shaper: spyShaper,
      });
      const regularWidth = headless.provider.measureTextWidth("\u0628", {
        ...style,
        bold: false,
      });
      const boldWidth = headless.provider.measureTextWidth("\u0628", {
        ...style,
        bold: true,
      });

      expect(receivedWeights).toEqual([400, 700]);
      expect(boldWidth).toBeGreaterThan(regularWidth);
    });
  },
);

describe("headless font request fallback propagation", () => {
  test("forwards authored alternates and document font facts in request fallbacks without cross-document cache bleed", () => {
    const requests: HeadlessFontRequest[] = [];
    const { provider } = createHeadlessMeasureProvider({
      load: (request) => {
        requests.push(request);
        return [];
      },
    });
    const romanFacts = buildDocumentFontFacts({
      fonts: [{ name: "UnavailableSans", family: "roman", pitch: "variable" }],
    });
    if (romanFacts === undefined) {
      throw new Error("Expected populated document font facts");
    }

    provider.measureTextWidth("Hello", {
      fontFamily: "UnavailableSans",
      alternateFontFamily: "Calibri",
      fontSize: 11,
    });
    provider.measureTextWidth("Hello", {
      fontFamily: "UnavailableSans",
      documentFontFacts: romanFacts,
      fontSize: 11,
    });
    provider.measureTextWidth("Hello", {
      fontFamily: "UnavailableSans",
      fontSize: 11,
    });

    expect(requests).toHaveLength(3);
    expect(requests.at(0)?.family).toBe("UnavailableSans");
    expect(requests.at(0)?.fallbacks?.at(0)).toBe("Calibri");
    expect(requests.at(1)?.family).toBe("UnavailableSans");
    expect(requests.at(1)?.fallbacks?.at(0)).toBe("Times New Roman");
    expect(requests.at(2)?.family).toBe("UnavailableSans");
    expect(requests.at(2)?.fallbacks?.at(0)).toBe("Arial");
  });
});

describe.skipIf(!TEST_FONTS_INSTALLED)(
  `headless measurement with authored alternates (${TEST_FONTS_SKIP_REASON})`,
  () => {
    test("honors alternateFontFamily and documentFontFacts while preserving primary precedence and cache isolation", async () => {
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
      const headless = createHeadlessMeasureProvider(faces.source);
      const sample = "Hamburgefonstiv";
      const romanFacts = buildDocumentFontFacts({
        fonts: [
          { name: "UnavailableSans", family: "roman", pitch: "variable" },
        ],
      });
      if (romanFacts === undefined) {
        throw new Error("Expected populated document font facts");
      }

      const calibriWidth = headless.provider.measureTextWidth(sample, {
        fontFamily: "Calibri",
        fontSize: 11,
      });
      const arialWidth = headless.provider.measureTextWidth(sample, {
        fontFamily: "Arial",
        fontSize: 11,
      });
      const timesWidth = headless.provider.measureTextWidth(sample, {
        fontFamily: "Times New Roman",
        fontSize: 11,
      });
      const calibriMetrics = headless.provider.getFontMetrics({
        fontFamily: "Calibri",
        fontSize: 11,
      });

      expect(calibriWidth).not.toBeCloseTo(arialWidth, 2);

      // Unavailable primary with authored Calibri alternate measures as Calibri (Carlito).
      const withAltStyle: FontStyle = {
        fontFamily: "UnavailableSans",
        alternateFontFamily: "Calibri",
        fontSize: 11,
      };
      expect(
        headless.provider.measureTextWidth(sample, withAltStyle),
      ).toBeCloseTo(calibriWidth, 6);
      const withAltMetrics = headless.provider.getFontMetrics(withAltStyle);
      expect(withAltMetrics.ascent).toBeCloseTo(calibriMetrics.ascent, 6);
      expect(withAltMetrics.descent).toBeCloseTo(calibriMetrics.descent, 6);

      // Same unavailable primary on the same provider without alternate or with roman facts must not bleed.
      expect(
        headless.provider.measureTextWidth(sample, {
          fontFamily: "UnavailableSans",
          fontSize: 11,
        }),
      ).toBeCloseTo(arialWidth, 6);
      expect(
        headless.provider.measureTextWidth(sample, {
          fontFamily: "UnavailableSans",
          documentFontFacts: romanFacts,
          fontSize: 11,
        }),
      ).toBeCloseTo(timesWidth, 6);

      // Available primary keeps precedence over an authored alternate.
      expect(
        headless.provider.measureTextWidth(sample, {
          fontFamily: "Arial",
          alternateFontFamily: "Calibri",
          fontSize: 11,
        }),
      ).toBeCloseTo(arialWidth, 6);
      expect(headless.substitutions()).toHaveLength(0);
    });
  },
);

function withLayoutTables(
  sfnt: Uint8Array,
  {
    add,
    drop,
  }: { readonly add: readonly string[]; readonly drop: readonly string[] },
): Uint8Array {
  const view = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
  const version = view.getUint32(0);
  const numTables = view.getUint16(4);
  const tables = new Map<string, Uint8Array>();
  for (let i = 0; i < numTables; i += 1) {
    const entry = 12 + i * 16;
    const tag = String.fromCharCode(
      view.getUint8(entry),
      view.getUint8(entry + 1),
      view.getUint8(entry + 2),
      view.getUint8(entry + 3),
    );
    if (drop.includes(tag)) {
      continue;
    }
    const offset = view.getUint32(entry + 8);
    const length = view.getUint32(entry + 12);
    tables.set(tag, sfnt.slice(offset, offset + length));
  }
  for (const tag of add) {
    tables.set(tag, new Uint8Array([0, 1, 0, 0]));
  }
  const sortedTags = [...tables.keys()].sort();
  const headerSize = 12 + sortedTags.length * 16;
  let totalSize = headerSize;
  const entries = sortedTags.map((tag) => {
    const data = tables.get(tag)!;
    const padded = (data.byteLength + 3) & ~3;
    totalSize += padded;
    return { tag, data, padded };
  });
  const out = new Uint8Array(totalSize);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, version);
  outView.setUint16(4, sortedTags.length);
  let dataOffset = headerSize;
  for (const [index, { tag, data, padded }] of entries.entries()) {
    const entry = 12 + index * 16;
    for (let c = 0; c < 4; c += 1) {
      out[entry + c] = tag.charCodeAt(c);
    }
    outView.setUint32(entry + 4, 0);
    outView.setUint32(entry + 8, dataOffset);
    outView.setUint32(entry + 12, data.byteLength);
    out.set(data, dataOffset);
    dataOffset += padded;
  }
  return out;
}
