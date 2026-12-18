import { describe, expect, test } from "bun:test";

import { parseFontFamilyList, resolveFontFamily } from "../utils/fontResolver";
import {
  createFontsourceFaces,
  cssString,
  type FontsourceFiles,
} from "./fontsourceFaces";

const encode = (text: string) => new TextEncoder().encode(text);

/** A fake `@fontsource/arimo` with a latin and a latin-ext face; the ranges overlap at U+0100. */
const arimoFiles = (reads: string[]): FontsourceFiles => {
  const files = new Map<string, Uint8Array>([
    ["arimo/files/arimo-latin-400-normal.woff", encode("latin")],
    ["arimo/files/arimo-latin-ext-400-normal.woff", encode("ext")],
    [
      "arimo/unicode.json",
      encode(
        JSON.stringify({
          latin: "U+0000-00FF,U+0100",
          "latin-ext": "U+0100-024F",
        }),
      ),
    ],
  ]);
  return {
    read: (packageName, relativePath) => {
      reads.push(`${packageName}/${relativePath}`);
      return files.get(`${packageName}/${relativePath}`) ?? null;
    },
  };
};

describe("createFontsourceFaces", () => {
  test("serves every subset of a face, through the authored-name mapping, cached", () => {
    const reads: string[] = [];
    const faces = createFontsourceFaces(arimoFiles(reads));

    const direct = faces.source.load({
      family: "Arimo",
      bold: false,
      italic: false,
    });
    const mapped = faces.source.load({
      family: "Arial",
      bold: false,
      italic: false,
    });
    const missing = faces.source.load({
      family: "Arimo",
      bold: true,
      italic: false,
    });

    expect(direct.map((bytes) => new TextDecoder().decode(bytes))).toEqual([
      "latin",
      "ext",
    ]);
    expect(mapped).toEqual(direct);
    expect(missing).toEqual([]);
    expect(
      reads.filter((read) => read.endsWith("arimo-latin-400-normal.woff"))
        .length,
    ).toBe(1);
  });

  test("declares each subset under its range minus what a higher-priority subset serves", () => {
    const faces = createFontsourceFaces(arimoFiles([]));

    const css = faces.fontFaceCss({ families: ["Arimo"] });
    const arimoRules = css
      .split("@font-face")
      .filter(
        (rule) =>
          rule.includes('font-family: "Arimo"') &&
          rule.includes("font-weight: 400;"),
      )
      .filter((rule) => rule.includes("font-style: normal"));

    expect(
      arimoRules.map((rule) => /unicode-range: ([^;]+);/u.exec(rule)?.[1]),
    ).toEqual(["U+0000-00FF,U+0100", "U+0101-024F"]);
  });

  test("quotes a family name so it closes exactly one CSS string", () => {
    expect(cssString('a"b\\c\nd')).toBe('"a\\"b\\\\c\\A d"');
  });

  test("orders Arabic fallback ahead of math and symbol fallbacks for Arabic runs in a Latin-only font", () => {
    const files = new Map<string, Uint8Array>([
      ["caladea/files/caladea-latin-400-normal.woff", encode("caladea-latin")],
      ["tinos/files/tinos-latin-400-normal.woff", encode("tinos-latin")],
      ["amiri/files/amiri-arabic-400-normal.woff", encode("amiri-arabic")],
      [
        "noto-sans-symbols-2/files/noto-sans-symbols-2-symbols-400-normal.woff",
        encode("noto-symbols"),
      ],
      [
        "noto-sans-math/files/noto-sans-math-latin-400-normal.woff",
        encode("noto-math"),
      ],
    ]);
    const faces = createFontsourceFaces({
      read: (pkg, rel) => files.get(`${pkg}/${rel}`) ?? null,
    });

    expect(
      faces.preflight({
        family: "Caladea",
        bold: false,
        italic: false,
        script: "Arab",
      }),
    ).toEqual({
      classification: "exact",
      bundledFamily: "Caladea",
    });
    const arabicOrder = faces.source
      .load({
        family: "Caladea",
        bold: false,
        italic: false,
        script: "Arab",
      })
      .map((bytes) => new TextDecoder().decode(bytes));

    const defaultOrder = faces.source
      .load({
        family: "Caladea",
        bold: false,
        italic: false,
      })
      .map((bytes) => new TextDecoder().decode(bytes));

    expect(arabicOrder).toEqual([
      "caladea-latin",
      "amiri-arabic",
      "tinos-latin",
      "noto-symbols",
      "noto-math",
    ]);
    expect(defaultOrder).toEqual([
      "caladea-latin",
      "tinos-latin",
      "amiri-arabic",
      "noto-symbols",
      "noto-math",
    ]);
  });

  test("an italic run takes the slanted Arabic face", () => {
    const files = new Map<string, Uint8Array>([
      ["tinos/files/tinos-latin-400-italic.woff", encode("tinos-italic")],
      ["amiri/files/amiri-arabic-400-normal.woff", encode("amiri-upright")],
      ["amiri/files/amiri-arabic-400-italic.woff", encode("amiri-italic")],
    ]);
    const loaded = createFontsourceFaces({
      read: (pkg, rel) => files.get(`${pkg}/${rel}`) ?? null,
    })
      .source.load({ family: "Tinos", bold: false, italic: true })
      .map((bytes) => new TextDecoder().decode(bytes));
    expect(loaded).toEqual(["tinos-italic", "amiri-italic"]);
  });

  test("resolves an unavailable primary through caller-supplied fallbacks without cross-document cache bleed", () => {
    const files = new Map<string, Uint8Array>([
      ["arimo/files/arimo-latin-400-normal.woff", encode("arimo")],
      ["carlito/files/carlito-latin-400-normal.woff", encode("carlito")],
      ["tinos/files/tinos-latin-400-normal.woff", encode("tinos")],
    ]);
    const faces = createFontsourceFaces({
      read: (pkg, rel) => files.get(`${pkg}/${rel}`) ?? null,
    });
    const decode = (binaries: readonly Uint8Array[]) =>
      binaries.map((bytes) => new TextDecoder().decode(bytes));

    for (const [fallback, bundledFamily] of [
      ["Calibri", "Carlito"],
      ["Times New Roman", "Tinos"],
    ] as const) {
      expect(
        faces.preflight({
          family: "UnavailableSans",
          bold: false,
          italic: false,
          fallbacks: [fallback],
        }),
      ).toEqual({
        classification: "fallback",
        bundledFamily,
      });
    }
    const withCalibriFallback = faces.source.load({
      family: "UnavailableSans",
      bold: false,
      italic: false,
      fallbacks: ["Calibri", "Carlito", "Arial", "sans-serif"],
    });
    const withSerifFallback = faces.source.load({
      family: "UnavailableSans",
      bold: false,
      italic: false,
      fallbacks: ["Times New Roman", "Tinos", "serif"],
    });
    const withoutFallbacks = faces.source.load({
      family: "UnavailableSans",
      bold: false,
      italic: false,
    });

    expect(decode(withCalibriFallback)).toEqual(["carlito", "arimo"]);
    expect(decode(withSerifFallback)).toEqual(["tinos"]);
    expect(decode(withoutFallbacks)).toEqual(["arimo"]);
  });

  test("preserves primary precedence over caller-supplied fallbacks when the primary is available", () => {
    const files = new Map<string, Uint8Array>([
      ["arimo/files/arimo-latin-400-normal.woff", encode("arimo")],
      ["carlito/files/carlito-latin-400-normal.woff", encode("carlito")],
      ["tinos/files/tinos-latin-400-normal.woff", encode("tinos")],
    ]);
    const faces = createFontsourceFaces({
      read: (pkg, rel) => files.get(`${pkg}/${rel}`) ?? null,
    });
    const decode = (binaries: readonly Uint8Array[]) =>
      binaries.map((bytes) => new TextDecoder().decode(bytes));

    expect(
      decode(
        faces.source.load({
          family: "Arial",
          bold: false,
          italic: false,
          fallbacks: ["Calibri", "Carlito", "sans-serif"],
        }),
      ),
    ).toEqual(["arimo"]);
    expect(
      decode(
        faces.source.load({
          family: "Calibri",
          bold: false,
          italic: false,
          fallbacks: ["Times New Roman", "Tinos", "serif"],
        }),
      ),
    ).toEqual(["carlito", "arimo"]);
  });

  for (const [family, bundledFamily, packageName, payload] of [
    ["Segoe UI", "Source Sans 3", "source-sans-3", "source"],
    ["Verdana", "Montserrat", "montserrat", "montserrat"],
  ] as const) {
    test(`preflight maps ${family} to ${bundledFamily} before generic fallbacks`, () => {
      const faces = createFontsourceFaces({
        read: (pkg, file) => {
          if (pkg === "arimo" && file === "files/arimo-latin-400-normal.woff")
            return encode("generic");
          return pkg === packageName &&
            file === `files/${packageName}-latin-400-normal.woff`
            ? encode(payload)
            : null;
        },
      });
      const request = { family, bold: false, italic: false };
      expect(faces.preflight(request)).toEqual({
        classification: "mapped",
        bundledFamily,
      });
      expect(faces.source.load(request)).toEqual([
        encode(payload),
        encode("generic"),
      ]);
      const alternate = resolveFontFamily(family, {
        alternateFontName: "Arial",
      });
      const withAlternate = {
        ...request,
        fallbacks: parseFontFamilyList(alternate.cssFallback).slice(1),
      };
      expect(faces.preflight(withAlternate)).toEqual({
        classification: "fallback",
        bundledFamily: "Arimo",
      });
      expect(faces.source.load(withAlternate)).toEqual([encode("generic")]);
    });
  }

  test("preflight distinguishes authored names sharing the same binaries", () => {
    const reads: string[] = [];
    const faces = createFontsourceFaces(arimoFiles(reads));
    for (const [family, classification] of [
      ["  aRiMo ", "exact"],
      ["Arial", "mapped"],
      ["Tahoma", "fallback"],
      ["sans-serif", "fallback"],
      ["Unregistered Sans Face", "fallback"],
    ] as const) {
      const request = { family, bold: false, italic: false };
      expect(faces.preflight(request)).toEqual({
        classification,
        bundledFamily: "Arimo",
      });
      const readCount = reads.length;
      expect(faces.source.load(request)).toHaveLength(2);
      expect(reads.length).toBe(readCount);
      for (const variant of [
        { ...request, bold: true },
        { ...request, italic: true },
      ]) {
        expect(faces.source.load(variant)).toEqual([]);
        const afterLoad = reads.length;
        expect(faces.preflight(variant)).toEqual({
          classification: "missing",
          bundledFamily: null,
        });
        expect(reads.length).toBe(afterLoad);
      }
    }
  });
});
