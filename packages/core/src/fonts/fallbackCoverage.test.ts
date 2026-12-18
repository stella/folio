/**
 * Every bundled face resolves the characters legal drafts use, through its
 * own subsets or its fallbacks, and the measurer, the PDF writer and the
 * browser's `@font-face` rules agree on which binary serves each one.
 *
 * `@fontsource` cuts each text face to Latin punctuation, so the shapes a
 * draft uses as blanks, bullets and checkboxes (`[●]`, `■`, `☐`), relations
 * and arrows (`≤`, `⇒`), `‡`, the narrow no-break space and, in Lato,
 * Czech and Hungarian letters reach no glyph of the face itself.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

import { BLACK } from "../display-list/primitives";
import type { DisplayFontFace, DisplayList } from "../display-list/types";
import { writePdf } from "../pdf/writePdf";
import { BUNDLED_WEIGHTS, FONTSOURCE_PACKAGES } from "./bundledFonts";
import { createFontsourceFaces } from "./fontsourceFaces";
import { createHeadlessMeasureProvider } from "./headlessMeasure";
import { parseSfnt, type SfntFont } from "./sfnt/parse";
import { toSfntBytes } from "./sfnt/woff";

const FONTS_DIR = path.join(
  import.meta.dir,
  "..",
  "..",
  "..",
  "fonts",
  "fonts",
);

const faces = createFontsourceFaces({
  read: (packageName, relativePath) => {
    const file = path.join(FONTS_DIR, packageName, relativePath);
    return existsSync(file) ? new Uint8Array(readFileSync(file)) : null;
  },
});

/** Symbols, punctuation and letters a Central European legal draft uses. */
const LEGAL_CHARACTERS = [
  ..."•●○■□▪☐☒✓✗§¶–—„“”‚‘’…€£¥°×÷≤≥≠±→←↑↓⇒©®™†‡",
  " ",
  " ",
  ..."áčďéěíňóřšťúůýžÁČĎÉĚÍŇÓŘŠŤÚŮÝŽ",
  ..."äĺľôŕÄĹĽÔŔ",
  ..."ąćęłńśźżĄĆĘŁŃŚŹŻ",
  ..."öüßÖÜ",
  ..."őűŐŰ",
];

const parse = (bytes: Uint8Array): SfntFont => {
  const font = parseSfnt(toSfntBytes(bytes).unwrap());
  return font.unwrap();
};

const VARIANTS = BUNDLED_WEIGHTS.flatMap((weight) =>
  [false, true].map((italic) => ({ bold: weight !== 400, italic })),
);

const hex = (character: string): string =>
  `U+${(character.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}`;

describe("bundled face fallbacks", () => {
  for (const [family, classification] of [
    ["montserrat", "exact"],
    ["Verdana", "mapped"],
  ] as const) {
    test.each(VARIANTS)(
      `loads the packaged Montserrat face for ${family} before generic fallbacks in %o`,
      ({ bold, italic }) => {
        const request = { family, bold, italic };
        expect(faces.preflight(request)).toEqual({
          classification,
          bundledFamily: "Montserrat",
        });
        const font = faces.source
          .load(request)
          .map(parse)
          .find((face) => face.glyphIdFor(0x41) !== 0);
        expect(font?.postScriptName).toMatch(/^Montserrat/);
        expect(font?.postScriptName.includes("Bold")).toBe(bold);
        expect(font?.postScriptName.includes("Italic")).toBe(italic);
      },
    );
  }

  test.each(VARIANTS)(
    "uses the generic text face for missing letters and marks in %o",
    ({ bold, italic }) => {
      const fonts = faces.source
        .load({ family: "Lato", bold, italic })
        .map(parse);
      const fontFor = (codePoint: number) =>
        fonts.find((font) => font.glyphIdFor(codePoint) !== 0)?.postScriptName;

      for (const codePoint of [0x0301, 0x03c9, 0x0416, 0x04e9, 0x1f04]) {
        expect(fontFor(codePoint)).toMatch(/^Arimo/);
      }
      expect(fontFor(0x25cf)).toMatch(/^NotoSansSymbols2/);
    },
  );

  test("every bundled face maps every legal-draft character", () => {
    const missing: string[] = [];
    for (const family of Object.keys(FONTSOURCE_PACKAGES)) {
      for (const { bold, italic } of VARIANTS) {
        const binaries = faces.source.load({ family, bold, italic });
        // A face the family is not cut in (Noto Sans Arabic has no italic)
        // is a substitution, reported elsewhere.
        if (binaries.length === 0) continue;
        const fonts = binaries.map(parse);
        for (const character of LEGAL_CHARACTERS) {
          const codePoint = character.codePointAt(0) ?? 0;
          if (fonts.every((font) => font.glyphIdFor(codePoint) === 0)) {
            missing.push(
              `${family} ${bold ? "bold" : "regular"}${italic ? " italic" : ""} ${hex(character)}`,
            );
          }
        }
      }
    }
    expect(missing).toEqual([]);
  });

  test("the measurer advances a fallback glyph at its own width, not .notdef's", () => {
    const binaries = faces.source.load({
      family: "Arial",
      bold: false,
      italic: false,
    });
    const fonts = binaries.map(parse);
    const serving = fonts.find((font) => font.glyphIdFor(0x25cf) !== 0);
    if (serving === undefined) throw new Error("no binary maps U+25CF");
    const primary = fonts[0];
    if (primary === undefined) throw new Error("Arial has no binary");
    const fontSize = 12;
    // The measurer takes points and answers pixels.
    const fontSizePx = (fontSize * 96) / 72;
    const { provider } = createHeadlessMeasureProvider(faces.source, {
      shaper: null,
    });

    const measured = provider.measureTextWidth("●", {
      fontFamily: "Arial",
      fontSize,
    });

    const expected =
      (serving.advanceWidthFor(serving.glyphIdFor(0x25cf)) * fontSizePx) /
      serving.unitsPerEm;
    const notdef =
      (primary.advanceWidthFor(0) * fontSizePx) / primary.unitsPerEm;
    expect(serving).not.toBe(primary);
    expect(measured).toBeCloseTo(expected, 6);
    expect(measured).not.toBeCloseTo(notdef, 3);
  });

  test("the PDF writer encodes every legal-draft character", async () => {
    const face: DisplayFontFace = {
      family: "Arial",
      weight: 400,
      italic: false,
      generic: "sans-serif",
      fallbacks: [],
      fontBoxAscentRatio: 0.9,
      fontBoxDescentRatio: 0.2,
    };
    const text = LEGAL_CHARACTERS.join("");
    const list: DisplayList = {
      pages: [
        {
          pageNumber: 1,
          widthPx: 816,
          heightPx: 1056,
          orientation: "portrait",
          regions: [],
          primitives: [
            {
              kind: "glyphRun",
              font: 0,
              fontSizePx: 16,
              color: BLACK,
              xPx: 72,
              baselineYPx: 100,
              text,
              advancesPx: [...text].map(() => 8),
              direction: "ltr",
              kerning: false,
              smallCaps: false,
            },
          ],
          links: [],
          comments: [],
        },
      ],
      fonts: [face],
      images: [],
      outline: [],
      metadata: {},
      unsupported: [],
    };

    const written = await writePdf(list, {
      fonts: {
        load: ({ family, weight, italic }) =>
          faces.source.load({ family, bold: weight >= 700, italic }),
      },
      timestamp: "2026-01-02T03:04:05Z",
    });

    expect(written.unwrap().unencodable).toEqual([]);
  });

  test("a page declares each fallback under the code points the face lacks", () => {
    const css = faces.fontFaceCss({ families: ["Arial"] });
    const ranges = css
      .split("@font-face")
      .filter(
        (rule) =>
          rule.includes('font-family: "Arial"') &&
          rule.includes("font-weight: 400;") &&
          rule.includes("font-style: normal"),
      )
      .map((rule) => /unicode-range: ([^;]+);/u.exec(rule)?.[1] ?? "");
    const covers = (range: string, codePoint: number) =>
      range.split(",").some((token) => {
        const [first = "", last = first] = token.replace("U+", "").split("-");
        return (
          codePoint >= Number.parseInt(first, 16) &&
          codePoint <= Number.parseInt(last, 16)
        );
      });

    const latin = ranges.at(0) ?? "";
    const [arabic = "", symbols = "", math = ""] = ranges.slice(-3);
    expect(covers(arabic, 0x0628)).toBe(true);
    expect(covers(symbols, 0x25cf)).toBe(true);
    expect(covers(math, 0x2264)).toBe(true);
    expect(covers(math, 0x2021)).toBe(true);
    // Arimo maps `A` and `•` itself; no fallback claims them.
    expect(covers(latin, 0x41)).toBe(true);
    for (const fallback of [arabic, symbols, math]) {
      expect(covers(fallback, 0x41)).toBe(false);
      expect(covers(fallback, 0x2022)).toBe(false);
    }
    // Only the families a page names carry the fallbacks' bytes.
    expect(
      faces
        .fontFaceCss()
        .split("@font-face")
        .map((rule) => /unicode-range: ([^;]+);/u.exec(rule)?.[1] ?? "")
        .filter((range) => covers(range, 0x25cf)),
    ).toEqual([]);
  });
});
