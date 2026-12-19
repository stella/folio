import { describe, expect, test } from "bun:test";

import type { FontTable } from "@stll/docx-core/model";

import {
  buildDocumentFontFacts,
  documentFontFactsCacheIdentity,
  documentFontInfoOf,
} from "../fonts/documentFontFacts";
import {
  buildFontString,
  getResolvedData,
} from "../layout-engine/measure/measureHelpers";
import {
  CJK_FALLBACK_FONT_FAMILY,
  getGoogleFontEquivalent,
  getGoogleFontsEnabled,
  getGoogleFontsToLoad,
  hasGoogleFontEquivalent,
  isCjkFont,
  orderFallbackStackForScript,
  parseFontFamilyList,
  resolveFontFamily,
  setGoogleFontsEnabled,
} from "./fontResolver";

describe("fontResolver — single-line ratios are derived from real hhea metrics", () => {
  // Expected ratios computed by hand from each font's real `hhea` table:
  // (hheaAscent + |hheaDescent| + hheaLineGap) / unitsPerEm. Measured against
  // real Word rendering (11pt, single spacing) for every font in this table.
  // This locks the facts driving FONT_MAPPINGS — a future edit that
  // hand-writes a different decimal into the table will fail here.
  const verifiedRatios: [font: string, expectedRatio: number][] = [
    ["aptos", 1.2207],
    ["aptos display", 1.2207],
    ["arial", 1.1499],
    ["times new roman", 1.1499],
    ["cg times", 1.1499],
    ["calibri", 1.2207],
    ["cambria", 1.1724],
    ["georgia", 1.1362],
    ["verdana", 1.2153],
    ["tahoma", 1.207],
    ["segoe ui", 1.3301],
    ["montserrat", 1.219],
    ["trebuchet ms", 1.1611],
    ["courier new", 1.1328],
    ["david", 0.9839],
    ["consolas", 1.1709],
    ["comic sans ms", 1.3936],
    ["impact", 1.2197],
    ["symbol", 1.2251],
    ["palatino linotype", 1.3491],
    ["book antiqua", 1.2056],
    ["garamond", 1.1273],
    ["century gothic", 1.2261],
    ["lucida console", 1.0],
    ["arial narrow", 1.1475],
    ["bookman old style", 1.1738],
    ["franklin gothic book", 1.1338],
    ["calibri light", 1.2207],
    ["candara", 1.2207],
    ["constantia", 1.2207],
    ["corbel", 1.2075],
    ["dubai", 1.688],
    ["amiri", 1.758],
    ["frankruehl", 0.9297],
    ["miriam", 1.0049],
  ];

  for (const [font, expectedRatio] of verifiedRatios) {
    test(`${font} → ${expectedRatio}`, () => {
      expect(resolveFontFamily(font).singleLineRatio).toBeCloseTo(
        expectedRatio,
        4,
      );
    });
  }
});

describe("fontResolver — Hebrew document faces", () => {
  test.each([
    ["FrankRuehl", "Frank Ruhl Libre", "serif"],
    ["Miriam", "Miriam Libre", "sans-serif"],
  ])("%s uses a script-compatible fallback", (font, googleFont, category) => {
    const resolved = resolveFontFamily(font);

    expect(resolved.googleFont).toBe(googleFont);
    expect(parseFontFamilyList(resolved.cssFallback)).toEqual(
      expect.arrayContaining([font, googleFont, category]),
    );
  });
});

describe("fontResolver — Aptos falls back to bundled Lato", () => {
  test.each(["Aptos", "Aptos Display"])(
    "%s keeps an Office-compatible fallback",
    (font) => {
      const resolved = resolveFontFamily(font);

      expect(resolved.googleFont).toBe("Lato");
      expect(resolved.cssFallback).toContain("Lato");
      expect(resolved.hasGoogleEquivalent).toBe(true);
    },
  );
});

describe("fontResolver — Verdana falls back to bundled Montserrat", () => {
  test("keeps installed Verdana first, uses Montserrat stand-in, and preserves metrics and fallback coverage", () => {
    const resolved = resolveFontFamily("Verdana");

    expect(resolved.googleFont).toBe("Montserrat");
    expect(resolved.hasGoogleEquivalent).toBe(true);
    expect(resolved.singleLineRatio).toBeCloseTo(1.2153, 4);
    expect(parseFontFamilyList(resolved.cssFallback)).toEqual([
      "Verdana",
      "Montserrat",
      "Arimo",
      "Arial",
      "Amiri",
      "sans-serif",
    ]);
  });

  test("respects an authored alternate ahead of Montserrat while keeping Verdana metrics", () => {
    const resolved = resolveFontFamily("Verdana", {
      alternateFontName: "Calibri",
    });
    const families = parseFontFamilyList(resolved.cssFallback);

    expect(families.slice(0, 2)).toEqual(["Verdana", "Calibri"]);
    expect(families.indexOf("Calibri")).toBeLessThan(
      families.indexOf("Montserrat"),
    );
    expect(resolved.singleLineRatio).toBeCloseTo(1.2153, 4);
  });

  test("respects embedded Verdana ahead of alternates and Montserrat", () => {
    const embeddedFontFamilyMap = new Map([
      ["Verdana", "folio-embedded-doc1-verdana"],
    ]);
    const withoutAlternate = parseFontFamilyList(
      resolveFontFamily("Verdana", { embeddedFontFamilyMap }).cssFallback,
    );
    expect(withoutAlternate.slice(0, 2)).toEqual([
      "folio-embedded-doc1-verdana",
      "Montserrat",
    ]);
    expect(withoutAlternate).not.toContain("Verdana");

    const withAlternate = parseFontFamilyList(
      resolveFontFamily("Verdana", {
        alternateFontName: "Calibri",
        embeddedFontFamilyMap,
      }).cssFallback,
    );
    expect(withAlternate.slice(0, 2)).toEqual([
      "folio-embedded-doc1-verdana",
      "Calibri",
    ]);
    expect(withAlternate).toContain("Montserrat");
    expect(withAlternate).not.toContain("Verdana");
  });
});

describe("fontResolver — David uses a Hebrew serif fallback", () => {
  test("keeps the authored face first and loads Noto Serif Hebrew", () => {
    const resolved = resolveFontFamily("David");

    expect(resolved.googleFont).toBe("Noto Serif Hebrew");
    expect(parseFontFamilyList(resolved.cssFallback).slice(0, 2)).toEqual([
      "David",
      "Noto Serif Hebrew",
    ]);
  });
});

describe("fontResolver — alternate families", () => {
  test("document font facts are a stable snapshot of source font data", () => {
    const fontTable: FontTable = {
      fonts: [
        {
          name: "LedgerFace",
          family: "roman",
          pitch: "variable",
          charset: { val: "00", characterSet: "ANSI" },
        },
      ],
    };
    const sourceFont = fontTable.fonts.at(0);
    if (!sourceFont) {
      throw new Error("Expected one test font");
    }
    const facts = buildDocumentFontFacts(fontTable);
    if (!facts) {
      throw new Error("Expected document font facts");
    }
    const cacheIdentity = documentFontFactsCacheIdentity(facts);

    sourceFont.family = "swiss";
    sourceFont.pitch = "fixed";
    if (sourceFont.charset) {
      sourceFont.charset.val = "02";
    }

    expect(documentFontFactsCacheIdentity(facts)).toBe(cacheIdentity);
    expect("byName" in facts).toBe(false);
    expect(documentFontInfoOf("ledgerface", facts)).toMatchObject({
      family: "roman",
      pitch: "variable",
      charset: { val: "00", characterSet: "ANSI" },
    });
    const fontInfo = documentFontInfoOf("ledgerface", facts);
    expect(Object.isFrozen(fontInfo)).toBe(true);
    expect(Object.isFrozen(fontInfo?.charset)).toBe(true);
    if (fontInfo?.charset) {
      expect(Reflect.set(fontInfo.charset, "val", "02")).toBe(false);
    }
  });

  test("uses font-table family and pitch facts for an unknown authored face", () => {
    const romanFacts = buildDocumentFontFacts({
      fonts: [{ name: "LedgerFace", family: "roman", pitch: "variable" }],
    });
    const fixedFacts = buildDocumentFontFacts({
      fonts: [{ name: "LedgerFace", family: "roman", pitch: "fixed" }],
    });

    const romanFallback = resolveFontFamily("LedgerFace", {
      documentFontFacts: romanFacts,
    }).cssFallback;
    expect(parseFontFamilyList(romanFallback)).toEqual([
      "LedgerFace",
      "Times New Roman",
      "Times",
      "Amiri",
      "serif",
    ]);
    expect(
      parseFontFamilyList(
        resolveFontFamily("LedgerFace", { documentFontFacts: fixedFacts })
          .cssFallback,
      ),
    ).toEqual(["LedgerFace", "Courier New", "Courier", "Amiri", "monospace"]);
    const fontString = buildFontString({
      fontFamily: "LedgerFace",
      documentFontFacts: romanFacts,
    });
    expect(
      parseFontFamilyList(fontString.slice(fontString.indexOf("px ") + 3)),
    ).toEqual(parseFontFamilyList(romanFallback));
  });

  test("falls back to a serif Hangul face for a serif Korean font-table entry", () => {
    const koreanSerif = (
      val: string,
      pitch: "fixed" | "variable" = "variable",
    ) =>
      buildDocumentFontFacts({
        fonts: [
          { name: "LedgerMyeong", family: "roman", pitch, charset: { val } },
        ],
      });
    for (const val of ["81", "82"]) {
      const resolved = resolveFontFamily("LedgerMyeong", {
        documentFontFacts: koreanSerif(val),
      });
      expect(parseFontFamilyList(resolved.cssFallback)).toEqual([
        "LedgerMyeong",
        "Batang",
        "바탕",
        "Noto Serif KR",
        "Amiri",
        "serif",
      ]);
      expect(resolved.googleFont).toBe("Noto Serif KR");
    }
    // The measurer builds its font string from the same stack.
    const hangulFacts = koreanSerif("81");
    if (!hangulFacts) {
      throw new Error("Expected document font facts");
    }
    const fontString = buildFontString({
      fontFamily: "LedgerMyeong",
      documentFontFacts: hangulFacts,
    });
    expect(
      parseFontFamilyList(fontString.slice(fontString.indexOf("px ") + 3)),
    ).toContain("Noto Serif KR");

    // A sans, fixed-pitch or non-Korean entry keeps its class fallback.
    const unchanged = [
      buildDocumentFontFacts({
        fonts: [
          {
            name: "LedgerMyeong",
            family: "swiss",
            pitch: "variable",
            charset: { val: "81" },
          },
        ],
      }),
      koreanSerif("81", "fixed"),
      koreanSerif("80"),
    ];
    for (const documentFontFacts of unchanged) {
      expect(
        parseFontFamilyList(
          resolveFontFamily("LedgerMyeong", { documentFontFacts }).cssFallback,
        ),
      ).not.toContain("Noto Serif KR");
    }
  });

  const latinFace = {
    name: "LedgerFace",
    family: "swiss",
    pitch: "variable",
    charset: { val: "00" },
    panose1: "020b0604020202020204",
    sig: { usb0: "00000007" },
  } as const;

  for (const [family, panose1, fallback] of [
    ["swiss", latinFace.panose1, "Calibri"],
    ["roman", "02050604020202020204", "Cambria"],
  ] as const) {
    test(`uses consistent faces and metrics for a classified ${family} font`, () => {
      const documentFontFacts = buildDocumentFontFacts({
        fonts: [{ ...latinFace, family, panose1 }],
      });
      const name = latinFace.name;
      const resolved = resolveFontFamily(name, { documentFontFacts });
      const expected = resolveFontFamily(fallback);
      expect(parseFontFamilyList(resolved.cssFallback)).toEqual([
        name,
        ...parseFontFamilyList(expected.cssFallback),
      ]);
      expect(resolved.googleFont).toBeNull();
      expect(getResolvedData(name, { documentFontFacts }).singleLineRatio).toBe(
        expected.singleLineRatio,
      );
      const arabic = resolveFontFamily(name, {
        documentFontFacts,
        script: "Arab",
      });
      expect(parseFontFamilyList(arabic.cssFallback).slice(0, 3)).toEqual([
        name,
        "Amiri",
        fallback,
      ]);
    });
  }

  test("keeps ambiguous classifications out of the classified font cache", () => {
    const name = latinFace.name;
    const classified = buildDocumentFontFacts({ fonts: [latinFace] });
    expect(
      getResolvedData(name, { documentFontFacts: classified }).cssFallback,
    ).toContain("Carlito");
    const fixed = { ...latinFace, pitch: "fixed" } as const;
    expect(
      documentFontFactsCacheIdentity(
        buildDocumentFontFacts({ fonts: [fixed] }),
      ),
    ).toBe(
      documentFontFactsCacheIdentity(
        buildDocumentFontFacts({ fonts: [{ ...fixed, sig: {} }] }),
      ),
    );
    for (const changes of [
      { pitch: "fixed" },
      { charset: { val: "cc" } },
      { family: "roman" },
      { sig: { usb0: "00008003" } },
      { sig: { usb0: "00000004" } },
      { panose1: "02050604020202020204" },
      { sig: { usb0: "7invalid" } },
      { panose1: "020b" },
      { panose1: "00000000000000000000" },
    ] as const) {
      const documentFontFacts = buildDocumentFontFacts({
        fonts: [{ ...latinFace, ...changes }],
      });
      expect(
        getResolvedData(name, { documentFontFacts }).cssFallback,
      ).not.toContain("Carlito");
      expect(documentFontFactsCacheIdentity(documentFontFacts)).not.toBe(
        documentFontFactsCacheIdentity(classified),
      );
      expect(getResolvedData(name, { documentFontFacts }).singleLineRatio).toBe(
        getResolvedData(name).singleLineRatio,
      );
    }
  });

  test("preserves embedded, known and alternate faces before classified substitutes", () => {
    const documentFontFacts = buildDocumentFontFacts({
      fonts: [latinFace, { ...latinFace, name: "Arial" }],
    });
    const name = latinFace.name;
    const embedded = resolveFontFamily(name, {
      documentFontFacts,
      embeddedFontFamilyMap: new Map([[name, "embedded-face"]]),
    });
    expect(parseFontFamilyList(embedded.cssFallback).at(0)).toBe(
      "embedded-face",
    );
    expect(embedded.cssFallback).not.toContain("Carlito");
    expect(resolveFontFamily("Arial", { documentFontFacts })).toEqual(
      resolveFontFamily("Arial"),
    );
    const alternate = resolveFontFamily(name, {
      documentFontFacts,
      alternateFontName: "Times New Roman",
    });
    expect(parseFontFamilyList(alternate.cssFallback).at(1)).toBe(
      "Times New Roman",
    );
  });

  test("tries an alternate immediately after a mapped primary", () => {
    const resolved = resolveFontFamily("Calibri", {
      alternateFontName: "Times New Roman",
    });
    const families = parseFontFamilyList(resolved.cssFallback);

    expect(families.slice(0, 2)).toEqual(["Calibri", "Times New Roman"]);
    expect(resolved.singleLineRatio).toBeCloseTo(1.2207, 4);
  });

  test("uses alternate metrics when the primary is unknown", () => {
    const resolved = resolveFontFamily("Unknown Brand Face", {
      alternateFontName: "Cambria",
    });

    expect(parseFontFamilyList(resolved.cssFallback).slice(0, 2)).toEqual([
      "Unknown Brand Face",
      "Cambria",
    ]);
    expect(resolved.singleLineRatio).toBeCloseTo(1.1724, 4);
    expect(resolved.googleFont).toBe("Caladea");
  });

  test("treats a comma-containing alternate as one font name", () => {
    const families = parseFontFamilyList(
      resolveFontFamily("Unknown Brand Face", {
        alternateFontName: "Name A, Name B",
      }).cssFallback,
    );

    expect(families.slice(0, 2)).toEqual([
      "Unknown Brand Face",
      "Name A, Name B",
    ]);
  });

  test("keeps an embedded primary ahead of its alternate", () => {
    const embeddedFontFamilyMap = new Map([
      ["Brand Face", "folio-embedded-doc1-brand"],
    ]);
    const families = parseFontFamilyList(
      resolveFontFamily("Brand Face", {
        alternateFontName: "Calibri",
        embeddedFontFamilyMap,
      }).cssFallback,
    );
    expect(families.slice(0, 2)).toEqual([
      "folio-embedded-doc1-brand",
      "Calibri",
    ]);
    expect(families).not.toContain("Brand Face");
  });

  test("canvas shorthand preserves style order and leaves small caps to the painter", () => {
    const fontFamily = "Arial";
    const fallback = resolveFontFamily(fontFamily).cssFallback;
    for (const italic of [false, true]) {
      for (const bold of [false, true]) {
        const font = buildFontString({
          fontFamily,
          fontSize: 12,
          italic,
          bold,
          fontVariant: "small-caps",
        });
        expect(font).toBe(
          [italic && "italic", bold && "700", "16px", fallback]
            .filter(Boolean)
            .join(" "),
        );
      }
    }
  });

  test("includes the alternate in the measurement font string", () => {
    const font = buildFontString({
      fontFamily: "Unknown Brand Face",
      alternateFontFamily: "Times New Roman",
      fontSize: 10,
    });

    expect(parseFontFamilyList(font.slice(font.indexOf("px ") + 3))).toEqual(
      expect.arrayContaining(["Unknown Brand Face", "Times New Roman"]),
    );
  });

  test("keeps resolved metric cache entries distinct by alternate", () => {
    const withoutAlternate = getResolvedData("Unknown Cache Face");
    const withArial = getResolvedData("Unknown Cache Face", {
      alternateFontFamily: "Arial",
    });
    const withCambria = getResolvedData("Unknown Cache Face", {
      alternateFontFamily: "Cambria",
    });

    expect(withoutAlternate.singleLineRatio).toBeCloseTo(1.15, 4);
    expect(withArial.singleLineRatio).toBeCloseTo(1.1499, 4);
    expect(withCambria.singleLineRatio).toBeCloseTo(1.1724, 4);
    expect(withArial.cssFallback).not.toBe(withCambria.cssFallback);
  });
});

describe("fontResolver — legacy Times-compatible faces", () => {
  test("CG Times uses Times New Roman metrics and CSS fallback", () => {
    const resolved = resolveFontFamily("CG Times");

    expect(resolved.originalFont).toBe("CG Times");
    expect(resolved.googleFont).toBe("Tinos");
    expect(resolved.cssFallback.startsWith('"Times New Roman", Tinos')).toBe(
      true,
    );
    expect(getResolvedData("CG Times").singleLineRatio).toBeCloseTo(1.1499, 4);
  });
});

describe("fontResolver — previously wrong ratios are corrected and reach consumers", () => {
  // These fonts hand-transcribed a ratio that dropped or mis-stated the line
  // gap; the corrected values come from the real hhea metrics above. Assert
  // through `getResolvedData` (the layout engine's public resolution path,
  // also used by `measureContainer.ts`) to prove the fix reaches consumers,
  // not just the raw `resolveFontFamily` call.
  const correctedCases: [font: string, correctedRatio: number][] = [
    ["cambria", 1.1724], // was hand-transcribed 1.2676 — wrong by 8%
    ["palatino linotype", 1.3491], // was hand-transcribed 1.0259 — wrong by 31%
    ["arial", 1.1499], // fixed in a prior revision; still exercised here
    ["book antiqua", 1.2056], // was hand-transcribed 1.0259 — wrong by 17%
    ["garamond", 1.1273], // replaces the unverified 1.068 legacy value
    ["century gothic", 1.2261], // was hand-transcribed 1.1611 — wrong by 6%
    ["trebuchet ms", 1.1611], // was hand-transcribed 1.1431 — wrong
    ["consolas", 1.1709], // was hand-transcribed 1.1626 — wrong
    ["lucida console", 1.0], // was hand-transcribed 1.1387 — wrong by 14%
  ];

  for (const [font, correctedRatio] of correctedCases) {
    test(`${font} resolves to the corrected ratio via getResolvedData`, () => {
      expect(getResolvedData(font).singleLineRatio).toBeCloseTo(
        correctedRatio,
        4,
      );
    });
  }
});

describe("fontResolver — faces without a readable font file carry a measured ratio", () => {
  // These ship with the office suite rather than as a font file this repository
  // can read hhea metrics from, so the ratio comes from a measured line pitch.
  // They are far above the 1.15 default, which is what makes them worth pinning.
  const measuredCases: [font: string, ratio: number][] = [
    ["helvetica", 1.2],
    ["simplified arabic", 1.6582],
    ["sakkal majalla", 1.3964],
  ];

  for (const [font, ratio] of measuredCases) {
    test(`${font} resolves to its measured ratio`, () => {
      expect(getResolvedData(font).singleLineRatio).toBeCloseTo(ratio, 4);
    });
  }
});

describe("fontResolver — unverified legacy fonts are left unchanged", () => {
  // The original face is not available here to read hhea metrics from, so its
  // hand-transcribed ratio stays unchanged until a verified source is available.
  const legacyCases: [font: string, unchangedRatio: number][] = [
    ["lucida sans", 1.1655],
  ];

  for (const [font, unchangedRatio] of legacyCases) {
    test(`${font} keeps its legacy ratio`, () => {
      expect(resolveFontFamily(font).singleLineRatio).toBeCloseTo(
        unchangedRatio,
        4,
      );
    });
  }
});

describe("fontResolver — Japanese Mincho/Gothic carry the measured East-Asian line height", () => {
  // Word font-links CJK glyphs to the default East-Asian face and uses its
  // taller single-line height; measured against real Word on a non-grid
  // Japanese document (10.5pt body → 13.68pt line pitch ≈ 1.303×). The value
  // is approximate for the CJK long tail (Yu Mincho renders ≈1.60 when
  // actually installed); these families all share the MS Mincho/Gothic default.
  const measuredJpFaces = [
    "MS Mincho",
    "MS Gothic",
    "ＭＳ 明朝",
    "ＭＳ Ｐ明朝",
    "ＭＳ ゴシック",
    "ＭＳ Ｐゴシック",
    // Romanized/native aliases sharing the MS Mincho/Gothic entries.
    "Yu Mincho",
    "Yu Gothic",
    "游明朝",
    "游ゴシック",
    "Meiryo",
  ];

  for (const face of measuredJpFaces) {
    test(`${face} → 1.303`, () => {
      expect(resolveFontFamily(face).singleLineRatio).toBeCloseTo(1.303, 4);
    });
  }

  test("the CJK line-height fallback family resolves to the measured ratio via getResolvedData", () => {
    // measureParagraph resolves the fallback through getResolvedData, so the
    // constant must land on the measured 1.303 entry through that path too.
    expect(
      getResolvedData(CJK_FALLBACK_FONT_FAMILY).singleLineRatio,
    ).toBeCloseTo(1.303, 4);
  });

  test("the CJK long tail keeps the default ratio until measured", () => {
    for (const face of ["SimSun", "SimHei", "宋体", "Malgun Gothic", "바탕"]) {
      expect(resolveFontFamily(face).singleLineRatio).toBeCloseTo(1.15, 4);
    }
  });
});

describe("fontResolver — isCjkFont classifies East-Asian faces", () => {
  // True only for mapped CJK entries (direct or via romanized alias); Latin
  // faces and unmapped families are false so the measurer falls back to
  // CJK_FALLBACK_FONT_FAMILY for them.
  const cjkFaces = [
    "MS Mincho",
    "ms gothic",
    "ＭＳ Ｐ明朝",
    "SimSun",
    "宋体",
    "微軟正黑體",
    "Malgun Gothic",
    "굴림",
    "Yu Mincho",
    "Meiryo",
  ];
  const nonCjkFaces = [
    "Arial",
    "Century",
    "Calibri",
    "Times New Roman",
    "Garamond",
    "Unknown Face",
  ];

  for (const face of cjkFaces) {
    test(`${face} is CJK`, () => {
      expect(isCjkFont(face)).toBe(true);
    });
  }

  for (const face of nonCjkFaces) {
    test(`${face} is not CJK`, () => {
      expect(isCjkFont(face)).toBe(false);
    });
  }
});

describe("fontResolver — native CJK theme typefaces map to matched Noto fonts", () => {
  // The names `applyThemeFontLang` writes into the empty `<a:ea>` slot are the
  // native typeface names from `theme1.xml`, not the romanized ones. Each must
  // resolve to the matching Noto family so measurement and rendering agree, as
  // Japanese already does. (folio bundles no CJK webfonts; the Noto family is a
  // CSS fallback token that resolves to the viewer's OS face when present.)
  const nativeCases: [string, string][] = [
    // Simplified Chinese
    ["宋体", "Noto Serif SC"],
    ["黑体", "Noto Sans SC"],
    ["微软雅黑", "Noto Sans SC"],
    ["等线", "Noto Sans SC"],
    ["仿宋", "Noto Serif SC"],
    ["楷体", "Noto Serif SC"],
    // Traditional Chinese
    ["新細明體", "Noto Serif TC"],
    ["細明體", "Noto Serif TC"],
    ["微軟正黑體", "Noto Sans TC"],
    ["標楷體", "Noto Serif TC"],
    // Korean
    ["맑은 고딕", "Noto Sans KR"],
    ["굴림", "Noto Sans KR"],
    ["돋움", "Noto Sans KR"],
    ["바탕", "Noto Serif KR"],
    ["궁서", "Noto Serif KR"],
    // Japanese native (full-width) — Phase 2 theme path writes these.
    ["ＭＳ 明朝", "Noto Serif JP"],
    ["ＭＳ ゴシック", "Noto Sans JP"],
  ];

  for (const [name, font] of nativeCases) {
    test(`${name} → ${font}`, () => {
      const resolved = resolveFontFamily(name);
      expect(resolved.googleFont).toBe(font);
      expect(resolved.hasGoogleEquivalent).toBe(true);
      expect(getGoogleFontEquivalent(name)).toBe(font);
    });
  }
});

describe("fontResolver — Google Fonts compatibility toggle", () => {
  test("suppresses Google font equivalents without changing local fallback stacks", () => {
    const before = getGoogleFontsEnabled();
    setGoogleFontsEnabled(false);

    try {
      const resolved = resolveFontFamily("Calibri");

      expect(getGoogleFontsEnabled()).toBe(false);
      expect(resolved.googleFont).toBeNull();
      expect(resolved.hasGoogleEquivalent).toBe(false);
      expect(resolved.cssFallback).toContain("Carlito");
      expect(getGoogleFontEquivalent("Calibri")).toBeNull();
      expect(hasGoogleFontEquivalent("Calibri")).toBe(false);
      expect(getGoogleFontsToLoad(["Calibri", "Cambria"])).toEqual([]);
    } finally {
      setGoogleFontsEnabled(before);
    }
  });
});

test.each(["Symbol", "Cambria Math"])(
  "%s has its own line height but no web font to stand in",
  (name) => {
    expect(hasGoogleFontEquivalent(name)).toBe(false);
    expect(resolveFontFamily(name).hasGoogleEquivalent).toBe(false);
  },
);

describe("fontResolver — embedded-font family scoping", () => {
  test("owned maps keep interleaved editor measurement and resolution independent", () => {
    const fonts = ["Calibri", "My Brand Sans"];
    const first = new Map(
      fonts.map((font) => [font, `folio-embedded-doc1-${font}`]),
    );
    const second = new Map(
      fonts.map((font) => [font, `folio-embedded-doc2-${font}`]),
    );
    // The old fixture exercised one active singleton at a time. Interleave
    // both owned maps and the host to catch cross-editor cache contamination.
    for (const embeddedFontFamilyMap of [
      first,
      second,
      first,
      undefined,
      second,
    ]) {
      for (const font of fonts) {
        const expected = embeddedFontFamilyMap?.get(font) ?? font;
        const options = { embeddedFontFamilyMap };
        const resolved = resolveFontFamily(font, options);
        expect(parseFontFamilyList(resolved.cssFallback).at(0)).toBe(expected);
        expect(getResolvedData(font, options).cssFallback).toBe(
          resolved.cssFallback,
        );
      }
    }
  });

  test("an absent font resolves with the authored family", () => {
    const embeddedFontFamilyMap = new Map([
      ["My Brand Sans", "folio-embedded-doc1-brand"],
    ]);
    expect(
      parseFontFamilyList(
        resolveFontFamily("Calibri", { embeddedFontFamilyMap }).cssFallback,
      ).at(0),
    ).toBe("Calibri");
  });

  test("an embedded alternate uses the same editor's map", () => {
    const embeddedFontFamilyMap = new Map([
      ["Cambria", "folio-embedded-doc1-Cambria"],
    ]);
    expect(
      parseFontFamilyList(
        resolveFontFamily("Brand", {
          alternateFontName: "Cambria",
          embeddedFontFamilyMap,
        }).cssFallback,
      ).slice(0, 2),
    ).toEqual(["Brand", "folio-embedded-doc1-Cambria"]);
  });
});

describe("fontResolver — romanized CJK aliases resolve to the native entry", () => {
  // Word writes the romanized name in run `rFonts`; it must land on the same
  // Noto family + serif/sans category as the native theme name.
  const aliasCases: [string, string, "serif" | "sans-serif"][] = [
    ["SimSun", "Noto Serif SC", "serif"],
    ["Microsoft YaHei", "Noto Sans SC", "sans-serif"],
    ["DengXian", "Noto Sans SC", "sans-serif"],
    ["PMingLiU", "Noto Serif TC", "serif"],
    ["Microsoft JhengHei", "Noto Sans TC", "sans-serif"],
    ["Batang", "Noto Serif KR", "serif"],
    ["Malgun Gothic", "Noto Sans KR", "sans-serif"],
    ["MS Mincho", "Noto Serif JP", "serif"],
    ["Meiryo", "Noto Sans JP", "sans-serif"],
    ["Yu Mincho", "Noto Serif JP", "serif"],
  ];

  for (const [name, font, category] of aliasCases) {
    test(`${name} → ${font} (${category})`, () => {
      const resolved = resolveFontFamily(name);
      expect(resolved.googleFont).toBe(font);
      expect(resolved.hasGoogleEquivalent).toBe(true);
      // A serif Noto family means the run will render with a serif fallback,
      // which is what the serif/sans split must preserve.
      const isSerif = /Noto Serif/u.test(resolved.googleFont ?? "");
      expect(isSerif).toBe(category === "serif");
      expect(hasGoogleFontEquivalent(name)).toBe(true);
    });
  }
});

describe("fontResolver — unmapped native serif faces stay serif", () => {
  // `detectFontCategory` must keep a 明朝/明體/宋 face serif even with no direct
  // mapping, so the generic fallback tail is `serif`, not `sans-serif`.
  for (const name of ["源ノ明朝", "未知明體", "某宋体变体"]) {
    test(`${name} falls back to a serif stack`, () => {
      const resolved = resolveFontFamily(name);
      expect(resolved.cssFallback.endsWith("serif")).toBe(true);
      expect(resolved.cssFallback.includes("sans-serif")).toBe(false);
    });
  }
});

describe("fontResolver — aliased families keep the authored name first", () => {
  // Meiryo / Yu Gothic / Yu Mincho alias to the MS Gothic/Mincho mapping, whose
  // stack does not name them — so the authored family must be prepended for the
  // viewer's own copy to win.
  for (const name of ["Meiryo", "Yu Gothic", "Yu Mincho", "メイリオ"]) {
    test(`${name} is the first fallback`, () => {
      const resolved = resolveFontFamily(name);
      // First family in the stack, with the optional CSS quotes stripped.
      const first = resolved.cssFallback.split(", ")[0]?.replace(/^"|"$/gu, "");
      expect(first).toBe(name);
    });
  }

  test("does not duplicate a name the target stack already lists (PMingLiU)", () => {
    const { cssFallback } = resolveFontFamily("PMingLiU");
    expect(cssFallback.match(/PMingLiU/giu)?.length).toBe(1);
  });
});

describe("fontResolver — untrusted family names are quoted safely", () => {
  test("escapes backslashes and quotes inside quoted CSS family names", () => {
    const { cssFallback } = resolveFontFamily('Evil\\"};x:y');

    expect(cssFallback.startsWith('"')).toBe(true);
    expect(cssFallback).toContain("\\\\");
    expect(cssFallback).toContain('\\"');
    expect(/[^\\]"\};x/u.test(cssFallback)).toBe(false);
  });

  test("hex-escapes CSS newline characters inside quoted family names", () => {
    const { cssFallback } = resolveFontFamily("a\nb\rc\fd");

    expect(cssFallback).not.toMatch(/[\n\r\f]/u);
    expect(cssFallback).toContain("\\a ");
    expect(cssFallback).toContain("\\d ");
    expect(cssFallback).toContain("\\c ");
  });
});

describe("fontResolver — parseFontFamilyList inverts the emitted quoting", () => {
  // Names the resolver must quote: commas, quotes, backslashes, and the
  // characters `escapeQuotedFontName` hex-escapes. Each round-trips through the
  // resolved stack as one family, so a comma inside a quoted name never splits
  // the list (which would leave the gate waiting on faces that do not exist and
  // never on the one that does).
  const authored = [
    "Foo, Bar",
    'Say "Hi"',
    "Back\\slash",
    "a\nb\rc\fd",
    " Foo ",
    "Plain Sans",
  ];

  test.each(authored)(
    "%j survives resolve -> parse as the first stack entry",
    (name) => {
      expect(name).not.toBe(resolveFontFamily(name).cssFallback);
      expect(
        parseFontFamilyList(resolveFontFamily(name).cssFallback).at(0),
      ).toBe(name);
    },
  );

  test("keeps every stack entry and drops nothing but whitespace", () => {
    const { cssFallback } = resolveFontFamily("Foo, Bar");
    const families = parseFontFamilyList(cssFallback);
    // The quoted primary plus each comma-separated fallback, generics included.
    expect(families.length).toBe(cssFallback.split(",").length - 1);
    expect(families.at(-1)).toBe("sans-serif");
    expect(families).not.toContain("Foo");
  });
});

describe("fontResolver — script-ordered glyph fallback", () => {
  test("places the Arabic fallback ahead of math/symbol and Latin fallbacks for Arabic runs", () => {
    const resolved = resolveFontFamily("Cambria", { script: "Arab" });
    const families = parseFontFamilyList(resolved.cssFallback);

    expect(families[0]).toBe("Cambria");
    expect(families[1]).toBe("Amiri");
    expect(families.indexOf("Amiri")).toBeLessThan(families.indexOf("Caladea"));
  });

  test.each([
    ["Dubai", "Noto Sans Arabic"],
    ["Simplified Arabic", "Noto Naskh Arabic"],
    ["Sakkal Majalla", "Noto Naskh Arabic"],
  ])("%s keeps the Arabic face it maps to", (family, mapped) => {
    const families = parseFontFamilyList(
      resolveFontFamily(family, { script: "Arab" }).cssFallback,
    );
    expect(families.slice(0, 2)).toEqual([family, mapped]);
    expect(families.indexOf("Amiri")).toBeGreaterThan(1);
  });

  test("orders Arabic fallback ahead of symbol and math faces in a custom stack", () => {
    const ordered = orderFallbackStackForScript(
      [
        "CustomLatin",
        "Noto Sans Symbols 2",
        "Noto Sans Math",
        "Amiri",
        "serif",
      ],
      "Arab",
    );

    expect(ordered).toEqual([
      "CustomLatin",
      "Amiri",
      "Noto Sans Symbols 2",
      "Noto Sans Math",
      "serif",
    ]);
  });
});
