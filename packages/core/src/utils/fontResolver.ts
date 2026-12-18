/**
 * Font Family Resolver
 *
 * Maps DOCX font names to Google Fonts equivalents with proper CSS fallback stacks.
 *
 * DOCX files often use fonts that aren't freely available (Calibri, Cambria, etc.)
 * This module provides mappings to metrically-compatible Google Fonts alternatives.
 */

import { ARABIC_FALLBACK_FAMILY } from "../fonts/bundledFonts";
import {
  type DocumentFontFacts,
  documentFontInfoOf,
} from "../fonts/documentFontFacts";
import type { ThemeFont, ThemeFontScheme } from "../types";
import type { DeepReadonly } from "../types/documentModel";

/**
 * Result of resolving a font family
 */
export type ResolvedFont = {
  /** Google Font name to load (null if no mapping available) */
  googleFont: string | null;
  /** CSS font-family value with proper fallback stack */
  cssFallback: string;
  /** Original font name from the DOCX */
  originalFont: string;
  /** Whether this font has a Google Fonts equivalent */
  hasGoogleEquivalent: boolean;
  /** Single-line height ratio (single-line height ÷ font size). See `FontLineHeight`. */
  singleLineRatio: number;
};

/**
 * Font category for fallback selection
 */
type FontCategory =
  "sans-serif" | "serif" | "monospace" | "cursive" | "fantasy" | "system-ui";

/**
 * Font mapping entry
 */
type FontMapping = {
  googleFont: string | null;
  category: FontCategory;
  fallbackStack: string[];
  /** Single-line height ratio (single-line height ÷ font size). See `FontLineHeight`. */
  singleLineRatio: number;
};

/**
 * Default single-line ratio for unmapped fonts.
 * Middle of the common range (1.07–1.27) for standard DOCX fonts.
 */
export const DEFAULT_SINGLE_LINE_RATIO = 1.15;

/**
 * Evidence backing a font's single-line height ratio.
 *
 * - `"hhea"`: the ratio is DERIVED from the font's own `hhea` table metrics
 *   (never hand-written). This is the verified, measured representation —
 *   see `singleLineRatioOf` for the formula and its provenance.
 * - `"legacy"`: an unverified hand-transcribed ratio, kept only for fonts we
 *   have not yet re-measured against real Word output. `note` records why.
 *   Do not add new "legacy" entries without a reason; prefer measuring the
 *   font's `hhea` table instead.
 * - `"measured"`: a ratio measured directly against real Word rendering when
 *   the `hhea` formula does not apply (East-Asian faces: Word derives their
 *   line height from font linking, not the declared font's own `hhea` table).
 *   `note` records the measurement context.
 *
 * Discriminated union so a future edit cannot silently drop the line gap by
 * hand-writing a decimal in its place — every verified font's ratio must
 * trace back to its raw metric fields.
 */
type FontLineHeight =
  | {
      source: "hhea";
      hheaAscent: number;
      hheaDescent: number;
      hheaLineGap: number;
      unitsPerEm: number;
    }
  | { source: "legacy"; ratio: number; note: string }
  | { source: "measured"; ratio: number; note: string };

/**
 * Single-line height ratio (single-line height ÷ font size) for a
 * `FontLineHeight`. This is the ONLY place the derivation formula lives.
 *
 * For `"hhea"` sources: `(hheaAscent + |hheaDescent| + hheaLineGap) / unitsPerEm`.
 * This matches Word's rendered single-line pitch (11pt, single spacing) for
 * every font measured against real Word output so far (16 fonts, no
 * exceptions) — Word does NOT drop the font's line gap. Earlier revisions of
 * this table hand-transcribed ratios from the OS/2 table and omitted the line
 * gap for most fonts, which undershot Word's rendered line height for several
 * of them (confirmed against real Word for cambria, trebuchet ms, palatino
 * linotype, book antiqua, century gothic, consolas, and lucida console; arial
 * and times new roman were fixed in a prior revision). Future readers: to
 * correct or add a font, edit its `hhea*`/`unitsPerEm` metric fields, never the
 * resulting ratio.
 *
 * Most CJK fonts are intentionally left on `DEFAULT_SINGLE_LINE_RATIO`: Word's
 * East-Asian line height is not the run font's hhea ratio (it derives from the
 * paragraph's `w:eastAsia` slot and East-Asian grid layout, not the ascii
 * font), so a single per-font constant cannot capture it correctly. The
 * Japanese Mincho/Gothic entries carry a `"measured"` ratio instead — see
 * `JP_MEASURED_LINE_HEIGHT`.
 */
const singleLineRatioOf = (lineHeight: FontLineHeight): number =>
  lineHeight.source === "hhea"
    ? (lineHeight.hheaAscent -
        lineHeight.hheaDescent +
        lineHeight.hheaLineGap) /
      lineHeight.unitsPerEm
    : lineHeight.ratio;

/**
 * Word's East-Asian single-line height for the Japanese Mincho/Gothic faces,
 * measured against real Word output on a NON-grid Japanese document
 * (10.5pt body renders at 13.68pt line pitch → 13.68 / 10.5 ≈ 1.303). Word
 * font-links CJK glyphs to the OS default East-Asian face and takes THAT
 * face's height, so the declared font's own `hhea` table is not the source of
 * truth here; a section with a `w:docGrid` line grid would override this value
 * entirely (out of scope). The ratio is approximate for the CJK long tail
 * (e.g. Yu Mincho renders taller, ≈1.60, when actually installed); it matches
 * the common MS Mincho/Gothic default.
 */
const JP_MEASURED_LINE_HEIGHT: FontLineHeight = {
  source: "measured",
  ratio: 1.303,
  note: "Measured against real Word: 10.5pt Japanese body, non-grid section, renders at 13.68pt line pitch.",
};

const APTOS_MEASURED_LINE_HEIGHT: FontLineHeight = {
  source: "measured",
  ratio: 1.2207,
  note: "Measured against real Word: 11pt Aptos body, non-grid section, renders at 13.43pt line pitch.",
};

/**
 * Mapping of common DOCX fonts to Google Fonts equivalents
 *
 * These are metrically compatible fonts that preserve document layout.
 * See: https://wiki.archlinux.org/title/Metric-compatible_fonts
 *
 * `singleLineRatio` values are computed by `singleLineRatioOf` from each
 * font's `FontLineHeight`, never hand-written. For "hhea" entries the raw
 * `hheaAscent`/`hheaDescent`/`hheaLineGap`/`unitsPerEm` fields below are read
 * directly from the real font files' `hhea` table; the ratio is whatever
 * falls out of the formula in `singleLineRatioOf`. The remaining "legacy"
 * entry (lucida sans) is an unverified hand-transcribed ratio carried over
 * unchanged, pending measurement.
 */
const FONT_MAPPINGS: Record<string, FontMapping> = {
  // Microsoft Office fonts -> bundled open-source equivalents
  aptos: {
    googleFont: "Lato",
    category: "sans-serif",
    fallbackStack: ["Aptos", "Lato", "Arial", "Helvetica", "sans-serif"],
    singleLineRatio: singleLineRatioOf(APTOS_MEASURED_LINE_HEIGHT),
  },
  "aptos display": {
    googleFont: "Lato",
    category: "sans-serif",
    fallbackStack: [
      "Aptos Display",
      "Lato",
      "Arial",
      "Helvetica",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf(APTOS_MEASURED_LINE_HEIGHT),
  },
  calibri: {
    googleFont: "Carlito",
    category: "sans-serif",
    fallbackStack: ["Calibri", "Carlito", "Arial", "Helvetica", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1950,
      hheaDescent: -550,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2207
  },
  "cambria math": {
    googleFont: null,
    category: "serif",
    fallbackStack: [
      "Cambria Math",
      "Latin Modern Math",
      "STIX Two Math",
      "serif",
    ],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  cambria: {
    googleFont: "Caladea",
    category: "serif",
    fallbackStack: ["Cambria", "Caladea", "Georgia", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1946,
      hheaDescent: -455,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1724 (was hand-transcribed 1.2676 — wrong by 8%)
  },
  arial: {
    googleFont: "Arimo",
    category: "sans-serif",
    fallbackStack: ["Arial", "Arimo", "Helvetica", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1854,
      hheaDescent: -434,
      hheaLineGap: 67,
      unitsPerEm: 2048,
    }), // 1.1499
  },
  "times new roman": {
    googleFont: "Tinos",
    category: "serif",
    fallbackStack: ["Times New Roman", "Tinos", "Times", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1825,
      hheaDescent: -443,
      hheaLineGap: 87,
      unitsPerEm: 2048,
    }), // 1.1499
  },
  "cg times": {
    googleFont: "Tinos",
    category: "serif",
    fallbackStack: ["Times New Roman", "Tinos", "Times", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1825,
      hheaDescent: -443,
      hheaLineGap: 87,
      unitsPerEm: 2048,
    }), // Metric-compatible Times New Roman substitute used by Word/LibreOffice.
  },
  "courier new": {
    googleFont: "Cousine",
    category: "monospace",
    fallbackStack: ["Courier New", "Cousine", "Courier", "monospace"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1705,
      hheaDescent: -615,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1328
  },
  david: {
    googleFont: "Noto Serif Hebrew",
    category: "serif",
    fallbackStack: ["David", "Noto Serif Hebrew", "Times New Roman", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1505,
      hheaDescent: -510,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 0.9839
  },

  // Additional common fonts
  georgia: {
    googleFont: "Tinos", // Similar but not perfect match
    category: "serif",
    fallbackStack: ["Georgia", "Tinos", "Times New Roman", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1878,
      hheaDescent: -449,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1362
  },
  verdana: {
    googleFont: "Open Sans", // Similar sans-serif
    category: "sans-serif",
    fallbackStack: ["Verdana", "Open Sans", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2059,
      hheaDescent: -430,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2153
  },
  tahoma: {
    googleFont: "Open Sans",
    category: "sans-serif",
    fallbackStack: ["Tahoma", "Open Sans", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2049,
      hheaDescent: -423,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2070 (was hand-transcribed 1.2075 — negligible, now derived)
  },
  "segoe ui": {
    googleFont: "Source Sans 3",
    category: "sans-serif",
    fallbackStack: [
      "Segoe UI",
      "Source Sans 3",
      "Arial",
      "Helvetica",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2210,
      hheaDescent: -514,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.3301
  },
  montserrat: {
    googleFont: "Montserrat",
    category: "sans-serif",
    fallbackStack: ["Montserrat", "Arimo", "Arial", "Helvetica", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 968,
      hheaDescent: -251,
      hheaLineGap: 0,
      unitsPerEm: 1000,
    }), // 1.2190
  },
  "trebuchet ms": {
    googleFont: "Fira Sans",
    category: "sans-serif",
    fallbackStack: ["Trebuchet MS", "Fira Sans", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1923,
      hheaDescent: -455,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1611 (was hand-transcribed 1.1431 — wrong)
  },
  "comic sans ms": {
    googleFont: "Comic Neue",
    category: "cursive",
    fallbackStack: ["Comic Sans MS", "Comic Neue", "cursive"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2257,
      hheaDescent: -597,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.3936
  },
  impact: {
    googleFont: "Anton",
    category: "sans-serif",
    fallbackStack: ["Impact", "Anton", "Arial Black", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2066,
      hheaDescent: -432,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2197
  },
  "palatino linotype": {
    googleFont: "EB Garamond",
    category: "serif",
    fallbackStack: [
      "Palatino Linotype",
      "EB Garamond",
      "Palatino",
      "Georgia",
      "serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2150,
      hheaDescent: -613,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.3491 (was hand-transcribed 1.0259 — WRONG by 31%)
  },
  "book antiqua": {
    googleFont: "EB Garamond",
    category: "serif",
    fallbackStack: [
      "Book Antiqua",
      "EB Garamond",
      "Palatino",
      "Georgia",
      "serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1891,
      hheaDescent: -578,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2056 (was hand-transcribed 1.0259 — wrong by 17%)
  },
  garamond: {
    googleFont: "EB Garamond",
    category: "serif",
    fallbackStack: ["Garamond", "EB Garamond", "Georgia", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "measured",
      ratio: 1.1273,
      note: "Measured at 11pt against a 12.4pt reference-layout line pitch.",
    }),
  },
  "century gothic": {
    googleFont: "Questrial",
    category: "sans-serif",
    fallbackStack: ["Century Gothic", "Questrial", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2060,
      hheaDescent: -451,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2261 (was hand-transcribed 1.1611 — wrong by 6%)
  },
  "lucida sans": {
    googleFont: "Open Sans",
    category: "sans-serif",
    fallbackStack: ["Lucida Sans", "Open Sans", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "legacy",
      ratio: 1.1655, // 2387/2048
      note: "Unverified hand-transcribed ratio; not yet measured against real Word output.",
    }),
  },
  "lucida console": {
    googleFont: "Cousine",
    category: "monospace",
    fallbackStack: ["Lucida Console", "Cousine", "Courier New", "monospace"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1616,
      hheaDescent: -432,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.0000 (was hand-transcribed 1.1387 — wrong; Word renders single-spaced Lucida Console at 1.0×)
  },
  consolas: {
    googleFont: "Inconsolata",
    category: "monospace",
    fallbackStack: [
      "Consolas",
      "Inconsolata",
      "Cousine",
      "Courier New",
      "monospace",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1521,
      hheaDescent: -527,
      hheaLineGap: 350,
      unitsPerEm: 2048,
    }), // 1.1709 (was hand-transcribed 1.1626 — wrong)
  },

  "arial narrow": {
    googleFont: "Arimo",
    category: "sans-serif",
    fallbackStack: [
      "Arial Narrow",
      "Arimo",
      "Arial",
      "Helvetica",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1916,
      hheaDescent: -434,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1475
  },
  helvetica: {
    googleFont: "Arimo",
    category: "sans-serif",
    fallbackStack: ["Helvetica", "Arimo", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "measured",
      ratio: 1.2,
      note: "Measured at 11pt against a 13.2pt reference-layout line pitch. Helvetica's hhea ascent and descent sum to exactly one em, and that 1.0 ratio is not the rendered pitch, so the formula does not apply here.",
    }),
  },
  "bookman old style": {
    googleFont: "EB Garamond",
    category: "serif",
    fallbackStack: ["Bookman Old Style", "EB Garamond", "Georgia", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1929,
      hheaDescent: -475,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1738
  },
  "franklin gothic book": {
    googleFont: "Libre Franklin",
    category: "sans-serif",
    fallbackStack: [
      "Franklin Gothic Book",
      "Libre Franklin",
      "Arial",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1877,
      hheaDescent: -445,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.1338
  },
  "calibri light": {
    googleFont: "Carlito",
    category: "sans-serif",
    fallbackStack: [
      "Calibri Light",
      "Calibri",
      "Carlito",
      "Arial",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1950,
      hheaDescent: -550,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2207
  },
  candara: {
    googleFont: "Carlito",
    category: "sans-serif",
    fallbackStack: ["Candara", "Carlito", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1484,
      hheaDescent: -564,
      hheaLineGap: 452,
      unitsPerEm: 2048,
    }), // 1.2207
  },
  constantia: {
    googleFont: "Caladea",
    category: "serif",
    fallbackStack: ["Constantia", "Caladea", "Georgia", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1538,
      hheaDescent: -510,
      hheaLineGap: 452,
      unitsPerEm: 2048,
    }), // 1.2207
  },
  corbel: {
    googleFont: "Carlito",
    category: "sans-serif",
    fallbackStack: ["Corbel", "Carlito", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1523,
      hheaDescent: -525,
      hheaLineGap: 425,
      unitsPerEm: 2048,
    }), // 1.2075
  },

  // The face of most bullets. Its glyphs are drawn from Unicode twins, but a
  // line it stands on keeps its height.
  symbol: {
    googleFont: null,
    category: "sans-serif",
    fallbackStack: ["Symbol", "Arial", "Helvetica", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 2059,
      hheaDescent: -450,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.2251
  },

  // Arabic faces. Their line height is far above the 1.15 default, so leaving
  // them unmapped understates every line box by a third or more.
  dubai: {
    googleFont: "Noto Sans Arabic",
    category: "sans-serif",
    fallbackStack: ["Dubai", "Noto Sans Arabic", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1129,
      hheaDescent: -559,
      hheaLineGap: 0,
      unitsPerEm: 1000,
    }), // 1.688
  },
  amiri: {
    googleFont: "Amiri",
    category: "serif",
    fallbackStack: ["Amiri", "Times New Roman", "serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1124,
      hheaDescent: -634,
      hheaLineGap: 0,
      unitsPerEm: 1000,
    }), // 1.758
  },
  "simplified arabic": {
    googleFont: "Noto Naskh Arabic",
    category: "serif",
    fallbackStack: [
      "Simplified Arabic",
      "Noto Naskh Arabic",
      "Times New Roman",
      "serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "measured",
      ratio: 1.6582,
      note: "Measured at 11pt against an 18.24pt reference-layout line pitch; the face ships with the office suite, not as a readable font file.",
    }),
  },
  "sakkal majalla": {
    googleFont: "Noto Naskh Arabic",
    category: "serif",
    fallbackStack: [
      "Sakkal Majalla",
      "Noto Naskh Arabic",
      "Times New Roman",
      "serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "measured",
      ratio: 1.3964,
      note: "Measured at 11pt against a 15.36pt reference-layout line pitch; the face ships with the office suite, not as a readable font file.",
    }),
  },

  // Hebrew faces
  frankruehl: {
    googleFont: "Frank Ruhl Libre",
    category: "serif",
    fallbackStack: [
      "FrankRuehl",
      "Frank Ruhl Libre",
      "Times New Roman",
      "serif",
    ],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1462,
      hheaDescent: -442,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 0.9297
  },
  miriam: {
    googleFont: "Miriam Libre",
    category: "sans-serif",
    fallbackStack: ["Miriam", "Miriam Libre", "Arial", "sans-serif"],
    singleLineRatio: singleLineRatioOf({
      source: "hhea",
      hheaAscent: 1546,
      hheaDescent: -512,
      hheaLineGap: 0,
      unitsPerEm: 2048,
    }), // 1.0049
  },

  // CJK fonts
  "ms mincho": {
    googleFont: "Noto Serif JP",
    category: "serif",
    fallbackStack: ["MS Mincho", "Noto Serif JP", "serif"],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  // Native Japanese typeface names as they appear in `theme1.xml`'s
  // `<a:font script="Jpan">` entries (full-width "ＭＳ"). Office stores these
  // rather than the romanized "MS Mincho"/"MS Gothic" names, so map them too.
  // NOTE: keys are matched against `name.toLowerCase()`, and full-width Latin
  // letters lowercase too (Ｍ→ｍ, Ｓ→ｓ, Ｐ→ｐ) — so these keys are lowercased.
  "ｍｓ 明朝": {
    googleFont: "Noto Serif JP",
    category: "serif",
    fallbackStack: ["MS Mincho", "ＭＳ 明朝", "Noto Serif JP", "serif"],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  "ｍｓ ｐ明朝": {
    googleFont: "Noto Serif JP",
    category: "serif",
    fallbackStack: ["MS PMincho", "ＭＳ Ｐ明朝", "Noto Serif JP", "serif"],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  "ms gothic": {
    googleFont: "Noto Sans JP",
    category: "sans-serif",
    fallbackStack: ["MS Gothic", "Noto Sans JP", "sans-serif"],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  "ｍｓ ゴシック": {
    googleFont: "Noto Sans JP",
    category: "sans-serif",
    fallbackStack: ["MS Gothic", "ＭＳ ゴシック", "Noto Sans JP", "sans-serif"],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  "ｍｓ ｐゴシック": {
    googleFont: "Noto Sans JP",
    category: "sans-serif",
    fallbackStack: [
      "MS PGothic",
      "ＭＳ Ｐゴシック",
      "Noto Sans JP",
      "sans-serif",
    ],
    singleLineRatio: singleLineRatioOf(JP_MEASURED_LINE_HEIGHT),
  },
  simhei: {
    googleFont: "Noto Sans SC",
    category: "sans-serif",
    fallbackStack: ["SimHei", "Noto Sans SC", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  simsun: {
    googleFont: "Noto Serif SC",
    category: "serif",
    fallbackStack: ["SimSun", "Noto Serif SC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  "malgun gothic": {
    googleFont: "Noto Sans KR",
    category: "sans-serif",
    fallbackStack: ["Malgun Gothic", "Noto Sans KR", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  // Native CJK typeface names as stored in `theme1.xml`'s `<a:font script="…">`
  // entries (port of eigenpal/docx-editor#957). `applyThemeFontLang` resolves
  // empty `<a:ea>` slots to these native names (not the romanized
  // "SimSun"/"Malgun Gothic"), so map them to the same Noto families. folio
  // bundles no CJK webfonts: the Noto family resolves to the viewer's OS face
  // when present, else the generic serif/sans tail. (CJK has no letter case, so
  // `.toLowerCase()` leaves these keys unchanged.)

  // Simplified Chinese
  宋体: {
    googleFont: "Noto Serif SC",
    category: "serif",
    fallbackStack: ["SimSun", "宋体", "Noto Serif SC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  黑体: {
    googleFont: "Noto Sans SC",
    category: "sans-serif",
    fallbackStack: ["SimHei", "黑体", "Noto Sans SC", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  微软雅黑: {
    googleFont: "Noto Sans SC",
    category: "sans-serif",
    fallbackStack: [
      "Microsoft YaHei",
      "微软雅黑",
      "Noto Sans SC",
      "sans-serif",
    ],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  等线: {
    googleFont: "Noto Sans SC",
    category: "sans-serif",
    fallbackStack: ["DengXian", "等线", "Noto Sans SC", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  仿宋: {
    googleFont: "Noto Serif SC",
    category: "serif",
    fallbackStack: ["FangSong", "仿宋", "Noto Serif SC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  楷体: {
    googleFont: "Noto Serif SC",
    category: "serif",
    fallbackStack: ["KaiTi", "楷体", "Noto Serif SC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },

  // Traditional Chinese
  新細明體: {
    googleFont: "Noto Serif TC",
    category: "serif",
    fallbackStack: ["PMingLiU", "新細明體", "Noto Serif TC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  細明體: {
    googleFont: "Noto Serif TC",
    category: "serif",
    fallbackStack: ["MingLiU", "細明體", "Noto Serif TC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  微軟正黑體: {
    googleFont: "Noto Sans TC",
    category: "sans-serif",
    fallbackStack: [
      "Microsoft JhengHei",
      "微軟正黑體",
      "Noto Sans TC",
      "sans-serif",
    ],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  標楷體: {
    googleFont: "Noto Serif TC",
    category: "serif",
    fallbackStack: ["DFKai-SB", "標楷體", "Noto Serif TC", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },

  // Korean
  "맑은 고딕": {
    googleFont: "Noto Sans KR",
    category: "sans-serif",
    fallbackStack: ["Malgun Gothic", "맑은 고딕", "Noto Sans KR", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  굴림: {
    googleFont: "Noto Sans KR",
    category: "sans-serif",
    fallbackStack: ["Gulim", "굴림", "Noto Sans KR", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  돋움: {
    googleFont: "Noto Sans KR",
    category: "sans-serif",
    fallbackStack: ["Dotum", "돋움", "Noto Sans KR", "sans-serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  바탕: {
    googleFont: "Noto Serif KR",
    category: "serif",
    fallbackStack: ["Batang", "바탕", "Noto Serif KR", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
  궁서: {
    googleFont: "Noto Serif KR",
    category: "serif",
    fallbackStack: ["Gungsuh", "궁서", "Noto Serif KR", "serif"],
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  },
};

/**
 * Default fallback stacks by category
 */
const DEFAULT_FALLBACKS = {
  "sans-serif": "Arial, Helvetica, sans-serif",
  serif: "Times New Roman, Times, serif",
  monospace: "Courier New, Courier, monospace",
  cursive: "cursive",
  fantasy: "fantasy",
  "system-ui": "system-ui, sans-serif",
} as const satisfies Record<FontCategory, string>;

/**
 * Detect font category from font name
 */
function detectFontCategory(fontName: string): FontCategory {
  const lower = fontName.toLowerCase();

  // Monospace indicators
  if (
    lower.includes("mono") ||
    lower.includes("courier") ||
    lower.includes("consolas") ||
    lower.includes("console") ||
    lower.includes("code") ||
    lower.includes("terminal")
  ) {
    return "monospace";
  }

  // Serif indicators
  if (
    lower.includes("times") ||
    lower.includes("georgia") ||
    lower.includes("garamond") ||
    lower.includes("palatino") ||
    lower.includes("baskerville") ||
    lower.includes("bodoni") ||
    lower.includes("cambria") ||
    lower.includes("mincho") ||
    lower.includes("明朝") ||
    lower.includes("明體") ||
    lower.includes("宋") ||
    lower.includes("ming") ||
    lower.includes("song") ||
    lower.includes("serif")
  ) {
    return "serif";
  }

  // Cursive/script indicators
  if (
    lower.includes("script") ||
    lower.includes("cursive") ||
    lower.includes("comic") ||
    lower.includes("brush") ||
    lower.includes("hand")
  ) {
    return "cursive";
  }

  // Default to sans-serif
  return "sans-serif";
}

const categoryFromDocumentFacts = (
  fontName: string,
  documentFontFacts: DocumentFontFacts | undefined,
): FontCategory => {
  const font = documentFontInfoOf(fontName, documentFontFacts);
  if (font?.pitch === "fixed") {
    return "monospace";
  }
  switch (font?.family) {
    case "decorative":
      return "fantasy";
    case "modern":
      return "monospace";
    case "roman":
      return "serif";
    case "script":
      return "cursive";
    case "swiss":
      return "sans-serif";
    case "auto":
    case undefined:
      return detectFontCategory(fontName);
  }
};

/** `w:charset` code pages of the Korean character sets: Hangul and Johab. */
const KOREAN_CHARSETS: ReadonlySet<string> = new Set(["81", "82"]);

/**
 * The face an unavailable serif Korean family falls back to: one whose
 * font-table entry gives a Korean `w:charset`, `w:family` roman and no fixed
 * `w:pitch`. Without it the stack ends in a Latin serif face, which carries no
 * Hangul, and the platform draws the Hangul in a face of its own choosing,
 * usually a sans one.
 */
const serifHangulStandIn = (
  fontName: string,
  documentFontFacts: DocumentFontFacts | undefined,
): FontMapping | undefined => {
  const font = documentFontInfoOf(fontName, documentFontFacts);
  const charset = font?.charset?.val?.trim().toLowerCase();
  if (
    font?.family !== "roman" ||
    font.pitch === "fixed" ||
    charset === undefined ||
    !KOREAN_CHARSETS.has(charset)
  ) {
    return undefined;
  }
  return FONT_MAPPINGS["바탕"];
};

/** `w:charset` code page for ANSI Latin. */
const ANSI_CHARSET = "00";

// Use the same fallback for the face and its line metrics. Ambiguous
// classifications retain the generic stack.
const ansiVariableStandIn = (
  fontName: string,
  documentFontFacts: DocumentFontFacts | undefined,
): FontMapping | undefined => {
  const font = documentFontInfoOf(fontName, documentFontFacts);
  if (
    font?.pitch !== "variable" ||
    font.charset?.val?.trim().toLowerCase() !== ANSI_CHARSET
  ) {
    return undefined;
  }
  if (font.family === "swiss" && font.latinStyle === "normal-sans") {
    return FONT_MAPPINGS.calibri;
  }
  if (font.family === "roman" && font.latinStyle === "obtuse-square-cove") {
    return FONT_MAPPINGS.cambria;
  }
  return undefined;
};

/**
 * Romanized CJK font spellings → the native key already present in
 * FONT_MAPPINGS (port of eigenpal/docx-editor#957). Word writes either the
 * native typeface name (the theme path, e.g. `新細明體`) or the romanized name
 * (run `rFonts`, e.g. `PMingLiU`); both must resolve to the same Noto family +
 * CSS stack + category. Aliasing keeps a single set of CJK entries instead of
 * duplicating each under both spellings. (Keys already present directly in
 * FONT_MAPPINGS — `simsun`, `simhei`, `malgun gothic`, `ms mincho`,
 * `ms gothic` — are intentionally omitted.)
 */
const CJK_FONT_ALIASES: Record<string, string> = {
  // Simplified Chinese
  "microsoft yahei": "微软雅黑",
  dengxian: "等线",
  fangsong: "仿宋",
  kaiti: "楷体",
  // Traditional Chinese
  pmingliu: "新細明體",
  mingliu: "細明體",
  "microsoft jhenghei": "微軟正黑體",
  "dfkai-sb": "標楷體",
  // Korean
  gulim: "굴림",
  dotum: "돋움",
  batang: "바탕",
  gungsuh: "궁서",
  // Japanese — Meiryo / Yu share Noto Sans/Serif JP with MS Gothic/Mincho
  meiryo: "ms gothic",
  メイリオ: "ms gothic",
  "yu gothic": "ms gothic",
  游ゴシック: "ms gothic",
  "yu mincho": "ms mincho",
  游明朝: "ms mincho",
};

/**
 * The Noto families every CJK entry in `FONT_MAPPINGS` maps to. A mapping
 * whose `googleFont` is one of these is an East-Asian face; this is the single
 * classification source for `isCjkFont`, kept as an explicit set (not a name
 * heuristic) so a future non-Noto CJK mapping must extend it deliberately.
 */
const CJK_NOTO_FAMILIES: ReadonlySet<string> = new Set([
  "Noto Serif JP",
  "Noto Sans JP",
  "Noto Serif SC",
  "Noto Sans SC",
  "Noto Serif TC",
  "Noto Sans TC",
  "Noto Serif KR",
  "Noto Sans KR",
]);

/**
 * True when `family` is a known East-Asian (CJK) typeface — a direct
 * `FONT_MAPPINGS` CJK entry or a romanized alias of one. Used by the measurer
 * to decide whether a run's `w:eastAsia` font can supply the line height for
 * CJK text, or whether Word would font-link to a default East-Asian face
 * instead (see `CJK_FALLBACK_FONT_FAMILY`). Unmapped families return false:
 * we cannot know their metrics, so the caller falls back.
 */
export function isCjkFont(family: string): boolean {
  const normalizedName = family.trim().toLowerCase();
  const mapping =
    FONT_MAPPINGS[CJK_FONT_ALIASES[normalizedName] ?? normalizedName];
  return (
    typeof mapping?.googleFont === "string" &&
    CJK_NOTO_FAMILIES.has(mapping.googleFont)
  );
}

/**
 * Font family whose `singleLineRatio` stands in for Word's default East-Asian
 * face when a CJK-text run declares no usable CJK font (its `w:eastAsia` slot
 * is absent or names a Latin face like "Century"). Word font-links those
 * glyphs to the OS default East-Asian font and takes THAT face's taller line
 * height; MS Mincho carries the measured ratio for it
 * (`JP_MEASURED_LINE_HEIGHT`, ≈1.303). Line-height resolution only — never
 * used for width measurement or painting.
 */
export const CJK_FALLBACK_FONT_FAMILY = "MS Mincho";

/**
 * Resolve a DOCX font name to a Google Font and CSS fallback stack
 *
 * @param docxFontName - The font name from the DOCX file
 * @returns Resolved font information
 */
// The bundled Latin (Croscore) faces carry no Arabic glyphs, so weave a
// bundled Arabic face into every fallback chain just before the generic
// family. Latin text keeps its named font; Arabic runs fall through to it.
const ARABIC_FALLBACK = `"${ARABIC_FALLBACK_FAMILY}"`;
/** The faces a stack can name that are cut for Arabic. */
const ARABIC_FACES: ReadonlySet<string> = new Set(
  [ARABIC_FALLBACK_FAMILY, "Noto Sans Arabic", "Noto Naskh Arabic"].map(
    (family) => family.toLowerCase(),
  ),
);
const isArabicFace = (family: string): boolean =>
  ARABIC_FACES.has(family.toLowerCase());
const TRAILING_GENERIC =
  /,\s*(?<generic>sans-serif|serif|monospace|cursive)\s*$/u;
const withArabicFallback = (stack: string, script?: string): string => {
  const ordered =
    script === "Arab"
      ? orderFallbackStackForScript(parseFontFamilyList(stack), script)
          .map(quoteFontName)
          .join(", ")
      : stack;
  if (
    parseFontFamilyList(ordered).some(
      (family) => family.toLowerCase() === ARABIC_FALLBACK_FAMILY.toLowerCase(),
    )
  ) {
    return ordered;
  }
  return TRAILING_GENERIC.test(ordered)
    ? ordered.replace(TRAILING_GENERIC, `, ${ARABIC_FALLBACK}, $<generic>`)
    : `${ordered}, ${ARABIC_FALLBACK}`;
};

/**
 * Order a CSS fallback stack for a run's ISO-15924 script.
 *
 * A run of Arabic text in a Latin-only font goes to the Arabic fallback face
 * directly after the primary authored family, ahead of math, symbol, and Latin
 * fallback faces with overlapping code points. A family mapped to an Arabic
 * face of its own keeps that face first.
 */
export function orderFallbackStackForScript(
  stack: readonly string[],
  script: string | undefined,
): readonly string[] {
  const [primary, ...rest] = stack;
  if (script !== "Arab" || primary === undefined || isArabicFace(primary)) {
    return stack;
  }
  const arabic = rest.filter(isArabicFace);
  return [
    primary,
    ...(arabic.length === 0 ? [ARABIC_FALLBACK_FAMILY] : arabic),
    ...rest.filter((family) => !isArabicFace(family)),
  ];
}

let googleFontsEnabled = true;

export const setGoogleFontsEnabled = (enabled: boolean): void => {
  googleFontsEnabled = enabled;
};

export const getGoogleFontsEnabled = (): boolean => googleFontsEnabled;

type FontResolutionOptions = {
  alternateFontName?: string | undefined;
  embeddedFontFamilyMap?: ReadonlyMap<string, string> | undefined;
  documentFontFacts?: DocumentFontFacts | undefined;
  /** Optional ISO-15924 script tag (e.g. `"Arab"`) to order glyph fallbacks. */
  script?: string | undefined;
};

type StandInResolutionParams = {
  docxFontName: string;
  leadFamily: string;
  standIn: FontMapping;
  googleFont: string | null;
  script: string | undefined;
};

const resolveStandInFont = ({
  docxFontName,
  leadFamily,
  standIn,
  googleFont,
  script,
}: StandInResolutionParams): ResolvedFont => ({
  googleFont,
  cssFallback: withArabicFallback(
    dedupeFontFamilies([leadFamily, ...standIn.fallbackStack])
      .map(quoteFontName)
      .join(", "),
    script,
  ),
  originalFont: docxFontName,
  hasGoogleEquivalent: googleFont !== null,
  singleLineRatio: standIn.singleLineRatio,
});

/** Resolve against the calling editor's immutable embedded-font lookup. */
export function resolveFontFamily(
  docxFontName: string,
  options: FontResolutionOptions = {},
): ResolvedFont {
  const {
    alternateFontName,
    embeddedFontFamilyMap,
    documentFontFacts,
    script,
  } = options;
  const normalizedName = docxFontName.trim().toLowerCase();
  const scopedFamily = embeddedFontFamilyMap?.get(docxFontName) ?? null;

  // Direct mapping, or a romanized CJK spelling aliased to its native entry.
  const aliasTarget = CJK_FONT_ALIASES[normalizedName];
  const mapping = FONT_MAPPINGS[aliasTarget ?? normalizedName];

  if (mapping) {
    // When reached via an alias, the authored family may be absent from the
    // target's stack (e.g. Meiryo / Yu Gothic alias to the MS Gothic mapping).
    // Prepend it so the viewer's own copy of the named face is tried first.
    const fallbackStack =
      aliasTarget &&
      !mapping.fallbackStack.some((f) => f.toLowerCase() === normalizedName)
        ? [docxFontName, ...mapping.fallbackStack]
        : mapping.fallbackStack;
    // An embedded face for this name takes priority over both the authored
    // name and the mapped stack — it leads the list; the raw name is dropped
    // entirely rather than also listed, since it was never registered.
    const primaryStack = scopedFamily
      ? [
          scopedFamily,
          ...fallbackStack.filter((f) => f.toLowerCase() !== normalizedName),
        ]
      : fallbackStack;
    if (
      alternateFontName === undefined ||
      alternateFontName.trim().length === 0 ||
      alternateFontName.trim().toLowerCase() === normalizedName
    ) {
      return {
        googleFont: googleFontsEnabled ? mapping.googleFont : null,
        cssFallback: withArabicFallback(
          primaryStack.map(quoteFontName).join(", "),
          script,
        ),
        originalFont: docxFontName,
        hasGoogleEquivalent: googleFontsEnabled && mapping.googleFont !== null,
        singleLineRatio: mapping.singleLineRatio,
      };
    }

    const alternate = resolveFontFamily(alternateFontName, {
      embeddedFontFamilyMap,
      documentFontFacts,
    });
    const category = mapping.category;
    const concreteStack = dedupeFontFamilies([
      scopedFamily ?? docxFontName,
      ...parseFontFamilyList(alternate.cssFallback),
      ...primaryStack,
    ]).filter((family) => !isCssGenericFontFamily(family));
    const cssFallback = withArabicFallback(
      [...concreteStack, category].map(quoteFontName).join(", "),
      script,
    );

    return {
      googleFont: googleFontsEnabled ? mapping.googleFont : null,
      cssFallback,
      originalFont: docxFontName,
      hasGoogleEquivalent: googleFontsEnabled && mapping.googleFont !== null,
      singleLineRatio: mapping.singleLineRatio,
    };
  }

  const alternateName = alternateFontName?.trim();
  if (alternateName && alternateName.toLowerCase() !== normalizedName) {
    const alternate = resolveFontFamily(alternateName, {
      embeddedFontFamilyMap,
      documentFontFacts,
    });
    const category = categoryFromDocumentFacts(docxFontName, documentFontFacts);
    const concreteStack = dedupeFontFamilies([
      scopedFamily ?? docxFontName,
      ...parseFontFamilyList(alternate.cssFallback),
    ]).filter((family) => !isCssGenericFontFamily(family));

    return {
      googleFont: googleFontsEnabled ? alternate.googleFont : null,
      cssFallback: withArabicFallback(
        [...concreteStack, category].map(quoteFontName).join(", "),
        script,
      ),
      originalFont: docxFontName,
      hasGoogleEquivalent: googleFontsEnabled && alternate.hasGoogleEquivalent,
      singleLineRatio: alternate.singleLineRatio,
    };
  }

  const serifHangul = serifHangulStandIn(docxFontName, documentFontFacts);
  if (serifHangul !== undefined) {
    return resolveStandInFont({
      docxFontName,
      leadFamily: scopedFamily ?? docxFontName,
      standIn: serifHangul,
      googleFont: googleFontsEnabled ? serifHangul.googleFont : null,
      script,
    });
  }

  if (scopedFamily === null) {
    const ansiVariable = ansiVariableStandIn(docxFontName, documentFontFacts);
    if (ansiVariable !== undefined) {
      return resolveStandInFont({
        docxFontName,
        leadFamily: docxFontName,
        standIn: ansiVariable,
        googleFont: null,
        script,
      });
    }
  }

  const category = categoryFromDocumentFacts(docxFontName, documentFontFacts);
  const defaultFallback = DEFAULT_FALLBACKS[category];
  return {
    googleFont: null,
    cssFallback: withArabicFallback(
      `${quoteFontName(scopedFamily ?? docxFontName)}, ${defaultFallback}`,
      script,
    ),
    originalFont: docxFontName,
    hasGoogleEquivalent: false,
    singleLineRatio: DEFAULT_SINGLE_LINE_RATIO,
  };
}

const isCssGenericFontFamily = (family: string): boolean =>
  /^(?:sans-serif|serif|monospace|cursive|fantasy|system-ui)$/u.test(
    family.trim().toLowerCase(),
  );

const dedupeFontFamilies = (families: string[]): string[] => {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const family of families) {
    const normalized = family.trim().toLowerCase();
    if (!normalized || seen.has(normalized)) {
      continue;
    }
    seen.add(normalized);
    result.push(family.trim());
  }
  return result;
};

const CSS_NEWLINE_ESCAPES: Record<string, string> = {
  "\n": "\\a ",
  "\r": "\\d ",
  "\f": "\\c ",
};

/**
 * Escape a DOCX-supplied font name for a double-quoted CSS string.
 */
function escapeQuotedFontName(fontName: string): string {
  return fontName
    .replace(/["\\]/g, "\\$&")
    .replace(/[\n\r\f]/g, (char) => CSS_NEWLINE_ESCAPES[char] ?? char);
}

/**
 * Quote a font name if it contains spaces or special characters
 */
function quoteFontName(fontName: string): string {
  // If it's a generic family, don't quote
  if (
    [
      "serif",
      "sans-serif",
      "monospace",
      "cursive",
      "fantasy",
      "system-ui",
    ].includes(fontName.toLowerCase())
  ) {
    return fontName;
  }

  // Quote if contains spaces or special characters
  if (/[\s,'"()]/.test(fontName)) {
    return `"${escapeQuotedFontName(fontName)}"`;
  }

  return fontName;
}

// Hex escapes are case-insensitive: `\A ` is the same newline as `\a `.
const CSS_NEWLINE_UNESCAPES: Record<string, string> = {
  a: "\n",
  A: "\n",
  d: "\r",
  D: "\r",
  c: "\f",
  C: "\f",
};

/**
 * Split a CSS `font-family` list built by `quoteFontName` back into family
 * names: the inverse of the quoting and escaping applied there. Quoted entries
 * may contain commas, quotes (backslash-escaped), and the newline escapes
 * `escapeQuotedFontName` emits; unquoted entries end at the next comma.
 */
export function parseFontFamilyList(list: string): string[] {
  const families: string[] = [];
  let current = "";
  let quote: '"' | "'" | null = null;
  // Set once an entry's quoted content has been read: separator whitespace
  // around the quotes is not content, whereas whitespace inside them is.
  let quoted = false;
  const push = () => {
    const name = quoted ? current : current.trim();
    if (name) {
      families.push(name);
    }
    current = "";
    quoted = false;
  };
  for (let index = 0; index < list.length; index += 1) {
    const char = list[index]!; // SAFETY: index < list.length
    if (quote === null) {
      if (char === ",") {
        push();
      } else if (quoted) {
        // Only separator whitespace may follow a closing quote.
        continue;
      } else if ((char === '"' || char === "'") && current.trim() === "") {
        quote = char;
        current = "";
      } else {
        current += char;
      }
      continue;
    }
    if (char === quote) {
      quote = null;
      quoted = true;
      continue;
    }
    if (char !== "\\") {
      current += char;
      continue;
    }
    const escaped = list[index + 1];
    if (escaped === undefined) {
      continue;
    }
    index += 1;
    const newline = CSS_NEWLINE_UNESCAPES[escaped];
    if (newline === undefined) {
      current += escaped;
      continue;
    }
    current += newline;
    // The escape is terminated by one optional space, which is not content.
    if (list[index + 1] === " ") {
      index += 1;
    }
  }
  push();
  return families;
}

/**
 * Resolve a theme font reference to actual font names
 *
 * @param themeRef - Theme font reference (e.g., 'majorAscii', 'minorHAnsi')
 * @param fontScheme - Theme font scheme from the DOCX
 * @returns Resolved font name or null if not found
 */
export function resolveThemeFont(
  themeRef: string,
  fontScheme?: DeepReadonly<ThemeFontScheme>,
): string | null {
  if (!fontScheme) {
    return null;
  }

  // Parse the theme reference
  const isMajor = themeRef.toLowerCase().startsWith("major");
  const themeFont: DeepReadonly<ThemeFont> | undefined = isMajor
    ? fontScheme.majorFont
    : fontScheme.minorFont;

  if (!themeFont) {
    return null;
  }

  // Determine which script variant to use
  const ref = themeRef.toLowerCase();

  if (ref.includes("eastasia") || ref.includes("ea")) {
    return themeFont.ea ?? themeFont.latin ?? null;
  }

  if (ref.includes("cs") || ref.includes("bidi")) {
    return themeFont.cs ?? themeFont.latin ?? null;
  }

  // Default to Latin/Western font
  return themeFont.latin ?? null;
}

/**
 * Get all Google Font names needed for a list of DOCX fonts
 *
 * @param docxFonts - Array of font names from the DOCX
 * @returns Array of Google Font names to load
 */
export function getGoogleFontsToLoad(docxFonts: string[]): string[] {
  const googleFonts = new Set<string>();

  for (const font of docxFonts) {
    const resolved = resolveFontFamily(font);
    if (resolved.googleFont) {
      googleFonts.add(resolved.googleFont);
    }
  }

  return Array.from(googleFonts);
}

/**
 * Build a CSS font-family string from an array of font names
 *
 * @param fonts - Array of font names
 * @param category - Fallback category
 * @returns CSS font-family value
 */
export function buildFontFamilyString(
  fonts: string[],
  category: FontCategory = "sans-serif",
): string {
  const quoted = fonts.map(quoteFontName);

  // Ensure we have the generic fallback
  const parts = [...quoted];
  if (!parts.some((p) => p.toLowerCase() === category)) {
    parts.push(category);
  }

  return parts.join(", ");
}

/**
 * Get the Google Font equivalent for a DOCX font (if any)
 *
 * @param docxFontName - The font name from the DOCX file
 * @returns Google Font name or null
 */
export function getGoogleFontEquivalent(docxFontName: string): string | null {
  // Delegate so CJK romanized aliases are honored identically to the CSS path.
  return resolveFontFamily(docxFontName).googleFont;
}

/**
 * Check if a font has a known Google Fonts equivalent
 *
 * @param docxFontName - The font name from the DOCX file
 * @returns true if there's a Google Fonts equivalent
 */
export function hasGoogleFontEquivalent(docxFontName: string): boolean {
  if (!googleFontsEnabled) {
    return false;
  }

  const normalizedName = docxFontName.trim().toLowerCase();
  const aliasTarget = CJK_FONT_ALIASES[normalizedName];
  const mapping = FONT_MAPPINGS[aliasTarget ?? normalizedName];
  return mapping !== undefined && mapping.googleFont !== null;
}
