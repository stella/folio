/**
 * Script segmentation for per-character font selection.
 *
 * Word resolves a run's font per character across three slots: East-Asian code
 * points use `w:eastAsia`, complex-script code points (Arabic, Hebrew, Indic,
 * South-East Asian) use `w:cs`, and everything else uses `w:ascii`/`w:hAnsi`.
 * folio mirrors this by splitting a run's text into maximal same-script
 * segments that the measurer and the painter both consume, so line wrapping
 * stays in sync with rendering.
 *
 * A three-value discriminator rather than the `isCjk` boolean this started as:
 * the question is "which font slot does this character take?", which already
 * has three answers and may grow again.
 *
 * Ranges are authored with `\u` escapes only — never pasted glyphs (a pasted
 * glyph once silently corrupted an RTL character class here).
 */

/** Which of Word's font slots a code point selects. */
export const SCRIPT_CLASS = {
  /** `w:eastAsia` — CJK ideographs, kana, Hangul. */
  eastAsia: "eastAsia",
  /** `w:cs` — Arabic, Hebrew, Indic, South-East Asian. */
  complex: "complex",
  /** `w:hAnsi` — non-ASCII western text when that slot has its own face. */
  hAnsi: "hAnsi",
  /** `w:ascii` / `w:hAnsi` — everything else. */
  western: "western",
} as const;

export type ScriptClass = (typeof SCRIPT_CLASS)[keyof typeof SCRIPT_CLASS];

export type ScriptSegment = {
  text: string;
  script: ScriptClass;
};

export type ScriptSegmentationOptions = {
  eastAsiaHint?: boolean | undefined;
  hasHAnsiFont?: boolean | undefined;
};

export type HAnsiFontSlot = {
  fontFamily?: string;
  alternateFontFamily?: string;
  hAnsiFontFamily?: string;
  hAnsiAlternateFontFamily?: string;
};

export function hasDistinctHAnsiFont({
  fontFamily,
  alternateFontFamily,
  hAnsiFontFamily,
  hAnsiAlternateFontFamily,
}: HAnsiFontSlot): boolean {
  return (
    hAnsiFontFamily !== undefined &&
    (hAnsiFontFamily !== fontFamily ||
      hAnsiAlternateFontFamily !== alternateFontFamily)
  );
}

const FIRST_CJK_CODE_POINT = 0x11_00;

/**
 * True when a code point belongs to an East-Asian script that Word renders with
 * the `w:eastAsia` font slot: CJK ideographs, kana, Hangul, CJK symbols and
 * punctuation, and fullwidth/halfwidth forms.
 */
export function isCjkCodePoint(cp: number): boolean {
  return (
    (cp >= 0x2e_80 && cp <= 0x2f_ff) || // CJK & Kangxi radicals, ideographic description
    (cp >= 0x30_00 && cp <= 0x33_ff) || // symbols/punctuation, kana, Bopomofo, Hangul compat Jamo, Kanbun, Bopomofo ext, CJK strokes, Katakana phonetic ext, enclosed/compatibility CJK
    (cp >= 0x34_00 && cp <= 0x4d_bf) || // CJK Unified Ideographs Extension A
    (cp >= 0x4e_00 && cp <= 0x9f_ff) || // CJK Unified Ideographs
    (cp >= 0xa9_60 && cp <= 0xa9_7f) || // Hangul Jamo Extended-A
    (cp >= 0xac_00 && cp <= 0xd7_ff) || // Hangul syllables + Jamo Extended-B
    (cp >= 0x11_00 && cp <= 0x11_ff) || // Hangul Jamo
    (cp >= 0xf9_00 && cp <= 0xfa_ff) || // CJK compatibility ideographs
    (cp >= 0xfe_30 && cp <= 0xfe_4f) || // CJK compatibility forms
    (cp >= 0xff_00 && cp <= 0xff_ef) || // Halfwidth and fullwidth forms
    (cp >= 0x2_00_00 && cp <= 0x3_ff_ff) // CJK Unified Ideographs Extension B+ (astral)
  );
}

/**
 * True when the text contains at least one East-Asian code point. Callers use
 * this to skip segmentation entirely on the common all-Latin path.
 */
export function hasCjk(text: string): boolean {
  for (let index = 0; index < text.length; index += 1) {
    if (text.charCodeAt(index) < FIRST_CJK_CODE_POINT) {
      continue;
    }
    // SAFETY: the loop condition bounds the index.
    if (isCjkCodePoint(text.codePointAt(index)!)) {
      return true;
    }
  }
  return false;
}

/**
 * True when a code point belongs to a script Word renders with the `w:cs`
 * (complex script) font slot: the bidirectional scripts plus the Indic and
 * South-East Asian scripts that need contextual shaping.
 *
 * Checked after CJK, which owns the ranges above U+2E80 that would otherwise
 * overlap the presentation forms below.
 */
export function isComplexScriptCodePoint(cp: number): boolean {
  return (
    (cp >= 0x05_90 && cp <= 0x05_ff) || // Hebrew
    (cp >= 0x06_00 && cp <= 0x06_ff) || // Arabic
    (cp >= 0x07_00 && cp <= 0x07_4f) || // Syriac
    (cp >= 0x07_50 && cp <= 0x07_7f) || // Arabic Supplement
    (cp >= 0x07_80 && cp <= 0x07_bf) || // Thaana
    (cp >= 0x07_c0 && cp <= 0x07_ff) || // NKo
    (cp >= 0x08_00 && cp <= 0x08_3f) || // Samaritan
    (cp >= 0x08_40 && cp <= 0x08_5f) || // Mandaic
    (cp >= 0x08_60 && cp <= 0x08_6f) || // Syriac Supplement
    (cp >= 0x08_70 && cp <= 0x08_9f) || // Arabic Extended-B
    (cp >= 0x08_a0 && cp <= 0x08_ff) || // Arabic Extended-A
    (cp >= 0x09_00 && cp <= 0x0d_7f) || // Devanagari through Malayalam
    (cp >= 0x0d_80 && cp <= 0x0d_ff) || // Sinhala
    (cp >= 0x0e_00 && cp <= 0x0e_7f) || // Thai
    (cp >= 0x0e_80 && cp <= 0x0e_ff) || // Lao
    (cp >= 0x0f_00 && cp <= 0x0f_ff) || // Tibetan
    (cp >= 0x10_00 && cp <= 0x10_9f) || // Myanmar
    (cp >= 0x17_80 && cp <= 0x17_ff) || // Khmer
    (cp >= 0xfb_1d && cp <= 0xfb_4f) || // Hebrew presentation forms
    (cp >= 0xfb_50 && cp <= 0xfd_ff) || // Arabic presentation forms-A
    (cp >= 0xfe_70 && cp <= 0xfe_ff) || // Arabic presentation forms-B
    // Astral blocks. The BMP ranges above stop at U+FEFF, which silently left
    // every astral Arabic-family script selecting the western slot.
    (cp >= 0x10_d0_0 && cp <= 0x10_d3_f) || // Hanifi Rohingya
    (cp >= 0x10_ec_0 && cp <= 0x10_ef_f) || // Arabic Extended-C
    (cp >= 0x10_f3_0 && cp <= 0x10_f6_f) || // Sogdian
    (cp >= 0x10_f7_0 && cp <= 0x10_fa_f) || // Old Uyghur
    (cp >= 0x1e_90_0 && cp <= 0x1e_95_f) || // Adlam
    (cp >= 0x1e_e0_0 && cp <= 0x1e_ef_f) // Arabic Mathematical Alphabetic Symbols
  );
}

/**
 * True when `w:rFonts/@w:hint="eastAsia"` moves a code point from the
 * `w:hAnsi` slot to the `w:eastAsia` slot (ECMA-376 §17.3.2.26): the ranges
 * the font-slot table resolves to the East Asian font whenever the hint is
 * `eastAsia`. Basic Latin never moves, and neither do the accented letters of
 * Latin-1 Supplement and the Latin Extended blocks, whose move the table also
 * conditions on the run's East Asian language.
 */
export function isEastAsiaHintCodePoint(cp: number): boolean {
  return (
    // Latin-1 Supplement symbols (inverted exclamation, currency, section, diaeresis,
    // feminine ordinal, soft hyphen, macron, degree through acute, pilcrow through
    // masculine ordinal, vulgar fractions, inverted question, multiply, divide)
    cp === 0xa1 ||
    cp === 0xa4 ||
    cp === 0xa7 ||
    cp === 0xa8 ||
    cp === 0xaa ||
    cp === 0xad ||
    cp === 0xaf ||
    (cp >= 0xb0 && cp <= 0xb4) ||
    (cp >= 0xb6 && cp <= 0xba) ||
    (cp >= 0xbc && cp <= 0xbf) ||
    cp === 0xd7 ||
    cp === 0xf7 ||
    (cp >= 0x02_b0 && cp <= 0x03_6f) || // Spacing Modifier Letters, Combining Diacritical Marks
    (cp >= 0x03_70 && cp <= 0x03_ff) || // Greek
    (cp >= 0x04_00 && cp <= 0x04_ff) || // Cyrillic
    (cp >= 0x20_00 && cp <= 0x20_2e) || // General Punctuation before narrow no-break space
    (cp >= 0x20_30 && cp <= 0x27_bf) || // General Punctuation through Dingbats
    (cp >= 0xe0_00 && cp <= 0xf8_ff) || // Private Use Area
    (cp >= 0xfb_00 && cp <= 0xfb_1c) // Alphabetic Presentation Forms before the Hebrew ones
  );
}

/** Characters assigned to `w:hAnsi` when no East Asian hint moves them. */
export function isHAnsiCodePoint(cp: number): boolean {
  return (
    cp >= 0xa0 &&
    cp <= 0xffff &&
    !isComplexScriptCodePoint(cp) &&
    !isCjkCodePoint(cp)
  );
}

/**
 * Whether a run's `w:hint="eastAsia"` takes effect. A run under `w:cs` or
 * `w:rtl` formats every character with the complex-script slot, which the
 * hint does not override.
 */
export function eastAsiaHintApplies(run: {
  readonly eastAsiaHint?: boolean | undefined;
  readonly forceComplexScript?: boolean | undefined;
  readonly rtl?: boolean | undefined;
}): boolean {
  return (
    run.eastAsiaHint === true &&
    run.forceComplexScript !== true &&
    run.rtl !== true
  );
}

/**
 * Which font slot a single code point selects. CJK wins where ranges meet.
 * `eastAsiaHint` is the run's effective `w:hint="eastAsia"`
 * (see {@link eastAsiaHintApplies}).
 */
export function scriptClassOf(
  cp: number,
  options: ScriptSegmentationOptions = {},
): ScriptClass {
  const { eastAsiaHint = false, hasHAnsiFont = false } = options;
  if (isCjkCodePoint(cp) || (eastAsiaHint && isEastAsiaHintCodePoint(cp))) {
    return SCRIPT_CLASS.eastAsia;
  }
  if (isComplexScriptCodePoint(cp)) {
    return SCRIPT_CLASS.complex;
  }
  if (
    hasHAnsiFont &&
    isHAnsiCodePoint(cp) &&
    !(eastAsiaHint && isEastAsiaHintCodePoint(cp))
  ) {
    return SCRIPT_CLASS.hAnsi;
  }
  return SCRIPT_CLASS.western;
}

const COMBINING_MARK = /^\p{M}$/u;

/**
 * True when a code point extends the cluster before it instead of starting
 * one: a combining mark (Unicode general category M, which covers the
 * variation selectors) or the zero-width joiner. A cluster draws in one face,
 * so such a code point takes its base character's slot rather than its own.
 */
function extendsCluster(cp: number): boolean {
  return (
    cp === 0x20_0d ||
    (cp >= 0x03_00 && COMBINING_MARK.test(String.fromCodePoint(cp)))
  );
}

/**
 * Per code point slot selection that keeps a cluster in one slot: call the
 * returned function with a text's code points in order. A code point that
 * extends a cluster ({@link extendsCluster}) takes the slot of the code point
 * before it; any other takes {@link scriptClassOf}. A mark at the start of
 * the text has no base and keeps its own slot.
 */
export function createScriptClassifier(
  options: ScriptSegmentationOptions = {},
): (cp: number) => ScriptClass {
  let previous: ScriptClass | undefined;
  return (cp) => {
    const own = scriptClassOf(cp, options);
    // The mark test runs only where the slot would change, which keeps the
    // common same-slot path free of it.
    const script =
      previous !== undefined && own !== previous && extendsCluster(cp)
        ? previous
        : own;
    previous = script;
    return script;
  };
}

/**
 * True when a code point belongs to a right-to-left script.
 *
 * A subset of the complex-script ranges: Thai, Lao, Khmer, Myanmar, Tibetan and
 * the Indic scripts shape but read left to right. Shaping needs the answer
 * because the direction decides the order glyphs come back in, and a run shaped
 * the wrong way round reads backwards.
 */
export function isRightToLeftCodePoint(cp: number): boolean {
  return (
    (cp >= 0x05_90 && cp <= 0x05_ff) || // Hebrew
    (cp >= 0x06_00 && cp <= 0x06_ff) || // Arabic
    (cp >= 0x07_00 && cp <= 0x07_4f) || // Syriac
    (cp >= 0x07_50 && cp <= 0x07_7f) || // Arabic Supplement
    (cp >= 0x07_80 && cp <= 0x07_bf) || // Thaana
    (cp >= 0x07_c0 && cp <= 0x07_ff) || // NKo
    (cp >= 0x08_00 && cp <= 0x08_3f) || // Samaritan
    (cp >= 0x08_40 && cp <= 0x08_5f) || // Mandaic
    (cp >= 0x08_60 && cp <= 0x08_6f) || // Syriac Supplement
    (cp >= 0x08_70 && cp <= 0x08_9f) || // Arabic Extended-B
    (cp >= 0x08_a0 && cp <= 0x08_ff) || // Arabic Extended-A
    (cp >= 0xfb_1d && cp <= 0xfb_4f) || // Hebrew presentation forms
    (cp >= 0xfb_50 && cp <= 0xfd_ff) || // Arabic presentation forms-A
    (cp >= 0xfe_70 && cp <= 0xfe_ff) || // Arabic presentation forms-B
    (cp >= 0x10_d0_0 && cp <= 0x10_d3_f) || // Hanifi Rohingya
    (cp >= 0x10_ec_0 && cp <= 0x10_ef_f) || // Arabic Extended-C
    (cp >= 0x10_f3_0 && cp <= 0x10_f6_f) || // Sogdian
    (cp >= 0x10_f7_0 && cp <= 0x10_fa_f) || // Old Uyghur
    (cp >= 0x1e_90_0 && cp <= 0x1e_95_f) || // Adlam
    (cp >= 0x1e_e0_0 && cp <= 0x1e_ef_f) // Arabic Mathematical Alphabetic Symbols
  );
}

/** True when the text contains at least one right-to-left code point. */
export function hasRightToLeft(text: string): boolean {
  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    if (isRightToLeftCodePoint(ch.codePointAt(0)!)) {
      return true;
    }
  }
  return false;
}

/** RLM, RLE, RLO and RLI: marks and controls that order text right to left. */
const RIGHT_TO_LEFT_CONTROL = /[\u200F\u202B\u202E\u2067]/u;

/** True when any of the text can be ordered right to left. */
export const ordersRightToLeft = (text: string): boolean =>
  RIGHT_TO_LEFT_CONTROL.test(text) || hasRightToLeft(text);

/** True when a code point belongs to the Arabic script blocks. */
export function isArabicCodePoint(cp: number): boolean {
  return (
    (cp >= 0x06_00 && cp <= 0x06_ff) || // Arabic
    (cp >= 0x07_50 && cp <= 0x07_7f) || // Arabic Supplement
    (cp >= 0x08_70 && cp <= 0x08_9f) || // Arabic Extended-B
    (cp >= 0x08_a0 && cp <= 0x08_ff) || // Arabic Extended-A
    (cp >= 0xfb_50 && cp <= 0xfd_ff) || // Arabic presentation forms-A
    (cp >= 0xfe_70 && cp <= 0xfe_ff) || // Arabic presentation forms-B
    (cp >= 0x10_ec_0 && cp <= 0x10_ef_f) || // Arabic Extended-C
    (cp >= 0x1e_e0_0 && cp <= 0x1e_ef_f) // Arabic Mathematical Alphabetic Symbols
  );
}

/**
 * ISO-15924 script tag for a text run when it needs script-ordered glyph
 * fallback, or `undefined` for default Latin/neutral ordering.
 */
export function detectRunScript(text: string): "Arab" | undefined {
  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    if (isArabicCodePoint(ch.codePointAt(0)!)) {
      return "Arab";
    }
  }
  return undefined;
}

/**
 * True when the text contains at least one complex-script code point. Callers
 * use this to skip segmentation entirely on the common all-Latin path.
 */
export function hasComplexScript(text: string): boolean {
  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    if (isComplexScriptCodePoint(ch.codePointAt(0)!)) {
      return true;
    }
  }
  return false;
}

/**
 * True when some code point of the text selects the `w:eastAsia` slot: a CJK
 * code point, or under an effective `w:hint="eastAsia"` one the hint moves.
 */
export function hasEastAsiaSlotText(
  text: string,
  eastAsiaHint = false,
): boolean {
  if (!eastAsiaHint) {
    return hasCjk(text);
  }
  const classify = createScriptClassifier({ eastAsiaHint: true });
  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    if (classify(ch.codePointAt(0)!) === SCRIPT_CLASS.eastAsia) {
      return true;
    }
  }
  return false;
}

/** True when text selects `w:hAnsi` and the run has an independent hAnsi face. */
export function hasHAnsiSlotText(
  text: string,
  options: { eastAsiaHint?: boolean | undefined } = {},
): boolean {
  const { eastAsiaHint = false } = options;
  const classify = createScriptClassifier({ eastAsiaHint, hasHAnsiFont: true });
  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    if (classify(ch.codePointAt(0)!) === SCRIPT_CLASS.hAnsi) {
      return true;
    }
  }
  return false;
}

/**
 * Split text into maximal runs of one script class (CJK vs. non-CJK). Iterates
 * by code point so astral ideographs (surrogate pairs) are never split between
 * fonts, and a combining mark stays in its base character's segment (see
 * {@link createScriptClassifier}). Empty input yields no segments;
 * single-class input yields one. `eastAsiaHint` is the run's effective
 * `w:hint="eastAsia"`.
 */
export function segmentByScript(
  text: string,
  options: ScriptSegmentationOptions = {},
): ScriptSegment[] {
  const segments: ScriptSegment[] = [];
  let current = "";
  let currentScript: ScriptClass = SCRIPT_CLASS.western;
  const classify = createScriptClassifier(options);

  for (const ch of text) {
    // SAFETY: for...of over a string yields whole code points.
    const script = classify(ch.codePointAt(0)!);
    if (current.length === 0) {
      current = ch;
      currentScript = script;
      continue;
    }
    if (script === currentScript) {
      current += ch;
      continue;
    }
    segments.push({ text: current, script: currentScript });
    current = ch;
    currentScript = script;
  }

  if (current.length > 0) {
    segments.push({ text: current, script: currentScript });
  }

  return segments;
}
