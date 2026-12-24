/**
 * Replaceable line-break policy for the layout engine.
 *
 * Providers return UTF-16 offsets so their output composes directly with the
 * run and ProseMirror positions used by the rest of the layout pipeline. The
 * default provider uses the platform's Unicode segmenter, then applies the
 * OOXML line-edge restrictions that are available in the flow model.
 */

import {
  getHyphenationDictionaryGeneration,
  hyphenationDictionaryFor,
  hyphenatorOrRequest,
} from "./hyphenationDictionaries";

export type LineBreakPolicy = {
  /** BCP-47 language tag resolved from `w:lang` for this run. */
  locale?: string;
  /** Apply East Asian first/last-character restrictions (`w:kinsoku`). */
  kinsoku?: boolean;
  /** Document replacement list: characters that may not begin a line. */
  noLineBreaksBefore?: ReadonlySet<string>;
  /** Document replacement list: characters that may not end a line. */
  noLineBreaksAfter?: ReadonlySet<string>;
  /** Use the legacy Ethiopic/Amharic compatibility behavior. */
  useLegacyEthiopicAmharicRules?: boolean;
  /** Keep words made entirely of capital letters unhyphenated. */
  doNotHyphenateCaps?: boolean;
  /** The run renders with the DOCX all-caps transform. */
  renderedAllCaps?: boolean;
};

export type LineBreakProvider = {
  /** Legal soft-wrap offsets, in ascending UTF-16 order. */
  findBreaks: (text: string, policy?: LineBreakPolicy) => number[];
  /** Grapheme-safe emergency-wrap offsets, in ascending UTF-16 order. */
  findGraphemeBreaks: (text: string, policy?: LineBreakPolicy) => number[];
  /** Dictionary-based discretionary hyphen offsets, in ascending UTF-16 order. */
  findHyphenationBreaks?: (text: string, policy?: LineBreakPolicy) => number[];
  /** Whether a trailing grapheme may overhang the line edge. */
  isHangingPunctuation?: (text: string, policy?: LineBreakPolicy) => boolean;
};

const SEGMENTER_CACHE_LIMIT = 16;
const LINE_BREAK_LOCALE_CACHE_LIMIT = 16;
const DEFAULT_SEGMENTER_KEY = "";
const SOFT_HYPHEN = "\u00AD";
const ZERO_WIDTH_SPACE = "\u200B";
const NEXT_LINE = "\u0085";
const FIRST_COMBINING_MARK_CODE_POINT = 0x0300;
const COMBINING_MARK = /^\p{Mark}$/u;
const LETTER = /^\p{Letter}$/u;
export const MAX_HYPHENATION_WORD_LENGTH = 256;

const wordSegmenters = new Map<string, Intl.Segmenter>();
const graphemeSegmenters = new Map<string, Intl.Segmenter>();
const eastAsianLineBreakLocales = new Map<string, boolean>();

const segmenterLocale = (locale?: string): string | undefined => {
  const language = locale?.trim().replaceAll("_", "-").split("-").at(0);
  return language && /^[a-z]{2,3}$/iu.test(language)
    ? language.toLowerCase()
    : undefined;
};

export const DICTIONARY_BREAK_SCRIPT =
  /[\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
const CJK_SCRIPT =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
// Word limits overflow punctuation to runs whose language is Chinese,
// Japanese, Korean, or Yi (treated as Simplified Chinese). Applying the
// East-Asian punctuation set to Latin runs lets ordinary commas and periods
// exceed a margin, changing otherwise unrelated line and page breaks.
const WORD_HANGING_PUNCTUATION_LANGUAGES = new Set([
  "cmn",
  "ii",
  "ja",
  "ko",
  "zh",
]);
const EAST_ASIAN_LINE_BREAK_SCRIPTS = new Set([
  "Hans",
  "Hant",
  "Jpan",
  "Kore",
  "Yiii",
]);
const SIMPLE_BREAK_TEXT =
  /^[\p{Script=Latin}\p{Script=Cyrillic}\p{Script=Greek}\p{Number}\p{Punctuation}\p{White_Space}]*$/u;
/**
 * Hyphens and dashes a line may end with, whatever follows: a letter, a digit,
 * punctuation or another dash. The horizontal bar (U+2015) and the minus sign
 * (U+2212) are not among them.
 */
const BREAK_AFTER_DASH: ReadonlySet<string> = new Set([
  "-",
  "\u058A", // Armenian hyphen
  "\u05BE", // Hebrew maqaf
  "\u1400", // Canadian syllabics hyphen
  "\u1806", // Mongolian todo soft hyphen
  "\u2010", // hyphen
  "\u2012", // figure dash
  "\u2013", // en dash
  "\u2014", // em dash
  "\u2E17", // double oblique hyphen
  "\u2E40", // double hyphen
  "\u30A0", // katakana-hiragana double hyphen
  "\uFE63", // small hyphen-minus
  "\uFF0D", // fullwidth hyphen-minus
]);
const BREAK_AFTER_CHARACTER: ReadonlySet<string> = new Set([
  ...BREAK_AFTER_DASH,
  ZERO_WIDTH_SPACE,
  "\u00AD", // soft hyphen
]);

export const isBreakAfterDash = (character: string): boolean =>
  BREAK_AFTER_DASH.has(character);

/** Whether a line may end after `character`, white space aside. */
export const isBreakAfterCharacter = (character: string): boolean =>
  BREAK_AFTER_CHARACTER.has(character);
// UAX #14 classes GL (no-break spaces, non-breaking hyphen) and WJ (word
// joiner, zero-width no-break space) glue their neighbours together: a line
// never breaks after them, and never before them, except that a GL character
// may start a line after a space or hyphen break (rules LB11, LB12, LB12a).
const isGlueCodeUnit = (code: number): boolean =>
  code >= 0x00a0 &&
  (code === 0x00a0 ||
    code === 0x2007 ||
    code === 0x2011 ||
    code === 0x202f ||
    code === 0x2060 ||
    code === 0xfeff);
const isWordJoinerCodeUnit = (code: number): boolean =>
  code === 0x2060 || code === 0xfeff;

const isBreakingWhitespace = (character: string): boolean =>
  /\s/u.test(character) && !isGlueCodeUnit(character.charCodeAt(0));

export const isNonBreakingGlue = (character: string | undefined): boolean =>
  character?.length === 1 && isGlueCodeUnit(character.charCodeAt(0));

/**
 * Whether glue characters permit a line break between `previous` and `next`.
 * Only the character after the break matters here: glue characters are never
 * break opportunities themselves, so a break after one is never proposed.
 */
export const gluePermitsBreakBefore = (
  previous: string | undefined,
  next: string | undefined,
): boolean => {
  if (!isNonBreakingGlue(next)) {
    return true;
  }
  if (
    isWordJoinerCodeUnit(next?.charCodeAt(0) ?? 0) ||
    previous === undefined
  ) {
    return false;
  }
  return isBreakingWhitespace(previous) || BREAK_AFTER_CHARACTER.has(previous);
};

type LineBoundaryOptions = {
  previous: string | undefined;
  next: string | undefined;
};

export const unicodeLineBoundaryPermitsBreak = ({
  previous,
  next,
}: LineBoundaryOptions): boolean => {
  if (next === ZERO_WIDTH_SPACE) {
    return false;
  }
  if (
    (previous === "\u17D2" || previous === "\u1039") &&
    next !== undefined &&
    LETTER.test(next)
  ) {
    return false;
  }
  if (
    next !== undefined &&
    next.charCodeAt(0) >= FIRST_COMBINING_MARK_CODE_POINT &&
    COMBINING_MARK.test(next) &&
    previous !== undefined &&
    previous !== ZERO_WIDTH_SPACE &&
    previous !== NEXT_LINE &&
    !BREAK_AFTER_CHARACTER.has(previous) &&
    !isBreakingWhitespace(previous)
  ) {
    return false;
  }
  return true;
};

// ECMA-376 kinsoku defaults are language-specific and can be replaced by
// settings.xml. This conservative common set covers punctuation excluded from
// line edges across Japanese and Chinese documents when no custom list applies.
const DEFAULT_PROHIBITED_LINE_START = new Set([
  "!",
  "%",
  ")",
  ",",
  ".",
  ":",
  ";",
  "?",
  "]",
  "}",
  "、",
  "。",
  "〉",
  "》",
  "」",
  "』",
  "】",
  "〕",
  "）",
  "］",
  "｝",
  "，",
  "．",
  "：",
  "；",
  "！",
  "％",
  "？",
  "…",
  "’",
  "”",
]);

const DEFAULT_PROHIBITED_LINE_END = new Set([
  "$",
  "(",
  "[",
  "{",
  "£",
  "¥",
  "〈",
  "《",
  "「",
  "『",
  "【",
  "〔",
  "（",
  "［",
  "｛",
  "‘",
  "“",
]);

const getSegmenter = (
  cache: Map<string, Intl.Segmenter>,
  granularity: "word" | "grapheme",
  locale?: string,
): Intl.Segmenter => {
  const normalizedLocale = segmenterLocale(locale);
  const key = normalizedLocale ?? DEFAULT_SEGMENTER_KEY;
  const cached = cache.get(key);
  if (cached) {
    return cached;
  }

  const segmenter = new Intl.Segmenter(normalizedLocale, { granularity });
  if (cache.size >= SEGMENTER_CACHE_LIMIT) {
    const oldestKey = cache.keys().next().value;
    if (typeof oldestKey === "string") {
      cache.delete(oldestKey);
    }
  }
  cache.set(key, segmenter);
  return segmenter;
};

/**
 * The boundaries between dictionary words of scripts written without spaces
 * (Thai, Lao, Khmer, Myanmar), as UTF-16 offsets into `text`. Only the word
 * segmentation decides them: hyphen and punctuation breaks are not words.
 */
export const dictionaryWordBreaks = (
  text: string,
  locale?: string,
): number[] => {
  if (!DICTIONARY_BREAK_SCRIPT.test(text)) return [];
  const breaks: number[] = [];
  let previousWord: string | undefined;
  for (const segment of getSegmenter(wordSegmenters, "word", locale).segment(
    text,
  )) {
    if (!segment.isWordLike) {
      previousWord = undefined;
      continue;
    }
    if (
      previousWord !== undefined &&
      (DICTIONARY_BREAK_SCRIPT.test(previousWord) ||
        DICTIONARY_BREAK_SCRIPT.test(segment.segment))
    ) {
      breaks.push(segment.index);
    }
    previousWord = segment.segment;
  }
  return breaks;
};

const firstCodePoint = (text: string, index: number): string | undefined => {
  if (index >= text.length) {
    return undefined;
  }
  return String.fromCodePoint(text.codePointAt(index) ?? 0);
};

const previousCodePoint = (text: string, index: number): string | undefined => {
  if (index <= 0) {
    return undefined;
  }
  const trailing = text.charCodeAt(index - 1);
  if (trailing >= 0xdc00 && trailing <= 0xdfff && index >= 2) {
    return text.slice(index - 2, index);
  }
  return text[index - 1];
};

const isProhibitedLineStart = (
  character: string | undefined,
  policy?: LineBreakPolicy,
): boolean =>
  character !== undefined &&
  policy?.kinsoku !== false &&
  (policy?.noLineBreaksBefore !== undefined
    ? policy.noLineBreaksBefore.has(character)
    : DEFAULT_PROHIBITED_LINE_START.has(character));

const isProhibitedLineEnd = (
  character: string | undefined,
  policy?: LineBreakPolicy,
): boolean =>
  character !== undefined &&
  policy?.kinsoku !== false &&
  (policy?.noLineBreaksAfter !== undefined
    ? policy.noLineBreaksAfter.has(character)
    : DEFAULT_PROHIBITED_LINE_END.has(character));

const isCjkLineBreakParticipant = (
  character: string | undefined,
  policy?: LineBreakPolicy,
): boolean =>
  character !== undefined &&
  // Basic CJK character-by-character breaking applies regardless of the
  // kinsoku setting; only the prohibited-edge participant checks below are
  // kinsoku-gated, matching `isProhibitedLineStart`/`isProhibitedLineEnd`.
  (CJK_SCRIPT.test(character) ||
    (policy?.kinsoku !== false &&
      (DEFAULT_PROHIBITED_LINE_START.has(character) ||
        DEFAULT_PROHIBITED_LINE_END.has(character) ||
        policy?.noLineBreaksBefore?.has(character) === true ||
        policy?.noLineBreaksAfter?.has(character) === true)));

const isLegacyEthiopicBreakCharacter = (
  character: string | undefined,
  policy?: LineBreakPolicy,
): boolean => {
  if (!policy?.useLegacyEthiopicAmharicRules || character === undefined) {
    return false;
  }
  const codePoint = character.codePointAt(0);
  return codePoint !== undefined && codePoint >= 0x1361 && codePoint <= 0x1368;
};

const localeUsesEastAsianLineBreaking = (
  locale?: string,
): boolean | undefined => {
  const language = segmenterLocale(locale);
  if (language === undefined) {
    return undefined;
  }
  const normalized =
    locale?.trim().replaceAll("_", "-").toLowerCase() ?? language;
  const cached = eastAsianLineBreakLocales.get(normalized);
  if (cached !== undefined) {
    return cached;
  }
  const subtags = normalized.split("-");
  const extensionIndex = subtags.findIndex(
    (part, index) => index > 0 && part.length === 1,
  );
  const explicitScript = subtags
    .slice(1, extensionIndex === -1 ? undefined : extensionIndex)
    .find((part) => /^[a-z]{4}$/u.test(part));
  const script = explicitScript
    ? `${explicitScript[0]?.toUpperCase()}${explicitScript.slice(1)}`
    : new Intl.Locale(language).maximize().script;
  const result =
    WORD_HANGING_PUNCTUATION_LANGUAGES.has(language) ||
    (script !== undefined && EAST_ASIAN_LINE_BREAK_SCRIPTS.has(script));
  if (eastAsianLineBreakLocales.size >= LINE_BREAK_LOCALE_CACHE_LIMIT) {
    const oldestKey = eastAsianLineBreakLocales.keys().next().value;
    if (typeof oldestKey === "string") {
      eastAsianLineBreakLocales.delete(oldestKey);
    }
  }
  eastAsianLineBreakLocales.set(normalized, result);
  return result;
};

const usesEastAsianLineBreaking = (text: string, locale?: string): boolean =>
  localeUsesEastAsianLineBreaking(locale) ?? CJK_SCRIPT.test(text);

const allowsBreak = (
  text: string,
  index: number,
  policy: LineBreakPolicy | undefined,
  usesEastAsianRules: boolean,
  nextLineStart?: string,
): boolean => {
  const previous = previousCodePoint(text, index);
  const next = nextLineStart ?? firstCodePoint(text, index);
  const appliesLineEdgeRestrictions =
    usesEastAsianRules ||
    policy?.kinsoku === true ||
    policy?.noLineBreaksBefore !== undefined ||
    policy?.noLineBreaksAfter !== undefined;
  if (!appliesLineEdgeRestrictions) {
    return true;
  }
  const permitsSpacedPercentage =
    previous === " " &&
    next === "%" &&
    policy?.kinsoku !== true &&
    policy?.noLineBreaksBefore === undefined &&
    !usesEastAsianRules;
  if (permitsSpacedPercentage) {
    return !isProhibitedLineEnd(previous, policy);
  }
  return (
    !isProhibitedLineEnd(previous, policy) &&
    !isProhibitedLineStart(next, policy)
  );
};

const pushBreak = (
  breaks: number[],
  text: string,
  index: number,
  policy: LineBreakPolicy | undefined,
  usesEastAsianRules: boolean,
  nextLineStart?: string,
): void => {
  if (index <= 0 || index > text.length || breaks.at(-1) === index) {
    return;
  }
  if (
    (text.charCodeAt(index) >= FIRST_COMBINING_MARK_CODE_POINT &&
      !unicodeLineBoundaryPermitsBreak({
        previous: previousCodePoint(text, index),
        next: firstCodePoint(text, index),
      })) ||
    (isGlueCodeUnit(text.charCodeAt(index)) &&
      !gluePermitsBreakBefore(previousCodePoint(text, index), text[index]))
  ) {
    return;
  }
  if (allowsBreak(text, index, policy, usesEastAsianRules, nextLineStart)) {
    breaks.push(index);
  }
};

const findSimpleGraphemeBreaks = (text: string): number[] | undefined => {
  if (!SIMPLE_BREAK_TEXT.test(text)) {
    return undefined;
  }

  const breaks: number[] = [];
  for (let index = 0; index < text.length; index += 1) {
    const codeUnit = text.charCodeAt(index);
    if (codeUnit >= 0xd800 && codeUnit <= 0xdfff) {
      return undefined;
    }
    if (codeUnit === 0x0d && text.charCodeAt(index + 1) === 0x0a) {
      index += 1;
    }
    breaks.push(index + 1);
  }
  return breaks;
};

const findUnicodeGraphemeBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] => {
  const simpleBreaks = findSimpleGraphemeBreaks(text);
  if (simpleBreaks !== undefined) {
    return simpleBreaks;
  }

  const breaks: number[] = [];
  for (const segment of getSegmenter(
    graphemeSegmenters,
    "grapheme",
    policy?.locale,
  ).segment(text)) {
    const end = segment.index + segment.segment.length;
    let position = segment.index;
    for (const character of segment.segment) {
      position += character.length;
      if (
        position < end &&
        (isBreakingWhitespace(character) ||
          BREAK_AFTER_CHARACTER.has(character)) &&
        unicodeLineBoundaryPermitsBreak({
          previous: character,
          next: firstCodePoint(text, position),
        })
      ) {
        breaks.push(position);
      }
    }
    if (
      unicodeLineBoundaryPermitsBreak({
        previous: previousCodePoint(text, end),
        next: firstCodePoint(text, end),
      })
    ) {
      breaks.push(end);
    }
  }
  return breaks;
};

const isSimpleWhitespace = (character: string, codePoint: number): boolean =>
  codePoint === 0x20 ||
  (codePoint >= 0x09 && codePoint <= 0x0d) ||
  (codePoint > 0x7f && /\s/u.test(character));

/**
 * Find the complete set of Unicode line-break opportunities for simple text
 * without invoking `Intl.Segmenter`.
 *
 * Latin, Cyrillic, and Greek letters plus ordinary numbers, punctuation, and
 * spacing are single grapheme clusters, except CRLF, which Unicode treats as
 * one cluster. Returning `undefined` for combining marks, astral characters,
 * dictionary-segmented scripts, CJK, and other complex input keeps the full
 * Unicode provider responsible for those cases.
 */
const findSimpleBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] | undefined => {
  if (!SIMPLE_BREAK_TEXT.test(text)) {
    return undefined;
  }

  const breaks: number[] = [];
  const usesEastAsianRules = usesEastAsianLineBreaking(text, policy?.locale);
  let whitespaceRunEnd = 0;
  let nextVisibleAfterWhitespace: string | undefined;
  for (let index = 0; index < text.length; index += 1) {
    const codePoint = text.charCodeAt(index);
    if (codePoint >= 0xd800 && codePoint <= 0xdfff) {
      return undefined;
    }
    if (codePoint === 0x0d && text.charCodeAt(index + 1) === 0x0a) {
      continue;
    }
    // SAFETY: index is bounded by text.length, and surrogate code units have
    // already fallen back to the complete Unicode provider above.
    const character = text[index]!;
    const isBreakableWhitespace =
      isSimpleWhitespace(character, codePoint) && !isGlueCodeUnit(codePoint);
    if (isBreakableWhitespace) {
      if (index >= whitespaceRunEnd) {
        whitespaceRunEnd = index + 1;
        let next = firstCodePoint(text, whitespaceRunEnd);
        while (next !== undefined && isBreakingWhitespace(next)) {
          whitespaceRunEnd += next.length;
          next = firstCodePoint(text, whitespaceRunEnd);
        }
        nextVisibleAfterWhitespace = next;
      }
      pushBreak(
        breaks,
        text,
        index + 1,
        policy,
        usesEastAsianRules,
        nextVisibleAfterWhitespace,
      );
    } else if (
      BREAK_AFTER_CHARACTER.has(character) ||
      isLegacyEthiopicBreakCharacter(character, policy)
    ) {
      pushBreak(breaks, text, index + 1, policy, usesEastAsianRules);
    }
  }

  return breaks;
};

const findUnicodeBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] => {
  if (text.length === 0) {
    return [];
  }

  const simpleBreaks = findSimpleBreaks(text, policy);
  if (simpleBreaks !== undefined) {
    return simpleBreaks;
  }

  const breaks: number[] = [];
  const usesEastAsianRules = usesEastAsianLineBreaking(text, policy?.locale);
  const graphemeBreaks = findUnicodeGraphemeBreaks(text, policy);
  let whitespaceRunEnd = 0;
  let nextVisibleAfterWhitespace: string | undefined;
  for (const index of graphemeBreaks) {
    const previous = previousCodePoint(text, index);
    if (previous !== undefined && isBreakingWhitespace(previous)) {
      if (index > whitespaceRunEnd) {
        whitespaceRunEnd = index;
        let next = firstCodePoint(text, whitespaceRunEnd);
        while (next !== undefined && isBreakingWhitespace(next)) {
          whitespaceRunEnd += next.length;
          next = firstCodePoint(text, whitespaceRunEnd);
        }
        nextVisibleAfterWhitespace = next;
      }
      pushBreak(
        breaks,
        text,
        index,
        policy,
        usesEastAsianRules,
        nextVisibleAfterWhitespace,
      );
    } else if (
      previous !== undefined &&
      (BREAK_AFTER_CHARACTER.has(previous) ||
        isLegacyEthiopicBreakCharacter(previous, policy))
    ) {
      pushBreak(breaks, text, index, policy, usesEastAsianRules);
    }
  }

  const dictionaryBreaks = dictionaryWordBreaks(text, policy?.locale);
  const hasCjk = CJK_SCRIPT.test(text);
  // The grapheme pass alone produces unique offsets in ascending order.
  if (dictionaryBreaks.length === 0 && !hasCjk) return breaks;

  for (const end of dictionaryBreaks) {
    pushBreak(breaks, text, end, policy, usesEastAsianRules);
  }

  if (hasCjk) {
    for (const index of graphemeBreaks) {
      const previous = previousCodePoint(text, index);
      if (isCjkLineBreakParticipant(previous, policy)) {
        pushBreak(breaks, text, index, policy, usesEastAsianRules);
      }
    }
  }

  return [...new Set(breaks)].sort((left, right) => left - right);
};

const isAllCapsWord = (text: string, locale?: string): boolean => {
  const letters = [...text]
    .filter((character) => /\p{Letter}/u.test(character))
    .join("");
  if (letters.length === 0) {
    return false;
  }
  const casingLocale = segmenterLocale(locale);
  return (
    letters === letters.toLocaleUpperCase(casingLocale) &&
    letters !== letters.toLocaleLowerCase(casingLocale)
  );
};

const findPatternHyphenationBreaks = (
  text: string,
  policy?: LineBreakPolicy,
): number[] => {
  if (text.length > MAX_HYPHENATION_WORD_LENGTH || text.includes(SOFT_HYPHEN)) {
    return [];
  }
  const dictionary = hyphenationDictionaryFor(policy?.locale);
  if (!dictionary) {
    return [];
  }
  if (
    policy?.doNotHyphenateCaps &&
    (policy.renderedAllCaps === true || isAllCapsWord(text, policy.locale))
  ) {
    return [];
  }
  const hyphenate = hyphenatorOrRequest(dictionary);
  if (!hyphenate) {
    return [];
  }

  const hyphenated = hyphenate(text);
  const breaks: number[] = [];
  let sourceOffset = 0;
  for (const character of hyphenated) {
    if (character === SOFT_HYPHEN) {
      breaks.push(sourceOffset);
      continue;
    }
    sourceOffset += character.length;
  }
  return sourceOffset === text.length ? breaks : [];
};

const isDefaultHangingPunctuation = (
  text: string,
  policy?: LineBreakPolicy,
): boolean => {
  const language = segmenterLocale(policy?.locale);
  if (!language || !WORD_HANGING_PUNCTUATION_LANGUAGES.has(language)) {
    return false;
  }
  const characters = [...text];
  return (
    characters.length > 0 &&
    characters.every((character) => isProhibitedLineStart(character, policy))
  );
};

export const defaultLineBreakProvider: LineBreakProvider = {
  findBreaks: findUnicodeBreaks,
  findGraphemeBreaks: findUnicodeGraphemeBreaks,
  findHyphenationBreaks: findPatternHyphenationBreaks,
  isHangingPunctuation: isDefaultHangingPunctuation,
};

let activeLineBreakProvider = defaultLineBreakProvider;
let lineBreakProviderGeneration = 0;

export const getLineBreakProvider = (): LineBreakProvider =>
  activeLineBreakProvider;

/**
 * Changes whenever the active provider or a hyphenation dictionary changes, so
 * layout caches cannot go stale. Both counters only grow, so their sum does too.
 */
export const getLineBreakProviderGeneration = (): number =>
  lineBreakProviderGeneration + getHyphenationDictionaryGeneration();

export const setLineBreakProvider = (provider: LineBreakProvider): void => {
  activeLineBreakProvider = provider;
  lineBreakProviderGeneration += 1;
};

export const resetLineBreakProvider = (): void => {
  activeLineBreakProvider = defaultLineBreakProvider;
  lineBreakProviderGeneration += 1;
};
