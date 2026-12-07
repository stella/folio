/**
 * Script-specific `ST_NumberFormat` values (ECMA-376 Part 1 §17.18.59):
 * Chinese, Japanese and Korean numerals, enclosed digits, kana and hangul
 * sequences, and Thai, Devanagari, Cyrillic and Vietnamese counters.
 *
 * Every formatter here takes a non-negative safe integer and returns
 * `undefined` when the format has no spelling for it, so the caller writes the
 * decimal value instead of inventing a numeral.
 */

import type { CounterFormat } from "../types/document";

/** Largest value the place-value and word formats spell out. */
const MAX_SPELLED_VALUE = 999_999;

/**
 * Values past this start again from 1 in the Thai digit and roman formats.
 */
export const DIGIT_SET_PERIOD = 32_767;

/**
 * A letter is written at most this many times before its set (Latin, Thai,
 * Cyrillic) starts again.
 */
export const MAX_LETTER_REPEATS = 30;

/** Start again from 1 past `period`; 0 stays 0. */
export const wrapCounter = (value: number, period: number): number =>
  value < 1 ? 0 : ((value - 1) % period) + 1;

const codePointRange = (first: number, last: number): string[] =>
  Array.from({ length: last - first + 1 }, (_, offset) =>
    String.fromCodePoint(first + offset),
  );

/** `value` with each ASCII digit replaced by the glyph at that index. */
const substituteDigits = (value: number, glyphs: readonly string[]): string =>
  [...String(value)].map((digit) => glyphs[Number(digit)] ?? digit).join("");

/** The glyph for 1…`glyphs.length`; nothing outside that range. */
const enumerated = (
  value: number,
  glyphs: readonly string[],
): string | undefined =>
  value >= 1 && value <= glyphs.length ? glyphs[value - 1] : undefined;

/** One letter per value, starting again from the first after the last. */
const cycled = (
  value: number,
  letters: readonly string[],
): string | undefined =>
  value >= 1 ? letters[(value - 1) % letters.length] : undefined;

/**
 * One letter, written once more on each pass through the set (`а`, … `я`,
 * `аа`). Past `period` the sequence starts again; zero has no letter and is
 * written as a space.
 */
const repeatedLetter = (
  value: number,
  letters: readonly string[],
  period = letters.length * MAX_LETTER_REPEATS,
): string => {
  const position = wrapCounter(value, period);
  if (position === 0) {
    return " ";
  }
  const letter = letters[(position - 1) % letters.length] ?? "";
  return letter.repeat(Math.floor((position - 1) / letters.length) + 1);
};

// ---------------------------------------------------------------------------
// Place-value numerals (ten, hundred, thousand, ten thousand)

type PlaceValueNumerals = {
  /** Glyphs for 0–9. */
  digits: readonly string[];
  /** Ten, hundred and thousand, in that order. */
  places: readonly [string, string, string];
  tenThousand: string;
  /** Written once for each run of skipped places between two digits. */
  zeroGap?: string;
  /**
   * Where a 1 before a place glyph is left out: only in 10–19, before every
   * place, or never.
   */
  bareOne: "teens" | "always" | "never";
  /** Whether a 1 before the ten-thousand glyph is left out. */
  bareOneTenThousand: boolean;
};

const chars = (text: string): readonly string[] => [...text];

const CHINESE_THOUSANDS: PlaceValueNumerals = {
  digits: chars("〇一二三四五六七八九"),
  places: ["十", "百", "千"],
  tenThousand: "万",
  zeroGap: "〇",
  bareOne: "teens",
  bareOneTenThousand: false,
};

const TAIWANESE_THOUSANDS: PlaceValueNumerals = {
  ...CHINESE_THOUSANDS,
  digits: chars("零一二三四五六七八九"),
  tenThousand: "萬",
  zeroGap: "零",
};

const CHINESE_LEGAL_SIMPLIFIED: PlaceValueNumerals = {
  digits: chars("零壹贰叁肆伍陆柒捌玖"),
  places: ["拾", "佰", "仟"],
  tenThousand: "萬",
  zeroGap: "零",
  bareOne: "never",
  bareOneTenThousand: false,
};

const CHINESE_LEGAL_TRADITIONAL: PlaceValueNumerals = {
  ...CHINESE_LEGAL_SIMPLIFIED,
  digits: chars("零壹貳參肆伍陸柒捌玖"),
};

const JAPANESE_COUNTING: PlaceValueNumerals = {
  digits: chars("〇一二三四五六七八九"),
  places: ["十", "百", "千"],
  tenThousand: "万",
  bareOne: "always",
  bareOneTenThousand: false,
};

/** Legal forms exist for 1, 2, 3 and 5 only; `阡` is the legal thousand. */
const JAPANESE_LEGAL: PlaceValueNumerals = {
  digits: chars("〇壱弐参四伍六七八九"),
  places: ["拾", "百", "阡"],
  tenThousand: "萬",
  bareOne: "never",
  bareOneTenThousand: false,
};

const KOREAN_COUNTING: PlaceValueNumerals = {
  digits: chars("영일이삼사오육칠팔구"),
  places: ["십", "백", "천"],
  tenThousand: "만",
  bareOne: "always",
  bareOneTenThousand: true,
};

/**
 * 1…9999 in `numerals`. `teens` marks a whole value in 10–19; `afterTenThousand`
 * marks the group written after the ten-thousand glyph, where a leading 1 of
 * the thousands is always written so it is not read as part of the count above.
 */
const placeValueGroup = (
  group: number,
  numerals: PlaceValueNumerals,
  teens: boolean,
  afterTenThousand: boolean,
): string => {
  const [ten, hundred, thousand] = numerals.places;
  const columns = [
    { size: 1000, glyph: thousand },
    { size: 100, glyph: hundred },
    { size: 10, glyph: ten },
    { size: 1, glyph: "" },
  ];
  let text = "";
  let skipped = false;
  for (const { size, glyph } of columns) {
    const digit = Math.floor(group / size) % 10;
    if (digit === 0) {
      skipped ||= text.length > 0;
      continue;
    }
    if (skipped && numerals.zeroGap !== undefined) {
      text += numerals.zeroGap;
    }
    skipped = false;
    const omitOne =
      digit === 1 &&
      size > 1 &&
      (numerals.bareOne === "always" ||
        (numerals.bareOne === "teens" && teens)) &&
      !(afterTenThousand && size === 1000);
    text += (omitOne ? "" : (numerals.digits[digit] ?? "")) + glyph;
  }
  return text;
};

const placeValue = (
  value: number,
  numerals: PlaceValueNumerals,
): string | undefined => {
  if (value > MAX_SPELLED_VALUE) {
    return undefined;
  }
  if (value === 0) {
    return numerals.digits[0];
  }
  const upper = Math.floor(value / 10_000);
  const lower = value % 10_000;
  if (upper === 0) {
    return placeValueGroup(lower, numerals, value >= 10 && value < 20, false);
  }
  let text =
    (upper === 1 && numerals.bareOneTenThousand
      ? ""
      : placeValueGroup(upper, numerals, false, false)) + numerals.tenThousand;
  if (lower === 0) {
    return text;
  }
  if (lower < 1000 && numerals.zeroGap !== undefined) {
    text += numerals.zeroGap;
  }
  return text + placeValueGroup(lower, numerals, false, true);
};

/** `chineseCounting`: ten-forms below 100, then one digit glyph per digit. */
const CHINESE_COUNTING_DIGITS = chars("○一二三四五六七八九");
const chineseCounting = (value: number): string => {
  if (value < 10) {
    return CHINESE_COUNTING_DIGITS[value] ?? "";
  }
  if (value >= 100) {
    return substituteDigits(value, CHINESE_COUNTING_DIGITS);
  }
  const tens = Math.floor(value / 10);
  const ones = value % 10;
  return (
    (tens === 1 ? "" : (CHINESE_COUNTING_DIGITS[tens] ?? "")) +
    "十" +
    (ones === 0 ? "" : (CHINESE_COUNTING_DIGITS[ones] ?? ""))
  );
};

const KOREAN_NATIVE_ONES = [
  "",
  "하나",
  "둘",
  "셋",
  "넷",
  "다섯",
  "여섯",
  "일곱",
  "여덟",
  "아홉",
] as const;
const KOREAN_NATIVE_TENS = [
  "",
  "열",
  "스물",
  "서른",
  "마흔",
  "쉰",
  "예순",
  "일흔",
  "여든",
  "아흔",
] as const;

/** `koreanLegal`: native Korean words for 1–99, Sino-Korean counting above. */
const koreanLegal = (value: number): string | undefined => {
  if (value < 1) {
    return undefined;
  }
  if (value > 99) {
    return placeValue(value, KOREAN_COUNTING);
  }
  const tens = KOREAN_NATIVE_TENS[Math.floor(value / 10)] ?? "";
  const ones = KOREAN_NATIVE_ONES[value % 10] ?? "";
  return tens + ones;
};

const HEAVENLY_STEMS = chars("甲乙丙丁戊己庚辛壬癸");
// The eleventh earthly branch is written U+620D, the glyph layouts show.
const EARTHLY_BRANCHES = chars("子丑寅卯辰巳午未申酉戍亥");

/** `ideographZodiacTraditional`: the sixty stem-and-branch pairs, then again. */
const sexagenaryCycle = (value: number): string | undefined => {
  if (value < 1) {
    return undefined;
  }
  const index = value - 1;
  return `${HEAVENLY_STEMS[index % 10] ?? ""}${EARTHLY_BRANCHES[index % 12] ?? ""}`;
};

const ENCLOSED_CIRCLE = codePointRange(0x2460, 0x2473); // ①…⑳
const ENCLOSED_PAREN = codePointRange(0x2474, 0x2487); // ⑴…⒇
const ENCLOSED_FULLSTOP = codePointRange(0x2488, 0x249b); // ⒈…⒛
const IDEOGRAPH_ENCLOSED = codePointRange(0x3220, 0x3229); // ㈠…㈩
const FULL_WIDTH_DIGITS = codePointRange(0xff10, 0xff19);
const IDEOGRAPH_DIGITS = chars("〇一二三四五六七八九");

const GANADA = chars("가나다라마바사아자차카타파하");
const CHOSUNG = chars("ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ");
// The gojūon order without ヰ and ヱ, which have no half-width form.
const AIUEO_FULL_WIDTH = chars(
  "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン",
);
const AIUEO_HALF_WIDTH = chars(
  "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ",
);
// The iroha order. The half-width set keeps full-width ヰ and ヱ.
const IROHA_FULL_WIDTH = chars(
  "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン",
);
const IROHA_HALF_WIDTH = chars(
  "ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ",
);

// ---------------------------------------------------------------------------
// Thai, Devanagari, Cyrillic, Vietnamese

// Thai consonants U+0E01–U+0E2E without the obsolete ฃ, ฅ and ฆ the format
// leaves out, and without the vowels ฤ and ฦ.
const THAI_LETTERS = codePointRange(0x0e01, 0x0e2e).filter(
  (letter) => !["ฃ", "ฅ", "ฆ", "ฤ", "ฦ"].includes(letter),
);
const THAI_DIGITS = codePointRange(0x0e50, 0x0e59);
const THAI_DIGIT_WORDS = [
  "ศูนย์",
  "หนึ่ง",
  "สอง",
  "สาม",
  "สี่",
  "ห้า",
  "หก",
  "เจ็ด",
  "แปด",
  "เก้า",
] as const;
/** Hundred, thousand, ten thousand, hundred thousand. */
const THAI_HIGH_PLACES = ["ร้อย", "พัน", "หมื่น", "แสน"] as const;

/** The word before `สิบ`: none for ten, `ยี่` for twenty. */
const thaiTensPrefix = (digit: number): string => {
  if (digit === 1) {
    return "";
  }
  return digit === 2 ? "ยี่" : (THAI_DIGIT_WORDS[digit] ?? "");
};

/**
 * `thaiCounting`: Thai number words. Ten is `สิบ` alone, twenty `ยี่สิบ`, and a
 * final one after any higher place is `เอ็ด`.
 */
const thaiCounting = (value: number): string | undefined => {
  if (value > MAX_SPELLED_VALUE) {
    return undefined;
  }
  if (value === 0) {
    return THAI_DIGIT_WORDS[0];
  }
  const digits = [...String(value)].map(Number);
  let text = "";
  digits.forEach((digit, index) => {
    const place = digits.length - 1 - index;
    if (digit === 0) {
      return;
    }
    if (place === 0) {
      text +=
        digit === 1 && value > 1 ? "เอ็ด" : (THAI_DIGIT_WORDS[digit] ?? "");
    } else if (place === 1) {
      text += `${thaiTensPrefix(digit)}สิบ`;
    } else {
      text += `${THAI_DIGIT_WORDS[digit] ?? ""}${THAI_HIGH_PLACES[place - 2] ?? ""}`;
    }
  });
  return text;
};

// The format names cross in the standard itself: `hindiVowels` writes the
// consonants U+0915–U+0939, `hindiConsonants` the vowels U+0905–U+0914 plus
// the anusvara and visarga forms of अ.
const DEVANAGARI_CONSONANTS = codePointRange(0x0915, 0x0939);
const DEVANAGARI_VOWELS = [...codePointRange(0x0905, 0x0914), "अं", "अः"];
/** Both Devanagari letter sequences start again after this value. */
const DEVANAGARI_PERIOD = 304;
const DEVANAGARI_DIGITS = codePointRange(0x0966, 0x096f);

// Russian letters without ё, й, ъ and ь.
const RUSSIAN_LOWER = codePointRange(0x0430, 0x044f).filter(
  (letter) => !["й", "ъ", "ь"].includes(letter),
);

/**
 * Vietnamese text as the counting format writes it: tone marks (grave, acute,
 * tilde, hook above, dot below) as combining characters after a letter whose
 * vowel quality (ă, â, ê, ô, ơ, ư) stays precomposed.
 */
const VIETNAMESE_TONE_MARKS = new Set([
  "\u0300",
  "\u0301",
  "\u0303",
  "\u0309",
  "\u0323",
]);
const vietnameseText = (text: string): string => {
  let result = "";
  let tones = "";
  let base = "";
  const flush = () => {
    result += base.normalize("NFC") + tones;
    base = "";
    tones = "";
  };
  for (const char of text.normalize("NFD")) {
    if (VIETNAMESE_TONE_MARKS.has(char)) {
      tones += char;
    } else if (/\p{M}/u.test(char)) {
      base += char;
    } else {
      flush();
      base = char;
    }
  }
  flush();
  return result;
};

const VIETNAMESE_DIGIT_WORDS = [
  "không",
  "một",
  "hai",
  "ba",
  "bốn",
  "năm",
  "sáu",
  "bảy",
  "tám",
  "chín",
] as const;

const vietnameseBelowHundred = (value: number): string => {
  if (value < 10) {
    return VIETNAMESE_DIGIT_WORDS[value] ?? "";
  }
  const tens = Math.floor(value / 10);
  const ones = value % 10;
  const tensWords =
    tens === 1 ? "mười" : `${VIETNAMESE_DIGIT_WORDS[tens] ?? ""} mươi`;
  if (ones === 0) {
    return tensWords;
  }
  let onesWord: string = VIETNAMESE_DIGIT_WORDS[ones] ?? "";
  if (ones === 5) {
    onesWord = "lăm";
  } else if (ones === 1 && tens > 1) {
    onesWord = "mốt";
  }
  return `${tensWords} ${onesWord}`;
};

/**
 * `vietnameseCounting`: Vietnamese number words up to one thousand, then
 * again from one. `lẻ` joins a hundred to a single following digit.
 */
const vietnameseCounting = (value: number): string => {
  if (value === 0) {
    return vietnameseText(VIETNAMESE_DIGIT_WORDS[0]);
  }
  const position = wrapCounter(value, 1000);
  if (position === 1000) {
    return vietnameseText("một ngàn");
  }
  const hundreds = Math.floor(position / 100);
  const rest = position % 100;
  if (hundreds === 0) {
    return vietnameseText(vietnameseBelowHundred(rest));
  }
  const hundredsWords = `${VIETNAMESE_DIGIT_WORDS[hundreds] ?? ""} trăm`;
  if (rest === 0) {
    return vietnameseText(hundredsWords);
  }
  const joiner = rest < 10 ? "lẻ " : "";
  return vietnameseText(
    `${hundredsWords} ${joiner}${vietnameseBelowHundred(rest)}`,
  );
};

/**
 * `value` (a non-negative safe integer) in a script-specific format, or
 * `undefined` when `format` is not one of them or has no spelling for `value`.
 */
export const formatScriptCounter = (
  value: number,
  format: CounterFormat,
): string | undefined => {
  switch (format) {
    case "chineseCounting":
    case "taiwaneseCounting":
      return chineseCounting(value);
    case "chineseCountingThousand":
      return placeValue(value, CHINESE_THOUSANDS);
    case "taiwaneseCountingThousand":
      return placeValue(value, TAIWANESE_THOUSANDS);
    case "chineseLegalSimplified":
      return placeValue(value, CHINESE_LEGAL_SIMPLIFIED);
    case "ideographLegalTraditional":
      return placeValue(value, CHINESE_LEGAL_TRADITIONAL);
    case "japaneseCounting":
      return placeValue(value, JAPANESE_COUNTING);
    case "japaneseLegal":
      return placeValue(value, JAPANESE_LEGAL);
    case "koreanCounting":
      return placeValue(value, KOREAN_COUNTING);
    case "koreanLegal":
      return koreanLegal(value);
    case "taiwaneseDigital":
      return substituteDigits(value, CHINESE_COUNTING_DIGITS);
    case "ideographDigital":
      return substituteDigits(value, IDEOGRAPH_DIGITS);
    case "japaneseDigitalTenThousand":
      // Nothing is written from ten thousand up.
      return value < 10_000 ? substituteDigits(value, IDEOGRAPH_DIGITS) : "";
    case "koreanDigital":
      return substituteDigits(value, KOREAN_COUNTING.digits);
    case "koreanDigital2":
      // Zero alone is the compatibility ideograph U+F9B2; inside a number it
      // is U+96F6.
      return value === 0
        ? "\uf9b2"
        : substituteDigits(value, TAIWANESE_THOUSANDS.digits);
    case "decimalFullWidth":
    case "decimalFullWidth2":
      return substituteDigits(value, FULL_WIDTH_DIGITS);
    case "decimalHalfWidth":
      return String(value);
    case "decimalEnclosedCircle":
      return enumerated(value, ENCLOSED_CIRCLE);
    case "decimalEnclosedCircleChinese":
      return enumerated(value, ENCLOSED_CIRCLE.slice(0, 10));
    case "decimalEnclosedFullstop":
      return enumerated(value, ENCLOSED_FULLSTOP);
    case "decimalEnclosedParen":
      return enumerated(value, ENCLOSED_PAREN) ?? `(${value})`;
    case "ideographEnclosedCircle":
      return enumerated(value, IDEOGRAPH_ENCLOSED);
    case "ideographTraditional":
      return enumerated(value, HEAVENLY_STEMS);
    case "ideographZodiac":
      return enumerated(value, EARTHLY_BRANCHES);
    case "ideographZodiacTraditional":
      return sexagenaryCycle(value);
    case "ganada":
      return cycled(value, GANADA);
    case "chosung":
      return cycled(value, CHOSUNG);
    case "aiueo":
      return cycled(value, AIUEO_HALF_WIDTH);
    case "aiueoFullWidth":
      return cycled(value, AIUEO_FULL_WIDTH);
    case "iroha":
      return cycled(value, IROHA_HALF_WIDTH);
    case "irohaFullWidth":
      return cycled(value, IROHA_FULL_WIDTH);
    case "thaiNumbers":
      return substituteDigits(
        wrapCounter(value, DIGIT_SET_PERIOD),
        THAI_DIGITS,
      );
    case "thaiLetters":
      return repeatedLetter(value, THAI_LETTERS);
    case "thaiCounting":
      return thaiCounting(value);
    case "hindiNumbers":
      return substituteDigits(value, DEVANAGARI_DIGITS);
    case "hindiVowels":
      return repeatedLetter(value, DEVANAGARI_CONSONANTS, DEVANAGARI_PERIOD);
    case "hindiConsonants":
      return repeatedLetter(value, DEVANAGARI_VOWELS, DEVANAGARI_PERIOD);
    case "russianLower":
      return repeatedLetter(value, RUSSIAN_LOWER);
    case "russianUpper":
      return repeatedLetter(value, RUSSIAN_LOWER).toUpperCase();
    case "vietnameseCounting":
      return vietnameseCounting(value);
    default:
      return undefined;
  }
};
