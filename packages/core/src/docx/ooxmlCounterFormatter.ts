import type { CounterFormat } from "../types/document";
import {
  DIGIT_SET_PERIOD,
  formatScriptCounter,
  MAX_LETTER_REPEATS,
  wrapCounter,
} from "./ooxmlCounterScripts";

const ROMAN_PAIRS = [
  [1000, "M"],
  [900, "CM"],
  [500, "D"],
  [400, "CD"],
  [100, "C"],
  [90, "XC"],
  [50, "L"],
  [40, "XL"],
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
] as const;

const LATIN_LOWER_SEQUENCE = [..."abcdefghijklmnopqrstuvwxyz"];
/** Reference marks (§17.18.59): one sign, written once more on each pass. */
const REFERENCE_MARK_SEQUENCE = ["*", "†", "‡", "§"];
const ARABIC_ALPHA_SEQUENCE = [..."أبتثجحخدذرزسشصضطظعغفقكلمنهوي"];
const ARABIC_ABJAD_SEQUENCE = [..."أبجدهوزحطيكلمنسعفصقرشتثخذضظغ"];
const ZERO_WIDTH_NON_JOINER = "\u200c";
const MAX_REPEATED_COUNTER_LENGTH = 1024;

/**
 * Roman numerals; thousands repeat `M` (`MMMM` for 4000), and values past
 * 32767 start again from `I`.
 */
const toRoman = (value: number): string => {
  if (value <= 0) {
    return String(value);
  }

  let remaining = wrapCounter(value, DIGIT_SET_PERIOD);
  let result = "";
  for (const [number, numeral] of ROMAN_PAIRS) {
    while (remaining >= number) {
      result += numeral;
      remaining -= number;
    }
  }
  return result;
};

/** Latin letters: one letter, written once more on each pass (`z`, `aa`). */
const toLatinLetter = (value: number): string =>
  toRepeatedSequence(
    wrapCounter(value, LATIN_LOWER_SEQUENCE.length * MAX_LETTER_REPEATS),
    LATIN_LOWER_SEQUENCE,
  ) ?? "";

const toRepeatedSequence = (
  value: number,
  sequence: string[],
): string | undefined => {
  if (!Number.isSafeInteger(value) || value <= 0) {
    return "";
  }

  const zeroBased = value - 1;
  const character = sequence.at(zeroBased % sequence.length);
  const repetitions = Math.floor(zeroBased / sequence.length) + 1;
  if (repetitions > MAX_REPEATED_COUNTER_LENGTH) {
    return undefined;
  }
  return character?.repeat(repetitions) ?? "";
};

const toOrdinal = (value: number): string => {
  const suffixes = ["th", "st", "nd", "rd"];
  const remainder = value % 100;
  return `${value}${suffixes[(remainder - 20) % 10] ?? suffixes[remainder] ?? "th"}`;
};

/** Zero-pad a counter to `width` digits (the `decimalZero` family). */
export const padDecimal = (value: number, width: number): string => {
  if (value < 0) {
    return String(value);
  }
  return String(value).padStart(width, "0");
};

/** Format one OOXML numbering counter using Microsoft Word display semantics. */
export const formatOoxmlCounter = (
  value: number,
  format: CounterFormat | undefined,
): string => {
  if (!Number.isFinite(value)) {
    return "";
  }

  const resolvedFormat = format ?? "decimal";
  if (Number.isSafeInteger(value) && value >= 0) {
    const scriptCounter = formatScriptCounter(value, resolvedFormat);
    if (scriptCounter !== undefined) {
      return scriptCounter;
    }
  }
  switch (resolvedFormat) {
    // The script formats below reach this list only for a value
    // `formatScriptCounter` has no spelling for, such as a negative counter
    // or one past the largest spelled value.
    case "decimal":
    case "cardinalText":
    case "ordinalText":
    case "hex":
    case "ideographDigital":
    case "japaneseCounting":
    case "aiueo":
    case "iroha":
    case "decimalFullWidth":
    case "decimalHalfWidth":
    case "japaneseLegal":
    case "japaneseDigitalTenThousand":
    case "decimalEnclosedCircle":
    case "decimalFullWidth2":
    case "aiueoFullWidth":
    case "irohaFullWidth":
    case "ganada":
    case "chosung":
    case "decimalEnclosedFullstop":
    case "decimalEnclosedCircleChinese":
    case "ideographEnclosedCircle":
    case "ideographTraditional":
    case "ideographZodiac":
    case "ideographZodiacTraditional":
    case "taiwaneseCounting":
    case "ideographLegalTraditional":
    case "taiwaneseCountingThousand":
    case "taiwaneseDigital":
    case "chineseCounting":
    case "chineseLegalSimplified":
    case "chineseCountingThousand":
    case "koreanDigital":
    case "koreanCounting":
    case "koreanLegal":
    case "koreanDigital2":
    case "vietnameseCounting":
    case "russianLower":
    case "russianUpper":
    case "hebrew1":
    case "hebrew2":
    case "hindiVowels":
    case "hindiConsonants":
    case "hindiNumbers":
    case "hindiCounting":
    case "thaiLetters":
    case "thaiNumbers":
    case "thaiCounting":
    // Word spells these two out in Thai baht and in dollars. folio counts in
    // digits rather than inventing a spelling, as it does for the other
    // written-out formats above.
    case "bahtText":
    case "dollarText":
    // A `custom` format folio does not recognise as a zero-padded decimal:
    // `counterFormatOf` resolves the ones it does into the `decimalZero`
    // family, so reaching here means the `@w:format` said something else.
    case "custom":
      return String(value);
    case "decimalZero":
      return padDecimal(value, 2);
    case "decimalZero3":
      return padDecimal(value, 3);
    case "decimalZero4":
      return padDecimal(value, 4);
    case "decimalZero5":
      return padDecimal(value, 5);
    case "chicago":
      return (
        toRepeatedSequence(value, REFERENCE_MARK_SEQUENCE) || String(value)
      );
    case "upperRoman":
      return toRoman(value);
    case "lowerRoman":
      return toRoman(value).toLowerCase();
    case "upperLetter":
      return toLatinLetter(value).toUpperCase();
    case "lowerLetter":
      return toLatinLetter(value);
    case "ordinal":
      return toOrdinal(value);
    case "bullet":
      return "•";
    case "none":
      return "";
    // Reached only for a value `formatScriptCounter` does not spell.
    case "decimalEnclosedParen":
      return `(${value})`;
    case "numberInDash":
      return `-${value}-`;
    case "arabicAlpha": {
      const counter = toRepeatedSequence(value, ARABIC_ALPHA_SEQUENCE);
      if (counter === undefined) {
        return String(value);
      }
      return counter ? `${counter}${ZERO_WIDTH_NON_JOINER}` : "";
    }
    case "arabicAbjad": {
      const counter = toRepeatedSequence(value, ARABIC_ABJAD_SEQUENCE);
      if (counter === undefined) {
        return String(value);
      }
      return counter ? `${ZERO_WIDTH_NON_JOINER}${counter}` : "";
    }
    default:
      resolvedFormat satisfies never;
      return String(value);
  }
};
