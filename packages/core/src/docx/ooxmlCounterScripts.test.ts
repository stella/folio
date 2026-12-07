import { describe, expect, test } from "bun:test";

import { NUMBER_FORMAT_VALUES } from "../types/documentEnumValues";
import { formatOoxmlCounter } from "./ooxmlCounterFormatter";

const counters = (
  format: Parameters<typeof formatOoxmlCounter>[1],
  values: readonly number[],
) => values.map((value) => formatOoxmlCounter(value, format));

describe("Chinese, Japanese and Korean place-value counters", () => {
  test("chineseCountingThousand writes 〇 once for each run of skipped places", () => {
    expect(
      counters(
        "chineseCountingThousand",
        [1, 10, 11, 20, 101, 110, 1001, 10_000, 10_001, 12_345],
      ),
    ).toEqual([
      "一",
      "十",
      "十一",
      "二十",
      "一百〇一",
      "一百一十",
      "一千〇一",
      "一万",
      "一万〇一",
      "一万二千三百四十五",
    ]);
  });

  test("taiwaneseCountingThousand uses 零 and 萬", () => {
    expect(counters("taiwaneseCountingThousand", [0, 101, 20_000])).toEqual([
      "零",
      "一百零一",
      "二萬",
    ]);
  });

  test("legal forms always write the 1", () => {
    expect(counters("chineseLegalSimplified", [10, 15, 101])).toEqual([
      "壹拾",
      "壹拾伍",
      "壹佰零壹",
    ]);
    expect(counters("ideographLegalTraditional", [12])).toEqual(["壹拾貳"]);
    expect(counters("japaneseLegal", [1, 10, 1000, 4])).toEqual([
      "壱",
      "壱拾",
      "壱阡",
      "四",
    ]);
  });

  test("japaneseCounting leaves out every 1 before a place but keeps it after 万", () => {
    expect(counters("japaneseCounting", [10, 101, 1100, 11_000])).toEqual([
      "十",
      "百一",
      "千百",
      "一万一千",
    ]);
  });

  test("koreanCounting leaves out the 1 before 만", () => {
    expect(counters("koreanCounting", [1, 15, 10_000, 20_001])).toEqual([
      "일",
      "십오",
      "만",
      "이만일",
    ]);
  });

  test("koreanLegal uses native words up to 99, counting beyond", () => {
    expect(counters("koreanLegal", [1, 10, 21, 99, 100])).toEqual([
      "하나",
      "열",
      "스물하나",
      "아흔아홉",
      "백",
    ]);
  });

  test("chineseCounting uses ten-forms below 100 and digit glyphs above", () => {
    expect(counters("chineseCounting", [0, 10, 23, 105])).toEqual([
      "○",
      "十",
      "二十三",
      "一○五",
    ]);
  });

  test("values past the spelled range stay decimal", () => {
    expect(formatOoxmlCounter(1_000_000, "chineseCountingThousand")).toBe(
      "1000000",
    );
    expect(formatOoxmlCounter(-3, "japaneseCounting")).toBe("-3");
  });
});

describe("digit-substitution and enclosed counters", () => {
  test("replace each decimal digit", () => {
    expect(formatOoxmlCounter(305, "ideographDigital")).toBe("三〇五");
    expect(formatOoxmlCounter(305, "koreanDigital")).toBe("삼영오");
    expect(formatOoxmlCounter(305, "koreanDigital2")).toBe("三零五");
    expect(formatOoxmlCounter(0, "koreanDigital2")).toBe("\uf9b2");
    expect(formatOoxmlCounter(42, "decimalFullWidth")).toBe("４２");
    expect(formatOoxmlCounter(42, "thaiNumbers")).toBe("๔๒");
    expect(formatOoxmlCounter(42, "hindiNumbers")).toBe("४२");
  });

  test("japaneseDigitalTenThousand writes nothing from ten thousand up", () => {
    expect(formatOoxmlCounter(9999, "japaneseDigitalTenThousand")).toBe(
      "九九九九",
    );
    expect(formatOoxmlCounter(10_000, "japaneseDigitalTenThousand")).toBe("");
  });

  test("enclosed sets cover their own range only", () => {
    expect(counters("decimalEnclosedCircle", [1, 20, 21])).toEqual([
      "①",
      "⑳",
      "21",
    ]);
    expect(counters("decimalEnclosedCircleChinese", [10, 11])).toEqual([
      "⑩",
      "11",
    ]);
    expect(counters("decimalEnclosedFullstop", [3])).toEqual(["⒊"]);
    expect(counters("ideographEnclosedCircle", [1, 10, 11])).toEqual([
      "㈠",
      "㈩",
      "11",
    ]);
  });
});

describe("ideographic cycles and kana", () => {
  test("stems, branches and the sixty-pair cycle", () => {
    expect(counters("ideographTraditional", [1, 10, 11])).toEqual([
      "甲",
      "癸",
      "11",
    ]);
    expect(counters("ideographZodiac", [1, 11, 12])).toEqual([
      "子",
      "\u620d",
      "亥",
    ]);
    expect(counters("ideographZodiacTraditional", [1, 2, 60, 61])).toEqual([
      "甲子",
      "乙丑",
      "癸亥",
      "甲子",
    ]);
  });

  test("hangul and kana sequences start again after their last letter", () => {
    expect(counters("ganada", [1, 3, 14, 15])).toEqual([
      "가",
      "다",
      "하",
      "가",
    ]);
    expect(counters("chosung", [1, 14, 15])).toEqual(["ㄱ", "ㅎ", "ㄱ"]);
    expect(counters("aiueoFullWidth", [1, 6, 46, 47])).toEqual([
      "ア",
      "カ",
      "ン",
      "ア",
    ]);
    expect(counters("aiueo", [1, 46])).toEqual(["ｱ", "ﾝ"]);
    expect(counters("irohaFullWidth", [1, 2, 48])).toEqual(["イ", "ロ", "ン"]);
    expect(counters("iroha", [1, 25, 48])).toEqual(["ｲ", "ヰ", "ﾝ"]);
  });
});

describe("Thai, Devanagari, Cyrillic and Vietnamese counters", () => {
  test("letter sets repeat their letter on each pass", () => {
    expect(counters("russianLower", [1, 9, 10, 29, 30])).toEqual([
      "а",
      "и",
      "к",
      "я",
      "аа",
    ]);
    expect(formatOoxmlCounter(30, "russianUpper")).toBe("АА");
    expect(counters("thaiLetters", [1, 4, 41, 42])).toEqual([
      "ก",
      "ง",
      "ฮ",
      "กก",
    ]);
    expect(formatOoxmlCounter(0, "russianLower")).toBe(" ");
  });

  test("hindiVowels writes consonants and hindiConsonants writes vowels", () => {
    expect(counters("hindiVowels", [1, 37, 38])).toEqual(["क", "ह", "कक"]);
    expect(counters("hindiConsonants", [1, 16, 17, 18, 19])).toEqual([
      "अ",
      "औ",
      "अं",
      "अः",
      "अअ",
    ]);
    expect(formatOoxmlCounter(305, "hindiVowels")).toBe("क");
  });

  test("thaiCounting spells Thai number words", () => {
    expect(counters("thaiCounting", [0, 1, 10, 11, 20, 21, 101, 1000])).toEqual(
      [
        "ศูนย์",
        "หนึ่ง",
        "สิบ",
        "สิบเอ็ด",
        "ยี่สิบ",
        "ยี่สิบเอ็ด",
        "หนึ่งร้อยเอ็ด",
        "หนึ่งพัน",
      ],
    );
  });

  test("vietnameseCounting spells words with combining tone marks", () => {
    const words = counters(
      "vietnameseCounting",
      [1, 10, 15, 21, 25, 101, 115, 1000, 1001],
    );
    expect(words.map((word) => word.normalize("NFC"))).toEqual([
      "một",
      "mười",
      "mười lăm",
      "hai mươi mốt",
      "hai mươi lăm",
      "một trăm lẻ một",
      "một trăm mười lăm",
      "một ngàn",
      "một",
    ]);
    // Tone marks follow the letter as combining characters; vowel quality
    // stays precomposed.
    expect([...(words[0] ?? "")]).toEqual(["m", "ô", "\u0323", "t"]);
    expect([...(words[1] ?? "")]).toEqual(["m", "ư", "ơ", "\u0300", "i"]);
  });
});

describe("Latin and roman ranges", () => {
  test("roman numerals repeat M past 3999 and start again past 32767", () => {
    expect(formatOoxmlCounter(4000, "upperRoman")).toBe("MMMM");
    expect(formatOoxmlCounter(32_768, "upperRoman")).toBe("I");
    expect(formatOoxmlCounter(4001, "lowerRoman")).toBe("mmmmi");
  });

  test("letters start again after thirty passes", () => {
    expect(formatOoxmlCounter(780, "upperLetter")).toBe("Z".repeat(30));
    expect(formatOoxmlCounter(781, "upperLetter")).toBe("A");
  });

  test("every modeled format still returns a string for hostile values", () => {
    for (const format of NUMBER_FORMAT_VALUES) {
      for (const value of [0, 1, 999_999, 1_000_000, Number.MAX_SAFE_INTEGER]) {
        expect(typeof formatOoxmlCounter(value, format)).toBe("string");
        expect(formatOoxmlCounter(value, format).length).toBeLessThan(1100);
      }
    }
  });
});
