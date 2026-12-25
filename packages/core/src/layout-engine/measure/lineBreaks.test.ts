import { beforeAll, describe, expect, test } from "bun:test";

import type { ParagraphBlock } from "../types";
import { computeFollowingTextLeads } from "./crossRunWords";
import { preloadHyphenationDictionaries } from "./hyphenationPreload";
import {
  dictionaryWordBreaks,
  getLineBreakProvider,
  resetLineBreakProvider,
  setLineBreakProvider,
} from "./lineBreakProvider";
import {
  findGraphemeBreaks,
  findHyphenationBreaks,
  findWordBreaks,
  isBreakChar,
  isHangingPunctuation,
} from "./lineBreaks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { computeRunWordBreaks } from "./runWordBreaks";

/** Whether a line may end between two runs of one paragraph. */
const isBreakBetween = (previous: string, next: string): boolean => {
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: "boundary",
    runs: [
      { kind: "text", text: previous },
      { kind: "text", text: next },
    ],
  };
  const breaks = computeRunWordBreaks({
    block,
    fieldValues: NO_FIELD_VALUES,
    followingTextLeads: computeFollowingTextLeads(block, NO_FIELD_VALUES),
  });
  return breaks[0]?.includes(previous.length) === true;
};

describe("findWordBreaks", () => {
  test("breaks after spaces and hyphens in Latin text", () => {
    expect(findWordBreaks("hello world")).toEqual([6]);
    expect(findWordBreaks("well-known")).toEqual([5]);
    expect(findWordBreaks("a  b")).toEqual([2, 3]);
    expect(findWordBreaks("hy\u00ADphen")).toEqual([3]);
  });

  test("treats an ASCII CRLF pair as one grapheme", () => {
    expect(findWordBreaks("first\r\nsecond")).toEqual([7]);
  });

  test("finds breaks in precomposed international Latin text", () => {
    expect(
      findWordBreaks("Příliš žluťoučký kůň úpěl ďábelské ódy.", {
        locale: "cs-CZ",
      }),
    ).toEqual([7, 17, 21, 26, 35]);
  });

  test("adds a break after every CJK code point", () => {
    expect(findWordBreaks("日本語")).toEqual([1, 2, 3]);
    expect(findWordBreaks("A世")).toEqual([2]);
  });

  test("handles astral CJK ideographs as single break units", () => {
    const text = "𠀀文";
    const breaks = findWordBreaks(text);
    expect(breaks).toEqual([2, 3]);
  });

  test("uses dictionary boundaries for scripts without spaces", () => {
    expect(findWordBreaks("ภาษาไทยภาษาไทย", { locale: "th" })).toEqual([
      4, 7, 11,
    ]);
  });

  test("dictionary breaks stay within adjacent words across separators", () => {
    const phrase = "ภาษาไทย";
    for (const separator of [" ", "—", "🐘", "\r\n", " / "]) {
      const prefix = phrase + separator;
      expect(dictionaryWordBreaks(prefix + phrase, "th")).toEqual([
        4,
        prefix.length + 4,
      ]);
    }
    expect(dictionaryWordBreaks("東京都の条例", "ja")).toEqual([]);
  });

  test("mixed line break sources return unique, increasing UTF-16 offsets", () => {
    for (const part of ["ภาษาไทย", "東京都", "نص", "a\u0301", "🐘"]) {
      const text = `${part}- ${part}\u200b${part} `;
      const breaks = findWordBreaks(text);
      expect(breaks).toContain(part.length + 1);
      expect(breaks).toEqual([...new Set(breaks)].sort((a, b) => a - b));
    }
  });

  test("falls back safely for malformed DOCX language tags", () => {
    expect(() =>
      findWordBreaks("hello world", { locale: "not_a_locale" }),
    ).not.toThrow();
  });

  test("keeps ordinary spaces breakable regardless of locale", () => {
    const text = "text v  text";

    expect(findWordBreaks(text, { locale: "cs-CZ" })).toEqual([5, 7, 8]);
    expect(findWordBreaks(text, { locale: "en-US" })).toEqual([5, 7, 8]);
    expect(findWordBreaks("textov text", { locale: "cs-CZ" })).toEqual([7]);
    expect(findWordBreaks("text o text", { locale: "cs-CZ" })).toEqual([5, 7]);
    expect(findWordBreaks("text a text", { locale: "cs-CZ" })).toEqual([5, 7]);
  });

  test("keeps zero-width spaces with the break after them across whitespace runs", () => {
    const prefix = "😀";
    for (const spaceCount of [1, 2, 3]) {
      const text = `${prefix}${" ".repeat(spaceCount)}\u200Btail`;
      const zeroWidthSpaceOffset = prefix.length + spaceCount;
      const breaks = findWordBreaks(text);

      expect(breaks).not.toContain(zeroWidthSpaceOffset);
      expect(breaks).toContain(zeroWidthSpaceOffset + 1);
    }
  });

  test("does not apply East-Asian line-edge punctuation defaults to Arabic text", () => {
    expect(findWordBreaks("بنك ………………..", { locale: "ar-SA" })).toEqual([4]);
    expect(
      findWordBreaks("بنك ………………..", { locale: "ar-SA", kinsoku: true }),
    ).toEqual([]);
  });

  test("allows a spaced percentage to wrap in non-East-Asian text", () => {
    expect(findWordBreaks("10 %. Pro", { locale: "cs-CZ" })).toEqual([3, 6]);
    expect(findWordBreaks("10 %. Next", { locale: "en-US" })).toEqual([3, 6]);
    expect(findWordBreaks("10\u00A0%", { locale: "cs-CZ" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "ja-JP" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "yue-HK" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "cmn-Hans-CN" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "mnp-Hans-CN" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "cmn" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "cmn-CN" })).toEqual([]);
    expect(findWordBreaks("10 %", { locale: "en-x-hans" })).toEqual([3]);
    expect(findWordBreaks("税率 10 %")).not.toContain(6);
    expect(findWordBreaks("10 %", { locale: "cs-CZ", kinsoku: true })).toEqual(
      [],
    );
    expect(
      findWordBreaks("10 %", {
        locale: "cs-CZ",
        noLineBreaksBefore: new Set(["%"]),
      }),
    ).toEqual([]);
    expect(
      findWordBreaks("10 %", {
        locale: "cs-CZ",
        kinsoku: false,
        noLineBreaksBefore: new Set(["%"]),
      }),
    ).toEqual([3]);
    expect(findWordBreaks("10\u2007%", { locale: "cs-CZ" })).toEqual([]);
    expect(findWordBreaks("10\u202F%", { locale: "cs-CZ" })).toEqual([]);
  });

  test("looks through consecutive spaces when applying kinsoku", () => {
    expect(findWordBreaks("10  %", { locale: "ja-JP" })).toEqual([]);
    expect(findWordBreaks("10   %", { kinsoku: true })).toEqual([]);
    expect(findWordBreaks("10 ％", { locale: "ja-JP" })).toEqual([]);
    expect(
      findWordBreaks(`${" ".repeat(20_000)}%`, { locale: "ja-JP" }),
    ).toEqual([]);
  });

  test("does not break at glue-class spaces", () => {
    expect(findWordBreaks("one\u00A0two")).toEqual([]);
    expect(findWordBreaks("one\u2007two")).toEqual([]);
    expect(findWordBreaks("one\u202Ftwo")).toEqual([]);
  });

  test("does not break at word joiners", () => {
    expect(findWordBreaks("one\u2060two")).toEqual([]);
    expect(findWordBreaks("one\uFEFFtwo")).toEqual([]);
    expect(findWordBreaks("one \u2060two")).toEqual([]);
  });

  test("does not break before glue characters between ideographs", () => {
    for (const glue of ["\u00A0", "\u2007", "\u202F", "\u2060", "\uFEFF"]) {
      expect(findWordBreaks(`中文${glue}测试`, { locale: "zh-CN" })).toEqual([
        1, 4, 5,
      ]);
    }
  });

  test("allows a no-break space to start a line after a space or hyphen", () => {
    expect(findWordBreaks("one \u00A0two")).toEqual([4]);
    expect(findWordBreaks("one-\u00A0two")).toEqual([4]);
  });

  test("keeps prohibited CJK punctuation off the next line", () => {
    expect(findWordBreaks("中文。测试", { locale: "zh-CN" })).toEqual([
      1, 3, 4, 5,
    ]);
  });

  test("applies document-specific kinsoku overrides", () => {
    expect(
      findWordBreaks("中文測", { noLineBreaksBefore: new Set(["測"]) }),
    ).toEqual([1, 3]);
  });

  test("ignores custom kinsoku lists when kinsoku is disabled", () => {
    expect(
      findWordBreaks("中文測", {
        kinsoku: false,
        noLineBreaksBefore: new Set(["測"]),
      }),
    ).toEqual([1, 2, 3]);
  });

  test("replaces the default kinsoku lists with language-specific settings", () => {
    expect(
      findWordBreaks("中文。」測", {
        locale: "ja-JP",
        kinsoku: true,
        noLineBreaksBefore: new Set(["。"]),
      }),
    ).toEqual([1, 3, 4, 5]);
    expect(
      findWordBreaks("中（文", {
        locale: "ja-JP",
        kinsoku: true,
        noLineBreaksAfter: new Set(["測"]),
      }),
    ).toEqual([1, 2, 3]);
  });

  test("applies legacy Ethiopic and Amharic break opportunities", () => {
    const text = "ሀ፡ለ";
    expect(findWordBreaks(text)).toEqual([]);
    expect(
      findWordBreaks(text, { useLegacyEthiopicAmharicRules: true }),
    ).toEqual([2]);
  });
});

describe("findGraphemeBreaks", () => {
  test("finds simple precomposed graphemes and keeps CRLF together", () => {
    expect(findGraphemeBreaks("café\r\nx")).toEqual([1, 2, 3, 4, 6, 7]);
  });

  test("never splits an emoji ZWJ sequence or combining character", () => {
    expect(findGraphemeBreaks("👨‍👩‍👧‍👦x")).toEqual([11, 12]);
    expect(findGraphemeBreaks("e\u0301x")).toEqual([2, 3]);
  });

  test("keeps Myanmar combining and spacing marks with their base", () => {
    const prefix = "😀";
    const samples = [
      { base: "က", marks: "\u102B" },
      { base: "က", marks: "\u102C" },
      { base: "လေ", marks: "\u1038" },
      { base: "က", marks: "\u102B\u102C\u1038\u1038" },
    ];

    for (const { base, marks } of samples) {
      const text = `${prefix}${base}${marks}`;
      expect(findGraphemeBreaks(text)).toEqual([prefix.length, text.length]);
    }
  });

  test("keeps a zero-width space on the preceding emergency-wrap fragment", () => {
    expect(findGraphemeBreaks("a\u200Bb")).toEqual([2, 3]);
  });

  test("keeps Khmer and Myanmar stacked consonants together", () => {
    for (const stack of ["ក\u17D2ក", "က\u1039က"]) {
      const text = `${stack}x`;
      expect(findGraphemeBreaks(text)).toEqual([stack.length, text.length]);
    }
    expect(findWordBreaks("က\u1039 \u1031က")).toContain(3);
  });
});

describe("findHyphenationBreaks", () => {
  beforeAll(async () => {
    expect(
      (await preloadHyphenationDictionaries(["en-US", "cs-CZ"])).isOk(),
    ).toBe(true);
  });

  test("uses the dictionary selected by the exact Word language", () => {
    expect(findHyphenationBreaks("hyphenation", { locale: "en-US" })).toEqual([
      2, 6,
    ]);
    expect(
      findHyphenationBreaks("nejneobhospodářovávatelnější", {
        locale: "cs-CZ",
      }),
    ).toEqual([3, 5, 7, 10, 12, 14, 16, 18, 20, 23, 26]);
  });

  test("fails closed for unsupported or missing locales", () => {
    expect(findHyphenationBreaks("hyphenation")).toEqual([]);
    expect(findHyphenationBreaks("hyphenation", { locale: "en" })).toEqual([]);
    expect(findHyphenationBreaks("hyphenation", { locale: "fr-FR" })).toEqual(
      [],
    );
    expect(() =>
      findHyphenationBreaks("HYPHENATION", {
        locale: "en-US-%%%",
        doNotHyphenateCaps: true,
      }),
    ).not.toThrow();
  });

  test("bounds dictionary work for hostile oversized words", () => {
    expect(findHyphenationBreaks("a".repeat(257), { locale: "en-US" })).toEqual(
      [],
    );
  });

  test("honors the document all-caps setting", () => {
    expect(
      findHyphenationBreaks("HYPHENATION", { locale: "en-US" }),
    ).not.toEqual([]);
    expect(
      findHyphenationBreaks("HYPHENATION", {
        locale: "en-US",
        doNotHyphenateCaps: true,
      }),
    ).toEqual([]);
    expect(
      findHyphenationBreaks("hyphenation", {
        locale: "en-US",
        doNotHyphenateCaps: true,
        renderedAllCaps: true,
      }),
    ).toEqual([]);
  });
});

describe("isHangingPunctuation", () => {
  test("allows closing punctuation but not opening punctuation to overhang", () => {
    expect(isHangingPunctuation("。", { locale: "zh-CN" })).toBe(true);
    expect(isHangingPunctuation("（", { locale: "zh-CN" })).toBe(false);
  });

  test("does not apply East-Asian hanging punctuation to Latin runs", () => {
    expect(isHangingPunctuation(",", { locale: "en-US" })).toBe(false);
    expect(isHangingPunctuation(",", { locale: "ja-JP" })).toBe(true);
  });

  test("includes document-specific prohibited line-start characters", () => {
    expect(
      isHangingPunctuation("※", {
        locale: "ja-JP",
        noLineBreaksBefore: new Set(["※"]),
      }),
    ).toBe(true);
    expect(
      isHangingPunctuation("※", {
        locale: "ja-JP",
        kinsoku: false,
        noLineBreaksBefore: new Set(["※"]),
      }),
    ).toBe(false);
  });

  test("does not hang default punctuation omitted from a custom list", () => {
    expect(
      isHangingPunctuation("」", {
        locale: "ja-JP",
        kinsoku: true,
        noLineBreaksBefore: new Set(["。"]),
      }),
    ).toBe(false);
  });
});

describe("line-break provider", () => {
  test("is replaceable and resettable", () => {
    const original = getLineBreakProvider();
    try {
      setLineBreakProvider({
        findBreaks: () => [1],
        findGraphemeBreaks: () => [1],
      });
      expect(findWordBreaks("abc")).toEqual([1]);
    } finally {
      resetLineBreakProvider();
    }
    expect(getLineBreakProvider()).toBe(original);
  });
});

describe("isBreakChar", () => {
  test("treats CJK code points and low surrogates as break chars", () => {
    expect(isBreakChar("世")).toBe(true);
    expect(isBreakChar("A")).toBe(false);
    expect(isBreakChar("\uDC00")).toBe(true);
  });

  test("never treats glue characters as break chars", () => {
    for (const glue of [
      "\u00A0",
      "\u2007",
      "\u2011",
      "\u202F",
      "\u2060",
      "\uFEFF",
    ]) {
      expect(isBreakChar(glue)).toBe(false);
    }
  });
});

describe("line breaks beside hyphens and dashes", () => {
  test.each([
    ["dddd\u2014eeee", 5],
    ["2020\u20132024", 5],
    ["10\u201312", 3],
    ["2020\u20122024", 5],
    ["dddd\u2014, eeee", 5],
    ["dddd\u2013) eeee", 5],
    ["\u201Cdddd\u2014\u201D eeee", 6],
    ["dddd\u2014\u201Ceeee\u201D", 5],
  ])("a line may end after the dash in %j", (text, offset) => {
    for (const locale of ["en-US", "cs-CZ", "de-DE"]) {
      expect(findWordBreaks(text, { locale })).toContain(offset);
    }
  });

  test("a line may end between two dashes", () => {
    expect(findWordBreaks("dddd\u2014\u2014eeee")).toEqual([5, 6]);
  });

  test("a horizontal bar, a minus sign and a slash keep the word whole", () => {
    for (const sign of ["\u2015", "\u2212", "/"]) {
      expect(findWordBreaks(`dddd${sign}eeee`)).toEqual([]);
    }
  });

  test("a run boundary breaks exactly where the same text would", () => {
    const characters = [
      ..."aЖΩ5-/\u2010\u2011\u2012\u2013\u2014\u2015\u2212\u058A\u05BE\u1400",
      ..."\u1806\u2E17\u2E40\uFE63\u00AD\u200B\u00A0\u202F\u2060 .,;)(\u201C\u201D",
    ];
    for (const previous of characters) {
      for (const next of characters) {
        expect({
          previous,
          next,
          breaks: isBreakBetween(previous, next),
        }).toEqual({
          previous,
          next,
          breaks: findWordBreaks(previous + next).includes(1),
        });
      }
    }
  });
});

describe("a break between two runs", () => {
  test("keeps a run boundary next to glue characters unbreakable", () => {
    expect(isBreakBetween("\u00A0", "a")).toBe(false);
    expect(isBreakBetween("a", "\u00A0")).toBe(false);
    expect(isBreakBetween("世", "\u202F")).toBe(false);
    expect(isBreakBetween(" ", "\u2060")).toBe(false);
  });

  test("keeps ordinary run boundary breaks", () => {
    expect(isBreakBetween(" ", "a")).toBe(true);
    expect(isBreakBetween(" ", "\u00A0")).toBe(true);
    expect(isBreakBetween("-", "\u00A0")).toBe(true);
    expect(isBreakBetween("世", "界")).toBe(true);
    expect(isBreakBetween("a", "b")).toBe(false);
  });

  test("protects zero-width spaces and combining marks across run boundaries", () => {
    expect(isBreakBetween(" ", "\u200B")).toBe(false);
    expect(isBreakBetween("-", "\u200B")).toBe(false);
    expect(isBreakBetween("世", "\u200B")).toBe(false);
    expect(isBreakBetween("世", "\u1038")).toBe(false);
    expect(isBreakBetween("\u200B", "a")).toBe(true);
    expect(isBreakBetween("\u200B", "\u1038")).toBe(true);
    expect(isBreakBetween(" ", "\u1038")).toBe(true);
  });
});
