/**
 * What `diffWordSegments` must produce, and what it must refuse to produce.
 *
 * The reconstruction and ordering rules are properties: they hold for every
 * pair of strings, and stating them as examples would only pin the pairs
 * someone happened to think of. The readability rules — the separator-only
 * rejection, the isolated-match rule, the fragmentation floor — get named
 * examples, because each one exists to make a specific redline read better and
 * the example IS the argument.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createWordDiffSession,
  diffWordSegments,
  MAX_EDGE_PUNCTUATION_TOKENS,
  tokenizeWords,
  type WordDiffSegment,
} from "./word-diff";

setDefaultTimeout(propertyTestTimeout(30_000));

const rebuildBefore = (segments: readonly WordDiffSegment[]): string =>
  segments
    .filter(({ type }) => type !== "ins")
    .map(({ text }) => text)
    .join("");

const rebuildAfter = (segments: readonly WordDiffSegment[]): string =>
  segments
    .filter(({ type }) => type !== "del")
    .map(({ text }) => text)
    .join("");

/** Prose-shaped strings: the input the diff is for, rather than random bytes. */
const sentence = fc
  .array(
    fc.constantFrom(
      "shall",
      "must",
      "the",
      "Goods",
      "Products",
      "thirty",
      "days",
      ",",
      ".",
    ),
    {
      minLength: 0,
      maxLength: 14,
    },
  )
  .map((words) => words.join(" "));

/** Space, no-break space and narrow no-break space: each separates words. */
const WORD_SEPARATORS = [
  " ",
  String.fromCodePoint(0xa0),
  String.fromCodePoint(0x20_2f),
];

/** Latin, Czech/German low-high, guillemet and typographic quotes, brackets, dashes, ellipsis. */
const PUNCTUATION_MARKS = [
  ".",
  ",",
  ";",
  ":",
  "!",
  "?",
  "(",
  ")",
  '"',
  "'",
  "„",
  "“",
  "”",
  "‘",
  "’",
  "«",
  "»",
  "–",
  "—",
  "…",
];

const unicodeText = fc
  .array(
    fc.constantFrom("a", " ", "\n", "😀", "👩‍⚖️", "§", "č", "م", "क", "e\u0301"),
    {
      minLength: 0,
      maxLength: 40,
    },
  )
  .map((units) => units.join(""));

describe("diffWordSegments", () => {
  test("both strings reconstruct from the segments, at either granularity", async () => {
    await fc.assert(
      fc.property(
        sentence,
        sentence,
        fc.constantFrom("word" as const, "character" as const),
        (before, after, granularity) => {
          const segments = diffWordSegments(before, after, { granularity });
          expect(rebuildBefore(segments)).toBe(before);
          expect(rebuildAfter(segments)).toBe(after);
        },
      ),
      propertyConfig({ numRuns: 200 }),
    );
  });

  test("arbitrary Unicode reconstructs exactly and aligns deterministically", async () => {
    await fc.assert(
      fc.property(
        unicodeText,
        unicodeText,
        fc.constantFrom("word" as const, "character" as const),
        (before, after, granularity) => {
          const first = diffWordSegments(before, after, { granularity });
          const second = diffWordSegments(before, after, { granularity });
          expect(first).toEqual(second);
          expect(rebuildBefore(first)).toBe(before);
          expect(rebuildAfter(first)).toBe(after);
        },
      ),
      propertyConfig({ numRuns: 200 }),
    );
  });

  test("a token-subsequence edit never invents the opposite change direction", async () => {
    const tokenSequence = fc.array(
      fc.tuple(fc.constantFrom("a", "b", "c", "."), fc.boolean()),
      {
        maxLength: 9,
      },
    );
    await fc.assert(
      fc.property(tokenSequence, (entries) => {
        const whole = entries.map(([token]) => token).join("");
        const subsequence = entries
          .filter(([, retained]) => retained)
          .map(([token]) => token)
          .join("");

        const insertion = diffWordSegments(subsequence, whole, {
          granularity: "character",
        });
        expect(insertion.some(({ type }) => type === "del")).toBe(false);
        expect(rebuildBefore(insertion)).toBe(subsequence);
        expect(rebuildAfter(insertion)).toBe(whole);

        const deletion = diffWordSegments(whole, subsequence, {
          granularity: "character",
        });
        expect(deletion.some(({ type }) => type === "ins")).toBe(false);
        expect(rebuildBefore(deletion)).toBe(whole);
        expect(rebuildAfter(deletion)).toBe(subsequence);

        const wholeWords = ["anchor", ...entries.map(([token]) => token)].join(
          " ",
        );
        const subsequenceWords = [
          "anchor",
          ...entries.filter(([, retained]) => retained).map(([token]) => token),
        ].join(" ");
        const wordInsertion = diffWordSegments(subsequenceWords, wholeWords);
        expect(wordInsertion.some(({ type }) => type === "del")).toBe(false);
        expect(rebuildBefore(wordInsertion)).toBe(subsequenceWords);
        expect(rebuildAfter(wordInsertion)).toBe(wholeWords);
        const wordDeletion = diffWordSegments(wholeWords, subsequenceWords);
        expect(wordDeletion.some(({ type }) => type === "ins")).toBe(false);
        expect(rebuildBefore(wordDeletion)).toBe(wholeWords);
        expect(rebuildAfter(wordDeletion)).toBe(subsequenceWords);
      }),
      propertyConfig({ numRuns: 500 }),
    );
  });

  test("an inserted punctuated word does not delete an existing mark", async () => {
    await fc.assert(
      fc.property(
        fc.constantFrom(".", ",", ";"),
        fc.constantFrom("x", "y", "word"),
        fc.constantFrom(...WORD_SEPARATORS),
        (mark, word, separator) => {
          const before = ["a", mark, "b"].join(separator);
          const after = ["a", mark, `${word}${mark}`, "b"].join(separator);
          const insertion = diffWordSegments(before, after);
          expect(rebuildBefore(insertion)).toBe(before);
          expect(rebuildAfter(insertion)).toBe(after);
          expect(insertion.some(({ type }) => type === "del")).toBe(false);

          const deletion = diffWordSegments(after, before);
          expect(rebuildBefore(deletion)).toBe(after);
          expect(rebuildAfter(deletion)).toBe(before);
          expect(deletion.some(({ type }) => type === "ins")).toBe(false);
        },
      ),
      propertyConfig({ numRuns: 200 }),
    );
  });

  test("inserting or deleting words at the start, middle or end marks only those words", async () => {
    const words = fc.array(
      fc.constantFrom("(1)", "Závislá", "práce", "the", "§", "15", ","),
      {
        minLength: 1,
        maxLength: 8,
      },
    );
    const wordsOf = (
      segments: readonly WordDiffSegment[],
      type: WordDiffSegment["type"],
    ) =>
      segments
        .filter((segment) => segment.type === type)
        .flatMap(({ text }) => text.split(/\s+/u))
        .filter((word) => word.length > 0);
    await fc.assert(
      fc.property(
        words,
        words,
        fc.nat(),
        fc.constantFrom(...WORD_SEPARATORS),
        (kept, inserted, rawSplit, separator) => {
          const split = rawSplit % (kept.length + 1);
          const shorter = kept.join(separator);
          const longer = [
            ...kept.slice(0, split),
            ...inserted,
            ...kept.slice(split),
          ].join(separator);

          const insertion = diffWordSegments(shorter, longer);
          expect(rebuildBefore(insertion)).toBe(shorter);
          expect(rebuildAfter(insertion)).toBe(longer);
          expect(wordsOf(insertion, "del")).toEqual([]);
          expect(wordsOf(insertion, "equal")).toEqual(kept);
          expect(wordsOf(insertion, "ins")).toHaveLength(inserted.length);

          const deletion = diffWordSegments(longer, shorter);
          expect(rebuildBefore(deletion)).toBe(longer);
          expect(rebuildAfter(deletion)).toBe(shorter);
          expect(wordsOf(deletion, "ins")).toEqual([]);
          expect(wordsOf(deletion, "equal")).toEqual(kept);
          expect(wordsOf(deletion, "del")).toHaveLength(inserted.length);
        },
      ),
      propertyConfig({ numRuns: 500 }),
    );
  });

  test("changing only punctuation around words marks only the punctuation", async () => {
    const mark = fc.constantFrom(...PUNCTUATION_MARKS);
    const marks = fc
      .array(mark, { maxLength: 2 })
      .map((chosen) => chosen.join(""));
    const punctuatedWord = fc.record({
      word: fc.constantFrom(
        "jmění",
        "d.o.o",
        "1.1.2026",
        "odst",
        "b",
        "3.5",
        "well-known",
        "Goods",
      ),
      before: fc.tuple(marks, marks),
      after: fc.tuple(marks, marks),
    });
    await fc.assert(
      fc.property(
        fc.array(punctuatedWord, { minLength: 1, maxLength: 40 }),
        fc.constantFrom(...WORD_SEPARATORS),
        (words, separator) => {
          const before = words
            .map(
              ({ word, before: [leading, trailing] }) =>
                `${leading}${word}${trailing}`,
            )
            .join(separator);
          const after = words
            .map(
              ({ word, after: [leading, trailing] }) =>
                `${leading}${word}${trailing}`,
            )
            .join(separator);

          const segments = diffWordSegments(before, after);
          expect(rebuildBefore(segments)).toBe(before);
          expect(rebuildAfter(segments)).toBe(after);
          for (const { type, text } of segments) {
            if (type !== "equal") {
              expect(text).toMatch(/^[\s\p{P}]*$/u);
            }
          }
        },
      ),
      propertyConfig({ numRuns: 500 }),
    );
  });

  test("a list item that gains a following item changes only its closing mark", () => {
    expect(
      diffWordSegments(
        "a) věci patřící do společného jmění.",
        "a) věci patřící do společného jmění,",
      ),
    ).toEqual([
      { type: "equal", text: "a) věci patřící do společného jmění" },
      { type: "del", text: "." },
      { type: "ins", text: "," },
    ]);
    expect(diffWordSegments("„smlouva“", '"smlouva"')).toEqual([
      { type: "del", text: "„" },
      { type: "ins", text: '"' },
      { type: "equal", text: "smlouva" },
      { type: "del", text: "“" },
      { type: "ins", text: '"' },
    ]);
  });

  test("punctuation changes preserve an unchanged symbol", () => {
    for (const symbol of ["§", "€", "+", "😀"]) {
      expect(diffWordSegments(`(${symbol})`, `[${symbol}]`)).toEqual([
        { type: "del", text: "(" },
        { type: "ins", text: "[" },
        { type: "equal", text: symbol },
        { type: "del", text: ")" },
        { type: "ins", text: "]" },
      ]);
    }
  });

  test("long punctuation edges retain nearby edits without unbounded token storage", () => {
    const before = `${".".repeat(100_000)}word.`;
    const after = ` ${".".repeat(100_000)}word,`;
    const tokens = tokenizeWords(before);
    expect(tokens.join("")).toBe(before);
    expect(tokens.length).toBeLessThanOrEqual(
      2 * MAX_EDGE_PUNCTUATION_TOKENS + 1,
    );
    const segments = diffWordSegments(before, after);

    expect(rebuildBefore(segments)).toBe(before);
    expect(rebuildAfter(segments)).toBe(after);
    expect(segments).toEqual([
      { type: "ins", text: " " },
      { type: "equal", text: `${".".repeat(100_000)}word` },
      { type: "del", text: "." },
      { type: "ins", text: "," },
    ]);
  });

  test("words removed before a closing mark are a pure deletion, and restoring them a pure insertion", () => {
    const longer =
      "…ke společnému dítěti i o povinnostech a právech rodičů k němu.";
    const shorter = "…ke společnému dítěti.";
    expect(diffWordSegments(longer, shorter)).toEqual([
      { type: "equal", text: "…ke společnému dítěti" },
      { type: "del", text: " i o povinnostech a právech rodičů k němu" },
      { type: "equal", text: "." },
    ]);
    expect(diffWordSegments(shorter, longer)).toEqual([
      { type: "equal", text: "…ke společnému dítěti" },
      { type: "ins", text: " i o povinnostech a právech rodičů k němu" },
      { type: "equal", text: "." },
    ]);
  });

  test("punctuation inside a word stays part of it", () => {
    expect(
      diffWordSegments("§ 755 odst. 2 písm. b)", "§ 755 odst. 3 písm. b)"),
    ).toEqual([
      { type: "equal", text: "§ 755 odst." },
      { type: "del", text: " 2" },
      { type: "ins", text: " 3" },
      { type: "equal", text: " písm. b)" },
    ]);
    expect(diffWordSegments("dne 1.1.2026", "dne 1.2.2026")).toEqual([
      { type: "equal", text: "dne" },
      { type: "del", text: " 1.1.2026" },
      { type: "ins", text: " 1.2.2026" },
    ]);
  });

  test("a paragraph number prefixed to a sentence is the only insertion", () => {
    const provision = "Závislá práce nezletilých je zakázána.";
    for (const separator of WORD_SEPARATORS) {
      expect(
        diffWordSegments(provision, `(1)${separator}${provision}`),
      ).toEqual([
        { type: "ins", text: `(1)${separator}` },
        { type: "equal", text: provision },
      ]);
    }
  });

  test("a whitespace change around an unchanged word marks the whitespace only", () => {
    expect(
      diffWordSegments(
        "the goods  and the services",
        "the goods and the services",
      ),
    ).toEqual([
      { type: "equal", text: "the goods" },
      { type: "del", text: "  " },
      { type: "ins", text: " " },
      { type: "equal", text: "and the services" },
    ]);
  });

  test("identical strings produce one equal segment and no change", async () => {
    await fc.assert(
      fc.property(sentence, (text) => {
        const segments = diffWordSegments(text, text);
        expect(segments).toEqual(
          text.length === 0 ? [] : [{ type: "equal", text }],
        );
      }),
      propertyConfig({ numRuns: 100 }),
    );
  });

  test("segments are nonempty and coalesced, with deletions before insertions", async () => {
    await fc.assert(
      fc.property(sentence, sentence, (before, after) => {
        const segments = diffWordSegments(before, after);
        for (const [index, { type, text }] of segments.entries()) {
          const previous = segments[index - 1]?.type;
          expect(text).not.toBe("");
          expect(type).not.toBe(previous);
          if (type === "del") {
            expect(previous).not.toBe("ins");
          }
        }
      }),
      propertyConfig({ numRuns: 200 }),
    );
  });

  test("marks only the changed word in a small replacement", () => {
    expect(
      diffWordSegments("The quick fox jumps.", "The slow fox jumps."),
    ).toEqual([
      { type: "equal", text: "The" },
      { type: "del", text: " quick" },
      { type: "ins", text: " slow" },
      { type: "equal", text: " fox jumps." },
    ]);
  });

  test("replaces a rewritten sentence whole rather than interleaving its coincidences", () => {
    // Both sides share "The", " days" and " receipt of" — enough for an LCS to
    // shred the sentence into six alternating fragments, and not enough for a
    // reader to see anything but a rewrite.
    const before =
      "The Supplier shall deliver the Goods within thirty days after receipt of the Purchase Order.";
    const after =
      "The Vendor must provide all Products no later than twenty business days following receipt of a valid order.";

    expect(diffWordSegments(before, after)).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
  });

  test("a rewrite reusing the old opening word mid-sentence is still replaced whole", () => {
    // Word text alone decides a match, so "Supplier" opening the old sentence
    // now matches " Supplier" inside the new one. The rewrite must not
    // shred around it.
    const before =
      "Supplier shall deliver the Goods within thirty days after receipt of the Purchase Order.";
    const after =
      "The Vendor must provide all Products no later than twenty business days following receipt of a valid order from the Supplier.";

    expect(diffWordSegments(before, after)).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
  });

  test("does not match on punctuation alone", () => {
    // The standalone comma is the only common token. Matching it would strike
    // out two halves of a clause separately and claim the comma survived both.
    const segments = diffWordSegments(
      "Payment falls due , without any deduction",
      "Interest accrues daily , at the statutory rate",
    );

    expect(segments.filter(({ type }) => type === "equal")).toEqual([]);
  });

  test("keeps a match that opens or closes the string, drops the island between two changes", () => {
    // Two changed words with an untouched run before, between and after them.
    expect(
      diffWordSegments(
        "The buyer shall pay the seller within thirty days.",
        "The buyer must pay the seller within sixty days.",
      ),
    ).toEqual([
      { type: "equal", text: "The buyer" },
      { type: "del", text: " shall" },
      { type: "ins", text: " must" },
      { type: "equal", text: " pay the seller within" },
      { type: "del", text: " thirty" },
      { type: "ins", text: " sixty" },
      { type: "equal", text: " days." },
    ]);

    // "goods" is the sole survivor between two rewritten halves.
    const island = diffWordSegments(
      "Risk in the goods passes to the buyer",
      "Title over goods vests in the purchaser",
    );
    expect(
      island.some(
        ({ type, text }) => type === "equal" && text.trim() === "goods",
      ),
    ).toBe(false);
  });

  test("anchors a unique term instead of matching more repeated boilerplate", () => {
    expect(
      diffWordSegments(
        "the the the the the SIGNATURE PAGE",
        "the the SIGNATURE PAGE the the the",
      ),
    ).toEqual([
      { type: "del", text: "the the the " },
      { type: "equal", text: "the the SIGNATURE PAGE" },
      { type: "ins", text: " the the the" },
    ]);
  });

  test("preserves the historical LCS tie break when no unique anchor is selected", () => {
    const cases = [
      {
        before: "aabb",
        after: "bbaa",
        granularity: "character" as const,
        expected: [
          { type: "del" as const, text: "aa" },
          { type: "equal" as const, text: "bb" },
          { type: "ins" as const, text: "aa" },
        ],
      },
      {
        before: "abab",
        after: "baba",
        granularity: "character" as const,
        expected: [
          { type: "del" as const, text: "a" },
          { type: "equal" as const, text: "bab" },
          { type: "ins" as const, text: "a" },
        ],
      },
      {
        before: "the the the",
        after: "the the",
        granularity: "word" as const,
        expected: [
          { type: "del" as const, text: "the " },
          { type: "equal" as const, text: "the the" },
        ],
      },
    ];

    for (const { before, after, granularity, expected } of cases) {
      expect(diffWordSegments(before, after, { granularity })).toEqual(
        expected,
      );
    }
  });

  test("preserves historical ties when a weak selected anchor would be discarded", () => {
    expect(
      diffWordSegments("ab", "aaba", { granularity: "character" }),
    ).toEqual([
      { type: "ins", text: "a" },
      { type: "equal", text: "ab" },
      { type: "ins", text: "a" },
    ]);
    expect(
      diffWordSegments("the the clause", "the the the clause the"),
    ).toEqual([
      { type: "ins", text: "the " },
      { type: "equal", text: "the the clause" },
      { type: "ins", text: " the" },
    ]);
  });

  test("character granularity marks the changed letters inside one word", () => {
    expect(
      diffWordSegments("clause 14.2", "clause 14.3", {
        granularity: "character",
      }),
    ).toEqual([
      { type: "equal", text: "clause 14." },
      { type: "del", text: "2" },
      { type: "ins", text: "3" },
    ]);
  });

  test("word granularity replaces the whole token the character diff would split", () => {
    expect(diffWordSegments("clause 14.2", "clause 14.3")).toEqual([
      { type: "equal", text: "clause" },
      { type: "del", text: " 14.2" },
      { type: "ins", text: " 14.3" },
    ]);
  });

  test("case normalization reports a re-capitalized word as unchanged", () => {
    expect(
      diffWordSegments("The Supplier shall pay", "The supplier shall pay", {
        normalization: { case: true },
      }),
    ).toEqual([{ type: "equal", text: "The Supplier shall pay" }]);
    // Without it, the difference is a change like any other.
    expect(
      diffWordSegments("The Supplier shall pay", "The supplier shall pay").some(
        ({ type }) => type !== "equal",
      ),
    ).toBe(true);
  });

  test("whitespace normalization ignores a collapsed run of spaces", () => {
    expect(
      diffWordSegments(
        "the goods  and the services",
        "the goods and the services",
        {
          normalization: { whitespace: true },
        },
      ),
    ).toEqual([{ type: "equal", text: "the goods  and the services" }]);
  });

  test("returns empty segments for two empty strings", () => {
    expect(diffWordSegments("", "")).toEqual([]);
  });

  test("falls back to a single whole-string del+ins pair once the token-count product exceeds the cell budget", () => {
    // Regression guard for the word-diff DoS fix: diffWordSegments used to
    // allocate an unbounded (m+1)*(n+1) DP table for two attacker-controlled
    // strings inside one `modified` block pair. 2,001 distinct words each
    // tokenize to 2,001 tokens; 2,001 * 2,001 = 4,004,001 cells, just over
    // the 4,000,000-cell budget, so the DP must be skipped entirely.
    const before = Array.from(
      { length: 2001 },
      (_unused, index) => `before${String(index)}`,
    ).join(" ");
    const after = Array.from(
      { length: 2001 },
      (_unused, index) => `after${String(index)}`,
    ).join(" ");

    expect(diffWordSegments(before, after)).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
  });

  test("factors a usable common affix before applying the residual cell budget", () => {
    const shared = Array.from(
      { length: 2001 },
      (_unused, index) => `clause${String(index)}`,
    ).join(" ");
    const before = `${shared} former`;
    const after = `${shared} revised`;

    expect(diffWordSegments(before, after)).toEqual([
      { type: "equal", text: shared },
      { type: "del", text: " former" },
      { type: "ins", text: " revised" },
    ]);
  });

  test("uses unique anchors when the whole input exceeds the residual cell budget", () => {
    const shared = Array.from(
      { length: 2000 },
      (_unused, index) => `clause${String(index)}`,
    ).join(" ");
    const before = `before ${shared} former`;
    const after = `after ${shared} revised`;

    expect(diffWordSegments(before, after)).toEqual([
      { type: "del", text: "before" },
      { type: "ins", text: "after" },
      { type: "equal", text: ` ${shared}` },
      { type: "del", text: " former" },
      { type: "ins", text: " revised" },
    ]);
  });

  test("bounds unique-anchor discovery for very large residuals at either granularity", () => {
    const wordAnchors = Array.from(
      { length: 8193 },
      (_unused, index) => `anchor${String(index)}`,
    ).join(" ");
    const wordBefore = `before ${wordAnchors} former`;
    const wordAfter = `after ${wordAnchors} revised`;
    expect(diffWordSegments(wordBefore, wordAfter)).toEqual([
      { type: "del", text: wordBefore },
      { type: "ins", text: wordAfter },
    ]);

    const characterAnchors = Array.from({ length: 8193 }, (_unused, index) =>
      String.fromCodePoint(0x10_000 + index),
    ).join("");
    const characterBefore = `a${characterAnchors}b`;
    const characterAfter = `c${characterAnchors}d`;
    expect(
      diffWordSegments(characterBefore, characterAfter, {
        granularity: "character",
      }),
    ).toEqual([
      { type: "del", text: characterBefore },
      { type: "ins", text: characterAfter },
    ]);
  });

  test("does not normalize every token after an oversized residual is refused", () => {
    let caseReads = 0;
    const normalization = {
      get case() {
        caseReads++;
        return true;
      },
    };
    const before = "ab".repeat(20_000);
    const after = "ba".repeat(20_000);

    expect(
      diffWordSegments(before, after, {
        granularity: "character",
        normalization,
      }),
    ).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
    expect(caseReads).toBeLessThanOrEqual(10);
  });

  test("applies the token-storage gate before a cell-cheap asymmetric residual", () => {
    let caseReads = 0;
    const normalization = {
      get case() {
        caseReads++;
        return true;
      },
    };
    const before = "z";
    const after = "ab".repeat(10_000);

    expect(
      diffWordSegments(before, after, {
        granularity: "character",
        normalization,
      }),
    ).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
    // Subsequence classification may inspect the long side once. A whole
    // comparison-key array would inspect every token a second time even
    // though the combined residual is already above its storage ceiling.
    expect(caseReads).toBeLessThanOrEqual(after.length + 10);
  });

  test("applies the code-unit gate before retaining normalized comparison keys", () => {
    let caseReads = 0;
    const normalization = {
      get case() {
        caseReads++;
        return true;
      },
    };
    const before = `${"a".repeat(600_000)}x`;
    const after = `${"b".repeat(600_000)}y`;

    expect(diffWordSegments(before, after, { normalization })).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
    // Prefix, suffix, and monotone classification compare the pair once each.
    // Building either residual or whole-input key arrays would read again.
    expect(caseReads).toBeLessThanOrEqual(6);
  });

  test("does not duplicate a capped residual's keys for the whole affixed input", () => {
    let caseReads = 0;
    const normalization = {
      get case() {
        caseReads++;
        return true;
      },
    };
    const before = "z";
    const after = `z${"a".repeat(16_384)}`;

    expect(
      diffWordSegments(before, after, {
        granularity: "character",
        normalization,
      }),
    ).toEqual([
      { type: "equal", text: before },
      { type: "ins", text: after.slice(1) },
    ]);
    expect(caseReads).toBeLessThanOrEqual(16_400);
  });

  test("shares one dense-cell allowance across a comparison session", () => {
    const alternating = (first: string, second: string): string =>
      Array.from({ length: 2000 }, (_unused, index) =>
        index % 2 === 0 ? first : second,
      ).join(" ");
    const before = alternating("a", "b");
    const after = alternating("b", "a");
    const session = createWordDiffSession();

    const first = session.diff(before, after);
    expect(first.some(({ type }) => type === "equal")).toBe(true);
    expect(session.diff(before, after)).toEqual([
      { type: "del", text: before },
      { type: "ins", text: after },
    ]);
    // A standalone call owns a fresh allowance.
    expect(diffWordSegments(before, after)).toEqual(first);
  });
});

const WORD_CHARACTER = /[\p{L}\p{N}\p{M}]/u;

/** Sentences over disjoint vocabularies, each closed by its own mark. */
const distinctSentences = (minLength: number) =>
  fc
    .uniqueArray(fc.nat({ max: 60 }), { minLength, maxLength: 5 })
    .chain((ids) =>
      fc.tuple(
        ...ids.map((id) =>
          fc
            .tuple(
              fc.array(
                fc.constantFrom("smlouva", "lhůta", "Goods", "days", "§", "15"),
                {
                  minLength: 1,
                  maxLength: 5,
                },
              ),
              fc.constantFrom(".", "!", "?", "…", ";", ".)"),
            )
            .map(
              ([stems, mark]) =>
                `${stems.map((stem, index) => `${stem}${id}x${index}`).join(" ")}${mark}`,
            ),
        ),
      ),
    );

const SWAPPED_DIRECTION = {
  equal: "equal",
  del: "ins",
  ins: "del",
} as const satisfies Record<WordDiffSegment["type"], WordDiffSegment["type"]>;

const swapDirection = (
  segments: readonly WordDiffSegment[],
): WordDiffSegment[] =>
  segments.map(({ type, text }) => ({ type: SWAPPED_DIRECTION[type], text }));

/** True when an unchanged run starts or ends inside a word, cutting it. */
const splitsAWord = (segments: readonly WordDiffSegment[]): boolean =>
  segments.slice(1).some(({ type, text }, index) => {
    const previous = segments[index];
    return (
      (type === "equal" || previous?.type === "equal") &&
      WORD_CHARACTER.test(previous?.text.slice(-1) ?? "") &&
      WORD_CHARACTER.test(text.charAt(0))
    );
  });

describe("diffWordSegments change boundaries", () => {
  test("adding a sentence anywhere marks exactly it, its own mark included; removing it is the mirror image", async () => {
    await fc.assert(
      fc.property(
        distinctSentences(2),
        fc.nat(),
        fc.constantFrom(" ", "\n", ...WORD_SEPARATORS),
        (sentences, rawAt, separator) => {
          const [added = "", ...kept] = sentences;
          const at = rawAt % (kept.length + 1);
          const shorter = kept.join(separator);
          const longer = [...kept.slice(0, at), added, ...kept.slice(at)].join(
            separator,
          );

          const insertion = diffWordSegments(shorter, longer);
          expect(rebuildBefore(insertion)).toBe(shorter);
          expect(rebuildAfter(insertion)).toBe(longer);
          const marked = insertion.filter(({ type }) => type !== "equal");
          expect(marked.map(({ type }) => type)).toEqual(["ins"]);
          expect(marked[0]?.text.trim()).toBe(added);
          expect(splitsAWord(insertion)).toBe(false);

          expect(diffWordSegments(longer, shorter)).toEqual(
            swapDirection(insertion),
          );
        },
      ),
      propertyConfig({ numRuns: 300 }),
    );
  });

  test("a prepended sentence leaves the old first word unmarked, even when it opens with that word", async () => {
    await fc.assert(
      fc.property(
        distinctSentences(2),
        fc.boolean(),
        (sentences, sharesFirstWord) => {
          const [added = "", ...kept] = sentences;
          const shorter = kept.join(" ");
          // The old first word, without a mark that would make it a sentence of its own.
          const firstWord = (shorter.split(" ").at(0) ?? "").replace(
            /\p{P}+$/u,
            "",
          );
          const prepended = sharesFirstWord ? `${firstWord} ${added}` : added;
          const longer = `${prepended} ${shorter}`;

          const insertion = diffWordSegments(shorter, longer);
          expect(
            insertion
              .filter(({ type }) => type !== "ins")
              .map(({ text }) => text),
          ).toEqual([shorter]);
          expect(
            insertion.find(({ type }) => type === "ins")?.text.trim(),
          ).toBe(prepended);
          expect(diffWordSegments(longer, shorter)).toEqual(
            swapDirection(insertion),
          );
        },
      ),
      propertyConfig({ numRuns: 300 }),
    );
  });

  test("never cuts a word the change did not touch", async () => {
    await fc.assert(
      fc.property(sentence, sentence, (before, after) => {
        const segments = diffWordSegments(before, after);
        expect(splitsAWord(segments)).toBe(false);
        expect(splitsAWord(diffWordSegments(after, before))).toBe(false);
      }),
      propertyConfig({ numRuns: 300 }),
    );
  });

  test("an appended sentence keeps its own full stop, not the one before it", () => {
    expect(diffWordSegments("Alpha beta.", "Alpha beta. Gamma delta.")).toEqual(
      [
        { type: "equal", text: "Alpha beta." },
        { type: "ins", text: " Gamma delta." },
      ],
    );
  });
});
