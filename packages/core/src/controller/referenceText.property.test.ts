import { panic } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";
import fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import { applyDocumentOps } from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { updateFieldOps } from "../canonical/updateFields";
import { DEFAULT_FIELD_CLOCK } from "../fields/fieldClock";
import * as fieldResolution from "../fields/resolveFieldValues";
import { collectFieldRuns } from "../layout-engine/fieldRuns";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import type { FieldRun } from "../layout-engine/types";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { numberedReferencesByParagraph } from "../prosemirror/numberedRefFields";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
  SimpleField,
} from "../types/document";
import { createFreshRenderRig } from "./__tests__/freshRenderHarness";

const CACHED = "cached";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const TARGET = "Target";
const OTHER = "Other";
type Bookmark = typeof TARGET | typeof OTHER;

/** One stretch of a paragraph, and the text a reference repeats for it. */
type Piece = {
  content: ParagraphContent[];
  /** Undefined when a field result of plain text cannot repeat it. */
  repeats: string | undefined | { bookmark: Bookmark };
};

const referenceTo = (
  instruction: string,
  locked = false,
): ParagraphContent => ({
  type: "simpleField",
  instruction,
  fieldType: "REF",
  content: [run(CACHED)],
  ...(locked ? { fldLock: true } : {}),
});
const reference = (bookmark: Bookmark): Piece => ({
  content: [referenceTo(`REF ${bookmark}`)],
  repeats: { bookmark },
});
/** A note reference shows no text of its own. */
const NOTE: Piece = {
  content: [{ type: "run", content: [{ type: "footnoteRef", id: 3 }] }],
  repeats: "",
};

const hidden = (value: string): Run => ({
  ...run(value),
  formatting: { hidden: true },
});
const revision = { id: 900, author: "A", date: "2026-01-01T00:00:00Z" };

/** A field no update computes, over saved result runs of its own. */
const savedField = (...content: SimpleField["content"]): ParagraphContent => ({
  type: "simpleField",
  instruction: "QUOTE x",
  fieldType: "UNKNOWN",
  content,
});

const BOX: Run = {
  type: "run",
  content: [
    {
      type: "shape",
      shape: {
        type: "shape",
        shapeType: "rect",
        size: { width: 914_400, height: 914_400 },
        wrap: { type: "square" },
        textBody: {
          content: [
            {
              type: "paragraph",
              paraId: "30000010",
              content: [run("in the box")],
            },
          ],
        },
      },
    },
  ],
};
const isBox = ({ content }: Piece) => content.includes(BOX);

const text = (value: string): Piece => ({
  content: [run(value)],
  repeats: value,
});
const words = fc.constantFrom("Clause", "one of", " two ", "ab", "Über", "ß");
const pieceArb: fc.Arbitrary<Piece> = fc.oneof(
  { weight: 24, arbitrary: words.map(text) },
  { weight: 2, arbitrary: fc.constant(reference(TARGET)) },
  { weight: 3, arbitrary: fc.constant(reference(OTHER)) },
  { weight: 2, arbitrary: fc.constant(NOTE) },
  fc.constant<Piece>({
    content: [referenceTo(`REF ${TARGET}`, true)],
    repeats: CACHED,
  }),
  fc.constant<Piece>({
    content: [{ type: "run", content: [{ type: "tab" }] }],
    repeats: "\t",
  }),
  fc.constant<Piece>({
    content: [{ type: "run", content: [{ type: "noBreakHyphen" }] }],
    repeats: "\u2011",
  }),
  fc.constant<Piece>({
    content: [{ type: "run", content: [{ type: "break" }] }],
    repeats: undefined,
  }),
  fc.constant<Piece>({
    content: [
      {
        type: "run",
        content: [{ type: "symbol", font: "Wingdings", char: "F0FC" }],
      },
    ],
    repeats: undefined,
  }),
  words.map<Piece>((value) => ({
    content: [{ ...run(value), formatting: { hidden: true } }],
    repeats: "",
  })),
  words.map<Piece>((value) => ({
    content: [{ ...run(value), formatting: { styleId: "Veiled" } }],
    repeats: "",
  })),
  words.map<Piece>((value) => ({
    content: [
      {
        type: "deletion",
        info: { id: 900, author: "A", date: "2026-01-01T00:00:00Z" },
        content: [run(value)],
      },
    ],
    repeats: "",
  })),
  words.map<Piece>((value) => ({
    content: [
      {
        type: "insertion",
        info: { id: 901, author: "A", date: "2026-01-01T00:00:00Z" },
        content: [run(value)],
      },
    ],
    repeats: value,
  })),
  words.map<Piece>((value) => ({
    content: [savedField(run(value))],
    repeats: value,
  })),
  words.map<Piece>((value) => ({
    content: [savedField(hidden(value))],
    repeats: "",
  })),
  fc.tuple(words, words, fc.boolean()).map<Piece>(([shown, veiled, first]) => ({
    content: [
      first
        ? savedField(run(shown), hidden(veiled))
        : savedField(hidden(veiled), run(shown)),
    ],
    repeats: shown,
  })),
  fc.constant<Piece>({ content: [BOX], repeats: undefined }),
);

/**
 * Where a bookmark opens or closes: in a paragraph, between the blocks its
 * paragraphs stand among, or outside the table or text box they stand in.
 */
type Edge = "paragraph" | "blocks" | "outside";
type Case = {
  paragraphs: { pieces: Piece[]; level: 0 | 1 | undefined }[];
  /** First and last paragraph the bookmark touches, as fractions. */
  place: readonly [number, number];
  cut: readonly [number, number];
  startEdge: Edge;
  endEdge: Edge | "none";
  /** `nextCell` starts what stands outside at the end of the cell before. */
  home: "body" | "cell" | "nextCell" | "textBox";
  /** What the other bookmark covers after its own words. */
  other: Bookmark | undefined;
  second: boolean;
  before: boolean;
  bookmark: string;
  switches: string;
};

const switchArb = fc
  .tuple(
    fc.constantFrom("", " \\h"),
    fc.constantFrom(
      "",
      "",
      "",
      "",
      "",
      "",
      " \\n",
      " \\r",
      " \\w",
      " \\p",
      " \\f",
      " \\t",
      " \\n \\p",
      " \\h\\p",
    ),
    fc.constantFrom("", " \\* MERGEFORMAT"),
    fc.constantFrom(
      "",
      "",
      " \\* Upper",
      " \\* lower",
      " \\* FirstCap",
      " \\*Caps",
      " \\* Arabic",
    ),
  )
  .map((parts) => parts.join(""));

/** Nothing encloses the body, so outside is between its blocks. */
const withBodyEdges = (input: Case): Case => {
  if (input.home !== "body") return input;
  const { startEdge, endEdge } = input;
  return {
    ...input,
    startEdge: startEdge === "outside" ? "blocks" : startEdge,
    endEdge: endEdge === "outside" ? "blocks" : endEdge,
  };
};

const caseArb: fc.Arbitrary<Case> = fc
  .record({
    paragraphs: fc.array(
      fc.record({
        pieces: fc.oneof(
          { weight: 5, arbitrary: fc.array(pieceArb, { maxLength: 4 }) },
          { weight: 1, arbitrary: fc.constant<Piece[]>([NOTE]) },
        ),
        level: fc.constantFrom(undefined, 0 as const, 1 as const),
      }),
      { minLength: 1, maxLength: 3 },
    ),
    place: fc.oneof(
      fc.nat(2).map((index) => [index, index] as const),
      fc.tuple(fc.nat(2), fc.nat(2)),
    ),
    // Mostly a start early and an end late, so that most ranges hold text.
    cut: fc.oneof(
      {
        weight: 3,
        arbitrary: fc.tuple(fc.nat(1), fc.integer({ min: 2, max: 4 })),
      },
      { weight: 1, arbitrary: fc.tuple(fc.nat(4), fc.nat(4)) },
    ),
    startEdge: fc.constantFrom<Edge>(
      "paragraph",
      "paragraph",
      "blocks",
      "outside",
    ),
    endEdge: fc.constantFrom(
      "paragraph",
      "paragraph",
      "paragraph",
      "blocks",
      "blocks",
      "outside",
      "none",
    ),
    home: fc.constantFrom("body", "body", "cell", "nextCell", "textBox"),
    other: fc.constantFrom(undefined, undefined, TARGET, OTHER),
    second: fc.boolean(),
    before: fc.boolean(),
    bookmark: fc.constantFrom(
      "Target",
      "Target",
      "TARGET",
      "TARGET",
      "target",
      "target",
      "Missing",
    ),
    switches: switchArb,
  })
  .map(withBodyEdges);

const isPlainRun = (item: ParagraphContent): boolean =>
  item.type === "run" &&
  item.formatting === undefined &&
  item.content.some((child) => child.type === "text" && child.text !== "");

const paraId = (index: number) => `3000000${String(index)}`;
const START: BlockContent = { type: "bookmarkStart", id: 7, name: TARGET };
const END: BlockContent = { type: "bookmarkEnd", id: 7 };

/**
 * The pieces a case draws of each paragraph. A box is drawn once, beside text:
 * its paragraph then stands beside it on the page.
 */
const drawnPieces = ({ paragraphs, home }: Case): Piece[][] => {
  const boxedParagraph =
    home === "textBox"
      ? -1
      : paragraphs.findIndex(
          ({ pieces }) =>
            pieces.some(isBox) &&
            pieces.some(({ content }) => content.some(isPlainRun)),
        );
  return paragraphs.map(({ pieces }, index) => {
    const box = index === boxedParagraph ? pieces.findIndex(isBox) : -1;
    return pieces.filter((piece, at) => !isBox(piece) || at === box);
  });
};

const buildCase = (input: Case) => {
  const count = input.paragraphs.length;
  const first =
    input.startEdge === "outside" ? 0 : Math.min(input.place[0], count - 1);
  const last =
    input.endEdge === "outside"
      ? count - 1
      : Math.max(first, Math.min(input.place[1], count - 1));
  let revisionId = 900;
  const withOwnRevisionId = (item: ParagraphContent): ParagraphContent =>
    item.type === "insertion" || item.type === "deletion"
      ? { ...item, info: { ...item.info, id: revisionId++ } }
      : item;
  const drawn = drawnPieces(input);
  const covered: Piece[][] = [];
  const target: BlockContent[] = [];
  for (const [index, { level }] of input.paragraphs.entries()) {
    const pieces = drawn[index] ?? [];
    const from =
      index === first && input.startEdge === "paragraph"
        ? Math.min(input.cut[0], pieces.length)
        : 0;
    const to =
      index === last && input.endEdge === "paragraph"
        ? Math.min(input.cut[1], pieces.length)
        : pieces.length;
    const starts = index === first;
    const ends = index === last;
    const end = starts ? Math.max(from, to) : to;
    if (index >= first && index <= last) covered.push(pieces.slice(from, end));
    const inline = (piece: Piece[]) =>
      piece.flatMap(({ content }) => content).map(withOwnRevisionId);
    const content: ParagraphContent[] = [
      ...inline(pieces.slice(0, from)),
      ...(starts && input.startEdge === "paragraph"
        ? [{ type: "bookmarkStart" as const, id: 7, name: TARGET }]
        : []),
      ...inline(pieces.slice(from, end)),
      ...(ends && input.endEdge === "paragraph"
        ? [{ type: "bookmarkEnd" as const, id: 7 }]
        : []),
      ...inline(pieces.slice(end)),
    ];
    if (starts && input.startEdge === "blocks") {
      target.push(START);
    }
    target.push({
      type: "paragraph",
      paraId: paraId(index),
      content,
      ...(level === undefined
        ? {}
        : {
            formatting: {
              numPr: paragraphNumberingReference({ numId: 5, ilvl: level }),
            },
            listRendering: {
              marker: level === 0 ? "%1." : "%1.%2.",
              level,
              numId: 5,
              abstractNumId: 7,
              isBullet: false,
              numFmt: "decimal",
              levelNumFmts: ["decimal", "decimal"],
              levelStarts: [1, 1],
            },
          }),
    });
    if (ends && input.endEdge === "blocks") {
      target.push(END);
    }
  }
  if (input.second) {
    target.push({
      type: "paragraph",
      paraId: paraId(8),
      content: [
        { type: "bookmarkStart", id: 8, name: "tArget" },
        run("the later one"),
        { type: "bookmarkEnd", id: 8 },
      ],
    });
  }
  const instruction = `REF ${input.bookmark}${input.switches}`;
  const outer: Paragraph = {
    type: "paragraph",
    paraId: paraId(9),
    content: [run("see "), referenceTo(instruction)],
  };
  const other: Paragraph = {
    type: "paragraph",
    paraId: paraId(6),
    content: [
      { type: "bookmarkStart", id: 9, name: OTHER },
      run("other words "),
      ...(input.other === undefined ? [] : reference(input.other).content),
      { type: "bookmarkEnd", id: 9 },
    ],
  };
  const opening = input.startEdge === "outside" ? [START] : [];
  const closing = input.endEdge === "outside" ? [END] : [];
  const host = (): BlockContent[] => {
    if (input.home === "cell" || input.home === "nextCell") {
      const inCellBefore = input.home === "nextCell";
      const before: BlockContent[] = [
        {
          type: "paragraph",
          paraId: paraId(5),
          content: [run("the cell before")],
        },
        ...(inCellBefore ? opening : []),
      ];
      return [
        ...(inCellBefore ? [] : opening),
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [
                ...(inCellBefore
                  ? [{ type: "tableCell" as const, content: before }]
                  : []),
                { type: "tableCell", content: target },
              ],
            },
          ],
        },
        ...closing,
      ];
    }
    if (input.home === "textBox") {
      return [
        ...opening,
        {
          type: "paragraph",
          paraId: paraId(7),
          content: [
            {
              type: "run",
              content: [
                {
                  type: "shape",
                  shape: {
                    type: "shape",
                    shapeType: "rect",
                    size: { width: 914_400, height: 914_400 },
                    textBody: { content: target },
                  },
                },
              ],
            },
          ],
        },
        ...closing,
      ];
    }
    return target;
  };
  const document: Document = {
    package: {
      styles: {
        styles: [
          {
            styleId: "Veiled",
            type: "character",
            name: "Veiled",
            rPr: { hidden: true },
          },
        ],
      },
      document: {
        content: input.before
          ? [outer, other, ...host()]
          : [...host(), other, outer],
      },
    },
  };
  return { document, instruction, covered };
};

/** What the page shows for every REF field, in document order. */
const paintedReferences = (document: Document): string[] => {
  const resolved = spyOn(fieldResolution, "resolveFieldValues");
  try {
    const rig = createFreshRenderRig({
      initialDoc: toProseDoc(document),
      leadingFrame: true,
      ext: null,
    });
    const blocks = rig.committedArtifacts()?.blocks;
    if (!blocks) return panic("no layout was committed");
    const result = resolved.mock.results.at(-1);
    const values = result?.type === "return" ? result.value.values : new Map();
    const fields: FieldRun[] = [];
    for (const block of blocks) collectFieldRuns(block, fields);
    return fields
      .filter(({ instruction }) => instruction?.startsWith("REF"))
      .map(({ pmStart, fallback }) => {
        const value = values.get(pmStart ?? -1);
        return value?.type === "fixed" ? value.text : (fallback ?? "");
      });
  } finally {
    resolved.mockRestore();
  }
};

const updated = (document: Document): Document => {
  const ops =
    updateFieldOps({
      document,
      lease: undefined,
      numberedReferences: numberedReferencesByParagraph(toProseDoc(document)),
      clock: DEFAULT_FIELD_CLOCK,
    }) ?? [];
  const applied = applyDocumentOps(document, ops);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

/** The saved result of every REF field, in document order. */
const savedReferences = ({ package: { document } }: Document): string[] => {
  const saved: string[] = [];
  const visitInline = (items: readonly ParagraphContent[]): void => {
    for (const item of items) {
      if (item.type === "run") {
        for (const child of item.content) {
          if (child.type === "shape" && child.shape.textBody) {
            visitBlocks(child.shape.textBody.content);
          }
        }
      }
      if (item.type !== "simpleField" || !item.instruction.startsWith("REF")) {
        continue;
      }
      saved.push(
        item.content
          .flatMap((child) => (child.type === "run" ? child.content : []))
          .map((child) => (child.type === "text" ? child.text : ""))
          .join(""),
      );
    }
  };
  const visitBlocks = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (block.type === "paragraph") visitInline(block.content);
      if (block.type !== "table") continue;
      for (const row of block.rows) {
        for (const cell of row.cells) visitBlocks(cell.content);
      }
    }
  };
  visitBlocks(document.content);
  return saved;
};

/** The result of the reference outside both bookmarks. */
const outerOf = (input: Case, results: readonly string[]) =>
  results.at(input.before ? 0 : -1) ?? "no reference";

/** Whether the range closes in the cell or story it opens in. */
const closesWhereItOpens = ({ home, startEdge, endEdge }: Case): boolean => {
  if (endEdge === "none") return false;
  if (home === "body") return true;
  if (home === "textBox") {
    return startEdge !== "outside" && endEdge !== "outside";
  }
  // A start outside takes its place from the first paragraph of the cell.
  return endEdge !== "outside";
};

/** The text a plain reference repeats, said without either implementation. */
const expectedText = (input: Case, covered: Piece[][]): string | undefined => {
  const inTarget = new Set(
    covered
      .flat()
      .flatMap(({ repeats }) => (typeof repeats === "object" ? [repeats] : []))
      .map(({ bookmark }) => bookmark),
  );
  const pieces = covered.flat();
  const wordsWith = (textOf: (bookmark: Bookmark) => string) =>
    covered
      .map((paragraph) =>
        paragraph
          .map(({ repeats }) =>
            typeof repeats === "object" ? textOf(repeats.bookmark) : repeats,
          )
          .join(""),
      )
      .filter((value) => value.trim() !== "");
  const holdsText =
    closesWhereItOpens(input) &&
    pieces.every(({ repeats }) => repeats !== undefined) &&
    wordsWith(() => CACHED).length === 1;
  if (!holdsText || input.bookmark === "Missing") return undefined;
  if (inTarget.has(TARGET)) return undefined;
  if (inTarget.has(OTHER) && input.other === TARGET) return undefined;
  // The other bookmark repeats itself, or ends with the text of this one.
  const textOfOther = input.other === OTHER ? CACHED : "other words";
  return wordsWith(() => textOfOther)[0]?.trim();
};

const PLAIN: Case = {
  paragraphs: [{ pieces: [text("one of")], level: undefined }],
  place: [0, 0],
  cut: [0, 4],
  startEdge: "paragraph",
  endEdge: "paragraph",
  home: "body",
  other: undefined,
  second: false,
  before: false,
  bookmark: TARGET,
  switches: "",
};

describe("REF fields", () => {
  test(
    "show on the page what updating them writes",
    () => {
      assertProperty(
        fc.property(caseArb, (input) =>
          withFakeTextMeasure(() => {
            const { document, instruction, covered } = buildCase(input);
            const painted = paintedReferences(document);
            const after = updated(document);
            const written = savedReferences(after);
            const outer = outerOf(input, written);
            const asksForMore = /\\[nrwptf]/u.test(input.switches);
            // The page leaves what depends on more than the text to an update.
            const shown = asksForMore
              ? written.with(input.before ? 0 : -1, CACHED)
              : written;
            expect([instruction, ...painted]).toEqual([instruction, ...shown]);
            // Once written, the page and a second update agree with it.
            expect(paintedReferences(after)).toEqual(written);
            expect(savedReferences(updated(after))).toEqual(written);

            if (input.endEdge === "none") return;
            const expected = expectedText(input, covered);
            if (/\\[ft]|Arabic/u.test(input.switches)) {
              expect(outer).toBe(CACHED);
            } else if (!asksForMore && !input.switches.includes("\\*")) {
              expect(outer).toBe(expected ?? CACHED);
            }
          }),
        ),
        { id: "fields.reference-text-paint-update", numRuns: 400 },
      );
    },
    propertyTestTimeout(60_000),
  );

  test.each([
    ["REF Target", "two words", "two words"],
    ["REF target \\h", "two words", "two words"],
    ["REF Target \\h \\* Upper", "TWO WORDS", "TWO WORDS"],
    ["REF Target \\* MERGEFORMAT \\* Caps", "Two Words", "Two Words"],
    ["REF Target \\n", CACHED, "1"],
    ["REF Target \\p \\h", CACHED, "above"],
    ["REF Target \\f", CACHED, CACHED],
    ["REF Target \\n \\p", CACHED, CACHED],
  ])("%s shows %s and saves %s", (instruction, shown, written) => {
    withFakeTextMeasure(() => {
      const { document } = buildCase({
        ...PLAIN,
        paragraphs: [
          {
            pieces: [text("Only "), text("two words"), text(" here")],
            level: 0,
          },
        ],
        cut: [1, 2],
        second: true,
        bookmark: instruction.split(" ")[1] ?? "",
        switches: instruction
          .split(" ")
          .slice(2)
          .map((word) => ` ${word}`)
          .join(""),
      });
      expect(paintedReferences(document)).toEqual([shown]);
      expect(savedReferences(updated(document))).toEqual([written]);
    });
  });

  test.each<[name: string, input: Partial<Case>, results: string[]]>([
    [
      "a bookmark that holds a reference to itself",
      {
        paragraphs: [
          { pieces: [text("x "), reference(TARGET)], level: undefined },
        ],
      },
      [CACHED, CACHED],
    ],
    [
      "two bookmarks with a reference to each other",
      {
        paragraphs: [
          { pieces: [text("x "), reference(OTHER)], level: undefined },
        ],
        other: TARGET,
      },
      [CACHED, CACHED, CACHED],
    ],
    [
      "two bookmarks with a reference to each other, one of them closed outside its text box",
      {
        paragraphs: [{ pieces: [reference(OTHER)], level: undefined }],
        endEdge: "outside",
        home: "textBox",
        other: TARGET,
      },
      ["other words cached", CACHED, CACHED],
    ],
    [
      "a bookmark that opens before the table it stands in",
      { home: "cell", startEdge: "outside" },
      ["one of"],
    ],
    [
      "a bookmark that opens at the end of the cell before",
      { home: "nextCell", startEdge: "outside" },
      ["one of"],
    ],
    [
      "a bookmark over a paragraph with only a note reference",
      {
        paragraphs: [
          { pieces: [text("one of")], level: undefined },
          { pieces: [NOTE], level: undefined },
        ],
        place: [0, 1],
      },
      ["one of"],
    ],
  ])("%s: the page and two updates agree", (_name, input, results) => {
    withFakeTextMeasure(() => {
      const { document } = buildCase({ ...PLAIN, ...input });
      const once = updated(document);
      expect({
        page: paintedReferences(document),
        first: savedReferences(once),
        second: savedReferences(updated(once)),
      }).toEqual({ page: results, first: results, second: results });
    });
  });

  const bookmarkOver = (...content: ParagraphContent[]): ParagraphContent[] => [
    { type: "bookmarkStart", id: 7, name: TARGET },
    ...content,
    { type: "bookmarkEnd", id: 7 },
  ];
  const complexField = (
    fieldType: "IF" | "UNKNOWN",
    instruction: string,
    fieldCode: Run[],
    result: string,
  ): ParagraphContent => ({
    type: "complexField",
    fieldType,
    instruction,
    fieldCode,
    fieldResult: [run(result)],
  });
  const code = (...content: Run["content"]): Run => ({ type: "run", content });
  const nestedReference = complexField(
    "IF",
    `IF 1 = 1 "c"`,
    [
      code({ type: "instrText", text: 'IF 1 = 1 "' }),
      code({ type: "fieldChar", charType: "begin" }),
      code({ type: "instrText", text: `REF ${TARGET}` }),
      code({ type: "fieldChar", charType: "separate" }),
      code({ type: "text", text: "c" }),
      code({ type: "fieldChar", charType: "end" }),
      code({ type: "instrText", text: '"' }),
    ],
    "c",
  );
  const formula = complexField(
    "UNKNOWN",
    `= ${TARGET} + 1`,
    [code({ type: "instrText", text: `= ${TARGET} + 1` })],
    "5",
  );
  const removed = (item: Run): ParagraphContent => ({
    type: "deletion",
    info: revision,
    content: [item],
  });

  test.each<
    [name: string, content: ParagraphContent[][], shown: string | string[]]
  >([
    [
      "a text box before the start in the same paragraph",
      [
        [BOX, { type: "bookmarkStart", id: 7, name: TARGET }, run("Alpha")],
        [{ type: "bookmarkEnd", id: 7 }, run("next")],
      ],
      "Alpha",
    ],
    ["a text box in the range", [bookmarkOver(run("Alpha"), BOX)], CACHED],
    [
      "a removed text box in the range",
      [bookmarkOver(run("Alpha"), removed(BOX))],
      "Alpha",
    ],
    [
      "a hidden text box in the range",
      [bookmarkOver(run("Alpha"), { ...BOX, formatting: { hidden: true } })],
      "Alpha",
    ],
    [
      "a field with a hidden result",
      [bookmarkOver(run("Clause "), savedField(hidden("5")))],
      "Clause",
    ],
    [
      "a field with a result hidden in part",
      [bookmarkOver(run("Clause "), savedField(hidden("5"), run("6")))],
      "Clause 6",
    ],
    [
      "a reference to the bookmark nested in another field",
      [bookmarkOver(run("x "), nestedReference)],
      CACHED,
    ],
    ["a formula that reads the bookmark", [bookmarkOver(formula)], CACHED],
    [
      "a bookmark closed in a field, with a reference to one that reads it",
      [
        [
          { type: "bookmarkStart", id: 7, name: "Unclosed" },
          referenceTo(`REF ${TARGET}`),
          savedField(run("5"), { type: "bookmarkEnd", id: 7 }),
        ],
        [
          { type: "bookmarkStart", id: 8, name: TARGET },
          run("x "),
          referenceTo("REF Unclosed"),
          { type: "bookmarkEnd", id: 8 },
        ],
      ],
      ["x cached", CACHED, "x cached"],
    ],
  ])("%s: the page and two updates agree", (_name, paragraphs, shown) => {
    withFakeTextMeasure(() => {
      const document: Document = {
        package: {
          document: {
            content: [
              ...paragraphs.map<Paragraph>((content, index) => ({
                type: "paragraph",
                paraId: paraId(index),
                content,
              })),
              {
                type: "paragraph",
                paraId: paraId(9),
                content: [referenceTo(`REF ${TARGET}`)],
              },
            ],
          },
        },
      };
      const results = [shown].flat();
      const once = updated(document);
      const twice = updated(once);
      expect({
        page: paintedReferences(document),
        first: savedReferences(once),
        second: savedReferences(twice),
      }).toEqual({ page: results, first: results, second: results });
      const savedFields = ({ package: { document: body } }: Document) =>
        body.content.flatMap((block) =>
          block.type === "paragraph"
            ? block.content.flatMap((item) =>
                item.type === "complexField" ? item.fieldResult : [],
              )
            : [],
        );
      expect(savedFields(twice)).toEqual(savedFields(document));
    });
  });
});
