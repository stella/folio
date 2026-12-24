import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { updateFieldOps } from "../canonical/updateFields";
import { bookmarkRanges } from "../fields/bookmarkRanges";
import { buildBookmarkText } from "../fields/bookmarkText";
import { evaluateFieldInstruction } from "../fields/evaluateField";
import { DEFAULT_FIELD_CLOCK } from "../fields/fieldClock";
import {
  resetBlockIdCounter,
  toFlowBlocks,
} from "../layout-bridge/convert/toFlowBlocks";
import type { FlowBlock } from "../layout-engine/types";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { numberedReferencesByParagraph } from "../prosemirror/numberedRefFields";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../types/document";

const CACHED = "cached";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** One stretch of a paragraph, and the text a reference repeats for it. */
type Piece = {
  content: ParagraphContent[];
  /** Undefined when a field result of plain text cannot repeat it. */
  repeats: string | undefined;
};

const text = (value: string): Piece => ({
  content: [run(value)],
  repeats: value,
});
const words = fc.constantFrom("Clause", "one of", " two ", "ab", "Über", "ß");
const pieceArb: fc.Arbitrary<Piece> = fc.oneof(
  { weight: 24, arbitrary: words.map(text) },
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
    content: [
      {
        type: "simpleField",
        instruction: "QUOTE x",
        fieldType: "UNKNOWN",
        content: [run(value)],
      },
    ],
    repeats: value,
  })),
);

type Edge = "paragraph" | "blocks";
type Case = {
  paragraphs: { pieces: Piece[]; level: 0 | 1 | undefined }[];
  /** First and last paragraph the bookmark touches, as fractions. */
  place: readonly [number, number];
  cut: readonly [number, number];
  startEdge: Edge;
  endEdge: "paragraph" | "blocks" | "none";
  home: "body" | "cell" | "textBox";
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

const caseArb: fc.Arbitrary<Case> = fc.record({
  paragraphs: fc.array(
    fc.record({
      pieces: fc.array(pieceArb, { maxLength: 4 }),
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
  startEdge: fc.constantFrom<Edge>("paragraph", "paragraph", "blocks"),
  endEdge: fc.constantFrom("paragraph", "paragraph", "blocks", "none"),
  home: fc.constantFrom("body", "body", "cell", "textBox"),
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
});

const paraId = (index: number) => `3000000${String(index)}`;

const buildCase = (input: Case) => {
  const count = input.paragraphs.length;
  const first = Math.min(input.place[0], count - 1);
  const last = Math.max(first, Math.min(input.place[1], count - 1));
  const covered: Piece[][] = [];
  const target: BlockContent[] = [];
  for (const [index, { pieces, level }] of input.paragraphs.entries()) {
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
    const inline = (piece: Piece[]) => piece.flatMap(({ content }) => content);
    const content: ParagraphContent[] = [
      ...inline(pieces.slice(0, from)),
      ...(starts && input.startEdge === "paragraph"
        ? [{ type: "bookmarkStart" as const, id: 7, name: "Target" }]
        : []),
      ...inline(pieces.slice(from, end)),
      ...(ends && input.endEdge === "paragraph"
        ? [{ type: "bookmarkEnd" as const, id: 7 }]
        : []),
      ...inline(pieces.slice(end)),
    ];
    if (starts && input.startEdge === "blocks") {
      target.push({ type: "bookmarkStart", id: 7, name: "Target" });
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
      target.push({ type: "bookmarkEnd", id: 7 });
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
  const reference: Paragraph = {
    type: "paragraph",
    paraId: paraId(9),
    content: [
      run("see "),
      {
        type: "simpleField",
        instruction,
        fieldType: "REF",
        content: [run(CACHED)],
      },
    ],
  };
  const host = (): BlockContent[] => {
    if (input.home === "cell") {
      return [
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [{ type: "tableCell", content: target }],
            },
          ],
        },
      ];
    }
    if (input.home === "textBox") {
      return [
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
        content: input.before ? [reference, ...host()] : [...host(), reference],
      },
    },
  };
  return { document, instruction, covered };
};

/** What the page shows for every REF field, laid out as the editor does. */
const paintedReferences = (document: Document): string[] => {
  const pm = toProseDoc(document);
  resetBlockIdCounter();
  const blocks = toFlowBlocks(pm);
  const bookmarkText = buildBookmarkText(blocks, bookmarkRanges(pm));
  const shown: string[] = [];
  const visit = (block: FlowBlock): void => {
    if (block.kind === "textBox") block.content.forEach(visit);
    if (block.kind === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) cell.blocks.forEach(visit);
      }
    }
    if (block.kind !== "paragraph") return;
    for (const item of block.runs) {
      if (item.kind !== "field" || !item.instruction?.startsWith("REF")) {
        continue;
      }
      shown.push(
        evaluateFieldInstruction(
          item.instruction,
          {
            pageNumber: 1,
            totalPages: 1,
            bookmarkPages: new Map(),
            bookmarkText,
            seqValues: new Map(),
            clock: DEFAULT_FIELD_CLOCK,
          },
          { fallback: item.fallback ?? "" },
        ),
      );
    }
  };
  blocks.forEach(visit);
  return shown;
};

const updated = (document: Document): Document => {
  const ops =
    updateFieldOps({
      document,
      lease: undefined,
      numberedReferences: numberedReferencesByParagraph(toProseDoc(document)),
      clock: DEFAULT_FIELD_CLOCK,
    }) ?? [];
  const contents = new Map(
    ops.map(({ blockId, content }) => [blockId, content]),
  );
  return {
    ...document,
    package: {
      ...document.package,
      document: {
        ...document.package.document,
        content: document.package.document.content.map((block) => {
          const content =
            block.type === "paragraph" && contents.get(block.paraId ?? "");
          return block.type === "paragraph" && content
            ? { ...block, content: [...content] }
            : block;
        }),
      },
    },
  };
};

const savedReference = (document: Document): string => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph" || block.paraId !== paraId(9)) continue;
    for (const item of block.content) {
      if (item.type !== "simpleField") continue;
      return item.content
        .flatMap((child) => (child.type === "run" ? child.content : []))
        .map((child) => (child.type === "text" ? child.text : ""))
        .join("");
    }
  }
  return "no reference";
};

/** The text a plain reference repeats, said without either implementation. */
const expectedText = (input: Case, covered: Piece[][]): string | undefined => {
  const pieces = covered.flat();
  // Without an end, only a start inside a paragraph marks that paragraph.
  if (pieces.some(({ repeats }) => repeats === undefined)) return undefined;
  const texts = covered
    .map((paragraph) => paragraph.map(({ repeats }) => repeats).join(""))
    .filter((value) => value.trim() !== "");
  if (input.bookmark === "Missing" || texts.length !== 1) return undefined;
  return texts[0]?.trim();
};

describe("REF fields", () => {
  test(
    "show on the page what updating them writes",
    () => {
      assertProperty(
        fc.property(caseArb, (input) => {
          const { document, instruction, covered } = buildCase(input);
          const painted = paintedReferences(document);
          const after = updated(document);
          const written = savedReference(after);
          const asksForMore = /\\[nrwptf]/u.test(input.switches);
          if (asksForMore) expect(painted).toEqual([CACHED]);
          else
            expect([instruction, ...painted]).toEqual([instruction, written]);
          // Once written, the page and a second update agree with it.
          expect(paintedReferences(after)).toEqual([written]);
          expect(savedReference(updated(after))).toBe(written);

          if (input.endEdge === "none") return;
          const expected = expectedText(input, covered);
          if (/\\[ft]|Arabic/u.test(input.switches)) {
            expect(written).toBe(CACHED);
          } else if (!asksForMore && !input.switches.includes("\\*")) {
            expect(written).toBe(expected ?? CACHED);
          }
        }),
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
    const { document } = buildCase({
      paragraphs: [
        { pieces: [text("Only "), text("two words"), text(" here")], level: 0 },
      ],
      place: [0, 0],
      cut: [1, 2],
      startEdge: "paragraph",
      endEdge: "paragraph",
      home: "body",
      second: true,
      before: false,
      bookmark: instruction.split(" ")[1] ?? "",
      switches: instruction
        .split(" ")
        .slice(2)
        .map((word) => ` ${word}`)
        .join(""),
    });
    expect(paintedReferences(document)).toEqual([shown]);
    expect(savedReference(updated(document))).toBe(written);
  });
});
