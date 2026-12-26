import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
  Table,
  TableRow,
} from "../types/document";
import {
  type PaintedFields,
  paintFields,
  savedResults,
  updateFields,
} from "./__tests__/paintedFields";

const MARKS = ["MarkA", "MarkB", "MarkC"] as const;

/** Fields the page and an update both compute. */
const INSTRUCTIONS = [
  "PAGE",
  "PAGE",
  ...MARKS.map((mark) => `PAGEREF ${mark}`),
  "PAGEREF marka",
  "SEQ Figure",
  "SEQ FIGURE",
  "SEQ figure \\c",
  "SEQ Figure \\r 0",
  "SEQ Table \\r 4",
] as const;

/** Five lines of 160 px fill a page; the shortest leave room for many rows. */
const LINE_HEIGHTS_TWIPS = [300, 1200, 2400] as const;

type Item =
  | { type: "text" }
  /** The rest of the paragraph stands on its next line. */
  | { type: "line" }
  | { type: "field"; instruction: string }
  | { type: "mark" }
  | { type: "box"; paragraphs: Item[][] };
type ParagraphSpec = { type: "paragraph"; items: Item[]; lineHeight: number };
type RowSpec = { cells: Block[][]; cantSplit: boolean };
type TableSpec = { type: "table"; rows: RowSpec[]; headerRows: number };
type Block = ParagraphSpec | TableSpec;

const plainItem: fc.Arbitrary<Item> = fc.oneof(
  { weight: 1, arbitrary: fc.constant<Item>({ type: "text" }) },
  { weight: 2, arbitrary: fc.constant<Item>({ type: "line" }) },
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("field" as const),
      instruction: fc.constantFrom(...INSTRUCTIONS),
    }),
  },
  { weight: 1, arbitrary: fc.constant<Item>({ type: "mark" }) },
);
const item: fc.Arbitrary<Item> = fc.oneof(
  { weight: 8, arbitrary: plainItem },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("box" as const),
      paragraphs: fc.array(fc.array(plainItem, { maxLength: 3 }), {
        minLength: 1,
        maxLength: 2,
      }),
    }),
  },
);
const paragraphSpec: fc.Arbitrary<ParagraphSpec> = fc.record({
  type: fc.constant("paragraph" as const),
  items: fc.array(item, { maxLength: 6 }),
  lineHeight: fc.constantFrom(...LINE_HEIGHTS_TWIPS),
});
const tableOf = (
  block: fc.Arbitrary<Block>,
  maxRows: number,
): fc.Arbitrary<TableSpec> =>
  fc.record({
    type: fc.constant("table" as const),
    rows: fc.array(
      fc.record({
        cells: fc.array(fc.array(block, { minLength: 1, maxLength: 3 }), {
          minLength: 1,
          maxLength: 2,
        }),
        cantSplit: fc.integer({ min: 0, max: 3 }).map((roll) => roll === 0),
      }),
      { minLength: 1, maxLength: maxRows },
    ),
    headerRows: fc.constantFrom(0, 0, 1, 2),
  });
const nestedTable = tableOf(paragraphSpec, 3);
const outerTable = tableOf(
  fc.oneof(
    { weight: 5, arbitrary: paragraphSpec },
    { weight: 1, arbitrary: nestedTable },
  ),
  6,
);
const caseArb: fc.Arbitrary<Block[]> = fc.array(
  fc.oneof(
    { weight: 1, arbitrary: paragraphSpec },
    { weight: 2, arbitrary: outerTable },
  ),
  { minLength: 1, maxLength: 3 },
);

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const buildDocument = (blocks: readonly Block[]): Document => {
  let nextId = 0;
  let marked = 0;
  const paragraph = (
    items: readonly Item[],
    lineSpacing: number = LINE_HEIGHTS_TWIPS[0],
  ): Paragraph => {
    nextId += 1;
    return {
      type: "paragraph",
      paraId: (0x30_00_00_00 + nextId).toString(16),
      formatting: {
        lineSpacing,
        lineSpacingRule: "exact",
        spaceBefore: 0,
        spaceAfter: 0,
      },
      content: items.flatMap(contentOf),
    };
  };
  const contentOf = (spec: Item): ParagraphContent[] => {
    switch (spec.type) {
      case "text":
        return [run("words ")];
      case "line":
        return [{ type: "run", content: [{ type: "break" }] }];
      case "field":
        return [
          {
            type: "simpleField",
            instruction: spec.instruction,
            fieldType: "UNKNOWN",
            content: [run("0")],
          },
        ];
      case "mark": {
        const name = MARKS[marked];
        if (name === undefined) return [];
        marked += 1;
        return [
          { type: "bookmarkStart", id: marked, name },
          run("marked"),
          { type: "bookmarkEnd", id: marked },
        ];
      }
      case "box":
        return [
          {
            type: "run",
            content: [
              {
                type: "shape",
                shape: {
                  type: "shape",
                  shapeType: "rect",
                  size: { width: 1_828_800, height: 914_400 },
                  wrap: { type: "square" },
                  textBody: {
                    content: spec.paragraphs.map((items) => paragraph(items)),
                  },
                },
              },
            ],
          },
        ];
      default:
        spec satisfies never;
        return panic("unknown item");
    }
  };
  const blockOf = (block: Block): BlockContent => {
    switch (block.type) {
      case "paragraph":
        return paragraph(block.items, block.lineHeight);
      case "table":
        return tableOfSpec(block);
      default:
        block satisfies never;
        return panic("unknown block");
    }
  };
  const tableOfSpec = ({ rows, headerRows }: TableSpec): Table => ({
    type: "table",
    rows: rows.map(({ cells, cantSplit }, index): TableRow => ({
      type: "tableRow",
      formatting: { header: index < headerRows, cantSplit },
      // A cell ends in a paragraph.
      cells: cells.map((content) => ({
        type: "tableCell",
        content: [...content.map(blockOf), paragraph([])],
      })),
    })),
  });
  return { package: { document: { content: blocks.map(blockOf) } } };
};

const updatedResults = (document: Document, painted: PaintedFields): string[] =>
  savedResults(updateFields(document, painted).package.document.content);

describe("fields in tables", () => {
  test(
    "show on the page what updating them writes",
    async () => {
      await assertProperty(
        fc.property(caseArb, (blocks) =>
          withFakeTextMeasure(() => {
            const document = buildDocument(blocks);
            const painted = paintFields(document);
            if (!painted.settled) return;
            expect(updatedResults(document, painted)).toEqual(painted.texts);
          }),
        ),
        { id: "fields.table-paint-update", numRuns: 300 },
      );
    },
    propertyTestTimeout(60_000),
  );

  const field = (instruction: string): Item => ({ type: "field", instruction });
  const mark: Item = { type: "mark" };
  const line: Item = { type: "line" };
  const tall = (...items: Item[]): ParagraphSpec => ({
    type: "paragraph",
    items,
    lineHeight: 2400,
  });
  const row = (...blocks: Block[]): RowSpec => ({
    cells: [blocks],
    cantSplit: false,
  });
  const table = (headerRows: number, ...rows: RowSpec[]): TableSpec => ({
    type: "table",
    rows,
    headerRows,
  });
  const filler = tall(line, line, line);

  test.each<[name: string, blocks: Block[], results: string[]]>([
    [
      "a row on a later page has its own page, and so has a reference to it",
      [
        tall(field("PAGEREF MarkA")),
        table(0, row(filler), row(tall(mark, field("PAGE")))),
      ],
      ["2", "2"],
    ],
    [
      "in a row split over two pages the line decides",
      [
        table(
          0,
          row(tall(field("PAGE"), line, line, line, line, line, field("PAGE"))),
        ),
      ],
      ["1", "2"],
    ],
    [
      "a reference to a paragraph in the second part of a split row",
      [tall(field("PAGEREF MarkA")), table(0, row(filler, tall(mark)))],
      ["2"],
    ],
    [
      "a row of a table in a cell",
      [
        table(
          0,
          row(table(0, row(filler), row(filler), row(tall(field("PAGE"))))),
        ),
      ],
      ["2"],
    ],
    [
      "a box in a cell",
      [
        table(
          0,
          row(filler),
          row(filler),
          row(tall({ type: "box", paragraphs: [[field("PAGE")]] })),
        ),
      ],
      ["2"],
    ],
    [
      "a repeated header row has the page it first stands on",
      [table(1, row(tall(field("PAGE"))), row(filler), row(filler))],
      ["1"],
    ],
    [
      "a sequence is one whatever the case of its name, and starts where told",
      [
        tall(
          field("SEQ Figure"),
          field("SEQ FIGURE"),
          field("SEQ figure \\r 0"),
          field("SEQ Figure"),
        ),
      ],
      ["1", "2", "0", "1"],
    ],
  ])("%s", (_name, blocks, results) => {
    withFakeTextMeasure(() => {
      const document = buildDocument(blocks);
      const painted = paintFields(document);
      expect(painted.texts).toEqual(results);
      expect(updatedResults(document, painted)).toEqual(results);
    });
  });
});
