import { panic } from "better-result";
import {
  afterAll,
  beforeAll,
  describe,
  expect,
  setSystemTime,
  spyOn,
  test,
} from "bun:test";
import fc from "fast-check";

import { applyDocumentOps } from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { updateFieldOps } from "../canonical/updateFields";
import { environmentFieldClock } from "../fields/fieldClock";
import * as fieldResolution from "../fields/resolveFieldValues";
import { collectFieldRuns } from "../layout-engine/fieldRuns";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import type { FieldRun, Layout } from "../layout-engine/types";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { numberedReferencesByParagraph } from "../prosemirror/numberedRefFields";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../types/document";
import { createFreshRenderRig } from "./__tests__/freshRenderHarness";

const CACHED = "cached";
const MARK = "Mark";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** Fields the page and an update both compute, in the body and in text boxes. */
const INSTRUCTIONS = [
  "SEQ Figure",
  "SEQ Figure",
  "SEQ Table \\* ROMAN",
  "SEQ Figure \\r 5",
  "SEQ Figure \\c",
  "PAGE",
  "NUMPAGES",
  "SECTIONPAGES",
  `PAGEREF ${MARK}`,
  `REF ${MARK}`,
  "REF Missing",
  'DATE \\@ "yyyy"',
] as const;

type Item =
  | { type: "text" }
  | { type: "field"; instruction: string; locked: boolean }
  | { type: "mark" }
  | { type: "box"; paragraphs: Item[][]; inTable: boolean };
type Block = { items: Item[]; newPage: boolean; inTable: boolean };

const plainItem = fc.oneof(
  { weight: 1, arbitrary: fc.constant<Item>({ type: "text" }) },
  {
    weight: 4,
    // The page counts a locked SEQ and an update does not, in the text as well.
    arbitrary: fc
      .record({
        type: fc.constant("field" as const),
        instruction: fc.constantFrom(...INSTRUCTIONS),
        locked: fc.integer({ min: 0, max: 9 }).map((roll) => roll === 0),
      })
      .filter(
        ({ instruction, locked }) => !(locked && instruction.startsWith("SEQ")),
      ),
  },
  { weight: 1, arbitrary: fc.constant<Item>({ type: "mark" }) },
);
const boxOf = (
  item: fc.Arbitrary<Item>,
  inTable: fc.Arbitrary<boolean>,
): fc.Arbitrary<Item> =>
  fc.record({
    type: fc.constant("box" as const),
    paragraphs: fc.array(fc.array(item, { maxLength: 3 }), {
      minLength: 1,
      maxLength: 2,
    }),
    inTable,
  });
const plainBox = boxOf(plainItem, fc.boolean());
/** In the editor a box holds another box only in a table cell. */
const outerBox = boxOf(
  fc.oneof(
    { weight: 2, arbitrary: plainItem },
    { weight: 1, arbitrary: plainBox },
  ),
  fc.constant(true),
);
const itemArb = fc.oneof(
  { weight: 3, arbitrary: plainItem },
  { weight: 2, arbitrary: plainBox },
  { weight: 1, arbitrary: outerBox },
);
const caseArb: fc.Arbitrary<Block[]> = fc.array(
  fc.record({
    items: fc.array(itemArb, { maxLength: 4 }),
    newPage: fc.boolean(),
    inTable: fc.integer({ min: 0, max: 3 }).map((roll) => roll === 0),
  }),
  { minLength: 1, maxLength: 4 },
);

const inTable = (content: BlockContent[]): BlockContent => ({
  type: "table",
  rows: [{ type: "tableRow", cells: [{ type: "tableCell", content }] }],
});

const buildDocument = (blocks: Block[]): Document => {
  let nextId = 0;
  let marked = false;
  const paragraph = (items: Item[]): Paragraph => {
    nextId += 1;
    return {
      type: "paragraph",
      paraId: (0x30_00_00_00 + nextId).toString(16),
      content: items.flatMap(contentOf),
    };
  };
  const contentOf = (item: Item): ParagraphContent[] => {
    switch (item.type) {
      case "text":
        return [run("words ")];
      case "field":
        return [
          {
            type: "simpleField",
            instruction: item.instruction,
            fieldType: "UNKNOWN",
            content: [run(CACHED)],
            ...(item.locked ? { fldLock: true } : {}),
          },
        ];
      case "mark":
        if (marked) return [];
        marked = true;
        return [
          { type: "bookmarkStart", id: 1, name: MARK },
          run("marked"),
          { type: "bookmarkEnd", id: 1 },
        ];
      case "box": {
        const content = item.paragraphs.map(paragraph);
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
                    content: item.inTable
                      ? [inTable(content), paragraph([])]
                      : content,
                  },
                },
              },
            ],
          },
        ];
      }
      default:
        item satisfies never;
        return panic("unknown item");
    }
  };
  const content = blocks.flatMap((block): BlockContent[] => {
    const own = paragraph(block.items);
    if (block.inTable) return [inTable([own])];
    return [
      block.newPage ? { ...own, formatting: { pageBreakBefore: true } } : own,
    ];
  });
  return { package: { document: { content } } };
};

type Painted = {
  /** What the page shows for each field, a box after what draws it. */
  texts: string[];
  layout: Layout;
  positions: ReadonlyMap<string, number>;
};

const paint = (document: Document): Painted => {
  const resolved = spyOn(fieldResolution, "resolveFieldValues");
  try {
    const doc = toProseDoc(document);
    const rig = createFreshRenderRig({
      initialDoc: doc,
      leadingFrame: true,
      ext: null,
    });
    const artifacts = rig.committedArtifacts();
    if (!artifacts?.layout) return panic("no layout was committed");
    const result = resolved.mock.results.at(-1);
    const values = result?.type === "return" ? result.value.values : new Map();
    const fields: FieldRun[] = [];
    for (const block of artifacts.blocks) collectFieldRuns(block, fields);
    const positions = new Map<string, number>();
    doc.descendants((node, position) => {
      const id: unknown = node.attrs["paraId"];
      if (typeof id === "string") positions.set(id, position);
    });
    return {
      texts: fields.map(({ pmStart, fallback }) => {
        const value = values.get(pmStart ?? -1);
        return value?.type === "fixed" ? value.text : (fallback ?? "");
      }),
      layout: artifacts.layout,
      positions,
    };
  } finally {
    resolved.mockRestore();
  }
};

const update = (document: Document, { layout, positions }: Painted) => {
  const ops = updateFieldOps({
    document,
    lease: undefined,
    layout,
    getParagraphPmStart: (paraId) => positions.get(paraId),
    numberedReferences: numberedReferencesByParagraph(toProseDoc(document)),
    clock: environmentFieldClock(),
  });
  const applied = applyDocumentOps(document, ops ?? panic("no revision ids"));
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

/** The saved result of each field, a box after what draws it. */
const savedResults = (blocks: readonly BlockContent[]): string[] =>
  blocks.flatMap((block): string[] => {
    if (block.type === "table") {
      return block.rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) => savedResults(content)),
      );
    }
    if (block.type !== "paragraph") return [];
    const own = block.content.flatMap((item) =>
      item.type === "simpleField"
        ? [
            item.content
              .flatMap((child) => (child.type === "run" ? child.content : []))
              .map((child) => (child.type === "text" ? child.text : ""))
              .join(""),
          ]
        : [],
    );
    const boxed = block.content.flatMap((item) =>
      item.type === "run"
        ? item.content.flatMap((child) =>
            child.type === "shape" && child.shape.textBody
              ? savedResults(child.shape.textBody.content)
              : [],
          )
        : [],
    );
    return [...own, ...boxed];
  });

describe("fields in text boxes", () => {
  // The page and the update read the same day.
  beforeAll(() => {
    setSystemTime(new Date("2024-03-05T12:00:00Z"));
  });
  afterAll(() => {
    setSystemTime();
  });

  test(
    "show on the page what updating them writes",
    () => {
      assertProperty(
        fc.property(caseArb, (blocks) =>
          withFakeTextMeasure(() => {
            const document = buildDocument(blocks);
            const painted = paint(document);
            const updated = update(document, painted);
            const results = savedResults(updated.package.document.content);
            expect(results).toEqual(painted.texts);
            // Updating again changes nothing.
            expect(update(updated, paint(updated))).toEqual(updated);
          }),
        ),
        { id: "fields.text-box-paint-update", numRuns: 300 },
      );
    },
    propertyTestTimeout(60_000),
  );

  const field = (instruction: string): Item => ({
    type: "field",
    instruction,
    locked: false,
  });
  const box = (...items: Item[]): Item => ({
    type: "box",
    paragraphs: [items],
    inTable: false,
  });
  const block = (...items: Item[]): Block => ({
    items,
    newPage: false,
    inTable: false,
  });

  test.each<[name: string, blocks: Block[], results: string[]]>([
    [
      "a caption in a box counts with those in the text",
      [
        block(field("SEQ Figure")),
        block({ type: "text" }, box(field("SEQ Figure"))),
        block(field("SEQ Figure")),
      ],
      ["1", "2", "3"],
    ],
    [
      "a box counts after the paragraph that draws it",
      [block(box(field("SEQ Figure")), field("SEQ Figure"))],
      ["1", "2"],
    ],
    [
      "a reference in a box to the text, and one in the text to a box",
      [
        block({ type: "text" }, box({ type: "mark" }, field(`REF ${MARK}`))),
        block(field(`REF ${MARK}`)),
      ],
      ["marked", "marked"],
    ],
    [
      "above and below are left alone where a box takes part",
      [
        block({ type: "mark" }),
        block({ type: "text" }, box(field(`REF ${MARK} \\p`))),
      ],
      [CACHED],
    ],
  ])("%s", (_name, blocks, results) => {
    withFakeTextMeasure(() => {
      const document = buildDocument(blocks);
      const painted = paint(document);
      const updated = update(document, painted);
      expect(savedResults(updated.package.document.content)).toEqual(results);
      expect(painted.texts).toEqual(results);
    });
  });

  const contentWith = (...items: Item[]): Run[] => {
    const [paragraph] = buildDocument([block(...items)]).package.document
      .content;
    if (paragraph?.type !== "paragraph") return panic("no paragraph");
    return paragraph.content.flatMap((item) =>
      item.type === "run" ? [item] : [],
    );
  };
  const boxWithMark = contentWith(box({ type: "mark" }, field("SEQ Figure")));

  test.each<[name: string, content: ParagraphContent[]]>([
    [
      "removed",
      [
        {
          type: "deletion",
          info: { id: 1, author: "Reviewer", date: "2024-01-01T00:00:00Z" },
          content: boxWithMark,
        },
      ],
    ],
    [
      "in the result of a field",
      [
        {
          type: "simpleField",
          instruction: "QUOTE text",
          fieldType: "UNKNOWN",
          content: boxWithMark,
        },
      ],
    ],
  ])("a box that is %s keeps its fields as they are", (_name, content) => {
    withFakeTextMeasure(() => {
      const document: Document = {
        package: {
          document: {
            content: [
              { type: "paragraph", paraId: "40000001", content },
              {
                type: "paragraph",
                paraId: "40000002",
                content: [
                  {
                    type: "simpleField",
                    instruction: "SEQ Figure",
                    fieldType: "SEQ",
                    content: [run(CACHED)],
                  },
                ],
              },
            ],
          },
        },
      };
      const updated = update(document, paint(document));
      const [kept, counted] = updated.package.document.content;
      expect(kept).toEqual(document.package.document.content[0]);
      expect(savedResults(counted ? [counted] : [])).toEqual(["1"]);
    });
  });
});
