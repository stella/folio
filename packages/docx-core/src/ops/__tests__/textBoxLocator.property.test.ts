/**
 * Finding the text box holding a paragraph equals searching every box drawn
 * in the story, in listing order, for each version of random runs of edits
 * and back to earlier versions, as undo brings them. Ids may repeat or be
 * missing, and boxes sit in tables, wrappers, notes and other boxes.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  DocumentBody,
  Paragraph,
  ShapeContent,
  TableCellBlock,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import { idKey } from "../ids";
import { paragraphLength } from "../offsets";
import {
  findStoryBody,
  paragraphTextBoxes,
  replaceStoryBody,
  type StoryAddress,
  textBoxStoriesIn,
  type TextBoxStory,
} from "../stories";
import { findTextBoxHolding } from "../textBoxLocator";
import {
  addressedTo,
  locateParagraphThroughTextBoxes,
  locateThroughTextBoxes,
} from "../textBoxRouting";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  type OpStory,
} from "../types";

setDefaultTimeout(propertyTestTimeout(120_000));

const COVERAGE_RUNS = 300;
const NOTE: OpStory = { kind: "footnote", id: 1 };
const STORIES: readonly OpStory[] = [OP_STORIES.MAIN, NOTE];

const hex = (value: number): string =>
  value.toString(16).toUpperCase().padStart(8, "0");

// ---------------------------------------------------------------------------
// The search over every box: each address read by a walk from the document
// ---------------------------------------------------------------------------

const walkedBody = (
  document: Document,
  story: StoryAddress,
): DocumentBody | undefined => {
  if (story === OP_STORIES.MAIN || story.kind !== "textBox")
    return findStoryBody(document, story);
  const host = walkedBody(document, story.host);
  const drawing =
    host &&
    storyParagraphs(host).find(
      ({ paragraph }) =>
        paragraph.paraId !== undefined &&
        idKey(paragraph.paraId) === idKey(story.blockId),
    )?.paragraph;
  const box = drawing && paragraphTextBoxes(drawing).at(story.index);
  return box && { content: box.leaf.shape.textBody.content };
};

const walkedBoxes = (
  document: Document,
  story: StoryAddress,
): TextBoxStory[] => {
  const body = walkedBody(document, story);
  if (body === undefined) return [];
  const out: TextBoxStory[] = [];
  for (const { paragraph } of storyParagraphs(body)) {
    const blockId = paragraph.paraId;
    if (blockId === undefined) continue;
    for (const index of paragraphTextBoxes(paragraph).keys()) {
      const box: TextBoxStory = {
        kind: "textBox",
        host: story,
        blockId,
        index,
      };
      // An address naming an earlier paragraph with fewer boxes reads none.
      if (walkedBody(document, box) !== undefined)
        out.push(box, ...walkedBoxes(document, box));
    }
  }
  return out;
};

const paragraphNamed = (body: DocumentBody | undefined, id: string) =>
  storyParagraphs(body ?? { content: [] }).find(
    ({ paragraph }) =>
      paragraph.paraId !== undefined && idKey(paragraph.paraId) === idKey(id),
  );

const expectLocatorOf = (
  document: Document,
  ids: readonly string[],
  counts: { found: number; repeated: number },
): void => {
  for (const story of STORIES) {
    const body = findStoryBody(document, story);
    if (body === undefined) continue;
    const boxes = walkedBoxes(document, story);
    expect(textBoxStoriesIn(document, story)).toEqual(boxes);
    for (const box of boxes)
      expect(findStoryBody(document, box)?.content).toBe(
        walkedBody(document, box)?.content,
      );
    for (const id of ids) {
      const holding = boxes.filter(
        (box) => paragraphNamed(walkedBody(document, box), id) !== undefined,
      );
      const first = holding.at(0);
      const find = (order: "first" | "last") =>
        findTextBoxHolding({ story, body, blockId: id, order });
      expect(find("first")?.story).toEqual(first);
      expect(find("last")?.story).toEqual(holding.at(-1));
      const own = paragraphNamed(body, id);
      const target = own === undefined ? first : story;
      const expected =
        target && paragraphNamed(walkedBody(document, target), id);
      const located = locateThroughTextBoxes(document, story, id);
      expect(located?.story).toEqual(target);
      expect(located?.location).toEqual(expected);
      expect(located?.location.paragraph).toBe(expected?.paragraph);
      expect(
        locateParagraphThroughTextBoxes(document, story, id)?.paragraph,
      ).toBe(expected?.paragraph);
      if (holding.length > 0) counts.found += 1;
      if (holding.length > 1) counts.repeated += 1;
    }
  }
};

// ---------------------------------------------------------------------------
// Documents
// ---------------------------------------------------------------------------

/** A block tree with places for ids, given to its paragraphs in order. */
type Shape =
  | { type: "paragraph"; boxes: Shape[][] }
  | { type: "table"; cells: Shape[][] }
  | { type: "wrapper"; blocks: Shape[] };

const shapeArbitrary = (depth: number): fc.Arbitrary<Shape> => {
  const plain: fc.Arbitrary<Shape> = fc.constant({
    type: "paragraph",
    boxes: [],
  });
  if (depth === 0) return plain;
  const inner = fc.array(shapeArbitrary(depth - 1), {
    minLength: 1,
    maxLength: 3,
  });
  return fc.oneof(
    { weight: 2, arbitrary: plain },
    {
      weight: 5,
      arbitrary: fc.record({
        type: fc.constant("paragraph" as const),
        boxes: fc.array(inner, { minLength: 1, maxLength: 2 }),
      }),
    },
    {
      weight: 1,
      arbitrary: fc.record({
        type: fc.constant("table" as const),
        cells: fc.array(inner, { minLength: 1, maxLength: 2 }),
      }),
    },
    {
      weight: 1,
      arbitrary: fc.record({
        type: fc.constant("wrapper" as const),
        blocks: inner,
      }),
    },
  );
};

const textBox = (content: TableCellBlock[]): ShapeContent => ({
  type: "shape",
  shape: {
    type: "shape",
    shapeType: "textBox",
    size: { width: 1, height: 1 },
    textBody: { content },
  },
});

const built = (
  shape: Shape,
  nextId: () => string | undefined,
): TableCellBlock => {
  switch (shape.type) {
    case "paragraph": {
      const paraId = nextId();
      return {
        type: "paragraph",
        ...(paraId === undefined ? {} : { paraId }),
        content: [
          {
            type: "run",
            content: [
              { type: "text", text: "Text" },
              ...shape.boxes.map((blocks) =>
                textBox(blocks.map((block) => built(block, nextId))),
              ),
            ],
          },
        ],
      };
    }
    case "table":
      return {
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: shape.cells.map((blocks) => ({
              type: "tableCell",
              content: blocks.map((block) => built(block, nextId)),
            })),
          },
        ],
      };
    case "wrapper":
      return {
        type: "blockCustomXml",
        openingXml: "<w:customXml>",
        closingXml: "</w:customXml>",
        content: shape.blocks.map((block) => built(block, nextId)),
      };
    default: {
      const unreachable: never = shape;
      return unreachable;
    }
  }
};

const documentOf = (main: BlockContent[], note: Paragraph[]): Document => ({
  package: {
    document: { content: main },
    footnotes: [{ type: "footnote", id: 1, content: note }],
  },
});

const isParagraph = (block: BlockContent): block is Paragraph =>
  block.type === "paragraph";

/** Few ids for many paragraphs, some in small letters, some missing. */
const POOL = 24;
const pooledId = (draw: number): string | undefined => {
  if (draw % 11 === 0) return undefined;
  const id = hex(0xab00 + (draw % POOL));
  return draw % 5 === 0 ? id.toLowerCase() : id;
};
const POOLED = Array.from({ length: POOL + 1 }, (_, at) => hex(0xab00 + at));

const rootsArbitrary = fc.array(shapeArbitrary(3), {
  minLength: 1,
  maxLength: 5,
});
const drawsArbitrary = fc.array(fc.nat(), { minLength: 1, maxLength: 60 });

const editArbitrary = fc.record({
  kind: fc.constantFrom("insert", "replace", "remove", "rotate", "back"),
  story: fc.nat(),
  at: fc.nat(),
  shape: shapeArbitrary(2),
  draws: drawsArbitrary,
});

const idsFrom = (draws: readonly number[]): (() => string | undefined) => {
  let at = 0;
  return () => {
    const draw = draws[at % draws.length] ?? 0;
    at += 1;
    // Past the drawn values, move on so a long tree still mixes ids.
    return pooledId(draw + Math.floor(at / draws.length));
  };
};

/** Every block list an edit may change: a story's own, or a box's at any depth. */
const editedStories = (document: Document): StoryAddress[] => {
  const out: StoryAddress[] = [];
  for (const story of STORIES) out.push(story, ...walkedBoxes(document, story));
  return out;
};

/** The boxed paragraphs text goes into, or every paragraph drawing a box to remove. */
const paragraphsFor = (
  document: Document,
  kind: "insert" | "removeBox",
): Paragraph[] => {
  const stories: StoryAddress[] = walkedBoxes(document, OP_STORIES.MAIN);
  if (kind === "removeBox") stories.unshift(OP_STORIES.MAIN);
  return stories
    .flatMap((story) =>
      storyParagraphs(walkedBody(document, story) ?? { content: [] }),
    )
    .map(({ paragraph }) => paragraph)
    .filter(
      (paragraph) =>
        kind === "insert" || paragraphTextBoxes(paragraph).length > 0,
    );
};

/** The box a search finds for the paragraph a text operation names. */
const searchedBox = (
  document: Document,
  op: DocumentOp,
): TextBoxStory | undefined => {
  let named: string | undefined;
  if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT) named = op.at.blockId;
  else if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE) named = op.from.blockId;
  if (named === undefined) return undefined;
  const id = named;
  return walkedBoxes(document, OP_STORIES.MAIN).findLast(
    (box) => paragraphNamed(walkedBody(document, box), id) !== undefined,
  );
};

describe("finding the text box holding a paragraph", () => {
  test("equals searching every box over a run of versions", async () => {
    const law = (counts: { found: number; repeated: number }) =>
      fc.property(
        rootsArbitrary,
        drawsArbitrary,
        fc.array(editArbitrary, { maxLength: 6 }),
        (roots, draws, edits) => {
          const nextId = idsFrom(draws);
          const blocks = roots.map((shape) => built(shape, nextId));
          let document = documentOf(
            blocks,
            roots.map((shape) => built(shape, nextId)).filter(isParagraph),
          );
          const versions = [document];
          expectLocatorOf(document, POOLED, counts);
          for (const edit of edits) {
            if (edit.kind === "back") {
              document = versions[edit.at % versions.length] ?? document;
              expectLocatorOf(document, POOLED, counts);
              continue;
            }
            const targets = editedStories(document);
            const story =
              targets[edit.story % targets.length] ?? OP_STORIES.MAIN;
            const body = walkedBody(document, story);
            if (body === undefined) throw new Error("A listed box is read.");
            const content: BlockContent[] = [...body.content];
            const at = edit.at % (content.length + 1);
            const block = built(edit.shape, idsFrom(edit.draws));
            if (edit.kind === "insert") content.splice(at, 0, block);
            else if (edit.kind === "replace") content.splice(at, 1, block);
            else if (edit.kind === "remove") content.splice(at, 1);
            else content.push(...content.splice(0, 1));
            document = replaceStoryBody({
              document,
              story,
              body: { content },
            });
            versions.push(document);
            expectLocatorOf(document, POOLED, counts);
          }
        },
      );
    await assertProperty(law({ found: 0, repeated: 0 }), {
      id: "the box holding a paragraph equals a search of every box",
      numRuns: COVERAGE_RUNS,
    });
    const counts = { found: 0, repeated: 0 };
    await checkCoverageSample(law(counts), COVERAGE_RUNS);
    expect(counts.found).toBeGreaterThan(1000);
    expect(counts.repeated).toBeGreaterThan(200);
  });

  test("a batch edits the boxes a search of every box finds, as boxes come and go", async () => {
    const law = (counts: { boxed: number; gone: number }) =>
      fc.property(
        rootsArbitrary,
        fc.array(
          fc.record({
            kind: fc.constantFrom("insert", "insert", "removeBox", "undo"),
            at: fc.nat(),
          }),
          { minLength: 1, maxLength: 8 },
        ),
        (roots, steps) => {
          let last = 0;
          const nextId = () => hex((last += 1));
          const original = documentOf(
            roots.map((shape) => built(shape, nextId)),
            [],
          );
          const ops: DocumentOp[] = [];
          let expected = original;
          let undo: readonly DocumentOp[] = [];
          for (const { kind, at } of steps) {
            let next: readonly DocumentOp[];
            if (kind === "undo") next = undo;
            else {
              const held = paragraphsFor(expected, kind);
              const target = held[at % Math.max(1, held.length)];
              if (target?.paraId === undefined) continue;
              const point = (offset: number) => ({
                story: OP_STORIES.MAIN,
                blockId: target.paraId ?? "",
                offset,
              });
              next = [
                kind === "insert"
                  ? {
                      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                      at: point(0),
                      text: "x",
                      runProps: INHERIT_RUN_PROPS,
                    }
                  : {
                      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                      from: point(0),
                      to: point(paragraphLength(target)),
                    },
              ];
            }
            // The expected document takes each operation in the searched box.
            let current = expected;
            const inverses: DocumentOp[][] = [];
            for (const op of next) {
              const box = searchedBox(current, op);
              const applied = applyDocumentOp(
                current,
                box === undefined ? op : addressedTo(op, OP_STORIES.MAIN, box),
              );
              if (applied.isErr()) throw applied.error;
              if (box !== undefined) counts.boxed += 1;
              current = applied.value.document;
              const undone = applyDocumentOp(expected, op);
              if (undone.isOk()) inverses.unshift([...undone.value.inverse]);
            }
            if (kind === "removeBox") counts.gone += 1;
            expected = current;
            ops.push(...next);
            undo = kind === "undo" ? [] : inverses.flat();
          }
          const applied = applyDocumentOps(original, ops);
          if (applied.isErr()) throw applied.error;
          expect(applied.value.document).toEqual(expected);
          const undone = applyDocumentOps(
            applied.value.document,
            applied.value.inverse,
          );
          if (undone.isErr()) throw undone.error;
          expect(undone.value.document).toEqual(original);
        },
      );
    await assertProperty(law({ boxed: 0, gone: 0 }), {
      id: "a batch in text boxes edits the boxes a search finds",
      numRuns: COVERAGE_RUNS,
    });
    const counts = { boxed: 0, gone: 0 };
    await checkCoverageSample(law(counts), COVERAGE_RUNS);
    expect(counts.boxed).toBeGreaterThan(300);
    expect(counts.gone).toBeGreaterThan(50);
  });
});
