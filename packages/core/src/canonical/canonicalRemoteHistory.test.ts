/**
 * A history stack crossing a remote edit made of several batches: a step's
 * selection the edit removes takes the fallback, a selection in the document
 * every batch leaves, never one moved again by the batches after.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import {
  applyBatch,
  CLIENT_BATCH_KINDS,
  type ClientChangeBatch,
  createClient,
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  paragraphLogicalText,
  SPLIT_HALVES,
} from "@stll/docx-core/ops";

import { itemAt } from "../../../../test/itemAt";
import type { Document, Paragraph } from "../types/document";
import { type HistoryStep, rebaseHistorySteps } from "./canonicalRemoteHistory";
import type { CanonicalSelection } from "./canonicalSession";

const story = OP_STORIES.MAIN;
const FIRST = "70000001";
const SECOND = "70000002";
const THIRD = "70000003";
const FOURTH = "70000004";
const FIFTH = "70000005";
const SIXTH = "70000006";

const paragraph = (paraId: string, text: string) => ({
  type: "paragraph" as const,
  paraId,
  content: [
    { type: "run" as const, content: [{ type: "text" as const, text }] },
  ],
});

const document: Document = {
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: { content: [paragraph(FIRST, "ab"), paragraph(SECOND, "cd")] },
  },
};

const remote = (revision: number, op: DocumentOp): ClientChangeBatch => ({
  kind: CLIENT_BATCH_KINDS.EDIT,
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId: "remote",
  actor: "remote",
  revision,
  baseRev: revision - 1,
  ops: [op],
});

const caret = (blockId: string, offset: number): CanonicalSelection => ({
  type: "text",
  anchor: { story, blockId, offset },
  head: { story, blockId, offset },
});

test("a selection a remote edit's first batch removes takes the fallback as given", () => {
  const fallback = caret(SECOND, 2);
  const [step, ...rest] = rebaseHistorySteps({
    document,
    over: [
      remote(1, {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story,
        blockIds: [FIRST],
      }),
      remote(1, {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: { story, blockId: SECOND, offset: 0 },
        text: "zz",
        runProps: INHERIT_RUN_PROPS,
      }),
    ],
    steps: [
      {
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story, blockId: SECOND, offset: 1 },
            text: "q",
            runProps: INHERIT_RUN_PROPS,
          },
        ],
        before: caret(FIRST, 1),
        after: caret(SECOND, 2),
      },
    ],
    fallback,
  });
  expect(rest).toEqual([]);
  expect(step?.before).toEqual(fallback);
  expect(step?.after).toEqual(caret(SECOND, 4));
});

const inner: Paragraph = paragraph(FIRST, "inner");
const ending: Paragraph = {
  ...inner,
  sectionProperties: { pageWidth: 11_906 },
};

/** A document may arrive with a section ending in a table cell. */
const arrived = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "table",
          columnWidths: [2400],
          rows: [
            {
              type: "tableRow",
              cells: [
                {
                  type: "tableCell",
                  content: [structuredClone(ending), paragraph(SECOND, "b")],
                },
              ],
            },
          ],
        },
        paragraph(THIRD, "after"),
        paragraph(FOURTH, "tail"),
        paragraph(FIFTH, "end"),
      ],
    },
  },
});

/** Takes the section out of the cell; its inverse restores it. */
const removal: DocumentOp = {
  type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
  story,
  expected: [ending],
  blocks: [inner],
  sectionBoundaries: "replace",
};

const split = (blockId: string, newBlockId: string): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
  at: { story, blockId, offset: 2 },
  newBlockId,
});

const typing = (blockId: string, offset: number, text: string): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: { story, blockId, offset },
  text,
  runProps: INHERIT_RUN_PROPS,
});

test("a history stack crosses a rejected edit's inverse that applyBatch refuses before a later batch", () => {
  const client = createClient(arrived());
  const enqueue = (opId: string, op: DocumentOp) =>
    client
      .enqueue({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId,
        actor: "local",
        baseRev: 0,
        ops: [op],
      })
      .unwrap();
  enqueue("removal", removal);
  enqueue("deletion", {
    type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
    story,
    blockIds: [SECOND],
  });
  const pending = client.document;
  const submitted = client.nextSubmission();
  if (submitted === undefined) return panic("The removal is submitted.");
  const answer = createSequencer(arrived()).submit({
    ...submitted,
    baseRev: 5,
  });
  if (answer.type !== "reject")
    return panic("A batch from no revision is rejected.");
  // The deletion does not carry past the removal's inverse: the client takes
  // it back, takes the removal back, then deletes again. The removal's
  // inverse restores the section in the cell, which `applyBatch` refuses.
  const [change, ...others] = client.receiveReject(answer);
  expect(others).toEqual([]);
  expect(change?.type).toBe("rebased");
  const batches = change?.batches ?? [];
  const [undoDeletion, undoRemoval, deletion, ...after] = batches;
  if (
    undoDeletion === undefined ||
    undoRemoval === undefined ||
    deletion === undefined
  )
    return panic("The change takes both edits back and deletes again.");
  expect(after).toEqual([]);
  const restored = applyBatch(pending, undoDeletion.ops).unwrap();
  expect(applyBatch(restored.document, undoRemoval.ops).isErr()).toBe(true);

  const steps = [
    {
      ops: [typing(FOURTH, 2, "q")],
      before: caret(FOURTH, 2),
      after: caret(FOURTH, 3),
    },
    {
      ops: [typing(FOURTH, 1, "r")],
      before: caret(FOURTH, 1),
      after: caret(FOURTH, 2),
    },
  ];
  expect(
    rebaseHistorySteps({
      document: pending,
      over: batches,
      steps,
      fallback: caret(THIRD, 0),
    }),
  ).toEqual(steps);
});

test("an undo step restoring a section in a cell crosses remote batches that read effects", () => {
  // The member split a paragraph, then took the section out of the cell:
  // the undo stack holds the recorded inverses, top first.
  const splitApplied = applyBatch(arrived(), [split(THIRD, SIXTH)]).unwrap();
  const removed = applyBatch(splitApplied.document, [removal]).unwrap();
  expect(applyBatch(removed.document, removed.inverse).isErr()).toBe(true);
  const sequencer = createSequencer(removed.document);
  expect(
    sequencer.submit({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: "typing",
      actor: "foreign",
      baseRev: 0,
      ops: [typing(FOURTH, 0, "x")],
    }).type,
  ).toBe("ack");
  expect(
    sequencer.submit({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: "deletion",
      actor: "foreign",
      baseRev: 1,
      ops: [
        { type: DOCUMENT_OP_TYPES.DELETE_BLOCKS, story, blockIds: [FIFTH] },
      ],
    }).type,
  ).toBe("ack");
  const steps = [
    {
      ops: removed.inverse,
      before: caret(FIRST, 5),
      after: caret(FIRST, 5),
    },
    {
      ops: splitApplied.inverse,
      before: caret(THIRD, 0),
      after: caret(THIRD, 2),
    },
  ];
  const fallback = caret(SECOND, 0);
  // Typing reads no effects: the step beneath, a join, settles the restoring
  // step first.
  const overTyping = rebaseHistorySteps({
    document: removed.document,
    over: [
      { ...itemAt(sequencer.broadcasts, 0), kind: CLIENT_BATCH_KINDS.EDIT },
    ],
    steps,
    fallback,
  });
  expect(overTyping).toEqual(steps);
  // A block deletion reads effects: each step applies where it stands.
  const typed = applyBatch(
    removed.document,
    itemAt(sequencer.broadcasts, 0).ops,
  ).unwrap();
  expect(
    rebaseHistorySteps({
      document: typed.document,
      over: [
        { ...itemAt(sequencer.broadcasts, 1), kind: CLIENT_BATCH_KINDS.EDIT },
      ],
      steps: overTyping,
      fallback,
    }),
  ).toEqual(steps);
});

test("a history stack crosses a rejected edit's inverse that reads effects", () => {
  const client = createClient(arrived());
  client
    .enqueue({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: "edit",
      actor: "local",
      baseRev: 0,
      ops: [split(THIRD, SIXTH), removal],
    })
    .unwrap();
  const pending = client.document;
  const submitted = client.nextSubmission();
  if (submitted === undefined) return panic("The edit is submitted.");
  const answer = createSequencer(arrived()).submit({
    ...submitted,
    baseRev: 5,
  });
  if (answer.type !== "reject")
    return panic("A batch from no revision is rejected.");
  // The client takes the edit back by its recorded inverse, a join after the
  // section's restoration, which `applyBatch` refuses.
  const [change, ...others] = client.receiveReject(answer);
  expect(others).toEqual([]);
  expect(change?.type).toBe("rebased");
  const [inverse, ...after] = change?.batches ?? [];
  if (inverse === undefined) return panic("The change takes the edit back.");
  expect(after).toEqual([]);
  expect(inverse.ops.map(({ type }) => type)).toEqual([
    DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
    DOCUMENT_OP_TYPES.JOIN_BLOCKS,
  ]);
  expect(applyBatch(pending, inverse.ops).isErr()).toBe(true);

  const steps = [
    {
      ops: [typing(FOURTH, 2, "q")],
      before: caret(FOURTH, 2),
      after: caret(FOURTH, 3),
    },
    {
      ops: [typing(FOURTH, 1, "r")],
      before: caret(FOURTH, 1),
      after: caret(FOURTH, 2),
    },
  ];
  expect(
    rebaseHistorySteps({
      document: pending,
      over: [inverse],
      steps,
      fallback: caret(SECOND, 0),
    }),
  ).toEqual(steps);
});

test.each([
  ["", FIRST],
  ["ab", THIRD],
])(
  "an undo step putting text back before %p crosses a split there",
  (text, kept) => {
    const at = { story, blockId: FIRST, offset: 0, zeroWidthBefore: 0 };
    const start: Document = {
      package: {
        readerCaptures: NO_READER_CAPTURES,
        document: {
          content: [
            text === ""
              ? { type: "paragraph", paraId: FIRST, content: [] }
              : paragraph(FIRST, text),
          ],
        },
      },
    };
    const step = {
      ops: [
        {
          type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
          at,
          slice: {
            content: [{ type: "run", content: [{ type: "text", text: "X" }] }],
            openStart: 0,
            openEnd: 0,
          },
        },
      ],
      before: caret(FIRST, 0),
      after: caret(FIRST, 1),
    } satisfies HistoryStep;
    const [rebased] = rebaseHistorySteps({
      document: start,
      over: [
        remote(1, {
          type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
          at,
          newBlockId: THIRD,
          newHalf: "second",
        }),
      ],
      steps: [step],
      fallback: caret(FIRST, 0),
    });
    expect(rebased?.ops).toMatchObject([{ at: { blockId: kept, offset: 0 } }]);
  },
);

/** What each step leaves once a remote batch, then the steps, applied in turn. */
const stepped = (
  start: Document,
  over: ClientChangeBatch,
  steps: readonly HistoryStep[],
): string[] => {
  const { document: sequenced, effects } = applyBatch(start, over.ops).unwrap();
  const rebased = rebaseHistorySteps({
    document: start,
    over: [{ ...over, effects }],
    steps,
    fallback: caret(FIRST, 0),
  });
  expect(rebased).toHaveLength(steps.length);
  let reached = sequenced;
  return rebased.map(({ ops }) => {
    reached = applyBatch(reached, ops).unwrap().document;
    return reached.package.document.content
      .map((block) =>
        block.type === "paragraph"
          ? `${block.paraId}:${paragraphLogicalText(block)}`
          : panic("The body holds paragraphs."),
      )
      .join(" ");
  });
};

const inserted = (text: string): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at: { story, blockId: FIRST, offset: 0, zeroWidthBefore: 0 },
  slice: {
    content: [{ type: "run", content: [{ type: "text", text }] }],
    openStart: 0,
    openEnd: 0,
  },
});

const step = (...ops: DocumentOp[]): HistoryStep => ({
  ops,
  before: caret(FIRST, 0),
  after: caret(FIRST, 0),
});

const oneParagraph = (text: string): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [text === "" ? empty(FIRST) : paragraph(FIRST, text)],
    },
  },
});

const empty = (paraId: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [],
});

test("a step replacing a paragraph's text keeps it there over a split inside the old text", () => {
  expect(
    stepped(
      oneParagraph("ab"),
      remote(1, {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story, blockId: FIRST, offset: 1, zeroWidthBefore: 0 },
        newBlockId: SECOND,
        newHalf: SPLIT_HALVES.SECOND,
      }),
      [
        step(
          {
            type: DOCUMENT_OP_TYPES.DELETE_RANGE,
            from: { story, blockId: FIRST, offset: 0, zeroWidthBefore: 0 },
            to: { story, blockId: FIRST, offset: 2, zeroWidthBefore: 0 },
          },
          inserted("X"),
        ),
      ],
    ),
  ).toEqual([`${FIRST}:X ${SECOND}:`]);
});

test("a step beneath one splitting an empty paragraph meets remote text where it stands", () => {
  expect(
    stepped(oneParagraph(""), remote(1, inserted("Y")), [
      step({
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story, blockId: FIRST, offset: 0, zeroWidthBefore: 0 },
        newBlockId: SECOND,
        newHalf: SPLIT_HALVES.SECOND,
      }),
      step(inserted("X")),
    ]),
  ).toEqual([`${FIRST}:Y ${SECOND}:`, `${FIRST}:YX ${SECOND}:`]);
});
