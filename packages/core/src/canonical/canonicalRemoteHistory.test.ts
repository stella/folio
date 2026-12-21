/**
 * A history stack crossing a remote edit made of several batches: a step's
 * selection the edit removes takes the fallback, a selection in the document
 * every batch leaves, never one moved again by the batches after.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";

import {
  applyBatch,
  createClient,
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  type SequencedBatch,
} from "@stll/docx-core/ops";

import { itemAt } from "../../../../test/itemAt";
import type { Document, Paragraph } from "../types/document";
import { rebaseHistorySteps } from "./canonicalRemoteHistory";
import type { CanonicalSelection } from "./canonicalSession";

const story = OP_STORIES.MAIN;
const FIRST = "70000001";
const SECOND = "70000002";
const THIRD = "70000003";

const paragraph = (paraId: string, text: string) => ({
  type: "paragraph" as const,
  paraId,
  content: [
    { type: "run" as const, content: [{ type: "text" as const, text }] },
  ],
});

const document: Document = {
  package: {
    document: { content: [paragraph(FIRST, "ab"), paragraph(SECOND, "cd")] },
  },
};

const remote = (revision: number, op: DocumentOp): SequencedBatch => ({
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

test("a history stack crosses a pending edit's inverse that applyBatch refuses", () => {
  const inner: Paragraph = paragraph(FIRST, "inner");
  const ending: Paragraph = {
    ...inner,
    sectionProperties: { pageWidth: 11_906 },
  };
  // A document may arrive with a section ending in a table cell.
  const arrived = (): Document => ({
    package: {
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
        ],
      },
    },
  });
  const client = createClient(arrived());
  client
    .enqueue({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: "removal",
      actor: "local",
      baseRev: 0,
      ops: [
        {
          type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
          story,
          expected: [ending],
          blocks: [inner],
          sectionBoundaries: "replace",
        },
      ],
    })
    .unwrap();
  const pending = client.document;
  // Typing in the paragraph the removal replaces drops the removal.
  const sequencer = createSequencer(arrived());
  const typed = sequencer.submit({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "typing",
    actor: "foreign",
    baseRev: 0,
    ops: [FIRST, THIRD].map((blockId) => ({
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story, blockId, offset: 0 },
      text: "x",
      runProps: INHERIT_RUN_PROPS,
    })),
  });
  expect(typed.type).toBe("ack");
  const broadcast = itemAt(sequencer.broadcasts, 0);
  const [change, ...others] = client.receiveBroadcast(broadcast).unwrap();
  expect(others).toEqual([]);
  // The client takes the removal back by its recorded inverse, then applies
  // the typing: the inverse restores the section in the cell, which
  // `applyBatch` refuses.
  const [inverse, typing, ...after] = change?.batches ?? [];
  if (inverse === undefined || typing === undefined)
    return panic("The change undoes the removal, then types.");
  expect(after).toEqual([]);
  expect(applyBatch(pending, inverse.ops).isErr()).toBe(true);

  const steps = rebaseHistorySteps({
    document: pending,
    over: [inverse, typing],
    steps: [
      {
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story, blockId: THIRD, offset: 2 },
            text: "q",
            runProps: INHERIT_RUN_PROPS,
          },
        ],
        before: caret(THIRD, 2),
        after: caret(THIRD, 3),
      },
      {
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story, blockId: THIRD, offset: 4 },
            text: "r",
            runProps: INHERIT_RUN_PROPS,
          },
        ],
        before: caret(THIRD, 4),
        after: caret(THIRD, 5),
      },
    ],
    fallback: caret(SECOND, 0),
  });
  expect(steps).toEqual([
    {
      ops: [
        {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at: { story, blockId: THIRD, offset: 3 },
          text: "q",
          runProps: INHERIT_RUN_PROPS,
        },
      ],
      before: caret(THIRD, 3),
      after: caret(THIRD, 4),
    },
    {
      ops: [
        {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at: { story, blockId: THIRD, offset: 5 },
          text: "r",
          runProps: INHERIT_RUN_PROPS,
        },
      ],
      before: caret(THIRD, 5),
      after: caret(THIRD, 6),
    },
  ]);
});
