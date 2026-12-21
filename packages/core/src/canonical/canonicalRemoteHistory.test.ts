/**
 * A history stack crossing a remote edit made of several batches: a step's
 * selection the edit removes takes the fallback, a selection in the document
 * every batch leaves, never one moved again by the batches after.
 */

import { expect, test } from "bun:test";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  type SequencedBatch,
} from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import { rebaseHistorySteps } from "./canonicalRemoteHistory";
import type { CanonicalSelection } from "./canonicalSession";

const story = OP_STORIES.MAIN;
const FIRST = "70000001";
const SECOND = "70000002";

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
