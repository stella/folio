/**
 * A rejection sequences nothing: when it replaces the client's change, the
 * replacement holds no batch standing for it, only the pending inverses and
 * the survivors.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";

import { type Document, NO_READER_CAPTURES } from "../../../model/document";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { createClient } from "../client";
import type { DocumentBatch } from "../envelope";
import { foldBatches } from "../foldBatches";
import { createSequencer } from "../sequencer";

const story = OP_STORIES.MAIN;
const BLOCK_ID = "70000001";
const REVISION = 7;

const arrived = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: BLOCK_ID,
          content: [{ type: "run", content: [{ type: "text", text: "ab" }] }],
        },
      ],
    },
  },
});

const batch = (opId: string, op: DocumentOp): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: "local",
  baseRev: 0,
  ops: [op],
});

const suggestion = batch("suggestion", {
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: { story, blockId: BLOCK_ID, offset: 1 },
  text: "x",
  runProps: INHERIT_RUN_PROPS,
  revision: { id: REVISION, author: "A", date: "2026-01-01T00:00:00Z" },
});

const acceptance = batch("acceptance", {
  type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
  story,
  revisionIds: [REVISION],
  decision: "accept",
});

test("a rejection that drops a dependent batch replaces with no empty batch", () => {
  const client = createClient(arrived());
  client.enqueue(suggestion).unwrap();
  client.enqueue(acceptance).unwrap();
  const before = client.document;
  const submitted = client.nextSubmission();
  if (submitted === undefined) panic("The suggestion is submitted.");
  const answer = createSequencer(arrived()).submit({
    ...submitted,
    baseRev: 5,
  });
  if (answer.type !== "reject") panic("A batch from no revision is rejected.");
  const changes = client.receiveReject(answer);
  // The acceptance decides the suggestion's revision and goes with it.
  expect(client.notices.map(({ opId }) => opId)).toEqual([
    "suggestion",
    "acceptance",
  ]);
  const change = changes.at(0);
  expect(changes).toHaveLength(1);
  if (change?.type !== "replaced") return panic("The change is replaced.");
  // Only the run of pending inverses: no survivor, nothing sequenced.
  expect(change.batches).toHaveLength(1);
  expect(change.batches.every(({ ops }) => ops.length > 0)).toBe(true);
  const folded = foldBatches(before, change.batches, applyBatch).unwrap();
  expect(folded.document).toEqual(client.document);
  expect(client.document).toEqual(arrived());
});
