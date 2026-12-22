/**
 * A client over a kernel of its own applies every edit batch through that
 * kernel, the batches it folds into a change included.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";

import { itemAt } from "../../../../../../test/itemAt";
import {
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { formatParaId } from "../../ids";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { clientOver } from "../clientOver";
import { NO_SEQUENCED_EFFECT } from "../envelope";
import { SEQUENCING_KERNEL } from "../kernel";
import { createSequencer } from "../sequencer";

const story = OP_STORIES.MAIN;

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const document = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [paragraph("70000001", "first"), paragraph("70000002", "next")],
    },
  },
});

test("a client folds a carried edit through its own kernel", () => {
  // A kernel that records no split effect, so a fold through it shows.
  const client = clientOver(document(), {
    ...SEQUENCING_KERNEL,
    applyBatch: (current, ops) =>
      applyBatch(current, ops).map((applied) =>
        Object.assign({}, applied, {
          effects: applied.effects.map((effect) =>
            effect.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
              ? { type: NO_SEQUENCED_EFFECT }
              : effect,
          ),
        }),
      ),
  });
  client
    .enqueue({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: "typing",
      actor: "local",
      baseRev: 0,
      ops: [
        {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at: { story, blockId: "70000002", offset: 0 },
          text: "x",
          runProps: INHERIT_RUN_PROPS,
        },
      ],
    })
    .unwrap();
  const sequencer = createSequencer(document());
  const lease = sequencer.grantIdLease("foreign").unwrap();
  const paragraphIds = lease.blocks.find(({ kind }) => kind === "paragraph");
  if (paragraphIds === undefined)
    return panic("The lease holds paragraph ids.");
  const answer = sequencer.submit({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "split",
    actor: "foreign",
    baseRev: 0,
    ops: [
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story, blockId: "70000001", offset: 2 },
        newBlockId: formatParaId(paragraphIds.start),
      },
    ],
  });
  expect(answer.type).toBe("ack");
  const [change, ...others] = client
    .receiveBroadcast(itemAt(sequencer.broadcasts, 0))
    .unwrap();
  expect(others).toEqual([]);
  expect(change?.type).toBe("rebased");
  // The split carried past the pending typing applies through the kernel.
  expect(change?.batches.map(({ effects }) => effects)).toEqual([
    [{ type: NO_SEQUENCED_EFFECT }],
  ]);
});
