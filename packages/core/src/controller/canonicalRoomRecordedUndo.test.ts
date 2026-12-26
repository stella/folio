import { Result } from "better-result";
import { expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import { DOCUMENT_OP_SCHEMA_VERSION } from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import { restoreCanonicalRoomAuthority } from "./canonicalRoomAuthority";
import { leadCanonicalRoom } from "./canonicalRoomHost";

/*
 * An undo stores the content it takes back. A room's records written by a
 * version whose decisions gave other records can hold an undo that finds
 * other content on replay. Such a room is refused whole, with a typed error
 * and its records as they were; nothing of it is served.
 */

const DATE = "2026-01-01T00:00:00Z";
const deletion = (id: number, text: string) => ({
  type: "deletion" as const,
  info: { id, author: "remover", date: DATE },
  content: [
    { type: "run" as const, content: [{ type: "text" as const, text }] },
  ],
});
const paragraph = [
  deletion(10, "a"),
  {
    type: "insertion" as const,
    info: { id: 11, author: "writer", date: DATE },
    content: [
      { type: "run" as const, content: [{ type: "text" as const, text: "b" }] },
    ],
  },
  deletion(12, "c"),
];
const document: Document = {
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [{ type: "paragraph", paraId: "00000001", content: paragraph }],
    },
  },
};

const sequenced = (opId: string, revision: number, op: object) => ({
  type: "sequenced",
  batch: {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId,
    actor: "writer",
    baseRev: revision - 1,
    ops: [op],
    revision,
    effects: [{ type: "touchedBlocks", blockIds: ["00000001"] }],
  },
});
/** The insertion rejected, then undone, as one record stood for both deletions. */
const recorded = () => [
  sequenced("reject", 1, {
    type: "resolveRevision",
    story: "main",
    decision: "reject",
    revisionIds: [11],
  }),
  sequenced("undo", 2, {
    type: "replaceInline",
    story: "main",
    blockId: "00000001",
    expected: [deletion(10, "ac")],
    content: paragraph,
  }),
];

test("a recorded undo that finds other content refuses the room", () => {
  const records = recorded();
  const restored = restoreCanonicalRoomAuthority({ document, records });
  expect(restored.isErr() && restored.error).toMatchObject({
    _tag: "CanonicalRoomAuthorityError",
    reason: "replayDiverged",
    message: "The stored batch undo does not sequence again at revision 2.",
  });
  expect(records).toEqual(recorded());
  // The records are still readable: those before the undo restore.
  const before = restoreCanonicalRoomAuthority({
    document,
    records: records.slice(0, 1),
  });
  expect(before.isOk() && before.value.headRev).toBe(1);
});

test("a host serves nothing of a room it cannot restore", async () => {
  const records = recorded();
  const sent: unknown[] = [];
  let appends = 0;
  const led = await leadCanonicalRoom({
    document,
    store: {
      takeOver: async () => ({ term: 1, records }),
      append: async () => {
        appends += 1;
        return Result.ok(undefined);
      },
    },
    send: (frame) => sent.push(frame),
  });
  expect(led.isErr() && led.error).toMatchObject({
    _tag: "CanonicalRoomHostError",
    reason: "restoreFailed",
  });
  expect({ sent, appends }).toEqual({ sent: [], appends: 0 });
  expect(records).toEqual(recorded());
});
