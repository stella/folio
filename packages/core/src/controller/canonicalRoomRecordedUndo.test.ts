import { Result } from "better-result";
import { expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  paragraphLogicalText,
} from "@stll/docx-core/ops";

import {
  type CanonicalHistoryDrop,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import type { Document } from "../types/document";
import { openCrossingRoom } from "./__tests__/crossingPeers";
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

const notedDocument = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            { type: "run", content: [{ type: "text", text: "Pay" }] },
            {
              type: "insertion",
              info: { id: 7, author: "author", date: DATE },
              content: [
                { type: "run", content: [{ type: "footnoteRef", id: 2 }] },
              ],
            },
          ],
        },
        {
          type: "paragraph",
          paraId: "00000003",
          content: [{ type: "run", content: [{ type: "text", text: "OK" }] }],
        },
      ],
    },
    footnotes: [
      {
        type: "footnote",
        id: 2,
        content: [
          {
            type: "paragraph",
            paraId: "00000002",
            content: [
              { type: "run", content: [{ type: "text", text: "net" }] },
            ],
          },
        ],
      },
    ],
  },
});

test("a missing journal prefix does not admit a stale note decision", () => {
  const noted = notedDocument();
  const decision = sequenced("review", 2, {
    type: "resolveRevision",
    story: "main",
    revisionIds: [7],
    decision: "reject",
  });
  const restored = restoreCanonicalRoomAuthority({
    document: noted,
    records: [decision],
  });
  expect(restored.isErr() && restored.error.reason).toBe("replayDiverged");
  const fresh = restoreCanonicalRoomAuthority({
    document: noted,
    records: [],
  }).unwrap();
  const answer = fresh.submit({
    actor: "writer",
    opId: "review",
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 1,
    ops: [
      {
        type: "resolveRevision",
        story: "main",
        revisionIds: [7],
        decision: "reject",
      },
    ],
  });
  expect(answer.answer).toMatchObject({
    type: "reject",
    reason: { reason: "staleBase" },
  });
  expect(fresh.document).toEqual(noted);
});

test.each(["waiting", "both stacks", "reconnecting"] as const)(
  "a reviewer can review again and undo with the edited note (%s)",
  async (mode) => {
    const room = await openCrossingRoom({
      document: notedDocument(),
      target: { story: "main", paragraph: 1 },
    });
    const author = await room.join("user:old", "direct");
    const reviewer = await room.join("user:new", "direct");
    const drops: CanonicalHistoryDrop[] = [];
    const otherDrops: CanonicalHistoryDrop[] = [];
    reviewer.session.onHistoryDrop((drop) => drops.push(drop));
    author.session.onHistoryDrop((drop) => otherDrops.push(drop));
    const note = () =>
      room.room.document.package.footnotes
        ?.find((n) => n.id === 2)
        ?.content.filter((block) => block.type === "paragraph")
        .map(paragraphLogicalText)
        .join("");
    const at = {
      story: { kind: "footnote", id: 2 },
      blockId: "00000002",
      offset: 3,
    } as const;
    const commit = author.session
      .prepareOps(
        author.state,
        [{ type: "insertText", at, text: " 30", runProps: "inherit" }],
        room.selectionOf(author),
      )
      .unwrap();
    author.state = publishCanonicalProjection({
      state: author.state,
      session: author.session,
      commit,
    }).unwrap().state;
    const reject = { type: "decide", index: 0, resolution: "reject" } as const;
    room.input(reviewer, { type: "select", from: 0 });
    room.input(reviewer, { type: "text", text: "T" });
    room.input(reviewer, reject);
    if (mode === "both stacks") {
      room.input(reviewer, { type: "select", from: 0 });
      room.input(reviewer, { type: "text", text: "U" });
      room.input(reviewer, { type: "undo" });
      expect(reviewer.session.canRedo).toBe(true);
    }
    expect(reviewer.session.canUndo).toBe(true);
    if (mode === "reconnecting") {
      reviewer.connection.disconnect();
      await room.deliver();
      reviewer.connection.reconnect();
    }
    await room.deliver();
    expect(room.refusals().map((n) => n.actor)).toEqual(["user:new"]);
    expect(note()).toBe("net 30");
    expect(drops).toEqual([{ undo: 2, redo: mode === "both stacks" ? 1 : 0 }]);
    expect(reviewer.session.canUndo).toBe(false);
    expect(reviewer.session.canRedo).toBe(false);
    expect(otherDrops).toEqual([]);
    expect(author.session.canUndo).toBe(true);
    const late = await room.join("late", "direct");
    await room.deliver();
    expect(late.session.document).toEqual(reviewer.session.document);
    room.input(reviewer, reject);
    await room.deliver();
    expect(note()).toBeUndefined();
    for (const type of ["undo", "redo", "undo"] as const) {
      room.input(reviewer, { type });
      await room.deliver();
      expect(note()).toBe(type === "undo" ? "net 30" : undefined);
    }
    expect(room.refusals()).toHaveLength(1);
  },
);

test("a restarted authority checks the entire interval since review", () => {
  const base = notedDocument();
  const room = restoreCanonicalRoomAuthority({
    document: base,
    records: [],
  }).unwrap();
  const records = [];
  for (const [index, story] of (
    ["main", { kind: "footnote", id: 2 }, "main"] as const
  ).entries()) {
    const submitted = room.submit({
      opId: `edit-${index}`,
      actor: "other",
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      baseRev: index,
      ops: [
        {
          type: "insertText",
          at: {
            story,
            blockId: story === "main" ? "00000003" : "00000002",
            offset: story === "main" ? 0 : 3,
          },
          text: story === "main" ? "!" : " 30",
          runProps: "inherit",
        },
      ],
    });
    expect(submitted.answer.type).toBe("ack");
    records.push(...submitted.records);
  }
  const restored = restoreCanonicalRoomAuthority({
    document: base,
    records: JSON.parse(JSON.stringify(records)),
  }).unwrap();
  expect(restored.headRev).toBe(3);
  for (const authority of [room, restored]) {
    const result = authority.submit({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      baseRev: 0,
      actor: "reviewer",
      opId: "review",
      ops: [
        {
          type: "resolveRevision",
          story: "main",
          decision: "reject",
          revisionIds: [7],
        },
      ],
    });
    expect(result.answer).toMatchObject({
      type: "reject",
      reason: { reason: "conflict" },
    });
    expect(result.records).toEqual([]);
  }
  expect(restored.document).toEqual(room.document);
});
