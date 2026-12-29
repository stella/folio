import { expect, test } from "bun:test";
import * as Y from "yjs";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import {
  createClient,
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentBatch,
  type DocumentOp,
} from "@stll/docx-core/ops";

import { run } from "../../docx/server/build";
import type { Document, Run } from "../../types/document";
import {
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "../canonicalYjsRoom";
import { expectSubmissionRefusal } from "./submissionFailure";

const story = { kind: "footnote", id: 1 } as const;
const blockId = "00000004";
const reference: Run = {
  type: "run",
  content: [{ type: "footnoteRef", id: 1 }],
};
const documentWithNote = (tracked: boolean): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            run("a"),
            tracked
              ? {
                  type: "deletion",
                  info: { id: 7, author: "A" },
                  content: [reference],
                }
              : reference,
          ],
        },
        { type: "paragraph", paraId: "00000002", content: [run("b")] },
      ],
    },
    footnotes: [
      {
        type: "footnote",
        id: 1,
        content: [
          { type: "paragraph", paraId: blockId, content: [run("net")] },
          { type: "paragraph", paraId: "00000005", content: [run("end")] },
        ],
      },
    ],
  },
});
const batch = (actor: string, op: DocumentOp, opId = actor): DocumentBatch => ({
  actor,
  opId,
  baseRev: 0,
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  ops: [op],
});
const remove = (tracked: boolean) =>
  batch(
    "A",
    tracked
      ? {
          type: "resolveRevision",
          story: "main",
          decision: "accept",
          revisionIds: [7],
        }
      : {
          type: "deleteRange",
          from: { story: "main", blockId: "00000001", offset: 1 },
          to: { story: "main", blockId: "00000001", offset: 2 },
        },
  );
const later = batch(
  "A",
  {
    type: "insertText",
    at: { story: "main", blockId: "00000002", offset: 1 },
    text: "!",
    runProps: {},
  },
  "later",
);
const split = (newBlockId: string) =>
  batch("B", {
    type: "splitBlock",
    at: { story, blockId, offset: 1 },
    newBlockId,
    newHalf: "second",
  });
const paragraphId = (start: number | undefined) => {
  if (start === undefined) throw new Error("Expected paragraph lease");
  return start.toString(16).padStart(8, "0").toUpperCase();
};

for (const tracked of [false, true]) {
  const action = tracked
    ? "accepting a reference deletion"
    : "deleting a reference";
  test(`Yjs answers stale paragraph edits after ${action} and takes the next edit`, async () => {
    const doc = new Y.Doc();
    const snapshot = "note";
    const server = serveCanonicalYjsRoom({
      doc,
      snapshot,
      document: documentWithNote(tracked),
    }).unwrap();
    const peer = openCanonicalYjsRoom({ doc, snapshot });
    try {
      const lease = (await peer.grantIdLease("B")).unwrap();
      const id = paragraphId(
        lease.blocks.find((b) => b.kind === "paragraph")?.start,
      );
      expect((await peer.submit(remove(tracked))).type).toBe("ack");
      for (const edit of [
        split(id),
        batch(
          "B",
          { type: "joinBlocks", story, blockId, nextBlockId: "00000005" },
          "join",
        ),
        batch(
          "B",
          {
            type: "insertBlocks",
            story,
            at: { type: "after", blockId },
            blocks: [{ type: "paragraph", paraId: id, content: [run("hi")] }],
          },
          "insert",
        ),
      ]) {
        expect(await peer.submit(edit)).toMatchObject({
          type: "reject",
          reason: {
            reason: "invalidOperation",
            message: "The addressed story does not exist.",
          },
        });
      }
      expect(await peer.submit(later)).toMatchObject({ type: "ack", rev: 2 });
      expect(server.journal.map((entry) => entry.opId)).toEqual(["A", "later"]);
      expect(doc.getArray("folio.canonical.inbox").length).toBe(0);
    } finally {
      peer.close();
      server.stop();
      doc.destroy();
    }
  });

  test(`waiting edits settle in both delivery orders after ${action}`, () => {
    for (const deletionFirst of [true, false]) {
      const document = documentWithNote(tracked);
      const server = createSequencer(document);
      const lease = server.grantIdLease("B").unwrap();
      const enter = split(
        paragraphId(lease.blocks.find((b) => b.kind === "paragraph")?.start),
      );
      const a = createClient(document);
      const b = createClient(document);
      const send = (client: typeof a) => {
        const request = client.nextSubmission();
        if (!request) throw new Error("Expected pending batch");
        return request;
      };
      a.enqueue(remove(tracked)).unwrap();
      b.enqueue(enter).unwrap();
      const removal = send(a);
      const insertion = send(b);
      a.enqueue(later).unwrap();
      const deliver = (request: DocumentBatch) => {
        const answer = server.submit(request);
        if (answer.type === "reject") {
          expect(request.actor).toBe("B");
          b.receiveReject(answer);
          return;
        }
        const broadcast = server.broadcasts.at(-1);
        if (!broadcast) throw new Error("Expected sequenced batch");
        for (const peer of [a, b]) peer.receiveBroadcast(broadcast).unwrap();
      };
      deliver(deletionFirst ? removal : insertion);
      deliver(deletionFirst ? insertion : removal);
      deliver(send(a));
      if (deletionFirst)
        expect(b.notices.map((n) => n.reason.reason)).toEqual([
          "invalidOperation",
        ]);
      for (const peer of [a, b]) {
        expect(peer.pending).toHaveLength(0);
        expect(peer.document).toEqual(server.document);
      }
    }
  });
}

test("a refusal while preparing Enter in a removed note leaves the room available", async () => {
  const room = createSequencer(documentWithNote(false));
  expect(room.submit(remove(false)).type).toBe("ack");
  await expectSubmissionRefusal(room.document, split("00000006"), "00000002");
});
