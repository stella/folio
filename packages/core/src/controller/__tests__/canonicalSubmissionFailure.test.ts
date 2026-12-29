import { Result } from "better-result";
import { expect, spyOn, test } from "bun:test";
import * as Y from "yjs";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import { BATCH_REJECTION_REASONS, BatchRejection } from "@stll/docx-core/ops";

import type { Document } from "../../types/document";
import * as roomAuthority from "../canonicalRoomAuthority";
import {
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "../canonicalYjsRoom";
import { typing, withHostReports } from "./submissionFailure";

const blockId = "00000001";
const document: Document = {
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [{ type: "paragraph", paraId: blockId, content: [] }],
    },
  },
};
for (const stage of ["journal", "answer"]) {
  test(`Yjs stops once on a failed ${stage} write and restores the unanswered request once`, () =>
    withHostReports(async (reports) => {
      const thrown = new Error("reporter");
      const doc = new Y.Doc();
      const snapshot = "base";
      const errors: string[] = [];
      const serve = () =>
        serveCanonicalYjsRoom({
          doc,
          document,
          snapshot,
          onError(error) {
            errors.push(error.reason);
            throw thrown;
          },
        });
      const room = serve().unwrap();
      const peer = openCanonicalYjsRoom({ doc, snapshot });
      const journal = doc.getArray("folio.canonical.journal"),
        inbox = doc.getArray("folio.canonical.inbox"),
        answers = doc.getMap("folio.canonical.answers");
      const fail = (): never => {
        throw new Error("private failure");
      };
      const fault =
        stage === "journal"
          ? spyOn(journal, "push").mockImplementation(fail)
          : spyOn(answers, "set").mockImplementation(fail);
      try {
        const first = peer.submit(typing(blockId, "one"));
        expect(errors).toEqual(["authorityStopped"]);
        expect(answers.size).toBe(0);
        expect(inbox.length).toBe(1);
        expect(journal.length).toBe(stage === "answer" ? 1 : 0);
        const second = peer.submit(typing(blockId, "two"));
        expect(inbox.length).toBe(2);
        expect(errors).toHaveLength(1);
        const failed = serve();
        expect(failed).toMatchObject({ error: { reason: "authorityStopped" } });
        expect(errors).toEqual(["authorityStopped", "authorityStopped"]);
        expect(inbox.length).toBe(2);
        fault.mockRestore();
        const restored = serve().unwrap();
        expect(await first).toMatchObject({ type: "ack", rev: 1 });
        expect(await second).toMatchObject({ type: "ack", rev: 2 });
        expect(restored.journal.map((b) => b.opId)).toEqual(["one", "two"]);
        expect(inbox.length).toBe(0);
        expect(errors).toHaveLength(2);
        expect(reports).toHaveLength(2);
        for (const error of reports) expect(error).toBe(thrown);
        restored.stop();
      } finally {
        fault.mockRestore();
        peer.close();
        room.stop();
        doc.destroy();
      }
    }));
}

test("every ordinary rejection is answered without a host failure signal", async () => {
  const doc = new Y.Doc();
  const errors: string[] = [];
  const snapshot = "refusals";
  const authority = roomAuthority
    .restoreCanonicalRoomAuthority({ document, records: [] })
    .unwrap();
  const restore = spyOn(
    roomAuthority,
    "restoreCanonicalRoomAuthority",
  ).mockReturnValue(Result.ok(authority));
  const server = serveCanonicalYjsRoom({
    doc,
    snapshot,
    document,
    onError: (error) => {
      errors.push(error.reason);
    },
  }).unwrap();
  const peer = openCanonicalYjsRoom({ doc, snapshot });
  try {
    for (const reason of Object.values(BATCH_REJECTION_REASONS)) {
      const refusal = new BatchRejection({
        reason,
        message: "Ordinary refusal",
      });
      const submit = spyOn(authority, "submit").mockReturnValue({
        answer: { type: "reject", opId: reason, headRev: 0, reason: refusal },
        records: [],
      });
      try {
        expect(await peer.submit(typing(blockId, reason))).toMatchObject({
          type: "reject",
          reason: { reason },
        });
      } finally {
        submit.mockRestore();
      }
    }
    expect(errors).toEqual([]);
  } finally {
    restore.mockRestore();
    server.stop();
    peer.close();
    doc.destroy();
  }
});

test("a lease waiting on a write survives a restart and malformed requests drain", async () => {
  const doc = new Y.Doc();
  const inbox = doc.getArray("folio.canonical.inbox");
  const answers = doc.getMap("folio.canonical.answers");
  const snapshot = "leases";
  const errors: string[] = [];
  const serve = () =>
    serveCanonicalYjsRoom({
      doc,
      snapshot,
      document,
      onError: (error) => {
        errors.push(error.reason);
      },
    }).unwrap();
  inbox.push([
    { type: "lease", actor: "A" },
    { type: "submit", batch: null },
  ]);
  const first = serve();
  expect(inbox.length).toBe(0);
  expect(errors).toEqual(["invalidInboxEntry", "invalidInboxEntry"]);
  const peer = openCanonicalYjsRoom({ doc, snapshot });
  const write = spyOn(answers, "set").mockImplementationOnce(() => {
    throw new Error("private");
  });
  try {
    const lease = peer.grantIdLease("A");
    expect(inbox.length).toBe(1);
    expect(errors.at(-1)).toBe("authorityStopped");
    const resumed = serve();
    expect((await lease).isOk()).toBe(true);
    expect(inbox.length).toBe(0);
    expect((await peer.submit(typing(blockId, "next"))).type).toBe("ack");
    resumed.stop();
  } finally {
    write.mockRestore();
    first.stop();
    peer.close();
    doc.destroy();
  }
});

test("a restored room keeps a refusal for the same operation id", async () => {
  const doc = new Y.Doc();
  const snapshot = "answers";
  const serve = () =>
    serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
  const first = serve();
  const peer = openCanonicalYjsRoom({ doc, snapshot });
  const request = { ...typing(blockId, "same"), baseRev: 1 };
  try {
    expect((await peer.submit(request)).type).toBe("reject");
    first.stop();
    const resumed = serve();
    expect((await peer.submit(typing(blockId, "next"))).type).toBe("ack");
    expect((await peer.submit(request)).type).toBe("reject");
    expect((await peer.submit({ ...request, opId: "fresh" })).type).toBe("ack");
    resumed.stop();
  } finally {
    first.stop();
    peer.close();
    doc.destroy();
  }
});

test("restore preserves answers read before a later write interrupted the same drain", async () => {
  const doc = new Y.Doc();
  const snapshot = "interrupted";
  const serve = () =>
    serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
  const first = serve();
  const peer = openCanonicalYjsRoom({ doc, snapshot });
  const answers = doc.getMap("folio.canonical.answers");
  const inbox = doc.getArray("folio.canonical.inbox");
  const journal = doc.getArray("folio.canonical.journal");
  const write = answers.set.bind(answers);
  const fault = spyOn(answers, "set").mockImplementation((key, value) => {
    if (key.includes("last")) throw new Error("interrupted answer");
    return write(key, value);
  });
  try {
    const stale = { ...typing(blockId, "early"), baseRev: 1 };
    const [refused, accepted, lease, renewed, pending] = doc.transact(
      () =>
        [
          peer.submit(stale),
          peer.submit(typing(blockId, "accepted")),
          peer.grantIdLease("editor"),
          peer.renewIdLease("editor", "paragraph"),
          peer.submit(typing(blockId, "last")),
        ] as const,
    );
    expect(await refused).toMatchObject({ type: "reject", headRev: 0 });
    expect(await accepted).toMatchObject({ type: "ack", rev: 1 });
    expect((await lease).isOk()).toBe(true);
    expect((await renewed).isOk()).toBe(true);
    expect(inbox.length).toBe(5);
    expect(answers.size).toBe(4);
    const read = new Map(answers.entries());
    const records = journal.length;
    fault.mockRestore();
    const resumed = serve();
    expect(await pending).toMatchObject({ type: "ack", rev: 2 });
    expect(await peer.submit(stale)).toMatchObject({
      type: "reject",
      headRev: 0,
    });
    expect(await peer.submit(typing(blockId, "accepted"))).toMatchObject({
      type: "ack",
      rev: 1,
    });
    for (const [key, value] of read) expect(answers.get(key)).toEqual(value);
    expect(inbox.length).toBe(0);
    expect(journal.length).toBe(records);
    expect(resumed.journal.map((batch) => batch.opId)).toEqual([
      "accepted",
      "last",
    ]);
    resumed.stop();
  } finally {
    fault.mockRestore();
    first.stop();
    peer.close();
    doc.destroy();
  }
});

for (const source of ["foreign", "malformed", "wrong operation"]) {
  test(`a ${source} answer leaves a submission and a lease to be judged once`, async () => {
    const doc = new Y.Doc();
    const snapshot = "answers";
    const authority = 17;
    doc.clientID = source === "foreign" ? 23 : authority;
    const answers = doc.getMap("folio.canonical.answers");
    const inbox = doc.getArray("folio.canonical.inbox");
    const key = JSON.stringify(["submit", "editor", "edit"]);
    const leaseKey = JSON.stringify(["lease", "editor", "grant"]);
    answers.set(
      key,
      source === "malformed"
        ? {}
        : {
            type: "ack",
            opId: source === "foreign" ? "edit" : "other",
            rev: 99,
          },
    );
    answers.set(
      leaseKey,
      source === "foreign" ? { ok: true, lease: { blocks: [] } } : {},
    );
    const peer = openCanonicalYjsRoom({ doc, snapshot, authority });
    const request = typing(blockId, "edit");
    const first = peer.submit(request);
    const retry = peer.submit(request);
    expect(await first).toEqual({ type: "disconnected", opId: "edit" });
    expect(inbox.length).toBe(1);
    inbox.push([{ type: "lease", actor: "editor", request: "grant" }]);
    const server = serveCanonicalYjsRoom({
      doc,
      snapshot,
      document,
      authority,
    }).unwrap();
    try {
      expect(await retry).toEqual({ type: "ack", opId: "edit", rev: 1 });
      expect(server.journal).toHaveLength(1);
      expect(inbox.length).toBe(0);
      expect(answers.get(leaseKey)).toMatchObject({
        ok: true,
        lease: {
          blocks: expect.arrayContaining([
            expect.objectContaining({ kind: "paragraph" }),
          ]),
        },
      });
    } finally {
      server.stop();
      peer.close();
      doc.destroy();
    }
  });
}

test("an initial host callback failure is reported once and the room answers the next request", () =>
  withHostReports(async (reports) => {
    const doc = new Y.Doc();
    const snapshot = "initial";
    const inbox = doc.getArray("folio.canonical.inbox");
    inbox.push(["malformed"]);
    const thrown = new Error("reporter");
    const room = serveCanonicalYjsRoom({
      doc,
      document,
      snapshot,
      onError: () => {
        throw thrown;
      },
    }).unwrap();
    const peer = openCanonicalYjsRoom({ doc, snapshot });
    try {
      expect(await peer.submit(typing(blockId, "next"))).toMatchObject({
        type: "ack",
        rev: 1,
      });
      expect(inbox.length).toBe(0);
      expect(reports).toHaveLength(1);
      expect(reports[0]).toBe(thrown);
      peer.close();
      expect(() => inbox.push(["bad"])).toThrow(thrown);
      doc.clientID = 77;
      expect(() =>
        doc.getArray("folio.canonical.journal").push(["other"]),
      ).toThrow(thrown);
      expect(reports).toHaveLength(1);
      room.stop();
      inbox.push(["malformed"]);
      expect(inbox.length).toBe(1);
    } finally {
      peer.close();
      room.stop();
      doc.destroy();
    }
  }));
