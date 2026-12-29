import { Result } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";
import { Awareness } from "y-protocols/awareness";
import * as Y from "yjs";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";

import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../../canonical/canonicalSession";
import type { Document } from "../../types/document";
import { connectCanonicalRoom } from "../canonicalCollaboration";
import {
  openCanonicalYjsRoom,
  readCanonicalYjsJournal,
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
const snapshot = "base";
const fragment = "prosemirror";
const earlier = new Y.Doc();
const paragraph = new Y.XmlElement("paragraph");
paragraph.insert(0, [new Y.XmlText("A red kite")]);
earlier.getXmlFragment(fragment).insert(0, [paragraph]);
const original = Y.encodeStateAsUpdate(earlier);

const copy = (update: Uint8Array) => {
  const doc = new Y.Doc({ gc: false });
  Y.applyUpdate(doc, update);
  return doc;
};

test("a standalone ProseMirror fragment is identified before any write", async () => {
  const doc = copy(original);
  doc.emit("sync", [true, doc]);
  const before = Y.encodeStateAsUpdate(doc);
  const refusal = { error: { reason: "legacyProseMirrorRoom" } };
  expect(readCanonicalYjsJournal({ doc, snapshot })).toMatchObject(refusal);
  expect(serveCanonicalYjsRoom({ doc, document, snapshot })).toMatchObject(
    refusal,
  );
  const tab = openCanonicalYjsRoom({ doc, snapshot });
  expect(tab).toMatchObject(refusal);
  expect(tab.connected).toBe(false);
  expect((await tab.grantIdLease("editor")).isErr()).toBe(true);
  expect((await tab.submit(typing(blockId, "one"))).type).toBe("disconnected");
  tab.close();
  expect(Y.encodeStateAsUpdate(doc)).toEqual(before);
});

test("an empty fragment beside the journal is ordinary", async () => {
  const doc = new Y.Doc();
  const notices: unknown[] = [];
  const options = {
    doc,
    snapshot,
    document,
    onNotice: (event: unknown) => notices.push(event),
  };
  const server = serveCanonicalYjsRoom(options).unwrap();
  const tab = openCanonicalYjsRoom(options);
  expect((await tab.submit(typing(blockId, "one"))).type).toBe("ack");
  tab.close();
  server.stop();
  doc.getXmlFragment(fragment);
  serveCanonicalYjsRoom(options).unwrap().stop();
  openCanonicalYjsRoom(options).close();
  expect(readCanonicalYjsJournal(options).unwrap()).toHaveLength(1);
  expect(notices).toEqual([]);
});

test("a mixed room reports both texts once per opening and preserves the fragment across snapshots", () =>
  withHostReports(async (reports) => {
    let doc = copy(original);
    doc.getMap("folio.canonical.room").set("snapshot", snapshot);
    const notices: unknown[] = [];
    const thrown = new Error("host notice");
    const onNotice = (notice: unknown) => {
      notices.push(notice);
      throw thrown;
    };
    for (let start = 0; start < 100; start += 25) {
      const options = { doc, snapshot, document, onNotice };
      const server = serveCanonicalYjsRoom(options).unwrap();
      const tab = openCanonicalYjsRoom(options);
      expect(tab.error).toBeUndefined();
      expect(tab.headRev).toBe(start);
      for (let i = start; i < start + 25; i++) {
        const batch = { ...typing(blockId, String(i)), baseRev: i };
        expect((await tab.submit(batch)).type).toBe("ack");
      }
      expect(server.headRev).toBe(start + 25);
      tab.close();
      server.stop();
      doc = copy(Y.encodeStateAsUpdate(doc));
      expect(readCanonicalYjsJournal({ doc, snapshot }).unwrap()).toHaveLength(
        start + 25,
      );
      // Project the current state onto the original writer, including its deletions.
      const state = Y.snapshot(doc);
      for (const id of state.sv.keys())
        if (id !== earlier.clientID) state.sv.delete(id);
      for (const id of state.ds.clients.keys())
        if (id !== earlier.clientID) state.ds.clients.delete(id);
      expect(
        Y.encodeStateAsUpdate(Y.createDocFromSnapshot(doc, state)),
      ).toEqual(original);
      expect(doc.getXmlFragment(fragment).toJSON()).toBe(
        earlier.getXmlFragment(fragment).toJSON(),
      );
    }
    expect(notices).toEqual(
      Array.from({ length: 8 }, () => ({ type: "olderTextPresent" })),
    );
    expect(reports).toEqual(Array.from({ length: 8 }, () => thrown));
  }));

test("a tab sees the mixed room notice on initial sync", () => {
  const source = copy(original);
  source.getMap("folio.canonical.room").set("snapshot", snapshot);
  const doc = new Y.Doc();
  const notices: unknown[] = [];
  const tab = openCanonicalYjsRoom({
    doc,
    snapshot,
    onNotice: (event: unknown) => notices.push(event),
  });
  Y.applyUpdate(doc, Y.encodeStateAsUpdate(source));
  expect(notices).toEqual([{ type: "olderTextPresent" }]);
  expect(tab.connected).toBe(true);
  tab.close();
});

test("the first sync also identifies a standalone fragment", () => {
  const doc = new Y.Doc();
  const tab = openCanonicalYjsRoom({ doc, snapshot });
  Y.applyUpdate(doc, original);
  doc.emit("sync", [true, doc]);
  expect(tab.error?.reason).toBe("legacyProseMirrorRoom");
  expect(tab.connected).toBe(false);
  expect(Y.encodeStateAsUpdate(doc)).toEqual(original);
  tab.close();
});

test("a journal with no snapshot still opens beside an older fragment", async () => {
  const doc = new Y.Doc();
  const server = serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
  const tab = openCanonicalYjsRoom({ doc, snapshot });
  expect((await tab.submit(typing(blockId, "one"))).type).toBe("ack");
  tab.close();
  server.stop();
  doc.getMap("folio.canonical.room").delete("snapshot");
  Y.applyUpdate(doc, original);
  const notices: unknown[] = [];
  const options = {
    doc,
    snapshot,
    document,
    onNotice: (event: unknown) => notices.push(event),
  };
  expect(readCanonicalYjsJournal(options).unwrap()).toHaveLength(1);
  const next = openCanonicalYjsRoom(options);
  expect(next.headRev).toBe(1);
  const restored = serveCanonicalYjsRoom(options).unwrap();
  expect(restored.headRev).toBe(1);
  expect(notices).toEqual([
    { type: "olderTextPresent" },
    { type: "olderTextPresent" },
  ]);
  next.close();
  restored.stop();
});

const seededJournal = async () => {
  const doc = new Y.Doc();
  const server = serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
  const tab = openCanonicalYjsRoom({ doc, snapshot });
  expect((await tab.submit(typing(blockId, "one"))).type).toBe("ack");
  tab.close();
  server.stop();
  return Y.encodeStateAsUpdate(doc);
};

test.each(["fragment", "journal"])(
  "a provider may deliver the %s first",
  async (first) => {
    const doc = new Y.Doc();
    const notices: unknown[] = [],
      errors: unknown[] = [],
      revisions: number[] = [];
    const tab = openCanonicalYjsRoom({
      doc,
      snapshot,
      onError: (error) => errors.push(error),
      onNotice: (event) => notices.push(event),
    });
    tab.subscribe(0, (batch) => revisions.push(batch.revision));
    const canonical = await seededJournal();
    Y.applyUpdate(doc, first === "fragment" ? original : canonical);
    await Promise.resolve();
    expect(tab.connected).toBe(true);
    expect(tab.error).toBeUndefined();
    expect(tab.headRev).toBe(first === "fragment" ? 0 : 1);
    expect(notices).toEqual([]);
    Y.applyUpdate(doc, first === "fragment" ? canonical : original);
    doc.emit("sync", [true, doc]);
    expect(errors).toEqual([]);
    expect(tab.connected).toBe(true);
    expect(revisions).toEqual([1]);
    expect(notices).toEqual([{ type: "olderTextPresent" }]);
    tab.close();
  },
);

test("a mismatched snapshot blocks a journal arriving in the same update", async () => {
  const doc = new Y.Doc();
  const revisions: number[] = [];
  const tab = openCanonicalYjsRoom({ doc, snapshot: "different" });
  tab.subscribe(0, (batch) => revisions.push(batch.revision));
  Y.applyUpdate(doc, await seededJournal());
  expect(tab.error?.reason).toBe("snapshotMismatch");
  expect(revisions).toEqual([]);
  expect(tab.headRev).toBe(0);
  tab.close();
});

test.each(["submit", "lease"])(
  "a provider without a sync event checks before %s",
  async (kind) => {
    const doc = new Y.Doc();
    const tab = openCanonicalYjsRoom({ doc, snapshot });
    Y.applyUpdate(doc, original);
    if (kind === "submit")
      expect((await tab.submit(typing(blockId, "one"))).type).toBe(
        "disconnected",
      );
    else expect((await tab.grantIdLease("editor")).isErr()).toBe(true);
    expect(tab.error?.reason).toBe("legacyProseMirrorRoom");
    expect(Y.encodeStateAsUpdate(doc)).toEqual(original);
    tab.close();
  },
);

test.each(["lease", "submit"])(
  "a provisional %s refusal permits the rest of the replay",
  async (kind) => {
    const doc = new Y.Doc();
    const reasons: string[] = [],
      notices: unknown[] = [],
      revisions: number[] = [];
    const tab = openCanonicalYjsRoom({
      doc,
      snapshot,
      onError: (error) => reasons.push(error.reason),
      onNotice: (event) => notices.push(event),
      connection: { connected: true, onChange: () => () => {} },
    });
    tab.subscribe(0, (batch) => revisions.push(batch.revision));
    Y.applyUpdate(doc, original);
    if (kind === "lease")
      expect((await tab.grantIdLease("editor")).isErr()).toBe(true);
    else
      expect((await tab.submit(typing(blockId, "wait"))).type).toBe(
        "disconnected",
      );
    expect(reasons).toEqual(["legacyProseMirrorRoom"]);
    expect(Y.encodeStateAsUpdate(doc)).toEqual(original);
    Y.applyUpdate(doc, await seededJournal());
    doc.emit("sync", [true, doc]);
    expect(tab.connected).toBe(true);
    expect(tab.error).toBeUndefined();
    expect(revisions).toEqual([1]);
    expect(notices).toEqual([{ type: "olderTextPresent" }]);
    const server = serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
    expect((await tab.grantIdLease("editor")).isOk()).toBe(true);
    expect(
      (await tab.submit({ ...typing(blockId, "again"), baseRev: 1 })).type,
    ).toBe("ack");
    server.stop();
    tab.close();
  },
);

test("a failed room does not publish presence", () => {
  const doc = copy(original);
  doc.emit("sync", [true, doc]);
  const awareness = new Awareness(doc);
  const tab = openCanonicalYjsRoom({ doc, snapshot, awareness });
  try {
    expect(tab.error?.reason).toBe("legacyProseMirrorRoom");
    const before = awareness.getLocalState();
    tab.presence?.publish({
      actor: "visitor",
      instance: "test",
      clock: 1,
      user: { name: "visitor", color: "#123456" },
      rev: 0,
      selection: null,
    });
    expect(awareness.getLocalState()).toEqual(before);
  } finally {
    tab.close();
    awareness.destroy();
  }
});

test("a cached fragment reports immediately and follows the later journal", async () => {
  const doc = copy(original);
  expect(doc.isSynced).toBe(false);
  const reasons: string[] = [],
    revisions: number[] = [];
  const tab = openCanonicalYjsRoom({
    doc,
    snapshot,
    onError: (error) => reasons.push(error.reason),
  });
  expect(reasons).toEqual(["legacyProseMirrorRoom"]);
  expect(tab.error?.reason).toBe("legacyProseMirrorRoom");
  tab.subscribe(0, (batch) => revisions.push(batch.revision));
  expect((await tab.grantIdLease("editor")).isErr()).toBe(true);
  expect(Y.encodeStateAsUpdate(doc)).toEqual(original);
  Y.applyUpdate(doc, await seededJournal());
  expect(revisions).toEqual([1]);
  expect(tab.error).toBeUndefined();
  expect(tab.connected).toBe(true);
  tab.close();
});

test("provisional refusal settles a join requested before the fragment", async () => {
  const doc = new Y.Doc();
  const reasons: string[] = [];
  const tab = openCanonicalYjsRoom({
    doc,
    snapshot,
    onError: (e) => reasons.push(e.reason),
  });
  const join = () =>
    connectCanonicalRoom({
      transport: tab,
      snapshot,
      actor: "early",
      open: (idLease) =>
        createCanonicalSession(document, undefined, { idLease }).map(
          (session) => {
            let state = EditorState.create({ doc: session.projection.doc });
            return {
              session,
              editor: {
                state: () => state,
                publish: (commit) => {
                  const next = publishCanonicalProjection({
                    session,
                    state,
                    commit,
                  });
                  if (next.isErr()) return next;
                  state = next.value.state;
                  return Result.ok(undefined);
                },
              },
            };
          },
        ),
    });
  const joining = join();
  const inbox = doc.getArray("folio.canonical.inbox");
  expect(inbox.length).toBe(1);
  Y.applyUpdate(doc, original);
  const before = Y.encodeStateAsUpdate(doc);
  expect((await tab.grantIdLease("later")).isErr()).toBe(true);
  expect(reasons).toEqual(["legacyProseMirrorRoom"]);
  expect(tab.error?.reason).toBe("legacyProseMirrorRoom");
  expect(Y.encodeStateAsUpdate(doc)).toEqual(before);
  expect(
    await Promise.race([joining, Bun.sleep(0).then(() => ({ pending: true }))]),
  ).toMatchObject({ error: { reason: "leaseRefused" } });
  Y.applyUpdate(doc, await seededJournal());
  expect(tab.error).toBeUndefined();
  expect(tab.headRev).toBe(1);
  expect(inbox.length).toBe(1);
  const server = serveCanonicalYjsRoom({ doc, snapshot, document }).unwrap();
  const joined = (await join()).unwrap();
  expect(joined.stopped).toBe(false);
  expect(joined.headRev).toBe(1);
  joined.leave();
  server.stop();
  tab.close();
});

test("a throwing snapshot mismatch callback leaves the other reader current", () =>
  withHostReports(async (reports) => {
    const doc = new Y.Doc();
    const thrown = new Error("host callback");
    const first = openCanonicalYjsRoom({
      doc,
      snapshot: "different",
      onError: () => {
        throw thrown;
      },
    });
    const second = openCanonicalYjsRoom({ doc, snapshot });
    const revisions: number[] = [];
    second.subscribe(0, (b) => revisions.push(b.revision));
    const update = await seededJournal();
    Y.applyUpdate(doc, update);
    expect(first.error?.reason).toBe("snapshotMismatch");
    expect(first.connected).toBe(false);
    expect(revisions).toEqual([1]);
    expect(reports).toEqual([thrown]);
    first.close();
    second.close();
  }));
