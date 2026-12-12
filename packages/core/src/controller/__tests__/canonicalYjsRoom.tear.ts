import {
  assert,
  type Choice,
  choice,
  expect,
  host,
  test,
} from "@anomaly/tear/mbt";
import * as Y from "yjs";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentBatch,
  OP_STORIES,
  paragraphsThroughTextBoxes,
} from "@stll/docx-core/ops";

import { FolioDocxReviewer } from "../../ai-edits/headless";
import { prepareCanonicalDocxInput } from "../../docx/canonicalSessionInput";
import { createDocx } from "../../docx/rezip";
import type { Document } from "../../types/document";
import {
  CANONICAL_YJS_AUTHORITY,
  type CanonicalYjsAuthority,
  type CanonicalYjsConnection,
  type CanonicalYjsRoom,
  type CanonicalYjsRoomError,
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "../canonicalYjsRoom";

type ClientId = "a" | "b";
const CLIENT_IDS: readonly ClientId[] = ["a", "b"];
const SNAPSHOT = "snap-tear-yjs";

type Seed = {
  document: Document;
  blockId: string;
};

let cachedSeed: Promise<Seed> | undefined;

const loadSeed = (): Promise<Seed> => {
  cachedSeed ??= (async () => {
    const raw = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Hello" }] },
              ],
            },
          ],
        },
      },
    });
    const prepared = await prepareCanonicalDocxInput(raw);
    if (prepared.isErr()) {
      throw prepared.error;
    }
    const { document } = await FolioDocxReviewer.openRoomBase(
      prepared.value.slice().buffer,
    );
    const paragraphs = paragraphsThroughTextBoxes(document, OP_STORIES.MAIN);
    const first = paragraphs.at(0)?.paragraph;
    if (first === undefined || first.paraId === undefined) {
      throw new Error("Seed document missing paragraph");
    }
    return { document, blockId: first.paraId };
  })();
  return cachedSeed;
};

type FakeConn = {
  conn: CanonicalYjsConnection;
  set: (next: boolean) => void;
};

const makeConn = (): FakeConn => {
  let connected = true;
  const listeners = new Set<(c: boolean) => void>();
  return {
    conn: {
      get connected() {
        return connected;
      },
      onChange: (listener) => {
        listeners.add(listener);
        return () => {
          listeners.delete(listener);
        };
      },
    },
    set: (next: boolean) => {
      if (connected === next) return;
      connected = next;
      for (const listener of [...listeners]) {
        listener(next);
      }
    },
  };
};

type YjsHarness = {
  seed: Seed;
  serverDoc: Y.Doc;
  authority: CanonicalYjsAuthority;
  clientDocs: Record<ClientId, Y.Doc>;
  rooms: Record<ClientId, CanonicalYjsRoom>;
  conns: Record<ClientId, FakeConn>;
  unsubs: Record<ClientId, () => void>;
  opSeq: number;
  inFlightSubmits: Record<ClientId, number>;
  seenRevs: Record<ClientId, Set<number>>;
  maxSeenRev: Record<ClientId, number>;
  invalidRevCount: number;
  phantomAckCount: number;
  fatalErrorCount: number;
  foreignErrorsSeen: number;
  injectedForeignCount: number;
  resubscribe: (id: ClientId) => void;
};

type SyncDir = "a->s" | "s->a" | "b->s" | "s->b";

type Act =
  | { op: "submit"; client: ClientId }
  | { op: "grantLease"; client: ClientId }
  | { op: "sync"; dir: SyncDir }
  | { op: "setConnected"; client: ClientId; connected: boolean }
  | { op: "injectForeignJournal"; client: ClientId };

type Reply = { op: Act["op"]; ok: boolean };

type Snap = {
  authorityHeadRev: number;
  authorityJournalContiguous: boolean;
  clientAHeadRev: number;
  clientBHeadRev: number;
  clientAConnected: boolean;
  clientBConnected: boolean;
  inFlightA: number;
  inFlightB: number;
  invalidRevCount: number;
  phantomAckCount: number;
  fatalErrorCount: number;
  foreignErrorsSeen: number;
  injectedForeignCount: number;
};

const flushMicrotasks = async () => {
  for (let i = 0; i < 8; i += 1) {
    await Promise.resolve();
  }
};

const yjsRoomHost = host<YjsHarness, Act, Reply, Snap>({
  open: async () => {
    const seed = await loadSeed();
    const serverDoc = new Y.Doc();
    serverDoc.clientID = CANONICAL_YJS_AUTHORITY;

    const docA = new Y.Doc();
    docA.clientID = 101;
    const docB = new Y.Doc();
    docB.clientID = 102;

    const connA = makeConn();
    const connB = makeConn();

    let fatalErrorCount = 0;
    let foreignErrorsSeen = 0;
    const onRoomError = (error: CanonicalYjsRoomError) => {
      if (error.reason !== "foreignJournalEntry") {
        fatalErrorCount += 1;
      }
    };

    const served = serveCanonicalYjsRoom({
      doc: serverDoc,
      snapshot: SNAPSHOT,
      document: seed.document,
      onError: onRoomError,
    });
    if (served.isErr()) {
      throw served.error;
    }

    // Seed initial room metadata into both client docs.
    const initUpdate = Y.encodeStateAsUpdate(serverDoc);
    Y.applyUpdate(docA, initUpdate);
    Y.applyUpdate(docB, initUpdate);

    const roomA = openCanonicalYjsRoom({
      doc: docA,
      snapshot: SNAPSHOT,
      connection: connA.conn,
      onError: (error) => {
        if (error.reason === "foreignJournalEntry") {
          foreignErrorsSeen += 1;
        } else {
          fatalErrorCount += 1;
        }
      },
    });
    const roomB = openCanonicalYjsRoom({
      doc: docB,
      snapshot: SNAPSHOT,
      connection: connB.conn,
      onError: (error) => {
        if (error.reason !== "foreignJournalEntry") {
          fatalErrorCount += 1;
        }
      },
    });

    const seenRevs: Record<ClientId, Set<number>> = {
      a: new Set(),
      b: new Set(),
    };
    const maxSeenRev: Record<ClientId, number> = { a: 0, b: 0 };
    let invalidRevCount = 0;

    const subscribeClient = (id: ClientId, room: CanonicalYjsRoom) =>
      room.subscribe(maxSeenRev[id], (batch) => {
        if (batch.revision < 1 || batch.revision > served.value.headRev) {
          invalidRevCount += 1;
        }
        seenRevs[id].add(batch.revision);
        if (batch.revision > maxSeenRev[id]) {
          maxSeenRev[id] = batch.revision;
        }
      });

    const unsubs: Record<ClientId, () => void> = {
      a: subscribeClient("a", roomA),
      b: subscribeClient("b", roomB),
    };

    const h: YjsHarness = {
      seed,
      serverDoc,
      authority: served.value,
      clientDocs: { a: docA, b: docB },
      rooms: { a: roomA, b: roomB },
      conns: { a: connA, b: connB },
      unsubs,
      opSeq: 1,
      inFlightSubmits: { a: 0, b: 0 },
      seenRevs,
      maxSeenRev,
      get invalidRevCount() {
        return invalidRevCount;
      },
      set invalidRevCount(v: number) {
        invalidRevCount = v;
      },
      phantomAckCount: 0,
      get fatalErrorCount() {
        return fatalErrorCount;
      },
      set fatalErrorCount(v: number) {
        fatalErrorCount = v;
      },
      get foreignErrorsSeen() {
        return foreignErrorsSeen;
      },
      set foreignErrorsSeen(v: number) {
        foreignErrorsSeen = v;
      },
      injectedForeignCount: 0,
      resubscribe: (id: ClientId) => {
        unsubs[id]();
        unsubs[id] = subscribeClient(id, id === "a" ? roomA : roomB);
      },
    };
    await flushMicrotasks();
    return h;
  },
  act: async (h, a) => {
    if (a.op === "submit") {
      const room = h.rooms[a.client];
      const opId = `yjs-op-${String(h.opSeq++)}`;
      const batch: DocumentBatch = {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId,
        actor: `actor-${a.client}`,
        baseRev: room.headRev,
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: OP_STORIES.MAIN, blockId: h.seed.blockId, offset: 0 },
            text: a.client,
            runProps: {},
          },
        ],
      };
      h.inFlightSubmits[a.client] += 1;
      void room.submit(batch).then((outcome) => {
        h.inFlightSubmits[a.client] -= 1;
        if (outcome.type === "ack") {
          const found = h.authority.journal.some(
            (b) => b.opId === outcome.opId && b.revision === outcome.rev,
          );
          if (!found) {
            h.phantomAckCount += 1;
          }
        }
        return undefined;
      });
      await flushMicrotasks();
      return { op: "submit", ok: true };
    }

    if (a.op === "grantLease") {
      void h.rooms[a.client].grantIdLease(`actor-${a.client}`);
      await flushMicrotasks();
      return { op: "grantLease", ok: true };
    }

    if (a.op === "sync") {
      if (a.dir === "a->s") {
        Y.applyUpdate(h.serverDoc, Y.encodeStateAsUpdate(h.clientDocs.a));
      } else if (a.dir === "s->a") {
        Y.applyUpdate(h.clientDocs.a, Y.encodeStateAsUpdate(h.serverDoc));
      } else if (a.dir === "b->s") {
        Y.applyUpdate(h.serverDoc, Y.encodeStateAsUpdate(h.clientDocs.b));
      } else {
        Y.applyUpdate(h.clientDocs.b, Y.encodeStateAsUpdate(h.serverDoc));
      }
      await flushMicrotasks();
      return { op: "sync", ok: true };
    }

    if (a.op === "setConnected") {
      const wasConnected = h.rooms[a.client].connected;
      h.conns[a.client].set(a.connected);
      if (!wasConnected && a.connected) {
        h.resubscribe(a.client);
      }
      await flushMicrotasks();
      return { op: "setConnected", ok: true };
    }

    // Foreign client writes a bogus entry directly to the journal array.
    h.injectedForeignCount += 1;
    h.clientDocs[a.client].getArray("folio.canonical.journal").push([
      {
        type: "sequenced",
        batch: { forged: true },
      },
    ]);
    await flushMicrotasks();
    return { op: "injectForeignJournal", ok: true };
  },
  observe: (h) => {
    const journal = h.authority.journal;
    let contiguous = true;
    for (let i = 0; i < journal.length; i += 1) {
      if (journal.at(i)?.revision !== i + 1) {
        contiguous = false;
        break;
      }
    }
    return {
      authorityHeadRev: h.authority.headRev,
      authorityJournalContiguous: contiguous,
      clientAHeadRev: h.rooms.a.headRev,
      clientBHeadRev: h.rooms.b.headRev,
      clientAConnected: h.rooms.a.connected,
      clientBConnected: h.rooms.b.connected,
      inFlightA: h.inFlightSubmits.a,
      inFlightB: h.inFlightSubmits.b,
      invalidRevCount: h.invalidRevCount,
      phantomAckCount: h.phantomAckCount,
      fatalErrorCount: h.fatalErrorCount,
      foreignErrorsSeen: h.foreignErrorsSeen,
      injectedForeignCount: h.injectedForeignCount,
    };
  },
  close: (h) => {
    for (const id of CLIENT_IDS) {
      h.unsubs[id]();
      h.rooms[id].close();
      h.clientDocs[id].destroy();
    }
    h.authority.stop();
    h.serverDoc.destroy();
  },
});

export default test<Act, Record<string, never>, { yjs: typeof yjsRoomHost }>({
  id: "folio-canonical-yjs-room",
  maxSteps: 18,
  concurrency: 2,
  hosts: { yjs: yjsRoomHost },
  state: () => ({}),
  choices(w): Choice<Act>[] {
    const snap = w.snapshots.yjs;
    const out: Choice<Act>[] = [
      choice<Act>({ op: "submit", client: "a" }, 3),
      choice<Act>({ op: "submit", client: "b" }, 3),
      choice<Act>({ op: "grantLease", client: "a" }, 1),
      choice<Act>({ op: "grantLease", client: "b" }, 1),
      choice<Act>({ op: "sync", dir: "a->s" }, 3),
      choice<Act>({ op: "sync", dir: "s->a" }, 3),
      choice<Act>({ op: "sync", dir: "b->s" }, 3),
      choice<Act>({ op: "sync", dir: "s->b" }, 3),
      choice<Act>({ op: "injectForeignJournal", client: "a" }, 1),
    ];
    out.push(
      choice<Act>(
        { op: "setConnected", client: "a", connected: !snap.clientAConnected },
        1,
      ),
    );
    out.push(
      choice<Act>(
        { op: "setConnected", client: "b", connected: !snap.clientBConnected },
        1,
      ),
    );
    return out;
  },
  act(w, a) {
    w.hosts.yjs.send(a);
  },
  check(w) {
    const snap = w.snapshots.yjs;

    assert(
      snap.authorityJournalContiguous,
      "authority-journal-contiguous",
      "authority journal had duplicate or non-contiguous revisions",
    );
    expect(snap.fatalErrorCount, "no-fatal-yjs-room-error").toEqual(0);
    expect(snap.invalidRevCount, "subscriber-revisions-valid").toEqual(0);
    expect(snap.phantomAckCount, "acked-batch-in-authority-journal").toEqual(0);
    assert(
      snap.foreignErrorsSeen >= snap.injectedForeignCount,
      "foreign-journal-writes-detected",
      `injected ${snap.injectedForeignCount} foreign entries but only ${snap.foreignErrorsSeen} errors reported`,
    );

    // Neither client's headRev ever exceeds the authority's headRev (even after foreign journal writes).
    assert(
      snap.clientAHeadRev <= snap.authorityHeadRev,
      "clientA-headRev-bounded-by-authority",
      `clientA headRev ${snap.clientAHeadRev} > authority ${snap.authorityHeadRev}`,
    );
    assert(
      snap.clientBHeadRev <= snap.authorityHeadRev,
      "clientB-headRev-bounded-by-authority",
      `clientB headRev ${snap.clientBHeadRev} > authority ${snap.authorityHeadRev}`,
    );

    // Disconnected clients have no unsettled submissions.
    if (!snap.clientAConnected) {
      expect(snap.inFlightA, "disconnected-clientA-no-pending-submits").toEqual(
        0,
      );
    }
    if (!snap.clientBConnected) {
      expect(snap.inFlightB, "disconnected-clientB-no-pending-submits").toEqual(
        0,
      );
    }
  },
});
