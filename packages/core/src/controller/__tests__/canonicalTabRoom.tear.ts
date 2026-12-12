import {
  assert,
  type Choice,
  choice,
  expect,
  host,
  test,
} from "@anomaly/tear/mbt";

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
import type { CanonicalRoomRecord } from "../canonicalRoomAuthority";
import {
  type CanonicalTabChannel,
  type CanonicalTabEnvironment,
  type CanonicalTabJournal,
  type CanonicalTabRoom,
  openCanonicalTabRoom,
} from "../canonicalTabRoom";

type TabId = "tabA" | "tabB";
const TAB_IDS: readonly TabId[] = ["tabA", "tabB"];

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

type QueuedBroadcast = {
  from: TabId;
  to: TabId;
  payload: string;
  targetChannel: SimChannel;
};

type SimChannel = {
  tab: TabId;
  closed: boolean;
  listeners: Set<(message: unknown) => void>;
};

type LockWaiter = {
  signal: AbortSignal;
  lead: () => Promise<void>;
  resolve: () => void;
  reject: (err: unknown) => void;
  onAbort: () => void;
};

type TabRoomHarness = {
  seed: Seed;
  records: CanonicalRoomRecord[];
  term: number;
  maxTermSeen: number;
  termRegressed: boolean;
  failNextAppend: boolean;
  tabs: Record<TabId, CanonicalTabRoom | null>;
  channels: Record<TabId, SimChannel | null>;
  broadcastQueue: QueuedBroadcast[];
  lockHeld: boolean;
  lockWaiters: LockWaiter[];
  opSeq: number;
  inFlightSubmits: number;
  ackedByOpId: Map<string, number>;
  phantomAckCount: number;
  openTab: (tab: TabId) => void;
  pumpLocks: () => void;
};

type Act =
  | { op: "deliverBroadcast"; from: TabId }
  | { op: "submit"; tab: TabId }
  | { op: "grantLease"; tab: TabId }
  | { op: "failNextAppend" }
  | { op: "closeTab"; tab: TabId }
  | { op: "reopenTab"; tab: TabId };

type Reply = { op: Act["op"]; ok: boolean };

type Snap = {
  term: number;
  termRegressed: boolean;
  journalHeadRev: number;
  journalRevisionsContiguous: boolean;
  phantomAckCount: number;
  inFlightSubmits: number;
  pendingFromA: number;
  pendingFromB: number;
  tabAOpen: boolean;
  tabBOpen: boolean;
  tabALeading: boolean;
  tabBLeading: boolean;
  tabAConnected: boolean;
  tabBConnected: boolean;
  tabAHeadRev: number;
  tabBHeadRev: number;
};

const flushMicrotasks = async () => {
  for (let i = 0; i < 12; i += 1) {
    await Promise.resolve();
  }
};

const tabRoomHost = host<TabRoomHarness, Act, Reply, Snap>({
  open: async () => {
    const seed = await loadSeed();

    const h: TabRoomHarness = {
      seed,
      records: [],
      term: 0,
      maxTermSeen: 0,
      termRegressed: false,
      failNextAppend: false,
      tabs: { tabA: null, tabB: null },
      channels: { tabA: null, tabB: null },
      broadcastQueue: [],
      lockHeld: false,
      lockWaiters: [],
      opSeq: 1,
      inFlightSubmits: 0,
      ackedByOpId: new Map(),
      phantomAckCount: 0,
      openTab: () => {},
      pumpLocks: () => {},
    };

    const pumpLocks = () => {
      if (h.lockHeld) return;
      while (h.lockWaiters.length > 0) {
        const next = h.lockWaiters.shift();
        if (next === undefined) return;
        next.signal.removeEventListener("abort", next.onAbort);
        if (next.signal.aborted) {
          next.reject(new Error("aborted"));
          continue;
        }
        h.lockHeld = true;
        void next.lead().then(
          () => {
            h.lockHeld = false;
            next.resolve();
            pumpLocks();
            return undefined;
          },
          (err: unknown) => {
            h.lockHeld = false;
            next.reject(err);
            pumpLocks();
            return undefined;
          },
        );
        return;
      }
    };
    h.pumpLocks = pumpLocks;

    const journal: CanonicalTabJournal = {
      load: async () => {
        await Promise.resolve();
        return { records: [...h.records], term: h.term };
      },
      storeTerm: async (nextTerm) => {
        await Promise.resolve();
        if (nextTerm < h.maxTermSeen) {
          h.termRegressed = true;
        }
        h.maxTermSeen = Math.max(h.maxTermSeen, nextTerm);
        h.term = nextTerm;
      },
      append: async (added) => {
        await Promise.resolve();
        if (h.failNextAppend) {
          h.failNextAppend = false;
          throw new Error("simulated journal append failure");
        }
        h.records.push(...added);
      },
    };

    const makeEnv = (tab: TabId): CanonicalTabEnvironment => ({
      openChannel: (): CanonicalTabChannel => {
        const ch: SimChannel = {
          tab,
          closed: false,
          listeners: new Set(),
        };
        h.channels[tab] = ch;
        return {
          post: (message: string) => {
            const other: TabId = tab === "tabA" ? "tabB" : "tabA";
            const peer = h.channels[other];
            if (peer !== null && !peer.closed) {
              h.broadcastQueue.push({
                from: tab,
                to: other,
                payload: message,
                targetChannel: peer,
              });
            }
          },
          onMessage: (listener) => {
            ch.listeners.add(listener);
            return () => {
              ch.listeners.delete(listener);
            };
          },
          close: () => {
            ch.closed = true;
            if (h.channels[tab] === ch) {
              h.channels[tab] = null;
            }
          },
        };
      },
      requestLock: (_name, signal, lead) =>
        new Promise<void>((resolve, reject) => {
          if (signal.aborted) {
            reject(new Error("aborted"));
            return;
          }
          const waiter: LockWaiter = {
            signal,
            lead,
            resolve,
            reject,
            onAbort: () => {
              const idx = h.lockWaiters.indexOf(waiter);
              if (idx !== -1) {
                h.lockWaiters.splice(idx, 1);
                reject(new Error("aborted"));
              }
            },
          };
          signal.addEventListener("abort", waiter.onAbort, { once: true });
          h.lockWaiters.push(waiter);
          pumpLocks();
        }),
    });

    h.openTab = (tab: TabId) => {
      if (h.tabs[tab] !== null) return;
      h.tabs[tab] = openCanonicalTabRoom({
        room: "tear-tab-room",
        snapshot: "snap-tear-tab",
        document: h.seed.document,
        journal,
        environment: makeEnv(tab),
        presenceRefreshMs: 0,
      });
    };

    h.openTab("tabA");
    h.openTab("tabB");
    await flushMicrotasks();
    return h;
  },
  act: async (h, a) => {
    if (a.op === "deliverBroadcast") {
      const idx = h.broadcastQueue.findIndex((m) => m.from === a.from);
      if (idx === -1) return { op: "deliverBroadcast", ok: false };
      const [msg] = h.broadcastQueue.splice(idx, 1);
      if (msg === undefined) return { op: "deliverBroadcast", ok: false };
      if (!msg.targetChannel.closed) {
        for (const listener of [...msg.targetChannel.listeners]) {
          listener(msg.payload);
        }
      }
      await flushMicrotasks();
      return { op: "deliverBroadcast", ok: true };
    }

    if (a.op === "submit") {
      const room = h.tabs[a.tab];
      if (room === null) return { op: "submit", ok: false };
      const opId = `op-${String(h.opSeq++)}`;
      const batch: DocumentBatch = {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId,
        actor: a.tab,
        baseRev: room.headRev,
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: OP_STORIES.MAIN, blockId: h.seed.blockId, offset: 0 },
            text: "a",
            runProps: {},
          },
        ],
      };
      h.inFlightSubmits += 1;
      void room.submit(batch).then((outcome) => {
        h.inFlightSubmits -= 1;
        if (outcome.type === "ack") {
          h.ackedByOpId.set(outcome.opId, outcome.rev);
          const recorded = h.records.some(
            (r) =>
              r.type === "sequenced" &&
              r.batch.opId === outcome.opId &&
              r.batch.revision === outcome.rev,
          );
          if (!recorded) {
            h.phantomAckCount += 1;
          }
        }
        return undefined;
      });
      await flushMicrotasks();
      return { op: "submit", ok: true };
    }

    if (a.op === "grantLease") {
      const room = h.tabs[a.tab];
      if (room === null) return { op: "grantLease", ok: false };
      void room.grantIdLease(a.tab);
      await flushMicrotasks();
      return { op: "grantLease", ok: true };
    }

    if (a.op === "failNextAppend") {
      h.failNextAppend = true;
      return { op: "failNextAppend", ok: true };
    }

    if (a.op === "closeTab") {
      const room = h.tabs[a.tab];
      if (room === null) return { op: "closeTab", ok: false };
      room.close();
      h.tabs[a.tab] = null;
      await flushMicrotasks();
      return { op: "closeTab", ok: true };
    }

    if (h.tabs[a.tab] !== null) return { op: "reopenTab", ok: false };
    h.openTab(a.tab);
    await flushMicrotasks();
    return { op: "reopenTab", ok: true };
  },
  observe: (h) => {
    const seqRevs = h.records
      .filter((r) => r.type === "sequenced")
      .map((r) => r.batch.revision);
    let contiguous = true;
    for (let i = 0; i < seqRevs.length; i += 1) {
      if (seqRevs.at(i) !== i + 1) {
        contiguous = false;
        break;
      }
    }
    return {
      term: h.term,
      termRegressed: h.termRegressed,
      journalHeadRev: seqRevs.length,
      journalRevisionsContiguous: contiguous,
      phantomAckCount: h.phantomAckCount,
      inFlightSubmits: h.inFlightSubmits,
      pendingFromA: h.broadcastQueue.filter((m) => m.from === "tabA").length,
      pendingFromB: h.broadcastQueue.filter((m) => m.from === "tabB").length,
      tabAOpen: h.tabs.tabA !== null,
      tabBOpen: h.tabs.tabB !== null,
      tabALeading: h.tabs.tabA?.leading ?? false,
      tabBLeading: h.tabs.tabB?.leading ?? false,
      tabAConnected: h.tabs.tabA?.connected ?? false,
      tabBConnected: h.tabs.tabB?.connected ?? false,
      tabAHeadRev: h.tabs.tabA?.headRev ?? 0,
      tabBHeadRev: h.tabs.tabB?.headRev ?? 0,
    };
  },
  close: async (h) => {
    for (const tab of TAB_IDS) {
      h.tabs[tab]?.close();
      h.tabs[tab] = null;
    }
    await flushMicrotasks();
  },
});

export default test<Act, Record<string, never>, { room: typeof tabRoomHost }>({
  id: "folio-canonical-tab-room",
  maxSteps: 18,
  concurrency: 2,
  hosts: { room: tabRoomHost },
  state: () => ({}),
  choices(w): Choice<Act>[] {
    const snap = w.snapshots.room;
    const out: Choice<Act>[] = [choice<Act>({ op: "failNextAppend" }, 1)];
    if (snap.pendingFromA > 0) {
      out.push(choice<Act>({ op: "deliverBroadcast", from: "tabA" }, 4));
    }
    if (snap.pendingFromB > 0) {
      out.push(choice<Act>({ op: "deliverBroadcast", from: "tabB" }, 4));
    }
    for (const tab of TAB_IDS) {
      const open = tab === "tabA" ? snap.tabAOpen : snap.tabBOpen;
      if (open) {
        out.push(choice<Act>({ op: "submit", tab }, 3));
        out.push(choice<Act>({ op: "grantLease", tab }, 1));
        out.push(choice<Act>({ op: "closeTab", tab }, 1));
      } else {
        out.push(choice<Act>({ op: "reopenTab", tab }, 2));
      }
    }
    return out;
  },
  act(w, a) {
    w.hosts.room.send(a);
  },
  check(w) {
    const snap = w.snapshots.room;

    assert(
      !(snap.tabALeading && snap.tabBLeading),
      "at-most-one-leader",
      "both tabA and tabB reported leading simultaneously",
    );
    assert(
      !snap.termRegressed,
      "monotonic-journal-term",
      "journal leadership term regressed",
    );
    assert(
      snap.journalRevisionsContiguous,
      "journal-revisions-contiguous",
      "sequenced journal records had duplicate or non-contiguous revisions",
    );
    expect(snap.phantomAckCount, "acked-batch-durably-in-journal").toEqual(0);

    // At rest with all messages delivered and both tabs open & connected, both agree with the journal headRev.
    if (
      snap.pendingFromA === 0 &&
      snap.pendingFromB === 0 &&
      snap.inFlightSubmits === 0 &&
      snap.tabAOpen &&
      snap.tabBOpen &&
      snap.tabAConnected &&
      snap.tabBConnected
    ) {
      expect(snap.tabAHeadRev, "tabA-converged-to-journal").toEqual(
        snap.journalHeadRev,
      );
      expect(snap.tabBHeadRev, "tabB-converged-to-journal").toEqual(
        snap.journalHeadRev,
      );
    }
  },
});
