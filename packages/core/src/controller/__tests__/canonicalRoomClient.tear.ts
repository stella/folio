import {
  assert,
  type Choice,
  choice,
  expect,
  host,
  test,
} from "@anomaly/tear/mbt";
import { Result } from "better-result";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentBatch,
  ID_LEASE_KINDS,
  type IdLease,
  type IdLeaseKind,
  type IdLeaseRefusal,
  OP_STORIES,
} from "@stll/docx-core/ops";

import type { CanonicalPresenceState } from "../canonicalPresence";
import {
  type CanonicalRoomClient,
  createCanonicalRoomClient,
} from "../canonicalRoomClient";
import type { CanonicalRoomSubmission } from "../canonicalRoomTransport";
import {
  type CanonicalRoomFrame,
  encodeLeaseGrant,
  encodeLeaseRenewal,
  encodeRoomSubmission,
} from "../canonicalRoomWire";

const SNAPSHOT = "snap-tear-client";
const SELF_ID = "client-a";
const PEER_ID = "peer-b";

const makeBatch = (opId: string, baseRev: number): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: SELF_ID,
  baseRev,
  ops: [
    {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "p1", offset: 0 },
      text: "x",
      runProps: {},
    },
  ],
});

type PendingSubmit = {
  opId: string;
  term: number;
  settled: CanonicalRoomSubmission | null;
};

type PendingLease = {
  ordinal: number;
  request: string;
  kind: IdLeaseKind | undefined;
  sentTerms: number[];
  settled: boolean;
};

type ClientHarness = {
  client: CanonicalRoomClient;
  posted: CanonicalRoomFrame[];
  invalidCount: number;
  opSeq: number;
  leaseSeq: number;
  pendingSubmits: PendingSubmit[];
  pendingLeases: PendingLease[];
  totalLeaseRequests: number;
  validLeaseAnswers: number;
  inFlightLeases: number;
  connectionHistory: boolean[];
  peerClockSeen: number | null;
  peerClockRegressed: boolean;
  closed: boolean;
  staleTermSettledSubmit: number;
  staleTermSettledLease: number;
  unfollowedLeftPendingSubmit: number;
  closedLeftPendingLease: number;
};

type Act =
  | { op: "announceLeader"; term: 1 | 2 | 3; headRev: 0 | 1 | 2 }
  | { op: "submit" }
  | { op: "answerSubmit"; opId: string; term: 1 | 2 | 3; ack: boolean }
  | { op: "requestLease"; renew: boolean }
  | { op: "answerLease"; ordinal: number; term: 1 | 2 | 3; malformed: boolean }
  | { op: "unfollow"; forgetTerm: boolean }
  | { op: "peerPresence"; clock: 1 | 2 | 3 }
  | { op: "close" };

type Reply = { op: Act["op"]; ok: boolean };

type Snap = {
  term: number;
  connected: boolean;
  headRev: number;
  closed: boolean;
  unsettledSubmitOpIds: string[];
  unsettledLeaseOrdinals: number[];
  totalLeaseRequests: number;
  validLeaseAnswers: number;
  inFlightLeases: number;
  invalidCount: number;
  peerClockRegressed: boolean;
  staleTermSettledSubmit: number;
  staleTermSettledLease: number;
  unfollowedLeftPendingSubmit: number;
  closedLeftPendingLease: number;
};

const flushMicrotasks = async () => {
  for (let i = 0; i < 6; i += 1) {
    await Promise.resolve();
  }
};

const roomClientHost = host<ClientHarness, Act, Reply, Snap>({
  open: () => {
    const posted: CanonicalRoomFrame[] = [];
    const pendingSubmits: PendingSubmit[] = [];
    const pendingLeases: PendingLease[] = [];
    const connectionHistory: boolean[] = [];

    const state: Omit<ClientHarness, "client"> = {
      posted,
      invalidCount: 0,
      opSeq: 1,
      leaseSeq: 1,
      pendingSubmits,
      pendingLeases,
      totalLeaseRequests: 0,
      validLeaseAnswers: 0,
      inFlightLeases: 0,
      connectionHistory,
      peerClockSeen: null,
      peerClockRegressed: false,
      closed: false,
      staleTermSettledSubmit: 0,
      staleTermSettledLease: 0,
      unfollowedLeftPendingSubmit: 0,
      closedLeftPendingLease: 0,
    };

    const client = createCanonicalRoomClient({
      snapshot: SNAPSHOT,
      self: SELF_ID,
      presenceRefreshMs: 0,
      post: (frame) => {
        posted.push(frame);
        if (frame.type === "lease") {
          const existing = pendingLeases.find(
            (l) => l.request === frame.request,
          );
          if (existing !== undefined) {
            existing.sentTerms.push(frame.term);
          } else {
            pendingLeases.push({
              ordinal: state.leaseSeq++,
              request: frame.request,
              kind: frame.kind,
              sentTerms: [frame.term],
              settled: false,
            });
          }
        }
      },
      onInvalid: () => {
        state.invalidCount += 1;
      },
    });

    client.transport.onConnection((connected) => {
      connectionHistory.push(connected);
    });

    client.transport.presence.subscribe((peer, presenceState) => {
      if (peer !== PEER_ID) return;
      if (presenceState === null) {
        state.peerClockSeen = null;
        return;
      }
      if (
        typeof presenceState === "object" &&
        "clock" in presenceState &&
        typeof presenceState.clock === "number"
      ) {
        if (
          state.peerClockSeen !== null &&
          presenceState.clock <= state.peerClockSeen
        ) {
          state.peerClockRegressed = true;
        }
        state.peerClockSeen = presenceState.clock;
      }
    });

    return {
      client,
      posted,
      get invalidCount() {
        return state.invalidCount;
      },
      set invalidCount(val: number) {
        state.invalidCount = val;
      },
      get opSeq() {
        return state.opSeq;
      },
      set opSeq(val: number) {
        state.opSeq = val;
      },
      get leaseSeq() {
        return state.leaseSeq;
      },
      set leaseSeq(val: number) {
        state.leaseSeq = val;
      },
      pendingSubmits,
      pendingLeases,
      get totalLeaseRequests() {
        return state.totalLeaseRequests;
      },
      set totalLeaseRequests(val: number) {
        state.totalLeaseRequests = val;
      },
      get validLeaseAnswers() {
        return state.validLeaseAnswers;
      },
      set validLeaseAnswers(val: number) {
        state.validLeaseAnswers = val;
      },
      get inFlightLeases() {
        return state.inFlightLeases;
      },
      set inFlightLeases(val: number) {
        state.inFlightLeases = val;
      },
      connectionHistory,
      get peerClockSeen() {
        return state.peerClockSeen;
      },
      set peerClockSeen(val: number | null) {
        state.peerClockSeen = val;
      },
      get peerClockRegressed() {
        return state.peerClockRegressed;
      },
      set peerClockRegressed(val: boolean) {
        state.peerClockRegressed = val;
      },
      get closed() {
        return state.closed;
      },
      set closed(val: boolean) {
        state.closed = val;
      },
      get staleTermSettledSubmit() {
        return state.staleTermSettledSubmit;
      },
      set staleTermSettledSubmit(val: number) {
        state.staleTermSettledSubmit = val;
      },
      get staleTermSettledLease() {
        return state.staleTermSettledLease;
      },
      set staleTermSettledLease(val: number) {
        state.staleTermSettledLease = val;
      },
      get unfollowedLeftPendingSubmit() {
        return state.unfollowedLeftPendingSubmit;
      },
      set unfollowedLeftPendingSubmit(val: number) {
        state.unfollowedLeftPendingSubmit = val;
      },
      get closedLeftPendingLease() {
        return state.closedLeftPendingLease;
      },
      set closedLeftPendingLease(val: number) {
        state.closedLeftPendingLease = val;
      },
    };
  },
  act: async (h, a) => {
    if (a.op === "announceLeader") {
      h.client.receive({
        type: "leader",
        term: a.term,
        headRev: a.headRev,
      });
      await flushMicrotasks();
      return { op: "announceLeader", ok: true };
    }

    if (a.op === "submit") {
      const opId = `op-${String(h.opSeq++)}`;
      const entry: PendingSubmit = {
        opId,
        term: h.client.term,
        settled: null,
      };
      h.pendingSubmits.push(entry);
      void h.client.transport
        .submit(makeBatch(opId, h.client.transport.headRev))
        .then((outcome) => {
          entry.settled = outcome;
          return undefined;
        });
      await flushMicrotasks();
      return { op: "submit", ok: true };
    }

    if (a.op === "answerSubmit") {
      const entry = h.pendingSubmits.find(
        (s) => s.opId === a.opId && s.settled === null,
      );
      if (entry === undefined) return { op: "answerSubmit", ok: false };
      const isStale = !h.client.transport.connected || a.term !== h.client.term;
      const outcome: CanonicalRoomSubmission = a.ack
        ? { type: "ack", opId: a.opId, rev: h.client.transport.headRev + 1 }
        : { type: "disconnected", opId: a.opId };
      h.client.receive({
        type: "answer",
        term: a.term,
        to: SELF_ID,
        outcome: encodeRoomSubmission(outcome),
      });
      await flushMicrotasks();
      if (
        isStale &&
        entry.settled !== null &&
        entry.settled.type !== "disconnected"
      ) {
        h.staleTermSettledSubmit += 1;
      }
      return { op: "answerSubmit", ok: true };
    }

    if (a.op === "requestLease") {
      h.totalLeaseRequests += 1;
      h.inFlightLeases += 1;
      if (h.closed) {
        h.validLeaseAnswers += 1;
      }
      const promise: Promise<Result<unknown, IdLeaseRefusal>> = a.renew
        ? h.client.transport.renewIdLease(SELF_ID, ID_LEASE_KINDS.PARAGRAPH)
        : h.client.transport.grantIdLease(SELF_ID);
      void promise.then(() => {
        h.inFlightLeases -= 1;
        return undefined;
      });
      await flushMicrotasks();
      return { op: "requestLease", ok: true };
    }

    if (a.op === "answerLease") {
      const entry = h.pendingLeases.find(
        (l) => l.ordinal === a.ordinal && !l.settled,
      );
      if (entry === undefined) return { op: "answerLease", ok: false };
      const isStale = !h.client.transport.connected || a.term !== h.client.term;
      let answer: unknown;
      if (a.malformed) {
        answer = { bad: true };
      } else if (entry.kind === undefined) {
        answer = encodeLeaseGrant(
          Result.ok<IdLease, IdLeaseRefusal>({
            blocks: [
              { kind: ID_LEASE_KINDS.PARAGRAPH, start: 1, end: 8 },
              { kind: ID_LEASE_KINDS.REVISION, start: 1, end: 64 },
              { kind: ID_LEASE_KINDS.CONTROL, start: 1, end: 16 },
              { kind: ID_LEASE_KINDS.COMMENT, start: 1, end: 16 },
            ],
          }),
        );
      } else {
        answer = encodeLeaseRenewal(
          Result.ok({ kind: entry.kind, start: 9, end: 16 }),
        );
      }
      if (!isStale && !a.malformed && !h.closed) {
        entry.settled = true;
        h.validLeaseAnswers += 1;
      }
      h.client.receive({
        type: "leaseAnswer",
        term: a.term,
        to: SELF_ID,
        request: entry.request,
        answer,
      });
      await flushMicrotasks();
      return { op: "answerLease", ok: true };
    }

    if (a.op === "unfollow") {
      h.client.unfollow({ forgetTerm: a.forgetTerm });
      await flushMicrotasks();
      if (h.pendingSubmits.some((s) => s.settled === null)) {
        h.unfollowedLeftPendingSubmit += 1;
      }
      return { op: "unfollow", ok: true };
    }

    if (a.op === "peerPresence") {
      const presenceState: CanonicalPresenceState = {
        actor: PEER_ID,
        instance: "inst-1",
        clock: a.clock,
        user: { name: "Peer B", color: "#3b82f6" },
        rev: h.client.transport.headRev,
        selection: null,
      };
      h.client.receive({
        type: "presence",
        from: PEER_ID,
        state: presenceState,
      });
      await flushMicrotasks();
      return { op: "peerPresence", ok: true };
    }

    h.closed = true;
    h.validLeaseAnswers = h.totalLeaseRequests;
    h.client.close();
    await flushMicrotasks();
    if (h.inFlightLeases > 0) {
      h.closedLeftPendingLease += 1;
    }
    if (h.pendingSubmits.some((s) => s.settled === null)) {
      h.unfollowedLeftPendingSubmit += 1;
    }
    return { op: "close", ok: true };
  },
  observe: (h) => ({
    term: h.client.term,
    connected: h.client.transport.connected,
    headRev: h.client.transport.headRev,
    closed: h.closed,
    unsettledSubmitOpIds: h.pendingSubmits
      .filter((s) => s.settled === null)
      .map((s) => s.opId),
    unsettledLeaseOrdinals: h.pendingLeases
      .filter((l) => !l.settled)
      .map((l) => l.ordinal),
    totalLeaseRequests: h.totalLeaseRequests,
    validLeaseAnswers: h.validLeaseAnswers,
    inFlightLeases: h.inFlightLeases,
    invalidCount: h.invalidCount,
    peerClockRegressed: h.peerClockRegressed,
    staleTermSettledSubmit: h.staleTermSettledSubmit,
    staleTermSettledLease: h.staleTermSettledLease,
    unfollowedLeftPendingSubmit: h.unfollowedLeftPendingSubmit,
    closedLeftPendingLease: h.closedLeftPendingLease,
  }),
  close: (h) => {
    h.client.close();
  },
});

export default test<
  Act,
  Record<string, never>,
  { client: typeof roomClientHost }
>({
  id: "folio-canonical-room-client",
  maxSteps: 18,
  concurrency: 2,
  hosts: { client: roomClientHost },
  state: () => ({}),
  choices(w): Choice<Act>[] {
    const snap = w.snapshots.client;
    const out: Choice<Act>[] = [
      choice<Act>({ op: "announceLeader", term: 1, headRev: 0 }, 2),
      choice<Act>({ op: "announceLeader", term: 2, headRev: 1 }, 2),
      choice<Act>({ op: "announceLeader", term: 3, headRev: 2 }, 2),
      choice<Act>({ op: "submit" }, 3),
      choice<Act>({ op: "requestLease", renew: false }, 2),
      choice<Act>({ op: "requestLease", renew: true }, 1),
      choice<Act>({ op: "unfollow", forgetTerm: false }, 2),
      choice<Act>({ op: "unfollow", forgetTerm: true }, 1),
      choice<Act>({ op: "peerPresence", clock: 1 }, 1),
      choice<Act>({ op: "peerPresence", clock: 2 }, 1),
      choice<Act>({ op: "peerPresence", clock: 3 }, 1),
    ];
    if (!snap.closed) {
      out.push(choice<Act>({ op: "close" }, 1));
    }
    for (const opId of snap.unsettledSubmitOpIds) {
      out.push(
        choice<Act>({ op: "answerSubmit", opId, term: 1, ack: true }, 2),
      );
      out.push(
        choice<Act>({ op: "answerSubmit", opId, term: 2, ack: true }, 2),
      );
      out.push(
        choice<Act>({ op: "answerSubmit", opId, term: 3, ack: false }, 1),
      );
    }
    for (const ordinal of snap.unsettledLeaseOrdinals) {
      out.push(
        choice<Act>(
          { op: "answerLease", ordinal, term: 1, malformed: false },
          2,
        ),
      );
      out.push(
        choice<Act>(
          { op: "answerLease", ordinal, term: 2, malformed: false },
          2,
        ),
      );
      out.push(
        choice<Act>(
          { op: "answerLease", ordinal, term: 3, malformed: true },
          1,
        ),
      );
    }
    return out;
  },
  act(w, a) {
    w.hosts.client.send(a);
  },
  check(w) {
    const snap = w.snapshots.client;

    if (snap.closed) {
      expect(snap.connected, "closed-client-never-connected").toEqual(false);
      expect(
        snap.unsettledSubmitOpIds.length,
        "closed-client-no-pending-submits",
      ).toEqual(0);
      expect(snap.inFlightLeases, "closed-client-no-pending-leases").toEqual(0);
    }
    if (!snap.connected) {
      expect(
        snap.unsettledSubmitOpIds.length,
        "disconnected-client-no-pending-submits",
      ).toEqual(0);
    }
    expect(
      snap.staleTermSettledSubmit,
      "stale-term-never-settles-submit",
    ).toEqual(0);
    assert(
      snap.totalLeaseRequests - snap.inFlightLeases <= snap.validLeaseAnswers,
      "stale-or-malformed-never-settles-lease",
      `settled ${snap.totalLeaseRequests - snap.inFlightLeases} leases but only ${snap.validLeaseAnswers} valid answers`,
    );
    expect(
      snap.unfollowedLeftPendingSubmit,
      "unfollow-settles-every-submit",
    ).toEqual(0);
    expect(snap.closedLeftPendingLease, "close-settles-every-lease").toEqual(0);
    assert(
      !snap.peerClockRegressed,
      "peer-presence-clock-never-regresses",
      "peer presence went backwards to an older clock",
    );
  },
});
