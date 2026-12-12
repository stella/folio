import {
  assert,
  type Choice,
  choice,
  expect,
  host,
  test,
} from "@anomaly/tear/mbt";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  type AcquiredLease,
  acquireLease,
  adoptLease,
  readLease,
} from "../lock";

type Actor = "a" | "b";
const ACTORS: readonly Actor[] = ["a", "b"];

type LockHarness = {
  root: string;
  documentPath: string;
  nowMs: number;
  txSeq: number;
  handles: Record<Actor, AcquiredLease | null>;
  /** The actor + token we expect to currently own the lock on disk, or null if free. */
  expectedOwner: {
    actor: Actor;
    token: string;
    leaseMs: number;
    expiresAtMs: number;
  } | null;
  liveAcquireUnexpectedlySucceeded: number;
  expiredAcquireUnexpectedlyFailed: number;
  forcedAcquireFailed: number;
  staleVerifySucceeded: number;
  staleRenewSucceeded: number;
  activeRenewFailed: number;
  staleReleaseDeletedActive: number;
  adoptedReleaseDeletedActive: number;
  validAdoptFailed: number;
  staleAdoptSucceeded: number;
  activeVerifyFailed: number;
};

type Act =
  | { op: "acquire"; actor: Actor; force: boolean; leaseMs: 1000 | 5000 }
  | { op: "verify"; actor: Actor }
  | { op: "renew"; actor: Actor }
  | { op: "release"; actor: Actor }
  | { op: "adoptRelease"; actor: Actor }
  | { op: "advanceClock"; deltaMs: 500 | 2000 | 6000 };

type Reply = { op: Act["op"]; ok: boolean };

type Snap = {
  nowMs: number;
  hasHandleA: boolean;
  hasHandleB: boolean;
  expectedOwnerActor: Actor | null;
  expectedExpired: boolean;
  diskState: "free" | "held" | "unreadable";
  diskTokenMatchesExpected: boolean;
  liveAcquireUnexpectedlySucceeded: number;
  expiredAcquireUnexpectedlyFailed: number;
  forcedAcquireFailed: number;
  staleVerifySucceeded: number;
  staleRenewSucceeded: number;
  activeRenewFailed: number;
  staleReleaseDeletedActive: number;
  adoptedReleaseDeletedActive: number;
  validAdoptFailed: number;
  staleAdoptSucceeded: number;
  activeVerifyFailed: number;
};

const BASE_TIME_MS = Date.UTC(2026, 0, 1, 0, 0, 0);

const lockHost = host<LockHarness, Act, Reply, Snap>({
  open: async () => {
    const root = await mkdtemp(path.join(tmpdir(), "folio-lock-tear-"));
    const documentPath = path.join(root, "contract.docx");
    await writeFile(documentPath, "stub");
    return {
      root,
      documentPath,
      nowMs: BASE_TIME_MS,
      txSeq: 1,
      handles: { a: null, b: null },
      expectedOwner: null,
      liveAcquireUnexpectedlySucceeded: 0,
      expiredAcquireUnexpectedlyFailed: 0,
      forcedAcquireFailed: 0,
      staleVerifySucceeded: 0,
      staleRenewSucceeded: 0,
      activeRenewFailed: 0,
      staleReleaseDeletedActive: 0,
      adoptedReleaseDeletedActive: 0,
      validAdoptFailed: 0,
      staleAdoptSucceeded: 0,
      activeVerifyFailed: 0,
    };
  },
  act: async (h, a) => {
    if (a.op === "advanceClock") {
      h.nowMs += a.deltaMs;
      return { op: "advanceClock", ok: true };
    }

    if (a.op === "acquire") {
      const now = new Date(h.nowMs);
      const wasLive =
        h.expectedOwner !== null && h.nowMs < h.expectedOwner.expiresAtMs;
      const wasExpired =
        h.expectedOwner !== null && h.nowMs >= h.expectedOwner.expiresAtMs;
      const res = await acquireLease({
        documentPath: h.documentPath,
        txId: `tx-${String(h.txSeq++)}`,
        owner: `actor-${a.actor}`,
        force: a.force,
        leaseMs: a.leaseMs,
        now,
      });
      if (res.isOk()) {
        if (!a.force && wasLive) {
          h.liveAcquireUnexpectedlySucceeded += 1;
        }
        h.handles[a.actor] = res.value;
        h.expectedOwner = {
          actor: a.actor,
          token: res.value.holder.token,
          leaseMs: a.leaseMs,
          expiresAtMs: h.nowMs + a.leaseMs,
        };
        return { op: "acquire", ok: true };
      }
      if (a.force) {
        h.forcedAcquireFailed += 1;
      } else if (wasExpired || h.expectedOwner === null) {
        h.expiredAcquireUnexpectedlyFailed += 1;
      }
      return { op: "acquire", ok: false };
    }

    if (a.op === "verify") {
      const handle = h.handles[a.actor];
      if (handle === null) return { op: "verify", ok: false };
      const isCurrent =
        h.expectedOwner !== null &&
        h.expectedOwner.token === handle.holder.token;
      const res = await handle.verify();
      if (isCurrent && res.isErr()) {
        h.activeVerifyFailed += 1;
      }
      if (!isCurrent && res.isOk()) {
        h.staleVerifySucceeded += 1;
      }
      return { op: "verify", ok: res.isOk() };
    }

    if (a.op === "renew") {
      const handle = h.handles[a.actor];
      if (handle === null) return { op: "renew", ok: false };
      const isCurrent =
        h.expectedOwner !== null &&
        h.expectedOwner.token === handle.holder.token;
      const res = await handle.renew(new Date(h.nowMs));
      if (isCurrent && h.expectedOwner !== null) {
        if (res.isOk()) {
          h.expectedOwner.expiresAtMs = h.nowMs + h.expectedOwner.leaseMs;
        } else {
          h.activeRenewFailed += 1;
        }
      }
      if (!isCurrent && res.isOk()) {
        h.staleRenewSucceeded += 1;
      }
      return { op: "renew", ok: res.isOk() };
    }

    if (a.op === "adoptRelease") {
      const handle = h.handles[a.actor];
      if (handle === null) return { op: "adoptRelease", ok: false };
      const isCurrent =
        h.expectedOwner !== null &&
        h.expectedOwner.token === handle.holder.token;
      const adopted = await adoptLease(h.documentPath, handle.holder.token);
      if (adopted.isErr()) {
        if (isCurrent) {
          h.validAdoptFailed += 1;
        }
        return { op: "adoptRelease", ok: false };
      }
      if (!isCurrent) {
        h.staleAdoptSucceeded += 1;
      }
      await adopted.value.release();
      if (isCurrent) {
        const after = await readLease(h.documentPath);
        if (
          after.type !== "held" ||
          after.holder.token !== handle.holder.token
        ) {
          h.adoptedReleaseDeletedActive += 1;
        }
      }
      return { op: "adoptRelease", ok: true };
    }

    const handle = h.handles[a.actor];
    if (handle === null) return { op: "release", ok: false };
    const isCurrent =
      h.expectedOwner !== null && h.expectedOwner.token === handle.holder.token;
    await handle.release();
    if (isCurrent) {
      h.expectedOwner = null;
      h.handles[a.actor] = null;
    } else if (h.expectedOwner !== null) {
      const after = await readLease(h.documentPath);
      if (
        after.type !== "held" ||
        after.holder.token !== h.expectedOwner.token
      ) {
        h.staleReleaseDeletedActive += 1;
      }
    }
    return { op: "release", ok: true };
  },
  observe: async (h) => {
    const disk = await readLease(h.documentPath);
    const diskTokenMatchesExpected =
      h.expectedOwner === null
        ? disk.type === "free"
        : disk.type === "held" && disk.holder.token === h.expectedOwner.token;
    return {
      nowMs: h.nowMs,
      hasHandleA: h.handles.a !== null,
      hasHandleB: h.handles.b !== null,
      expectedOwnerActor: h.expectedOwner?.actor ?? null,
      expectedExpired:
        h.expectedOwner !== null && h.nowMs >= h.expectedOwner.expiresAtMs,
      diskState: disk.type,
      diskTokenMatchesExpected,
      liveAcquireUnexpectedlySucceeded: h.liveAcquireUnexpectedlySucceeded,
      expiredAcquireUnexpectedlyFailed: h.expiredAcquireUnexpectedlyFailed,
      forcedAcquireFailed: h.forcedAcquireFailed,
      staleVerifySucceeded: h.staleVerifySucceeded,
      staleRenewSucceeded: h.staleRenewSucceeded,
      activeRenewFailed: h.activeRenewFailed,
      staleReleaseDeletedActive: h.staleReleaseDeletedActive,
      adoptedReleaseDeletedActive: h.adoptedReleaseDeletedActive,
      validAdoptFailed: h.validAdoptFailed,
      staleAdoptSucceeded: h.staleAdoptSucceeded,
      activeVerifyFailed: h.activeVerifyFailed,
    };
  },
  close: async (h) => {
    await rm(h.root, { recursive: true, force: true });
  },
});

export default test<Act, Record<string, never>, { lock: typeof lockHost }>({
  id: "folio-cli-lock",
  maxSteps: 18,
  hosts: { lock: lockHost },
  state: () => ({}),
  choices(w): Choice<Act>[] {
    const snap = w.snapshots.lock;
    const out: Choice<Act>[] = [
      choice<Act>({ op: "advanceClock", deltaMs: 500 }, 2),
      choice<Act>({ op: "advanceClock", deltaMs: 2000 }, 2),
      choice<Act>({ op: "advanceClock", deltaMs: 6000 }, 1),
    ];
    for (const actor of ACTORS) {
      out.push(
        choice<Act>({ op: "acquire", actor, force: false, leaseMs: 1000 }, 3),
      );
      out.push(
        choice<Act>({ op: "acquire", actor, force: true, leaseMs: 5000 }, 2),
      );
      const hasHandle = actor === "a" ? snap.hasHandleA : snap.hasHandleB;
      if (hasHandle) {
        out.push(choice<Act>({ op: "verify", actor }, 2));
        out.push(choice<Act>({ op: "renew", actor }, 2));
        out.push(choice<Act>({ op: "release", actor }, 2));
        out.push(choice<Act>({ op: "adoptRelease", actor }, 1));
      }
    }
    return out;
  },
  act(w, a) {
    w.hosts.lock.send(a);
  },
  check(w) {
    const snap = w.snapshots.lock;

    assert(
      snap.diskTokenMatchesExpected,
      "disk-lock-matches-model",
      "lock file on disk diverged from expected lease owner",
    );
    expect(
      snap.liveAcquireUnexpectedlySucceeded,
      "live-lease-blocks-non-forced-acquire",
    ).toEqual(0);
    expect(
      snap.expiredAcquireUnexpectedlyFailed,
      "expired-lease-allows-non-forced-acquire",
    ).toEqual(0);
    expect(snap.forcedAcquireFailed, "forced-acquire-always-succeeds").toEqual(
      0,
    );
    expect(snap.staleVerifySucceeded, "stale-holder-cannot-verify").toEqual(0);
    expect(snap.staleRenewSucceeded, "stale-holder-cannot-renew").toEqual(0);
    expect(snap.activeRenewFailed, "active-holder-can-renew").toEqual(0);
    expect(
      snap.staleReleaseDeletedActive,
      "stale-release-cannot-delete-active-lock",
    ).toEqual(0);
    expect(
      snap.adoptedReleaseDeletedActive,
      "adopted-release-preserves-active-lock",
    ).toEqual(0);
    expect(snap.validAdoptFailed, "valid-adopt-always-succeeds").toEqual(0);
    expect(snap.staleAdoptSucceeded, "stale-adopt-must-fail").toEqual(0);
    expect(snap.activeVerifyFailed, "active-holder-always-verifies").toEqual(0);
  },
});
