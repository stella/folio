import { describe, expect, setDefaultTimeout, test } from "bun:test";
import { appendFile, mkdtemp, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import { subprocessTestTimeout } from "../../../../test/subprocess";
import { fileVersionOf, readDocumentFile } from "../document";
import {
  appendJournal,
  findCommit,
  journalPathFor,
  recoverStages,
  stagePrefixFor,
} from "../journal";
import { acquireLease } from "../lock";
import { resolveRoots } from "../roots";
import { type CommitCheckpoint, commitTransaction } from "../transaction";
import { buildDocx } from "./fixtures";

const WORKER_PATH = path.join(import.meta.dirname, "crash-worker.ts");

setDefaultTimeout(subprocessTestTimeout(1));

type CrashRun = {
  root: string;
  documentPath: string;
  journalPath: string;
  fromVersion: string;
  toVersion: string;
  toBytes: Uint8Array<ArrayBuffer>;
  txId: string;
  exitCode: number | null;
  signalCode: Bun.Subprocess["signalCode"];
  stderr: string;
};

const runCrashingCommit = async ({
  checkpoint,
  stealLease = false,
}: {
  checkpoint: CommitCheckpoint;
  stealLease?: boolean;
}): Promise<CrashRun> => {
  const root = await mkdtemp(path.join(tmpdir(), "folio-crash-consistency-"));
  const documentPath = path.join(root, "agreement.docx");
  const nextDocxPath = path.join(root, "next.docx");
  const journalPath = journalPathFor(documentPath, undefined);
  const txId = `tx-${checkpoint}`;

  const fromRaw = await buildDocx([{ text: "Original clause" }]);
  const toRaw = await buildDocx([{ text: "Amended clause" }]);
  const toBytes = new Uint8Array(new ArrayBuffer(toRaw.byteLength));
  toBytes.set(toRaw);

  await writeFile(documentPath, fromRaw);
  await writeFile(nextDocxPath, toBytes);

  const fromVersion = fileVersionOf(fromRaw);
  const toVersion = fileVersionOf(toBytes);

  const args = [
    process.execPath,
    WORKER_PATH,
    documentPath,
    nextDocxPath,
    txId,
    checkpoint,
    ...(stealLease ? ["stealLease"] : []),
  ];
  const proc = Bun.spawn(args, { stdout: "pipe", stderr: "pipe" });
  const [exitCode, stderr] = await Promise.all([
    proc.exited,
    new Response(proc.stderr).text(),
  ]);
  return {
    root,
    documentPath,
    journalPath,
    fromVersion,
    toVersion,
    toBytes,
    txId,
    exitCode,
    signalCode: proc.signalCode,
    stderr,
  };
};

const remainingStages = async (documentPath: string): Promise<string[]> => {
  const prefix = stagePrefixFor(documentPath);
  const names = await readdir(path.dirname(documentPath));
  return names.filter((name) => name.startsWith(prefix));
};

const currentDocumentVersion = async (
  documentPath: string,
): Promise<string> => {
  const doc = await readDocumentFile(documentPath);
  if (doc.isErr()) throw doc.error;
  return doc.value.fileVersion;
};

describe("commitTransaction real-process crash consistency (SIGKILL)", () => {
  test.each(["afterStage", "afterBackup"] as const)(
    "crash at %s leaves destination untouched, recovers dead lease, discards stage idempotently, and allows clean retry",
    async (checkpoint) => {
      const run = await runCrashingCommit({ checkpoint });
      try {
        // Hard kill by SIGKILL: no cleanup handlers ran in the child.
        expect(run.stderr).toBe("");
        expect(run.signalCode).toBe("SIGKILL");
        expect(await remainingStages(run.documentPath)).toHaveLength(1);

        // Dead child left its lock on disk; non-forced acquire must reclaim it.
        const lease = await acquireLease({
          documentPath: run.documentPath,
          txId: `${run.txId}-recover`,
          force: false,
          owner: "recovery-runner",
        });
        expect(lease.isOk()).toBe(true);
        if (lease.isErr()) return;

        // First recovery discards the unjournaled stage without touching destination.
        const first = await recoverStages({
          documentPath: run.documentPath,
          journalPath: run.journalPath,
          now: "2026-12-12T12:01:00.000Z",
        });
        expect(first.isOk()).toBe(true);
        expect(await remainingStages(run.documentPath)).toEqual([]);
        expect(await currentDocumentVersion(run.documentPath)).toBe(
          run.fromVersion,
        );

        // Second recovery is a strict no-op (idempotent).
        const second = await recoverStages({
          documentPath: run.documentPath,
          journalPath: run.journalPath,
          now: "2026-12-12T12:01:01.000Z",
        });
        expect(second.isOk()).toBe(true);
        if (second.isOk()) expect(second.value).toEqual([]);

        // Journal has no committed receipt for txId; retrying with same txId commits cleanly.
        const prior = await findCommit(run.journalPath, run.txId);
        expect(prior.isOk() && prior.value === undefined).toBe(true);

        const source = await readDocumentFile(run.documentPath);
        const roots = await resolveRoots([path.dirname(run.documentPath)]);
        expect(source.isOk() && roots.isOk()).toBe(true);
        if (source.isErr() || roots.isErr()) return;

        const retried = await commitTransaction({
          txId: run.txId,
          destinationPath: run.documentPath,
          destination: { type: "inPlace" },
          scope: { type: "withinRoots", roots: roots.value },
          sourcePath: run.documentPath,
          sourceIdentity: source.value.identity,
          fromVersion: run.fromVersion,
          bytes: run.toBytes,
          changedParts: [],
          journalPath: run.journalPath,
          verifyLease: lease.value.verify,
          entry: {
            txId: run.txId,
            requestHash: `req-${run.txId}`,
            tool: "crash-test",
            fromVersion: run.fromVersion,
            author: "Crash Tester",
            time: "2026-12-12T12:02:00.000Z",
            ops: [],
            receipts: [],
          },
          receipt: { txId: run.txId, ok: true },
        });
        expect(retried.isOk()).toBe(true);
        expect(await currentDocumentVersion(run.documentPath)).toBe(
          run.toVersion,
        );
        await lease.value.release();
      } finally {
        await rm(run.root, { recursive: true, force: true });
      }
    },
  );

  test.each(["afterJournal", "afterRename", "afterSync"] as const)(
    "crash at %s rolls forward or preserves commit, is idempotent on double recovery, and replays receipt via findCommit",
    async (checkpoint) => {
      const run = await runCrashingCommit({ checkpoint });
      try {
        expect(run.stderr).toBe("");
        expect(run.signalCode).toBe("SIGKILL");
        if (checkpoint === "afterJournal") {
          expect(await remainingStages(run.documentPath)).toHaveLength(1);
        } else {
          expect(await remainingStages(run.documentPath)).toEqual([]);
        }

        const lease = await acquireLease({
          documentPath: run.documentPath,
          txId: `${run.txId}-recover`,
          force: false,
          owner: "recovery-runner",
        });
        expect(lease.isOk()).toBe(true);
        if (lease.isErr()) return;

        const first = await recoverStages({
          documentPath: run.documentPath,
          journalPath: run.journalPath,
          now: "2026-12-12T12:01:00.000Z",
        });
        expect(first.isOk()).toBe(true);
        if (first.isOk() && checkpoint === "afterJournal") {
          expect(first.value).toEqual([
            { txId: run.txId, action: "rolledForward" },
          ]);
        }
        expect(await remainingStages(run.documentPath)).toEqual([]);
        expect(await currentDocumentVersion(run.documentPath)).toBe(
          run.toVersion,
        );

        // Second recovery is a no-op.
        const second = await recoverStages({
          documentPath: run.documentPath,
          journalPath: run.journalPath,
          now: "2026-12-12T12:01:01.000Z",
        });
        expect(second.isOk()).toBe(true);
        if (second.isOk()) expect(second.value).toEqual([]);

        // Committed receipt is durable in the journal for idempotent retry replay.
        const committed = await findCommit(run.journalPath, run.txId);
        expect(committed.isOk()).toBe(true);
        if (committed.isOk()) {
          expect(committed.value?.toVersion).toBe(run.toVersion);
          expect(committed.value?.receipt["fileVersion"]).toBe(run.toVersion);
        }
        await lease.value.release();
      } finally {
        await rm(run.root, { recursive: true, force: true });
      }
    },
  );

  test("crash during abandon after losing lease never leaves a phantom committed receipt", async () => {
    const run = await runCrashingCommit({
      checkpoint: "beforeAbandonCleanup",
      stealLease: true,
    });
    try {
      expect(run.stderr).toBe("");
      expect(run.signalCode).toBe("SIGKILL");
      // Stage file still exists on disk because SIGKILL landed before unlink.
      expect(await remainingStages(run.documentPath)).toHaveLength(1);

      // Destination must still be at fromVersion (write was abandoned).
      expect(await currentDocumentVersion(run.documentPath)).toBe(
        run.fromVersion,
      );

      // Even before recovery runs, findCommit MUST NOT report a phantom commit.
      const beforeRecover = await findCommit(run.journalPath, run.txId);
      expect(beforeRecover.isOk()).toBe(true);
      if (beforeRecover.isOk()) {
        expect(beforeRecover.value).toBeUndefined();
      }

      // Recovery cleans up the leftover stage file without rolling it forward.
      const recovered = await recoverStages({
        documentPath: run.documentPath,
        journalPath: run.journalPath,
        now: "2026-12-12T12:01:00.000Z",
      });
      expect(recovered.isOk()).toBe(true);
      expect(await remainingStages(run.documentPath)).toEqual([]);
      expect(await currentDocumentVersion(run.documentPath)).toBe(
        run.fromVersion,
      );
    } finally {
      await rm(run.root, { recursive: true, force: true });
    }
  });

  test("torn partial journal line is skipped safely and does not swallow subsequent appends", async () => {
    const run = await runCrashingCommit({ checkpoint: "afterJournal" });
    try {
      expect(run.stderr).toBe("");
      expect(run.signalCode).toBe("SIGKILL");

      // Simulate a crash mid-append of a subsequent journal line (no trailing newline).
      await appendFile(
        run.journalPath,
        '{"type":"commit","txId":"tx-torn","path":',
      );

      // Next append after the torn tail must start on a fresh line so it is readable.
      const nextAppend = await appendJournal(run.journalPath, {
        type: "commit",
        txId: "tx-after-torn",
        requestHash: "req-after-torn",
        tool: "crash-test",
        path: run.documentPath,
        fromVersion: run.toVersion,
        toVersion: run.toVersion,
        destinationVersionBefore: run.toVersion,
        stage: ".stage-after-torn",
        author: "Crash Tester",
        time: "2026-12-12T12:00:30.000Z",
        ops: [],
        receipts: [],
        receipt: { txId: "tx-after-torn", ok: true },
      });
      expect(nextAppend.isOk()).toBe(true);

      const first = await recoverStages({
        documentPath: run.documentPath,
        journalPath: run.journalPath,
        now: "2026-12-12T12:01:00.000Z",
      });
      expect(first.isOk()).toBe(true);
      expect(await currentDocumentVersion(run.documentPath)).toBe(
        run.toVersion,
      );

      const torn = await findCommit(run.journalPath, "tx-torn");
      expect(torn.isOk() && torn.value === undefined).toBe(true);
      const valid = await findCommit(run.journalPath, run.txId);
      expect(valid.isOk() && valid.value?.toVersion === run.toVersion).toBe(
        true,
      );
      const afterTorn = await findCommit(run.journalPath, "tx-after-torn");
      expect(
        afterTorn.isOk() && afterTorn.value?.txId === "tx-after-torn",
      ).toBe(true);
    } finally {
      await rm(run.root, { recursive: true, force: true });
    }
  });
});
