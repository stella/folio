/**
 * Child process worker for crash-consistency tests: acquires a real write lease
 * on `documentPath`, runs `commitTransaction`, and kills itself with `SIGKILL`
 * at the requested persistence checkpoint (no `finally` blocks or cleanup run).
 */

import { readFile } from "node:fs/promises";
import path from "node:path";

import { readDocumentFile } from "../document";
import { journalPathFor } from "../journal";
import { acquireLease } from "../lock";
import { resolveRoots } from "../roots";
import {
  COMMIT_CHECKPOINTS,
  type CommitCheckpoint,
  commitTransaction,
} from "../transaction";

const isCheckpoint = (value: string | undefined): value is CommitCheckpoint =>
  COMMIT_CHECKPOINTS.some((cp) => cp === value);

const [, , documentPath, nextDocxPath, txId, checkpointArg, stealAtArg] =
  process.argv;

if (
  documentPath === undefined ||
  nextDocxPath === undefined ||
  txId === undefined ||
  !isCheckpoint(checkpointArg)
) {
  process.stderr.write("Invalid crash-worker arguments\n");
  process.exit(2);
}

const checkpoint: CommitCheckpoint = checkpointArg;
const stealLeaseAtAfterJournal = stealAtArg === "stealLease";

const main = async () => {
  const source = await readDocumentFile(documentPath);
  if (source.isErr()) {
    process.stderr.write(`${source.error.message}\n`);
    process.exit(3);
  }
  const nextRaw = await readFile(nextDocxPath);
  const nextBytes = new Uint8Array(new ArrayBuffer(nextRaw.byteLength));
  nextBytes.set(nextRaw);

  const lease = await acquireLease({
    documentPath,
    txId,
    force: false,
    owner: "crash-worker",
  });
  if (lease.isErr()) {
    process.stderr.write(`${lease.error.message}\n`);
    process.exit(4);
  }

  const roots = await resolveRoots([path.dirname(documentPath)]);
  if (roots.isErr()) {
    process.stderr.write(`${roots.error.message}\n`);
    process.exit(5);
  }

  const result = await commitTransaction({
    txId,
    destinationPath: documentPath,
    destination: { type: "inPlace" },
    scope: { type: "withinRoots", roots: roots.value },
    sourcePath: documentPath,
    sourceIdentity: source.value.identity,
    fromVersion: source.value.fileVersion,
    bytes: nextBytes,
    changedParts: [],
    journalPath: journalPathFor(documentPath, undefined),
    verifyLease: lease.value.verify,
    entry: {
      txId,
      requestHash: `req-${txId}`,
      tool: "crash-test",
      fromVersion: source.value.fileVersion,
      author: "Crash Tester",
      time: "2026-12-12T12:00:00.000Z",
      ops: [],
      receipts: [],
    },
    receipt: { txId, ok: true },
    onCheckpoint: async (point) => {
      if (stealLeaseAtAfterJournal && point === "afterJournal") {
        // Simulate another process forcibly taking over the lease right before
        // the post-journal fence check, forcing `commitTransaction` into `abandon`.
        const stolen = await acquireLease({
          documentPath,
          txId: `${txId}-stealer`,
          force: true,
          owner: "rival-writer",
        });
        if (stolen.isOk()) {
          await stolen.value.release();
        }
      }
      if (point === checkpoint) {
        process.kill(process.pid, "SIGKILL");
      }
    },
  });

  if (result.isErr()) {
    process.stderr.write(`${result.error.message}\n`);
    process.exit(6);
  }
  await lease.value.release();
};

await main();
