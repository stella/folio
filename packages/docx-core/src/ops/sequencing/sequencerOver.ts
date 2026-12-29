import type { Document } from "../../model/document";
import { validateOpsDocument } from "../contract";
import { itemBefore } from "../listItems";
import { DOCUMENT_OP_TYPES, type DocumentOp } from "../types";
import { captureDocumentOp, restoreDocumentOp } from "../wire";
import { applyRebasedBatch } from "./continuedInsertion";
import { dependentChanges, removalConflict } from "./dependentContent";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
  type SequencedBatch,
  validateDocumentBatch,
  validateSequencedBatch,
} from "./envelope";
import { createIdLeaseTable, type IdLeaseState } from "./idLeases";
import type { SequencingKernel } from "./kernel";
import type {
  BatchAck,
  BatchReject,
  BatchSubmission,
  createSequencer,
  SequencerOptions,
} from "./sequencer";
import type { BatchAbsorptions, BatchSplitLengths } from "./transform";

const SUBMISSION_TYPES = { ACK: "ack", REJECT: "reject" } as const;

type KernelSequencerOptions = SequencerOptions & { kernel: SequencingKernel };

/** `createSequencer` over the given kernel. */
export const sequencerOver = (
  document: Document,
  options: KernelSequencerOptions,
): ReturnType<typeof createSequencer> => {
  const valid = validateOpsDocument(document);
  if (valid.isErr()) {
    throw valid.error;
  }
  const leaseTable = createIdLeaseTable(document, options.idLeases);
  if (leaseTable.isErr()) {
    throw leaseTable.error;
  }
  const leases = leaseTable.value;
  let current = document;
  const journal: SequencedBatch[] = [];
  const changes: string[][] = [];
  // What each journaled batch joined, which its broadcast does not say.
  const absorbed: BatchAbsorptions[] = [];
  // The paragraph lengths its splits found, which it does not say either.
  const splitLengths: BatchSplitLengths[] = [];
  // A replayed outcome answers only the actor whose batch first claimed the id.
  const results = new Map<
    string,
    { actor: unknown; outcome: BatchSubmission }
  >();

  const submit = (batch: DocumentBatch): BatchSubmission => {
    const previous = results.get(batch.opId);
    if (previous !== undefined) {
      if (previous.actor === batch.actor) return previous.outcome;
      return {
        type: SUBMISSION_TYPES.REJECT,
        opId: batch.opId,
        reason: new BatchRejection({
          reason: BATCH_REJECTION_REASONS.CONFLICT,
          message: "The operation id was already submitted by another actor.",
        }),
        headRev: journal.length,
      };
    }
    const reject = (reason: BatchRejection): BatchReject => {
      const outcome: BatchReject = {
        type: SUBMISSION_TYPES.REJECT,
        opId: batch.opId,
        reason,
        headRev: journal.length,
      };
      results.set(batch.opId, { actor: batch.actor, outcome });
      return outcome;
    };
    const validated = validateDocumentBatch(batch);
    if (validated.isErr()) {
      return reject(validated.error);
    }
    batch = validated.value;
    if (batch.revision !== undefined || batch.baseRev > journal.length) {
      return reject(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.STALE_BASE,
          message: "Submission does not name an available base revision.",
        }),
      );
    }
    if (
      batch.baseRev < journal.length &&
      batch.ops.some(
        (op) =>
          op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK && op.newHalf === undefined,
      )
    ) {
      return reject(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.CONFLICT,
          message:
            "Stale split must state which half receives the new identity.",
        }),
      );
    }
    const over = journal.slice(batch.baseRev);
    const transformed = options.kernel.transformBatch(validated.value, over, {
      absorbedRevisions: absorbed.slice(batch.baseRev),
      splitLengths: splitLengths.slice(batch.baseRev),
    });
    if (transformed.isErr()) {
      return reject(transformed.error);
    }
    const settled = applyRebasedBatch(
      current,
      transformed.value.ops,
      options.kernel.applyBatch,
    );
    if (settled.isErr()) {
      return reject(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
          message: settled.error.message,
        }),
      );
    }
    const { ops: settledOps, applied } = settled.value;
    const { changed, removed } = dependentChanges(
      current,
      applied.document,
      settledOps,
      applied.retired,
    );
    if (removed.size)
      for (const earlier of over) {
        if (earlier.actor === batch.actor) continue;
        const conflict = removalConflict(
          removed,
          itemBefore(changes, earlier.revision) ?? ["*"],
        );
        if (conflict) return reject(conflict);
      }
    const leased = leases.check(batch.actor, applied.document);
    if (leased.isErr()) {
      return reject(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.OUTSIDE_ID_LEASE,
          idKind: leased.error.kind,
          message: `The ${leased.error.kind} id ${leased.error.id} is outside the submitter's lease.`,
        }),
      );
    }
    const revision = journal.length + 1;
    const normalizedOps: DocumentOp[] = [];
    for (const [index, op] of settledOps.entries()) {
      const restored = restoreDocumentOp(op);
      if (restored.isErr()) {
        return reject(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
            message: restored.error.message,
          }),
        );
      }
      const admitted = restored.value;
      const effect = applied.effects.at(index);
      normalizedOps.push(
        captureDocumentOp(
          admitted.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
            effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
            ? { ...admitted, newHalf: effect.newHalf }
            : admitted,
        ),
      );
    }
    const sequenced: SequencedBatch = {
      ...transformed.value,
      ops: normalizedOps,
      baseRev: journal.length,
      revision,
      effects: applied.effects,
    };
    const wire = validateSequencedBatch(sequenced);
    if (wire.isErr()) return reject(wire.error);
    changes.push(changed);
    journal.push(wire.value);
    absorbed.push(applied.absorbedRevisions);
    splitLengths.push(applied.splitLengths);
    current = applied.document;
    leases.record(batch.actor, current, leased.value);
    const ack: BatchAck = {
      type: SUBMISSION_TYPES.ACK,
      opId: batch.opId,
      rev: revision,
    };
    results.set(batch.opId, { actor: batch.actor, outcome: ack });
    return ack;
  };

  return {
    submit,
    grantIdLease: leases.grant,
    renewIdLease: leases.renew,
    get idLeases(): IdLeaseState {
      return leases.state;
    },
    get document(): Document {
      return current;
    },
    get headRev(): number {
      return journal.length;
    },
    get broadcasts(): readonly SequencedBatch[] {
      return journal.slice();
    },
  };
};
