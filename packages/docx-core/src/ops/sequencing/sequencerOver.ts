import { Result } from "better-result";

import type { Document } from "../../model/document";
import { validateOpsDocument } from "../contract";
import { DOCUMENT_OP_TYPES, type DocumentOp } from "../types";
import { captureDocumentOp, restoreDocumentOp } from "../wire";
import { applyRebasedBatch } from "./continuedInsertion";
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
  // What each journaled batch joined, which its broadcast does not say.
  const absorbed: BatchAbsorptions[] = [];
  // The paragraph lengths its splits found, which it does not say either.
  const splitLengths: BatchSplitLengths[] = [];
  // A replayed outcome answers only the actor whose batch first claimed the id.
  const results = new Map<
    string,
    { actor: unknown; outcome: BatchSubmission }
  >();

  const prepare = (
    batch: DocumentBatch,
    step: { stage: string; opId: string; actor: string },
  ): BatchSubmission | (() => BatchAck) => {
    step.opId = batch.opId;
    step.actor = batch.actor;
    const previous = results.get(step.opId);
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
    step.stage = "transform";
    const transformed = options.kernel.transformBatch(
      validated.value,
      journal.slice(batch.baseRev),
      {
        absorbedRevisions: absorbed.slice(batch.baseRev),
        splitLengths: splitLengths.slice(batch.baseRev),
      },
    );
    if (transformed.isErr()) {
      return reject(transformed.error);
    }
    step.stage = "apply";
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
    step.stage = "leases";
    const leased = leases.prepare(batch.actor, applied.document);
    if (leased.isErr()) {
      return reject(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.OUTSIDE_ID_LEASE,
          idKind: leased.error.kind,
          message: `The ${leased.error.kind} id ${leased.error.id} is outside the submitter's lease.`,
        }),
      );
    }
    step.stage = "wire";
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
    const ack: BatchAck = {
      type: SUBMISSION_TYPES.ACK,
      opId: batch.opId,
      rev: revision,
    };
    const {
      absorbedRevisions,
      splitLengths: lengths,
      document: after,
    } = applied;
    return () => {
      leased.value();
      journal.push(wire.value);
      absorbed.push(absorbedRevisions);
      splitLengths.push(lengths);
      current = after;
      results.set(batch.opId, { actor: batch.actor, outcome: ack });
      return ack;
    };
  };

  const submit = (batch: DocumentBatch): BatchSubmission => {
    const step = { stage: "validate", opId: "", actor: "" };
    const prepared = Result.try({
      try: () => prepare(batch, step),
      catch: (error: unknown) => error,
    });
    if (prepared.isErr()) {
      const reason = new BatchRejection({
        reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
        message: `Submission failed during ${step.stage}.`,
      });
      // The exception is local. The wire carries just the refusal and stage.
      Object.defineProperty(reason, "cause", { value: prepared.error });
      const outcome: BatchReject = {
        type: SUBMISSION_TYPES.REJECT,
        opId: step.opId,
        reason,
        headRev: journal.length,
      };
      if (step.opId && step.actor)
        results.set(step.opId, { actor: step.actor, outcome });
      return outcome;
    }
    return typeof prepared.value === "function"
      ? prepared.value()
      : prepared.value;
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
