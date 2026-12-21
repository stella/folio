import type { Result } from "better-result";

import type { Document } from "../../model/document";
import { readerCapturesIn } from "../drawings";
import type { IdBlock, IdLease, IdLeaseKind } from "../idLease";
import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import type { IdLeaseRefusal, IdLeaseState } from "./idLeases";
import { SEQUENCING_KERNEL } from "./kernel";
import { sequencerOver } from "./sequencerOver";

export type BatchAck = { type: "ack"; opId: string; rev: number };
export type BatchReject = {
  type: "reject";
  opId: string;
  reason: BatchRejection;
  headRev: number;
};
export type BatchSubmission = BatchAck | BatchReject;

export type SequencerOptions = {
  /** The room's lease table, as `idLeases` gave it before a restart. */
  idLeases?: IdLeaseState;
};

/**
 * Deterministic append-only authority; the caller supplies delivery and
 * storage. Every actor mints fresh ids only from the blocks the sequencer
 * leases it, and a batch introducing an id outside its actor's lease is
 * rejected, so concurrent actors never mint the same id.
 */
export const createSequencer = (
  document: Document,
  options: SequencerOptions = {},
): {
  submit: (batch: DocumentBatch) => BatchSubmission;
  /** The actor's remaining lease; the first call grants one block per kind. */
  grantIdLease: (actor: string) => Result<IdLease, IdLeaseRefusal>;
  /** One more block of `kind` for an actor running low. */
  renewIdLease: (
    actor: string,
    kind: IdLeaseKind,
  ) => Result<IdBlock, IdLeaseRefusal>;
  readonly document: Document;
  readonly headRev: number;
  readonly broadcasts: readonly SequencedBatch[];
  /** The lease table to persist with the journal. */
  readonly idLeases: IdLeaseState;
} => {
  readerCapturesIn(document);
  return sequencerOver(document, { ...options, kernel: SEQUENCING_KERNEL });
};
