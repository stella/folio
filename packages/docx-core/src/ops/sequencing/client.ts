import type { Result } from "better-result";

import type { Document } from "../../model/document";
import type { DocumentOp } from "../types";
import { clientOver } from "./clientOver";
import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import { SEQUENCING_KERNEL } from "./kernel";
import type { BatchAck, BatchReject } from "./sequencer";

export type ClientNotice = {
  opId: string;
  reason: BatchRejection;
  ops: readonly DocumentOp[];
};

/**
 * How the optimistic `document` moved when the authority answered: applied in
 * order to the document before the answer, `batch.ops` give the one after it.
 * `rebased`: a foreign revision rebased over every pending local batch, or a
 * refused local batch's inverse rebased over the ones after it, so positions
 * and history can be transformed over it. `replaced`: a pending batch could not
 * be rebased, or the rebased change would not reach the replayed document, so
 * the change undoes every pending batch, applies what the authority sequenced
 * and replays the survivors; only the document is exact. Its `batches` keep
 * their boundaries, since each settles at its own end: the pending batches'
 * inverses as one batch (a run of inverses), the sequenced batch, then each
 * survivor. They apply only folded in turn (`foldBatches`). When every pending
 * batch survived and the rebased change reaches a document with the same
 * paragraphs at the same lengths (the two differ only in how records are cut
 * or which tracked change holds some content), `moves` is that rebased
 * change: positions move over it exactly as over a `rebased` one.
 */
export type ClientDocumentChange =
  | { type: "rebased"; batch: SequencedBatch }
  | {
      type: "replaced";
      batches: readonly SequencedBatch[];
      moves?: SequencedBatch;
    };

/** The batches `change` applies, in order: each folds in at its own end. */
export const changeBatches = (
  change: ClientDocumentChange,
): readonly SequencedBatch[] =>
  change.type === "replaced" ? change.batches : [change.batch];

/** Optimistic state with ordered authoritative replay and one causal submission in flight. */
export const createClient = (
  document: Document,
): {
  enqueue: (batch: DocumentBatch) => Result<DocumentBatch, BatchRejection>;
  nextSubmission: () => DocumentBatch | undefined;
  receiveAck: (ack: BatchAck) => void;
  receiveReject: (rejection: BatchReject) => readonly ClientDocumentChange[];
  receiveBroadcast: (
    batch: SequencedBatch,
  ) => Result<readonly ClientDocumentChange[], BatchRejection>;
  readonly document: Document;
  readonly headRev: number;
  readonly pending: readonly DocumentBatch[];
  readonly notices: readonly ClientNotice[];
} => clientOver(document, SEQUENCING_KERNEL);
