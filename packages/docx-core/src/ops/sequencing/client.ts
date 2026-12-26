import type { Result } from "better-result";

import type { Document } from "../../model/document";
import { readerCapturesIn } from "../drawings";
import type { DocumentOp } from "../types";
import type { ClientBatchKind } from "./clientBatchKinds";
import { clientOver } from "./clientOver";
import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import { SEQUENCING_KERNEL } from "./kernel";
import type { BatchAck, BatchReject } from "./sequencer";

/**
 * A batch of a client change and what it is (see `CLIENT_BATCH_KINDS`).
 * `moved` names the pending edit the change moves, on the inverse taking it
 * back and on the batch putting it where it lands (`transformPosition`).
 */
export type ClientChangeBatch = SequencedBatch & {
  readonly kind: ClientBatchKind;
  readonly moved?: string;
};

export type ClientNotice = {
  opId: string;
  reason: BatchRejection;
  ops: readonly DocumentOp[];
};

/**
 * How the optimistic `document` moved when the authority answered: its
 * `batches`, folded in turn (`foldBatches`) on the document before the
 * answer, give the one after it. Each settles at its own end, so they never
 * apply joined. `rebased`: a foreign revision rebased over every pending local
 * batch, or a refused local batch's inverse rebased over the ones after it, so
 * positions and history can be transformed over it; a pending batch that does
 * not rebase leaves several (its inverse, the leading batches, its rebased
 * self). `replaced`: a pending batch could not be rebased, or the rebased
 * change would not reach the replayed document, so the change undoes every
 * pending batch, applies what the authority sequenced and replays the
 * survivors; only the document is exact. Its batches are the pending batches'
 * inverses as one batch (a run of inverses), the sequenced batch when the
 * authority sequenced one (a rejection does not), then each survivor. When the
 * rebased change, a dropped batch's inverse included, reaches a document with the same paragraphs at the same
 * lengths (the two differ only in how records are cut or which tracked change
 * holds some content), `moves` is that rebased change: positions move over it
 * exactly as over a `rebased` one. Otherwise `moves` is the replacement with
 * each pending batch taken back and put again on its own, so positions in a
 * survivor's text go with it. Each batch names its `kind`: the
 * client folds a recorded inverse by inspection and any other batch as an
 * operation of its own (`foldClientBatches`), and so must every reader.
 */
export type ClientDocumentChange =
  | { type: "rebased"; batches: readonly ClientChangeBatch[] }
  | {
      type: "replaced";
      batches: readonly ClientChangeBatch[];
      moves?: readonly ClientChangeBatch[];
    };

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
} => {
  readerCapturesIn(document);
  return clientOver(document, SEQUENCING_KERNEL);
};
