import type { DocumentOp } from "../types";

/**
 * What a batch of a client change is: a recorded inverse, by which the client
 * takes a pending edit back, or an edit (sequenced, rebased over the pending
 * batches, or a pending batch replayed). An inverse may restore what an edit
 * may not make, so it applies by inspection; an edit applies as an operation
 * of its own.
 */
export const CLIENT_BATCH_KINDS: Readonly<{
  readonly INVERSE: "inverse";
  readonly EDIT: "edit";
}> = Object.freeze({
  INVERSE: "inverse",
  EDIT: "edit",
} as const);

/** One of {@link CLIENT_BATCH_KINDS}. */
export type ClientBatchKind =
  (typeof CLIENT_BATCH_KINDS)[keyof typeof CLIENT_BATCH_KINDS];

/** A client change's batch as it applies: its kind and its operations. */
export type ClientBatchOps = {
  readonly kind: ClientBatchKind;
  readonly ops: readonly DocumentOp[];
};
