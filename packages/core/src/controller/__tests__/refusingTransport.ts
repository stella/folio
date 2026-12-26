import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type BatchRejectionReason,
  type DocumentBatch,
} from "@stll/docx-core/ops";

import type {
  CanonicalMemoryConnection,
  CanonicalRoomSubmission,
  CanonicalRoomTransport,
} from "../canonicalRoomTransport";

/**
 * A transport refusing the batches `refuses` names, once `answer` is called.
 * They never reach the room.
 */
export const refusingTransport = (
  refuses: (batch: DocumentBatch, sent: number) => boolean,
  reason: BatchRejectionReason = BATCH_REJECTION_REASONS.CONFLICT,
) => {
  const waiting: (() => void)[] = [];
  const sent: DocumentBatch[] = [];
  let refused = 0;
  return {
    sent,
    get waiting() {
      return waiting.length;
    },
    get refused() {
      return refused;
    },
    answer: () => {
      for (const reply of waiting.splice(0)) reply();
    },
    through: (
      connection: CanonicalMemoryConnection,
    ): CanonicalRoomTransport => ({
      snapshot: connection.snapshot,
      get headRev() {
        return connection.headRev;
      },
      get connected() {
        return connection.connected;
      },
      submit: (batch) => {
        sent.push(batch);
        if (!refuses(batch, refused)) return connection.submit(batch);
        refused += 1;
        return new Promise<CanonicalRoomSubmission>((resolve) => {
          waiting.push(() =>
            resolve({
              type: "reject",
              opId: batch.opId,
              reason: new BatchRejection({ reason, message: "Refused." }),
              headRev: connection.headRev,
            }),
          );
        });
      },
      subscribe: (after, onSequenced) =>
        connection.subscribe(after, onSequenced),
      onConnection: (listener) => connection.onConnection(listener),
      grantIdLease: (actor) => connection.grantIdLease(actor),
      renewIdLease: (actor, kind) => connection.renewIdLease(actor, kind),
    }),
  };
};
