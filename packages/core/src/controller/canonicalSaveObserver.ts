import { DOCUMENT_OP_SCHEMA_VERSION } from "@stll/docx-core/ops";

import type {
  CanonicalCommittedBatch,
  CanonicalSession,
} from "../canonical/canonicalSession";

export type SaveMirror = {
  onCommit: (batch: CanonicalCommittedBatch) => void;
  onError: (reason: unknown) => void;
};

type SaveObserverOptions = SaveMirror & {
  session: CanonicalSession;
  isActive: () => boolean;
  markSaved: (version: number) => void;
};

/**
 * The snapshot and subscription are acquired in one synchronous call.
 * The receiver may transfer its buffers to a worker, never the editor's.
 */
export const observeSessionSaves = ({
  session,
  isActive,
  onCommit,
  onError,
  markSaved,
}: SaveObserverOptions) => {
  const snapshot = structuredClone(session.captureSaveSnapshot());
  let active = true;
  let delivered = snapshot.version;
  const unsubscribe = session.onCommitted((batch) => {
    if (!active || !isActive()) return;
    if (batch.version !== delivered + 1) {
      dispose();
      onError(new Error("Canonical save mirror missed a commit"));
      return;
    }
    delivered = batch.version;
    try {
      onCommit(structuredClone(batch));
    } catch (error) {
      // The edit has already published. A broken mirror cannot acknowledge it.
      dispose();
      onError(error);
    }
  });
  const dispose = () => {
    active = false;
    unsubscribe();
  };
  const isCurrent = (version: number) =>
    active &&
    isActive() &&
    !session.isComposing &&
    version === delivered &&
    session.version === version;
  return {
    snapshot,
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    isCurrent,
    acknowledge: (version: number) => {
      if (!isCurrent(version)) return false;
      markSaved(version);
      return true;
    },
    dispose,
  };
};
