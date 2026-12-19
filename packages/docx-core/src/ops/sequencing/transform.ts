import type { Result } from "better-result";

import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import { PAIR_RULES } from "./pairRules";
import { rebaseBatch } from "./rebase";

export type TransformOptions = {
  order?: "before" | "after";
  /** Effects measured by the caller in the local batch's original document. */
  localEffects?: SequencedBatch["effects"];
};

/** Rebase an atomic batch over an ordered journal tail. */
export const transformBatch = (
  batch: DocumentBatch,
  over: readonly SequencedBatch[],
  options: TransformOptions = {},
): Result<DocumentBatch, BatchRejection> =>
  rebaseBatch(batch, over, { ...options, rules: PAIR_RULES });
