import { Result } from "better-result";

import type { Document } from "../../model/document";
import type { DocumentOpRefusal } from "../refusal";
import type { inspectBatch } from "./applyBatch";
import type { SequencedBatch } from "./envelope";

type FoldedBatches = {
  document: Document;
  /** Each batch's effects, in the order the batches applied. */
  effects: NonNullable<SequencedBatch["effects"]>[];
};

/**
 * Batches applied in turn, each settled at its own end: a document is the
 * fold of its settled batches, so this is the only way to apply several.
 * Joining two batches' operations into one would settle once where they
 * settle twice. `step` is `applyBatch`, or a sequencing kernel's, or
 * {@link inspectBatch}.
 */
export const foldBatches = (
  document: Document,
  batches: readonly Pick<SequencedBatch, "ops">[],
  step: typeof inspectBatch,
): Result<FoldedBatches, DocumentOpRefusal> => {
  let cursor = document;
  const effects: FoldedBatches["effects"] = [];
  for (const { ops } of batches) {
    const applied = step(cursor, ops);
    if (applied.isErr()) return Result.err(applied.error);
    cursor = applied.value.document;
    effects.push(applied.value.effects);
  }
  return Result.ok({ document: cursor, effects });
};
