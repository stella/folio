import type { Result } from "better-result";

import type { RevisionAbsorption } from "../types";
import type { BatchRejection, DocumentBatch, SequencedBatch } from "./envelope";
import { PAIR_RULES } from "./pairRules";
import { rebaseBatch } from "./rebase";

/** The revisions each operation of a batch joined into another, by operation. */
export type BatchAbsorptions = readonly (readonly RevisionAbsorption[])[];

/**
 * The length of the paragraph each split of a batch found, by operation;
 * undefined for every other operation.
 */
export type BatchSplitLengths = readonly (number | undefined)[];

export type TransformOptions = {
  order?: "before" | "after";
  /** Effects measured by the caller in the local batch's original document. */
  localEffects?: SequencedBatch["effects"];
  /**
   * What applying each batch of `over` joined, as `applyBatch` reports it. A
   * decision over one that joined a revision it names with another is refused:
   * it would decide the other as well, or nothing. Without them such a
   * decision passes.
   */
  absorbedRevisions?: readonly (BatchAbsorptions | undefined)[];
  /**
   * The paragraph lengths the splits of each batch of `over` found, as
   * `applyBatch` reports them: text typed into an empty paragraph stays with
   * the paragraph's id. Without them a split counts as finding content.
   */
  splitLengths?: readonly (BatchSplitLengths | undefined)[];
};

/** Rebase an atomic batch over an ordered journal tail. */
export const transformBatch = (
  batch: DocumentBatch,
  over: readonly SequencedBatch[],
  options: TransformOptions = {},
): Result<DocumentBatch, BatchRejection> =>
  rebaseBatch(batch, over, { ...options, rules: PAIR_RULES });
