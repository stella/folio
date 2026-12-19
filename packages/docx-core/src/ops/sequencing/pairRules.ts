import type { DocumentOp } from "../types";
import { moveCommentAnchor } from "./commentTransform";
import { TABLE_EXCLUSIVE_OP_TYPES } from "./envelope";
import { heldRevisionIds } from "./heldRevisions";
import { transformInlinePair } from "./inlineTransform";
import { transformRestorePair } from "./restoreTransform";

/**
 * The pair rules a rebase consults below `transformBatch`. Rebasing takes
 * them as an argument so a mutation test can break one rule for one call:
 * a module mock would replace the rule for every later test in the process.
 */
export type PairRules = {
  moveCommentAnchor: typeof moveCommentAnchor;
  transformInlinePair: typeof transformInlinePair;
  transformRestorePair: typeof transformRestorePair;
  heldRevisionIds: typeof heldRevisionIds;
  /** Whether the operation is a table structure edit or its inverse. */
  isTableExclusive: (op: DocumentOp) => boolean;
};

export const PAIR_RULES: PairRules = {
  moveCommentAnchor,
  transformInlinePair,
  transformRestorePair,
  heldRevisionIds,
  isTableExclusive: (op) => Object.hasOwn(TABLE_EXCLUSIVE_OP_TYPES, op.type),
};
