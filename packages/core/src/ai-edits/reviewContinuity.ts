import type {
  FolioAbsorbedBlock,
  FolioReviewChange,
  trackedChangeGroups,
} from "./read";

/** The outcome of one all-or-nothing decision on ordinary body changes. */
export type FolioReviewDecision =
  | {
      status: "resolved";
      /** One entry per previous body change. A null successor means it left
       * the body, including a nested change removed with its parent. */
      changes: readonly {
        before: FolioReviewChange;
        after: FolioReviewChange | null;
      }[];
      absorbedBlocks: readonly FolioAbsorbedBlock[];
    }
  | {
      status: "refused";
      reason:
        | "missing"
        | "locked"
        | "suggestion"
        | "ambiguous"
        | "unsupported"
        | "comment-anchor";
    };

type Groups = ReturnType<typeof trackedChangeGroups>;

/**
 * An ordinary decision cannot mint an independent revision. Match surviving
 * physical records before publishing: a paragraph join can change the block,
 * a nested decision can shorten the text, and a folded change can lose its
 * first id. Splits and merges cannot identify a unique successor.
 */
export const reviewContinuity = (
  before: Groups,
  after: Groups,
  targets: ReadonlySet<number>,
) => {
  const prior = new Map<number, FolioReviewChange>();
  for (const { ids, change } of before) {
    for (const id of ids) {
      const known = prior.get(id);
      if (known && known !== change) return null;
      prior.set(id, change);
    }
  }
  const survivors = new Map<FolioReviewChange, FolioReviewChange>();
  for (const { ids, change } of after) {
    const source = prior.get(change.id);
    if (
      !source ||
      source.type !== change.type ||
      source.author !== change.author ||
      source.date !== change.date ||
      survivors.has(source) ||
      ids.some((id) => targets.has(id) || prior.get(id) !== source)
    )
      return null;
    survivors.set(source, change);
  }
  return before.map(({ change }) => ({
    before: change,
    after: survivors.get(change) ?? null,
  }));
};
