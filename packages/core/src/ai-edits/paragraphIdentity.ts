import type { FolioAIEditParagraphIdentity } from "./types";

type JoinedParagraphIdentityOptions = {
  /** The paragraph a `deleteBlock` addressed, when a deletion made the join. */
  deletedBlockId: string | undefined;
  /** The paragraph that holds the joined words. */
  blockId: string;
  /** The paragraph whose id the join retired. */
  retiredBlockId: string;
};

/**
 * The identity a direct join reports for the operation that made it. A
 * deleted paragraph that keeps its id holds the previous paragraph's words
 * under it: its id names other words from then on, which a plain join does
 * not say.
 */
export const joinedParagraphIdentity = ({
  deletedBlockId,
  blockId,
  retiredBlockId,
}: JoinedParagraphIdentityOptions): FolioAIEditParagraphIdentity =>
  deletedBlockId === blockId
    ? { type: "deletedFinalHoldsPrevious", blockId, retiredBlockId }
    : { type: "joined", blockId, retiredBlockId };
