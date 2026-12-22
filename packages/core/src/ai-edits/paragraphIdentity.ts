import { panic } from "better-result";

import type { FolioAIEditParagraphIdentity } from "./types";

/**
 * What made a join an operation reports. A deletion that takes the mark
 * before the paragraph it deletes keeps the deleted paragraph's id, which then
 * holds the previous paragraph's words; every other join keeps the id of the
 * paragraph whose own words remain. A join one operation made is a plain join
 * to every other operation it names.
 */
export const JOIN_CAUSES: {
  readonly JOIN: "join";
  readonly FINAL_DELETION: "finalDeletion";
} = {
  JOIN: "join",
  FINAL_DELETION: "finalDeletion",
};
export type JoinCause = (typeof JOIN_CAUSES)[keyof typeof JOIN_CAUSES];

type JoinedParagraphIdentityOptions = {
  cause: JoinCause;
  /** The paragraph that holds the joined words. */
  blockId: string;
  /** The paragraph whose id the join retired. */
  retiredBlockId: string;
};

/** The identity a join reports, by what made it. */
export const joinedParagraphIdentity = ({
  cause,
  blockId,
  retiredBlockId,
}: JoinedParagraphIdentityOptions): FolioAIEditParagraphIdentity => {
  switch (cause) {
    case JOIN_CAUSES.JOIN:
      return { type: "joined", blockId, retiredBlockId };
    case JOIN_CAUSES.FINAL_DELETION:
      return { type: "deletedFinalHoldsPrevious", blockId, retiredBlockId };
    default:
      cause satisfies never;
      return panic("Unknown join cause", { cause });
  }
};

/** A paragraph an identity retires, and the paragraph that holds its words. */
type ParagraphRetirement = { blockId: string; retiredBlockId: string };

/**
 * The paragraph `identity` retires, or undefined when it retires none. Every
 * reader that follows or settles a retired id goes through here, so a new
 * identity variant is decided once.
 */
export const paragraphRetirementOf = (
  identity: FolioAIEditParagraphIdentity,
): ParagraphRetirement | undefined => {
  switch (identity.type) {
    case "joined":
    case "deletedFinalHoldsPrevious":
      return {
        blockId: identity.blockId,
        retiredBlockId: identity.retiredBlockId,
      };
    case "retained":
      return undefined;
    default:
      identity satisfies never;
      return panic("Unknown paragraph identity");
  }
};
