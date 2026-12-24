/**
 * Which paragraphs of a story a resolution has to read. A batch resolving many
 * changes one at a time would otherwise read the whole story for each.
 */
import type { Paragraph } from "../model/document";
import type { ParagraphLocation } from "./blocks";
import { IDENTITY_SPACES, slotKey } from "./ids";

export const revisionKey = (id: number): string =>
  slotKey({ space: IDENTITY_SPACES.REVISION, id });

/** The keys both sets hold, asked of the larger one. */
export const keysInBoth = (
  left: ReadonlySet<string>,
  right: ReadonlySet<string>,
): string[] => {
  const [few, many] = left.size <= right.size ? [left, right] : [right, left];
  return [...few].filter((key) => many.has(key));
};

export type ParagraphNames = {
  /** Every slot key the paragraph names: its own, and those its cuts wait on. */
  named: ReadonlySet<string>;
  /** Whether a change in it hands an identity to a record elsewhere. */
  handsOver: boolean;
};

type ParagraphsToResolveOptions = {
  paragraphs: readonly ParagraphLocation[];
  /** The revision ids resolved. */
  ids: ReadonlySet<number>;
  namesOf: (paragraph: Paragraph) => ParagraphNames;
  /**
   * Whether resolving none of a paragraph's changes leaves it as it is, and it
   * holds nothing another paragraph's resolution reads.
   */
  isSettled: (paragraph: Paragraph) => boolean;
};

/**
 * The paragraphs a resolution of `ids` has to read: all but the settled ones
 * naming none of them. The paragraph after a recorded cut stays, as the cut is
 * read against it, and all stay where a selected change can hand its identity
 * on, as that can select a change in any of them.
 */
export const paragraphsToResolve = ({
  paragraphs,
  ids,
  namesOf,
  isSettled,
}: ParagraphsToResolveOptions): readonly ParagraphLocation[] => {
  const selected = new Set([...ids].map(revisionKey));
  const read: ParagraphLocation[] = [];
  let followsCut = false;
  for (const location of paragraphs) {
    const { paragraph } = location;
    const { named, handsOver } = namesOf(paragraph);
    const selects = keysInBoth(named, selected).length > 0;
    if (selects && handsOver) return paragraphs;
    if (selects || followsCut || !isSettled(paragraph)) read.push(location);
    followsCut = paragraph.pPrMark?.resolutionJoin !== undefined;
  }
  return read;
};
