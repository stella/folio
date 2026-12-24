import type {
  BlockContent,
  Paragraph,
  ParagraphFormatting,
  ParagraphMarkChange,
  TrackedChangeInfo,
} from "../model/document";
import { markGoes } from "./blockDeletion";
import type { ParagraphLocation } from "./blocks";
import {
  getParagraphPropertySnapshot,
  registerStatedParagraphFormatting,
} from "./paragraphPropertySnapshot";
import { blockFollower, isBlockBoundary } from "./rangeBoundaries";
import {
  paragraphPropertiesOf,
  paragraphPropertyChange,
  paragraphPropertyChangeReturnsToBaseline,
  reviewFieldsOf,
  sameParagraphProperties,
  withMarkFormatting,
} from "./review";
import { DOCUMENT_OP_TYPES, type SetParagraphReviewOp } from "./types";

/**
 * Whether a block can go between `words` and `final`, the paragraph their
 * deleted break runs into, by taking that break over: standing apart again,
 * the words would lose a pending property change only `final` holds.
 */
export const receiverTakesBlock = (
  final: Paragraph,
  words: Paragraph,
): boolean => {
  const changes = final.propertyChanges?.length ?? 0;
  return (
    changes === 0 ||
    (changes === 1 &&
      sameParagraphProperties(
        getParagraphPropertySnapshot(final),
        getParagraphPropertySnapshot(words),
      ))
  );
};

type JoinReceiverOptions = {
  /** The paragraph a deleted break runs into. */
  final: Paragraph;
  /** The properties of the paragraph that break ends. */
  current: ParagraphFormatting | undefined;
  /** The deletion of the break. */
  deletion: TrackedChangeInfo;
  /** The id of a change it needs; the deletion's, to be freshened, if absent. */
  changeId?: number;
  /** Whether a pending change of `final`'s own stays when it is undone. */
  keepsPending: boolean;
};

/**
 * The paragraph a deleted break runs into, showing the properties of the one
 * the break ends, so accepting the deletion leaves that one's: the change is
 * the deletion's, unless `final` already holds one, which then ends in them.
 */
export const joinReceiver = ({
  final,
  current,
  deletion,
  changeId = deletion.id,
  keepsPending,
}: JoinReceiverOptions): Paragraph => {
  if (sameParagraphProperties(getParagraphPropertySnapshot(final), current))
    return final;
  const pending = final.propertyChanges?.at(0);
  const { formatting: _formatting, propertyChanges: _changes, ...kept } = final;
  const formatting = withMarkFormatting(current, final.formatting);
  const undone =
    pending !== undefined &&
    paragraphPropertyChangeReturnsToBaseline(pending, current) &&
    !(keepsPending && pending.resolvesWith !== deletion.id);
  const receiver: Paragraph = {
    ...kept,
    ...(formatting === undefined ? {} : { formatting }),
    ...(undone
      ? {}
      : {
          propertyChanges: [
            pending === undefined
              ? {
                  ...paragraphPropertyChange(
                    { ...deletion, id: changeId },
                    final,
                    current,
                  ),
                  resolvesWith: deletion.id,
                }
              : { ...pending, currentFormatting: current ?? {} },
          ],
        }),
  };
  registerStatedParagraphFormatting(receiver);
  return receiver;
};

type ReturnedBreakOptions = {
  story: SetParagraphReviewOp["story"];
  list: readonly BlockContent[];
  location: ParagraphLocation;
  /** The suggested block's mark, which holds the deletion. */
  mark: ParagraphMarkChange;
  /** Whether the resolution removes a paragraph, by its mark. */
  goes: (mark: ParagraphMarkChange | undefined) => boolean;
};

type ReturnedBreak = {
  /** Gives the deletion to the break before the block. */
  holder: SetParagraphReviewOp;
  /**
   * Gives the paragraph the deletion runs into its properties, once the block
   * is gone: a change it needs takes the id the block's mark had.
   */
  receiver: SetParagraphReviewOp | undefined;
};

/**
 * Rejecting a suggested block that took over a deleted break gives the
 * deletion back to the break before it, and the paragraph it runs into the
 * properties of the paragraph that break ends: a suggestion is no change in
 * the file, so rejecting it leaves the deletion as if it had not been made.
 * `undefined` where the break before it is gone or deleted itself.
 */
export const returnedBreak = ({
  story,
  list,
  location,
  mark: { info, deletion: taken },
  goes,
}: ReturnedBreakOptions): ReturnedBreak | undefined => {
  if (taken?.takenFrom === undefined) return undefined;
  const { takenFrom, ...deletion } = taken;
  let holder: Paragraph | undefined;
  for (let at = location.index - 1; holder === undefined; at -= 1) {
    const block = list[at];
    if (block !== undefined && isBlockBoundary(block)) continue;
    if (block?.type !== "paragraph") return undefined;
    if (!goes(block.pPrMark)) holder = block;
  }
  if (holder.paraId === undefined || markGoes(holder)) return undefined;
  let final: Paragraph | undefined;
  for (let at = location.index; final === undefined;) {
    const { block, index } = blockFollower(list, at);
    if (block?.type !== "paragraph") return undefined;
    at = index;
    if (!markGoes(block)) final = block;
  }
  const { blockId, ...cut } = takenFrom;
  const first = holder.paraId === blockId;
  const held = reviewFieldsOf(holder);
  const pPrMark: ParagraphMarkChange =
    holder.pPrMark === undefined
      ? { ...(first ? cut : {}), ...deletion, kind: "del" }
      : {
          ...holder.pPrMark,
          deletion: first ? deletion : { ...deletion, takenFrom },
        };
  const returned = {
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
    story,
    blockId: holder.paraId,
    expected: held,
    review: { ...held, pPrMark },
  };
  const change = final.propertyChanges?.at(0);
  // Back where it stood, the deletion takes its own change back; a change the
  // paragraph held before ends in the words' properties again.
  if (final.paraId === undefined || (first && change === undefined))
    return { holder: returned, receiver: undefined };
  const current =
    first && change?.resolvesWith === deletion.info.id
      ? change.previousFormatting
      : getParagraphPropertySnapshot(holder);
  const receiver = joinReceiver({
    final,
    current: paragraphPropertiesOf(current),
    deletion: deletion.info,
    changeId: info.id,
    keepsPending: true,
  });
  return {
    holder: returned,
    receiver:
      receiver === final
        ? undefined
        : {
            type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
            story,
            blockId: final.paraId,
            expected: reviewFieldsOf(final),
            review: reviewFieldsOf(receiver),
          },
  };
};
