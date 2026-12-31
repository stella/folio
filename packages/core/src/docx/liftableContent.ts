/**
 * The containers a text box is lifted out of, for the pass that lifts it and
 * the writer that puts it back into its group. One list: a container only one
 * of them entered would have its boxes written twice, or not at all.
 */

import type {
  Hyperlink,
  InlineSdt,
  ParagraphContent,
  TrackedRunChange,
} from "../types/document";

/** Everything a run can sit in on the way down from a paragraph. */
export type LiftableContent =
  | ParagraphContent
  | InlineSdt["content"][number]
  | TrackedRunChange["content"][number]
  | Hyperlink["children"][number];

/** What `item` holds, when text boxes are lifted out of it. */
export const liftableWithin = (
  item: LiftableContent,
): readonly LiftableContent[] | undefined => {
  switch (item.type) {
    case "hyperlink":
      return item.children;
    case "inlineSdt":
    case "inlineWrapper":
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return item.content;
    case "run":
    case "simpleField":
    case "complexField":
    case "mathEquation":
    case "preservedInline":
    case "bookmarkStart":
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "commentReference":
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return undefined;
    default:
      return item satisfies never;
  }
};
