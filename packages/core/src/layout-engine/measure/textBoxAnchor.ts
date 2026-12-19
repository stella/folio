/** The one reader and writer of the paragraph that holds a text box's anchor. */

import type { BlockId, TextBoxBlock } from "../types";

const TEXT_BOX_ANCHOR_BLOCK_ID = Symbol.for("stll.textBoxAnchorBlockId");

/**
 * Id of the paragraph block holding a text box's anchor, when flow conversion
 * recorded one. A `paragraph`-relative vertical offset measures from the top
 * of that paragraph.
 */
export const readTextBoxAnchorBlockId = (
  block: object,
): BlockId | undefined => {
  const id: unknown = Reflect.get(block, TEXT_BOX_ANCHOR_BLOCK_ID);
  return typeof id === "string" || typeof id === "number" ? id : undefined;
};

/** Record the paragraph block that holds a text box's anchor. */
export const recordTextBoxAnchorBlockId = (
  block: TextBoxBlock,
  anchorBlockId: BlockId,
): void => {
  Reflect.set(block, TEXT_BOX_ANCHOR_BLOCK_ID, anchorBlockId);
};
