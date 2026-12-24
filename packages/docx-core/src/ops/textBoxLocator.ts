import type { BlockContent, DocumentBody, Paragraph } from "../model/document";
import { blockIndex, eachParagraph, paragraphBlocks } from "./blockIndex";
import { idKey } from "./ids";
import { findStoryParagraph } from "./paragraphLocator";
import {
  type LocatedTextBox,
  paragraphTextBoxes,
  type StoryAddress,
  textBoxBody,
  textBoxesDrawnIn,
} from "./stories";

/**
 * Finding the text box holding a paragraph without listing every box of the
 * story.
 *
 * Blocks are never changed in place, so the paragraphs in the boxes a block
 * draws are read once per block object, and `boxedBlocks` says which
 * top-level blocks draw a box holding each id.
 */

/** The paragraph drawing a box, and which of its boxes. */
type Drawing = { paragraph: Paragraph; index: number };
/** The boxes around a boxed paragraph, the outermost first. */
type Drawings = readonly Drawing[];

type Boxed = ReadonlyMap<string, readonly Drawings[]>;
const NOTHING_BOXED: Boxed = new Map();
const boxedParagraphs = new WeakMap<BlockContent, Boxed>();

const boxedIn = (block: BlockContent): Boxed => {
  const known = boxedParagraphs.get(block);
  if (known !== undefined) return known;
  const out = new Map<string, Drawings[]>();
  const add = (key: string, drawings: Drawings): void => {
    const held = out.get(key);
    if (held === undefined) out.set(key, [drawings]);
    else held.push(drawings);
  };
  eachParagraph([block], (paragraph) => {
    // A box is addressed by the id of the paragraph drawing it.
    if (paragraph.paraId === undefined) return;
    for (const [index, { leaf }] of paragraphTextBoxes(paragraph).entries()) {
      const drawing: Drawing = { paragraph, index };
      const { content } = leaf.shape.textBody;
      eachParagraph(content, ({ paraId }) => {
        if (paraId !== undefined) add(idKey(paraId), [drawing]);
      });
      for (const inner of content)
        for (const [key, held] of boxedIn(inner))
          for (const drawings of held) add(key, [drawing, ...drawings]);
    }
  });
  const boxed = out.size === 0 ? NOTHING_BOXED : out;
  boxedParagraphs.set(block, boxed);
  return boxed;
};

const boxedBlocks = blockIndex((block, visit) => {
  for (const [key, held] of boxedIn(block)) for (const _ of held) visit(key);
});

/** The box `drawings` lead to, unless the id of a paragraph drawing one is repeated. */
const drawnBox = (
  story: StoryAddress,
  body: DocumentBody,
  drawings: Drawings,
): LocatedTextBox | undefined => {
  let host = { story, body };
  let box: LocatedTextBox | undefined;
  for (const { paragraph, index } of drawings) {
    const blockId = paragraph.paraId;
    const drawn = paragraphTextBoxes(paragraph).at(index);
    if (
      blockId === undefined ||
      drawn === undefined ||
      paragraphBlocks.holders(host.body.content, idKey(blockId)).length > 1
    )
      return undefined;
    box = {
      story: { kind: "textBox", host: host.story, blockId, index },
      body: textBoxBody(drawn.leaf.shape.textBody),
    };
    host = box;
  }
  return box;
};

type FindTextBoxHoldingOptions = {
  /** The story drawing the boxes, and its body. */
  story: StoryAddress;
  body: DocumentBody;
  blockId: string;
  /** Which box when several hold the id: the first, or the last (the innermost). */
  order: "first" | "last";
};

/** The text box drawn in a story, at any depth, that holds the paragraph `blockId` names. */
export const findTextBoxHolding = ({
  story,
  body,
  blockId,
  order,
}: FindTextBoxHoldingOptions): LocatedTextBox | undefined => {
  const key = idKey(blockId);
  const [block, ...others] = boxedBlocks.holders(body.content, key);
  if (block === undefined) return undefined;
  const drawings =
    others.length > 0 ? undefined : boxedIn(block).get(key)?.at(0);
  const box = drawings && drawnBox(story, body, drawings);
  if (box !== undefined) return box;
  // With a repeated id, the boxes are read in document order.
  const boxes = textBoxesDrawnIn(story, body);
  const holds = (each: LocatedTextBox) =>
    findStoryParagraph(each.body, blockId) !== undefined;
  return order === "first" ? boxes.find(holds) : boxes.findLast(holds);
};
