import type {
  BlockContent,
  DocumentBody,
  Paragraph,
  SdtProperties,
} from "../model/document";
import { blockPosition, paragraphBlocks } from "./blockIndex";
import {
  descendBlockList,
  type ParagraphLocation,
  storyParagraphs,
} from "./blocks";
import { idKey } from "./ids";
import { listKey, sourceSplice } from "./listSplice";

/**
 * Finding a story's paragraph by its id without locating every paragraph of
 * the story.
 *
 * The paragraphs a top-level block holds are located once per block object,
 * and `paragraphBlocks` says which top-level blocks hold each id.
 */

/** Each id a top-level block holds, with where it sits inside the block, as if the block stood first. */
const ownLocations = new WeakMap<
  BlockContent,
  ReadonlyMap<string, readonly ParagraphLocation[]>
>();

const locationsIn = (
  block: BlockContent,
): ReadonlyMap<string, readonly ParagraphLocation[]> => {
  let known = ownLocations.get(block);
  if (known === undefined) {
    const byKey = new Map<string, ParagraphLocation[]>();
    for (const location of storyParagraphs({ content: [block] })) {
      const id = location.paragraph.paraId;
      if (id === undefined) continue;
      const key = idKey(id);
      const held = byKey.get(key);
      if (held === undefined) byKey.set(key, [location]);
      else held.push(location);
    }
    known = byKey;
    ownLocations.set(block, known);
  }
  return known;
};

/** A location inside a block standing first, moved to where the block stands. */
const placed = (
  location: ParagraphLocation,
  block: number,
): ParagraphLocation => {
  const [first, ...rest] = location.list;
  return first === undefined
    ? { list: [], index: block, paragraph: location.paragraph }
    : {
        list: [{ ...first, block }, ...rest],
        index: location.index,
        paragraph: location.paragraph,
      };
};

/** The first paragraph of a story body that `blockId` names, compared as hex. */
export const findStoryParagraph = (
  body: DocumentBody,
  blockId: string,
): ParagraphLocation | undefined =>
  findInStoryOrder({ body, blockId, order: "first" });

/** The last holder of a nonempty id, for a planner that kept the last match. */
export const findLastStoryParagraph = (
  body: DocumentBody,
  blockId: string,
): ParagraphLocation | undefined =>
  findInStoryOrder({ body, blockId, order: "last" });

type FindStoryParagraphOptions = {
  body: DocumentBody;
  blockId: string;
  order: "first" | "last";
};

// A single caret asks for one id repeatedly. Keep its top-level slot, not
// the block or list, so an edit can reuse the proof about the prefix without
// retaining the document. Look up the location within the current block anew.
const firstSlots = new WeakMap<object, { key: string; index: number }>();

const singleLocation = (
  blocks: readonly BlockContent[],
  key: string,
): ParagraphLocation | undefined => {
  const identity = listKey(blocks);
  const known = firstSlots.get(identity);
  const splice = sourceSplice(blocks);
  let slot = known;
  if (!slot && splice) {
    slot = firstSlots.get(splice.previous);
    // An earlier splice could introduce a matching paragraph before this one.
    if (slot && splice.start < slot.index) return undefined;
  }
  if (!slot) {
    // Shared endpoints hint that an existing index may be cheaper to derive.
    // Only the ordinary index path validates which blocks actually changed.
    const base = paragraphBlocks.latest();
    if (
      base &&
      blocks.length > 0 &&
      (base.at(0) === blocks.at(0) || base.at(-1) === blocks.at(-1))
    ) {
      return undefined;
    }
    const index = blocks.findIndex((block) => {
      if (block.type !== "paragraph") return locationsIn(block).has(key);
      const id = block.paraId;
      return id !== undefined && idKey(id) === key;
    });
    if (index < 0) return undefined;
    slot = { key, index };
  }
  if (slot.key !== key) return undefined;
  const block = blocks[slot.index];
  const first = block && locationsIn(block).get(key)?.at(0);
  if (!first) return undefined;
  if (!known) firstSlots.set(identity, slot);
  return placed(first, slot.index);
};

const findInStoryOrder = ({
  body,
  blockId,
  order,
}: FindStoryParagraphOptions): ParagraphLocation | undefined => {
  const key = idKey(blockId);
  if (order === "first" && !paragraphBlocks.has(body.content)) {
    const location = singleLocation(body.content, key);
    if (location) return location;
  }
  const held = paragraphBlocks.holders(body.content, key);
  if (held.length === 0) return undefined;
  const [block] = held;
  const located = block === undefined ? undefined : locationsIn(block).get(key);
  // A repeated id is found in physical story order.
  if (held.length > 1 || block === undefined || located?.length !== 1) {
    const locations = storyParagraphs(body);
    const matches = ({ paragraph }: ParagraphLocation) =>
      idKey(paragraph.paraId ?? "") === key;
    return order === "first"
      ? locations.find(matches)
      : locations.findLast(matches);
  }
  const [location] = located;
  return location === undefined
    ? undefined
    : placed(location, blockPosition(body.content, block));
};

/** The paragraph and its physical siblings, within the same body, wrapper or cell. */
export const locateParagraphInBlockList = (
  body: DocumentBody,
  blockId: string,
):
  | {
      paragraph: Paragraph;
      blocks: readonly BlockContent[];
      index: number;
      /** The content controls around it, outermost first. */
      controls: readonly SdtProperties[];
    }
  | undefined => {
  const at =
    blockId === ""
      ? storyParagraphs(body).find(
          ({ paragraph }) => (paragraph.paraId ?? "") === "",
        )
      : findStoryParagraph(body, blockId);
  if (at === undefined) return undefined;
  const { blocks, controls } = descendBlockList(body.content, at.list);
  return { paragraph: at.paragraph, blocks, index: at.index, controls };
};
