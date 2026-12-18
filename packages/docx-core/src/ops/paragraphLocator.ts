import type {
  BlockContent,
  DocumentBody,
  Paragraph,
  SdtProperties,
} from "../model/document";
import {
  descendBlockList,
  type ParagraphLocation,
  storyParagraphs,
} from "./blocks";
import { idKey } from "./ids";
import { changedListBounds, listKey, sourceSplice } from "./listSplice";
import { recentValues } from "./recentValues";

/**
 * Finding a story's paragraph by its id without locating every paragraph of
 * the story.
 *
 * Operations never change a block list in place: each returns a new list
 * that keeps the blocks it left. So the paragraphs a top-level block holds
 * are located once per block object, and which top-level blocks hold each id
 * is indexed once per block list, derived from a list indexed before it
 * along the blocks that differ between the two.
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

type Holders = readonly BlockContent[];
type Leaf = Map<number, Holders>;
type SuffixPage = Map<number, Leaf>;
type PrefixPage = Map<number, SuffixPage>;
type HolderPages = Map<number, PrefixPage>;

type IndexRoot = {
  type: "root";
  pages: HolderPages;
  other: Map<string, Holders>;
  depth: 0;
};

/**
 * Each overlay contains the keys whose holders changed, including removals.
 * The shared root uses a fixed number of bounded pages per hexadecimal key.
 */
type IndexOverlay = {
  type: "overlay";
  parent: IndexNode;
  holders: Map<string, Holders>;
  depth: number;
};
type IndexNode = IndexRoot | IndexOverlay;

const MAX_CHAIN = 32;

const HEX_ID = /^[0-9A-F]{8}$/;
const isHexId = (key: string) => key.length === 8 && HEX_ID.test(key);
const BYTE_MASK = 0xff;

const holdersIn = (node: IndexNode, key: string): Holders => {
  let at = node;
  while (at.type === "overlay") {
    const held = at.holders.get(key);
    if (held !== undefined) return held;
    at = at.parent;
  }
  if (!isHexId(key)) return at.other.get(key) ?? [];
  const id = Number.parseInt(key, 16);
  return (
    at.pages
      .get(id >>> 24)
      ?.get((id >>> 16) & BYTE_MASK)
      ?.get((id >>> 8) & BYTE_MASK)
      ?.get(id & BYTE_MASK) ?? []
  );
};

const draftPage = <Key, Value>(
  original: Map<Key, Value> | undefined,
  drafts: WeakSet<object>,
): Map<Key, Value> => {
  if (original !== undefined && drafts.has(original)) return original;
  const copy = new Map(original);
  drafts.add(copy);
  return copy;
};

const changedRoot = (
  changes: ReadonlyMap<string, Holders>,
  base?: IndexRoot,
): IndexRoot => {
  const drafts = new WeakSet<object>();
  let pages = base?.pages ?? new Map<number, PrefixPage>();
  let other = base?.other ?? new Map<string, Holders>();
  for (const [key, held] of changes) {
    if (!isHexId(key)) {
      other = draftPage(other, drafts);
      if (held.length === 0) other.delete(key);
      else other.set(key, held);
      continue;
    }
    pages = draftPage(pages, drafts);
    const id = Number.parseInt(key, 16);
    const first = id >>> 24;
    const second = (id >>> 16) & BYTE_MASK;
    const third = (id >>> 8) & BYTE_MASK;
    const last = id & BYTE_MASK;
    const existingPrefix = pages.get(first);
    const prefix = draftPage(existingPrefix, drafts);
    const existingSuffix = prefix.get(second);
    const suffix = draftPage(existingSuffix, drafts);
    const existingLeaf = suffix.get(third);
    const leaf = draftPage(existingLeaf, drafts);
    if (held.length === 0) leaf.delete(last);
    else leaf.set(last, held);
    if (leaf.size === 0) suffix.delete(third);
    else if (leaf !== existingLeaf) suffix.set(third, leaf);
    if (suffix.size === 0) prefix.delete(second);
    else if (suffix !== existingSuffix) prefix.set(second, suffix);
    if (prefix.size === 0) pages.delete(first);
    else if (prefix !== existingPrefix) pages.set(first, prefix);
  }
  return { type: "root", pages, other, depth: 0 };
};

// A splice on either side of a block preserves its position from the opposite end.
const positions = new WeakMap<
  BlockContent,
  { index: number; fromEnd: number }
>();
const rememberPosition = (
  blocks: readonly BlockContent[],
  index: number,
): void => {
  const block = blocks[index];
  if (block !== undefined)
    positions.set(block, { index, fromEnd: blocks.length - index });
};
const blockPosition = (
  blocks: readonly BlockContent[],
  block: BlockContent,
): number => {
  const known = positions.get(block);
  if (known !== undefined) {
    if (blocks[known.index] === block) return known.index;
    const shifted = blocks.length - known.fromEnd;
    if (blocks[shifted] === block) return shifted;
  }
  const index = blocks.indexOf(block);
  rememberPosition(blocks, index);
  return index;
};

const rootOf = (blocks: readonly BlockContent[]): IndexNode => {
  const holders = new Map<string, BlockContent[]>();
  const addHolder = (key: string, block: BlockContent): void => {
    const list = holders.get(key);
    if (list === undefined) holders.set(key, [block]);
    else list.push(block);
  };
  for (const [index, block] of blocks.entries()) {
    rememberPosition(blocks, index);
    if (block.type === "paragraph") {
      if (block.paraId !== undefined) addHolder(idKey(block.paraId), block);
      continue;
    }
    for (const [key, held] of locationsIn(block))
      for (let count = 0; count < held.length; count += 1)
        addHolder(key, block);
  }
  return changedRoot(holders);
};

/** Retain only the newest holders per changed key when bounding the chain. */
const settled = (node: IndexOverlay): IndexRoot => {
  const changes = new Map<string, Holders>();
  let at: IndexNode = node;
  while (at.type === "overlay") {
    for (const [key, held] of at.holders)
      if (!changes.has(key)) changes.set(key, held);
    at = at.parent;
  }
  return changedRoot(changes, at);
};

const nodes = new WeakMap<readonly BlockContent[], IndexNode>();
const recent = recentValues<readonly BlockContent[]>();

/**
 * The index of `blocks` from `previous`'s: the ids the differing blocks hold
 * get the holders they have now; every other id keeps its holders.
 */
const derivedFrom = (
  previous: readonly BlockContent[],
  base: IndexNode,
  blocks: readonly BlockContent[],
): IndexNode | undefined => {
  const { start, previousEnd, end } = changedListBounds(previous, blocks);
  const removed = previous.slice(start, previousEnd);
  const added = blocks.slice(start, end);
  // A list that shares little with the base is counted in full.
  if (removed.length + added.length > blocks.length / 2 + 8) return undefined;
  const holders = new Map<string, BlockContent[]>();
  const holdersOf = (key: string): BlockContent[] => {
    let held = holders.get(key);
    if (held === undefined) {
      held = [...holdersIn(base, key)];
      holders.set(key, held);
    }
    return held;
  };
  for (const block of removed)
    for (const [key, located] of locationsIn(block)) {
      const held = holdersOf(key);
      for (let count = 0; count < located.length; count += 1) {
        const at = held.indexOf(block);
        if (at >= 0) held.splice(at, 1);
      }
    }
  for (const [offset, block] of added.entries()) {
    rememberPosition(blocks, start + offset);
    for (const [key, located] of locationsIn(block)) {
      const held = holdersOf(key);
      for (let count = 0; count < located.length; count += 1) held.push(block);
    }
  }
  const node: IndexOverlay = {
    type: "overlay",
    parent: base,
    holders,
    depth: base.depth + 1,
  };
  return node.depth >= MAX_CHAIN ? settled(node) : node;
};

const indexOf = (blocks: readonly BlockContent[]): IndexNode => {
  let node = nodes.get(blocks);
  if (node === undefined) {
    for (const previous of recent.values()) {
      const base = nodes.get(previous);
      if (base === undefined) continue;
      node = derivedFrom(previous, base, blocks);
      break;
    }
    node ??= rootOf(blocks);
    nodes.set(blocks, node);
  }
  recent.remember(blocks);
  return node;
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
    const base = recent.values().at(0);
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
  if (order === "first" && !nodes.has(body.content)) {
    const location = singleLocation(body.content, key);
    if (location) return location;
  }
  const held = holdersIn(indexOf(body.content), key);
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
