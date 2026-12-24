import type { BlockContent, Paragraph } from "../model/document";
import { idKey } from "./ids";
import { changedListBounds } from "./listSplice";
import { recentValues } from "./recentValues";

/**
 * Which blocks of a block list hold a key, without reading the whole list
 * for each version of it.
 *
 * Operations never change a block list in place: each returns a new list
 * that keeps the blocks it left. So a list is indexed once, derived from a
 * list indexed before it along the blocks that differ between the two.
 */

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
/** Where `block` stands in `blocks`. */
export const blockPosition = (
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

/** Calls `visit` with each key a block holds, once per time it holds it. */
type EachKey = (block: BlockContent, visit: (key: string) => void) => void;

/** Which blocks of a block list hold a key. */
type BlockIndex = {
  /**
   * The blocks holding `key`, a block that holds it twice given twice. More
   * than one are in no particular order.
   */
  holders: (
    blocks: readonly BlockContent[],
    key: string,
  ) => readonly BlockContent[];
  /** Whether `blocks` is indexed already. */
  has: (blocks: readonly BlockContent[]) => boolean;
  /** The list asked for last. */
  latest: () => readonly BlockContent[] | undefined;
};

export const blockIndex = (eachKey: EachKey): BlockIndex => {
  const nodes = new WeakMap<readonly BlockContent[], IndexNode>();
  const recent = recentValues<readonly BlockContent[]>();

  const rootOf = (blocks: readonly BlockContent[]): IndexNode => {
    const holders = new Map<string, BlockContent[]>();
    for (const [index, block] of blocks.entries()) {
      rememberPosition(blocks, index);
      eachKey(block, (key) => {
        const held = holders.get(key);
        if (held === undefined) holders.set(key, [block]);
        else held.push(block);
      });
    }
    return changedRoot(holders);
  };

  /**
   * The index of `blocks` from `previous`'s: the keys the differing blocks
   * hold get the holders they have now; every other key keeps its holders.
   */
  const derivedFrom = (
    previous: readonly BlockContent[],
    base: IndexNode,
    blocks: readonly BlockContent[],
  ): IndexNode | undefined => {
    const { start, previousEnd, end } = changedListBounds(previous, blocks);
    // A list that shares little with the base is counted in full.
    if (previousEnd - start + (end - start) > blocks.length / 2 + 8)
      return undefined;
    const holders = new Map<string, BlockContent[]>();
    const holdersOf = (key: string): BlockContent[] => {
      let held = holders.get(key);
      if (held === undefined) {
        held = [...holdersIn(base, key)];
        holders.set(key, held);
      }
      return held;
    };
    for (const block of previous.slice(start, previousEnd))
      eachKey(block, (key) => {
        const held = holdersOf(key);
        const at = held.indexOf(block);
        if (at >= 0) held.splice(at, 1);
      });
    for (const [offset, block] of blocks.slice(start, end).entries()) {
      rememberPosition(blocks, start + offset);
      eachKey(block, (key) => {
        holdersOf(key).push(block);
      });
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
      // The list asked for last may be another story's, sharing no block.
      for (const previous of recent.values()) {
        const base = nodes.get(previous);
        node = base && derivedFrom(previous, base, blocks);
        if (node !== undefined) break;
      }
      node ??= rootOf(blocks);
      nodes.set(blocks, node);
    }
    recent.remember(blocks);
    return node;
  };

  return {
    holders: (blocks, key) => holdersIn(indexOf(blocks), key),
    has: (blocks) => nodes.has(blocks),
    latest: () => recent.values().at(0),
  };
};

/** Calls `visit` with each paragraph of a block list's tree, in document order. */
export const eachParagraph = (
  blocks: readonly BlockContent[],
  visit: (paragraph: Paragraph) => void,
): void => {
  for (const block of blocks)
    switch (block.type) {
      case "paragraph":
        visit(block);
        break;
      case "table":
        for (const row of block.rows)
          for (const cell of row.cells) eachParagraph(cell.content, visit);
        break;
      case "blockSdt":
      case "blockCustomXml":
        eachParagraph(block.content, visit);
        break;
      default:
        break;
    }
};

/** The paragraph ids of a table or wrapper, read once per block. */
const nestedKeys = new WeakMap<BlockContent, readonly string[]>();

/** Which blocks hold the paragraph an id key names. */
export const paragraphBlocks = blockIndex((block, visit) => {
  if (block.type === "paragraph") {
    if (block.paraId !== undefined) visit(idKey(block.paraId));
    return;
  }
  let keys = nestedKeys.get(block);
  if (keys === undefined) {
    const own: string[] = [];
    eachParagraph([block], ({ paraId }) => {
      if (paraId !== undefined) own.push(idKey(paraId));
    });
    keys = own;
    nestedKeys.set(block, keys);
  }
  for (const key of keys) visit(key);
});
