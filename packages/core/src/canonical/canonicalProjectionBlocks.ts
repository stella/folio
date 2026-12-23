/**
 * A story projection's addresses held per top-level block, so the next
 * projection can keep every block an edit left and walk only the ones it
 * changed.
 *
 * A paragraph's start is kept relative to the top-level node holding it, and
 * the paragraph ids are indexed by block, so the blocks after an edit keep
 * their records: their starts follow from the new block starts and their
 * index entries from the number of blocks the edit added or removed.
 */
import type { Result } from "better-result";
import type { Node as PMNode } from "prosemirror-model";

import {
  type ParagraphCommentMarkers,
  visitCommentMarkerItems,
} from "../docx/commentAnchorIndex";
import { visitBookmarkBoundaries } from "../prosemirror/conversion/toProseDoc";
import type { BlockContent, Paragraph } from "../types/document";
import type { CanonicalInlineGaps } from "./canonicalInlineGaps";

export type ParagraphAddress = {
  blockId: string;
  container: readonly BlockContent[];
  start: number;
  text: string;
  /** Each offset's editor positions and the seams they stand for. */
  gaps: CanonicalInlineGaps;
  node: PMNode;
  source: Paragraph;
};

/** A paragraph's text and the editor positions of each of its offsets. */
export type ParagraphInline = Pick<ParagraphAddress, "text" | "gaps">;

/** A paragraph as the top-level block holding it projects it. */
export type BlockParagraph = {
  blockId: string;
  /** The source ordinal at projection time, before any reuse. */
  sourceBlock: number;
  /** The blocks holding the paragraph, or undefined for the story's own. */
  container: readonly BlockContent[] | undefined;
  /** From the start of the top-level node holding it. */
  offset: number;
  /**
   * The paragraph's text and gaps, worked out on the first call: a
   * projection that opens a story aligns each paragraph's source with its
   * editor node only when the paragraph is first addressed. The message
   * says why the two do not align.
   */
  inline: () => Result<ParagraphInline, string>;
  node: PMNode;
  source: Paragraph;
};

/** What projecting one top-level node found. */
export type ProjectedBlock = {
  /** The node the projection walked. */
  node: PMNode;
  /** The story block at the node's index, which the node was projected from when the projection is reusable. */
  source: BlockContent | undefined;
  paragraphs: readonly BlockParagraph[];
  /** The id of every source paragraph the block holds, addressed or not. */
  sourceIds: readonly string[];
  /** The comment ranges open at the block's start and after it, in their set's order. */
  openBefore: readonly number[];
  openAfter: readonly number[];
};

/** The story-wide facts every paragraph's gaps read. */
export type StoryProjectionFacts = {
  pairedBookmarkIds: ReadonlySet<number>;
  rangedIds: ReadonlySet<number>;
  pointIds: ReadonlySet<number>;
  /** Every comment id appearing in any marker in the story. */
  commentIds: ReadonlySet<number>;
};

/** Where a paragraph id stands: its block, and its paragraph there or -1 when it has no address. */
export type ParagraphSlot = { block: number; paragraph: number };

/** Index levels a lookup passes before the index is rebuilt flat. */
const MAX_INDEX_DEPTH = 16;
const MAX_STARTS_DEPTH = 16;

type StartsBase = {
  readonly prev: BlockStarts;
  readonly start: number;
  readonly window: readonly number[];
  readonly delta: number;
  readonly shift: number;
};

/**
 * Top-level ProseMirror node start positions. An edited projection keeps its
 * predecessor as a base and shifts every position after the replaced window by
 * a single `delta` instead of rewriting all starts on every step.
 */
export class BlockStarts {
  readonly length: number;
  private readonly flat: readonly number[] | undefined;
  private readonly base: StartsBase | undefined;
  private readonly depth: number;

  private constructor(
    length: number,
    flat: readonly number[] | undefined,
    base: StartsBase | undefined,
    depth: number,
  ) {
    this.length = length;
    this.flat = flat;
    this.base = base;
    this.depth = depth;
  }

  static of(doc: PMNode): BlockStarts {
    const starts: number[] = [];
    let position = 0;
    for (let child = 0; child < doc.childCount; child += 1) {
      starts.push(position);
      position += doc.child(child).nodeSize;
    }
    return new BlockStarts(starts.length, starts, undefined, 0);
  }

  get(block: number): number | undefined {
    if (block < 0 || block >= this.length) return undefined;
    if (this.flat !== undefined) return this.flat[block];
    const base = this.base;
    if (base === undefined) return undefined;
    if (block < base.start) return base.prev.get(block);
    const local = block - base.start;
    if (local < base.window.length) return base.window[local];
    const prevPos = base.prev.get(block - base.shift);
    return prevPos === undefined ? undefined : prevPos + base.delta;
  }

  replaced({
    start,
    end,
    previousDoc,
    doc,
    window,
  }: {
    start: number;
    end: number;
    previousDoc: PMNode;
    doc: PMNode;
    window: readonly ProjectedBlock[];
  }): BlockStarts {
    if (this.depth + 1 >= MAX_STARTS_DEPTH) return BlockStarts.of(doc);
    const basePos =
      start === 0
        ? 0
        : (this.get(start - 1) ?? 0) + previousDoc.child(start - 1).nodeSize;
    const oldEndPos =
      end === previousDoc.childCount
        ? previousDoc.content.size
        : (this.get(end) ?? previousDoc.content.size);
    const windowStarts: number[] = [];
    let pos = basePos;
    for (const block of window) {
      windowStarts.push(pos);
      pos += block.node.nodeSize;
    }
    const delta = pos - oldEndPos;
    const shift = window.length - (end - start);
    return new BlockStarts(
      doc.childCount,
      undefined,
      { prev: this, start, window: windowStarts, delta, shift },
      this.depth + 1,
    );
  }
}

/**
 * Paragraph ids by the block holding them. An index for the next projection
 * keeps this one as its base and records only the blocks the edit replaced,
 * shifting the slots of the blocks after them, so building it costs the
 * replaced blocks and a lookup at most a few levels.
 */
type IndexBase = {
  index: ParagraphIdIndex;
  /** Ids of the base's replaced blocks. */
  removed: ReadonlySet<string>;
  /**
   * The base's replaced blocks, from `start` up to `end`: an id the window
   * still holds is in the new index's own slots, so the base's slot for any
   * id there is gone, a paragraph a removed block drew (a text box's) too.
   */
  start: number;
  /** The base's blocks from here on stand `shift` blocks later. */
  end: number;
  shift: number;
};

export class ParagraphIdIndex {
  private readonly own: ReadonlyMap<string, ParagraphSlot>;
  private readonly base: IndexBase | undefined;
  private readonly depth: number;

  private constructor(
    own: ReadonlyMap<string, ParagraphSlot>,
    base: IndexBase | undefined,
    depth: number,
  ) {
    this.own = own;
    this.base = base;
    this.depth = depth;
  }

  /** Every id of `blocks`; an addressed paragraph's slot over an unaddressed one of the same id. */
  static of(blocks: readonly ProjectedBlock[]): ParagraphIdIndex {
    return new ParagraphIdIndex(slotsOf(blocks, 0), undefined, 0);
  }

  get(id: string): ParagraphSlot | undefined {
    const own = this.own.get(id);
    if (own !== undefined) return own;
    const base = this.base;
    if (base === undefined || base.removed.has(id)) return undefined;
    const slot = base.index.get(id);
    if (slot === undefined || slot.block < base.start) return slot;
    if (slot.block < base.end) return undefined;
    return { block: slot.block + base.shift, paragraph: slot.paragraph };
  }

  /**
   * This index with its blocks from `start` up to `end` replaced by
   * `window`, the blocks after them moved by the difference. `blocks` is the
   * new projection's every block, read when the index is rebuilt flat.
   */
  replaced({
    start,
    end,
    removed,
    window,
    blocks,
  }: {
    start: number;
    end: number;
    removed: ReadonlySet<string>;
    window: readonly ProjectedBlock[];
    blocks: readonly ProjectedBlock[];
  }): ParagraphIdIndex {
    if (this.depth + 1 >= MAX_INDEX_DEPTH) return ParagraphIdIndex.of(blocks);
    return new ParagraphIdIndex(
      slotsOf(window, start),
      { index: this, removed, start, end, shift: start + window.length - end },
      this.depth + 1,
    );
  }
}

const slotsOf = (
  blocks: readonly ProjectedBlock[],
  first: number,
): Map<string, ParagraphSlot> => {
  const slots = new Map<string, ParagraphSlot>();
  for (const [index, block] of blocks.entries())
    for (const id of block.sourceIds)
      slots.set(id, { block: first + index, paragraph: -1 });
  for (const [index, block] of blocks.entries())
    for (const [paragraph, { blockId }] of block.paragraphs.entries())
      slots.set(blockId, { block: first + index, paragraph });
  return slots;
};

/** Whether two id lists hold the same ids in the same order. */
export const sameIdOrder = (
  left: readonly number[],
  right: readonly number[],
): boolean =>
  left.length === right.length && left.every((id, at) => right[at] === id);

const bookmarkFactContributions = (
  blocks: readonly BlockContent[],
): number[] => {
  const contributions: number[] = [];
  visitBookmarkBoundaries(blocks, ({ id, type, placement }) =>
    contributions.push(
      type === "start" ? 0 : 1,
      placement === "inline" ? 0 : 1,
      id,
    ),
  );
  return contributions;
};

type UpdatedStoryFactsOptions = {
  previous: StoryProjectionFacts;
  before: readonly BlockContent[];
  after: readonly BlockContent[];
  markersOf: ParagraphCommentMarkers;
};

/**
 * The story-wide facts when `after` replaces `before` inside a reusable
 * projection, or undefined when the change can affect kept blocks outside the
 * replaced window.
 *
 * Brand-new comment ids (absent from `previous.commentIds`) cannot be
 * referenced by any kept block; as long as `projectChangedBlocks` also checks
 * that `openAfter` matches `following.openBefore`, adding a self-contained
 * comment inside the window updates `facts` incrementally without re-walking
 * the rest of the story.
 */
export const updatedStoryFacts = ({
  previous,
  before,
  after,
  markersOf,
}: UpdatedStoryFactsOptions): StoryProjectionFacts | undefined => {
  if (
    !sameIdOrder(
      bookmarkFactContributions(before),
      bookmarkFactContributions(after),
    )
  )
    return undefined;
  const beforeComments: number[] = [];
  visitCommentMarkerItems(before, {
    markersOf,
    visit(item, position) {
      if (item.type === "commentRangeStart") beforeComments.push(2, item.id);
      if (item.type === "commentReference") beforeComments.push(3, item.id);
      if (item.type === "commentRangeEnd" && position === "positioned")
        beforeComments.push(4, item.id);
    },
  });
  const existingAfter: number[] = [];
  const addedIds = new Set<number>();
  const addedRanged = new Set<number>();
  const addedReferenced = new Set<number>();
  visitCommentMarkerItems(after, {
    markersOf,
    visit(item, position) {
      if (previous.commentIds.has(item.id)) {
        if (item.type === "commentRangeStart") existingAfter.push(2, item.id);
        if (item.type === "commentReference") existingAfter.push(3, item.id);
        if (item.type === "commentRangeEnd" && position === "positioned")
          existingAfter.push(4, item.id);
        return;
      }
      addedIds.add(item.id);
      if (item.type === "commentRangeStart") addedRanged.add(item.id);
      if (item.type === "commentReference") addedReferenced.add(item.id);
    },
  });
  if (!sameIdOrder(beforeComments, existingAfter)) return undefined;
  if (addedIds.size === 0) return previous;
  const addedPoint = [...addedReferenced].filter((id) => !addedRanged.has(id));
  return {
    pairedBookmarkIds: previous.pairedBookmarkIds,
    rangedIds:
      addedRanged.size === 0
        ? previous.rangedIds
        : new Set([...previous.rangedIds, ...addedRanged]),
    pointIds:
      addedPoint.length === 0
        ? previous.pointIds
        : new Set([...previous.pointIds, ...addedPoint]),
    commentIds: new Set([...previous.commentIds, ...addedIds]),
  };
};
