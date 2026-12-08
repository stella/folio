/**
 * Range boundaries in content a resolution removes.
 *
 * A bookmark, comment or move range boundary is a position, not revision
 * payload. Rejecting a change removes the content it added (an insertion, a
 * move's destination) but keeps every boundary that content held where it
 * was, so a range shrinks to what remains and nothing a user placed is
 * dropped. A range that leaves ending before its start covers nothing, so
 * its end closes on its start: every range stays well-formed.
 *
 * Accepting a change removes what a direct deletion made earlier would: it
 * keeps the endpoints of balanced comment and move ranges that continue past
 * the removed content, so accepting a tracked deletion equals deleting directly.
 *
 * A comment whose whole range was removed is the comment owner's to retire
 * (see `isCommentExhausted`); its boundaries go with it.
 *
 * A paragraph that goes whole takes none of its boundaries with it
 * ({@link paragraphRemains}): its bookmarks, move ranges and comment anchors
 * normally go to a paragraph that stays. If that would move a block-level
 * range boundary past an opaque block or a section break, it stands at
 * the original gap.
 */

import { panic } from "better-result";

import type {
  BlockContent,
  DocumentBody,
  Paragraph,
  PositionedBookmarkMarker,
  Run,
} from "../model/document";
import {
  copyOriginAncestorsOf,
  isTrackedRunContent,
  recordsCopyOrigin,
  rejectCopyOriginAncestorsInNodes,
} from "./copyOriginAncestors";
import {
  childNodes,
  type CommentAnchorCarrier,
  type InlineNode,
  isCommentAnchor,
  isEmptyRecord,
  leafSpans,
  rebuildNode,
  sameOwnFields,
} from "./leaves";
import { itemBefore } from "./listItems";
import { isHyperlinkChild } from "./offsets";
import { isTrackedWrapper } from "./review";

const BOUNDARY_SIDES: {
  readonly bookmarkStart: {
    readonly family: "bookmark";
    readonly side: "start";
  };
  readonly bookmarkEnd: {
    readonly family: "bookmark";
    readonly side: "end";
  };
  readonly commentRangeStart: {
    readonly family: "comment";
    readonly side: "start";
  };
  readonly commentRangeEnd: {
    readonly family: "comment";
    readonly side: "end";
  };
  readonly moveFromRangeStart: {
    readonly family: "moveFrom";
    readonly side: "start";
  };
  readonly moveFromRangeEnd: {
    readonly family: "moveFrom";
    readonly side: "end";
  };
  readonly moveToRangeStart: {
    readonly family: "moveTo";
    readonly side: "start";
  };
  readonly moveToRangeEnd: {
    readonly family: "moveTo";
    readonly side: "end";
  };
} = {
  bookmarkStart: { family: "bookmark", side: "start" },
  bookmarkEnd: { family: "bookmark", side: "end" },
  commentRangeStart: { family: "comment", side: "start" },
  commentRangeEnd: { family: "comment", side: "end" },
  moveFromRangeStart: { family: "moveFrom", side: "start" },
  moveFromRangeEnd: { family: "moveFrom", side: "end" },
  moveToRangeStart: { family: "moveTo", side: "start" },
  moveToRangeEnd: { family: "moveTo", side: "end" },
} as const satisfies Record<string, { family: string; side: "start" | "end" }>;

export const rangeBoundaryDefinitions = (): {
  readonly bookmarkStart: {
    readonly family: "bookmark";
    readonly side: "start";
  };
  readonly bookmarkEnd: {
    readonly family: "bookmark";
    readonly side: "end";
  };
  readonly commentRangeStart: {
    readonly family: "comment";
    readonly side: "start";
  };
  readonly commentRangeEnd: {
    readonly family: "comment";
    readonly side: "end";
  };
  readonly moveFromRangeStart: {
    readonly family: "moveFrom";
    readonly side: "start";
  };
  readonly moveFromRangeEnd: {
    readonly family: "moveFrom";
    readonly side: "end";
  };
  readonly moveToRangeStart: {
    readonly family: "moveTo";
    readonly side: "start";
  };
  readonly moveToRangeEnd: {
    readonly family: "moveTo";
    readonly side: "end";
  };
} => BOUNDARY_SIDES;

type BoundaryType = keyof typeof BOUNDARY_SIDES;
type Boundary = Extract<InlineNode, { type: BoundaryType }>;
type CommentAnchor = CommentAnchorCarrier;
type OrderedBoundary = Exclude<Boundary, CommentAnchor>;

export const isBoundary = (node: InlineNode): node is Boundary =>
  Object.hasOwn(BOUNDARY_SIDES, node.type);

/** The range a boundary belongs to: its family and id. */
const rangeKey = (boundary: Boundary): string =>
  `${BOUNDARY_SIDES[boundary.type].family}:${boundary.id}`;

/** Comment ids with both a start and an end among `nodes`. */
export const pairedCommentRanges = (
  nodes: readonly InlineNode[],
): ReadonlySet<number> => {
  const starts = new Set<number>();
  const ends = new Set<number>();
  const visit = (items: readonly InlineNode[]): void => {
    for (const node of items) {
      if (node.type === "commentRangeStart") starts.add(node.id);
      if (node.type === "commentRangeEnd") ends.add(node.id);
      visit(childNodes(node) ?? []);
    }
  };
  visit(nodes);
  return new Set([...starts].filter((id) => ends.has(id)));
};

/**
 * The boundaries a rejection kept from removed content, and their ranges.
 * Each kept boundary maps to the date of the revision it was kept from, the
 * empty string when that revision has none.
 */
export type RelocatedBoundaries = {
  ranges: Set<string>;
  nodes: WeakMap<InlineNode, string>;
};

export const noRelocatedBoundaries = (): RelocatedBoundaries => ({
  ranges: new Set(),
  nodes: new WeakMap(),
});

/**
 * The range boundaries removed content leaves where it was, in document
 * order. Rejecting keeps every one and records it in `relocated`, for
 * {@link wellFormedRanges}; accepting keeps the source occurrences selected
 * by the balanced-range deletion plan, in their original containing records.
 *
 * A pending deletion nested in rejected content that this resolution does not
 * resolve (`leavesPending`) keeps the boundaries it holds inside it, still
 * pending: rejecting the content around it says nothing about the deletion,
 * so accepting it later removes them, as deleting them directly does, and
 * rejecting it keeps them. A deletion holding no such boundary goes with the
 * content. An automatic note mark is source-owned content too: its formatted
 * run survives removal, inside every revision this resolution leaves pending.
 */
export const removedContentBoundaries = ({
  nodes,
  rejecting,
  pairedComments,
  ownedCommentRanges,
  relocated,
  revisionDate = "",
  leavesPending = () => false,
  keptPaths,
  path,
  keepAutomaticMark = () => [],
}: {
  nodes: readonly InlineNode[];
  rejecting: boolean;
  pairedComments: ReadonlySet<number>;
  /** Complete comment ranges in the removed wrapper, before examining any slices. */
  ownedCommentRanges: ReadonlySet<number>;
  relocated: RelocatedBoundaries;
  /** The date of the revision whose content is removed. */
  revisionDate?: string;
  /** Whether the resolution leaves the revision with this id pending. */
  leavesPending?: (revisionId: number) => boolean;
  /** Occurrences an accepted deletion must keep to retain balanced ranges. */
  keptPaths: ReadonlySet<string>;
  path: readonly number[];
  /** The resolver retains a note's owned mark, with its run properties resolved. */
  keepAutomaticMark?: (run: Run) => readonly InlineNode[];
}): InlineNode[] =>
  nodes.flatMap((node, index): InlineNode[] => {
    const sourcePath = [...path, index];
    if (!rejecting && isBoundary(node))
      return keptPaths.has(sourcePath.join(".")) ? [node] : [];
    if (isBoundary(node) && rejecting) {
      relocated.ranges.add(rangeKey(node));
      relocated.nodes.set(node, revisionDate);
      return [node];
    }
    if (isCommentAnchor(node))
      return pairedComments.has(node.id) && !ownedCommentRanges.has(node.id)
        ? [node]
        : [];
    if (node.type === "run") {
      const marks = keepAutomaticMark(node);
      if (marks.length > 0) return [...marks];
    }
    const inner = removedContentBoundaries({
      nodes: childNodes(node) ?? [],
      rejecting,
      pairedComments,
      ownedCommentRanges,
      relocated,
      revisionDate,
      leavesPending,
      keptPaths,
      path: sourcePath,
      keepAutomaticMark,
    });
    // A direct deletion around a kept endpoint retains the source records
    // holding it. Acceptance preserves that same ancestry; rejection still
    // floats boundaries through its explicit source-owner joins below.
    if (!rejecting && inner.length > 0 && !isTrackedWrapper(node))
      return [rebuildNode(node, inner)];
    if (
      isTrackedWrapper(node) &&
      inner.length > 0 &&
      leavesPending(node.info.id) &&
      ((rejecting && node.type === "deletion") ||
        leafSpans(inner).some(({ node: leaf }) => leaf.type === "noteMarker"))
    ) {
      const content = inner.map((kept) =>
        isTrackedRunContent(kept)
          ? kept
          : panic("A retained boundary or note mark is tracked run content."),
      );
      if (leafSpans(inner).some(({ node: leaf }) => leaf.type === "noteMarker"))
        return [{ ...node, content }];
      const { resolutionJoins: _joins, ...pending } = node;
      return [{ ...pending, content }];
    }
    return inner;
  });

/** A boundary a block list holds between its blocks. */
export type BlockBoundary = Exclude<Boundary, CommentAnchor>;

/**
 * Whether a block-list entry is a range boundary standing between blocks. A
 * block list holds no comment anchor, so every boundary in it is one of these.
 */
export const isBlockBoundary = (block: BlockContent): block is BlockBoundary =>
  Object.hasOwn(BOUNDARY_SIDES, block.type);

/** The block after a paragraph, past the range boundaries standing before it. */
export type BlockFollower = {
  /** The follower's index, or the list's length when none follows. */
  index: number;
  block: BlockContent | undefined;
  /** The boundaries between the paragraph and its follower, in order. */
  standing: BlockBoundary[];
};

/**
 * What follows the block at `index` for adjacency. A range boundary standing
 * between blocks marks a position, not content: it neither separates two
 * paragraphs nor follows one, so the follower is the first block past it, and
 * a paragraph with only boundaries after it ends its container.
 */
export const blockFollower = (
  blocks: readonly BlockContent[],
  index: number,
): BlockFollower => {
  const standing: BlockBoundary[] = [];
  let next = index + 1;
  for (; next < blocks.length; next += 1) {
    const block = blocks[next] ?? panic("A block is listed.");
    if (!isBlockBoundary(block)) break;
    standing.push(block);
  }
  return { index: next, block: blocks[next], standing };
};

/** The last block of a list that is not a range boundary standing there. */
export const lastBlockPastBoundaries = (
  blocks: readonly BlockContent[],
): BlockContent | undefined =>
  blocks.findLast((block) => !isBlockBoundary(block));

/**
 * The paragraph that resolving a pending change of a paragraph mark can
 * join with the paragraph at `index` of `blocks`, on `side`: the one whose
 * mark it is before it, the one its own mark joins after it. `undefined`
 * when none can.
 */
export const joinNeighbour = (
  blocks: readonly BlockContent[],
  { index, side }: { index: number; side: "before" | "after" },
): Paragraph | undefined => {
  /**
   * The block the mark of the paragraph at `at` joins it with, past the
   * range boundaries between them, whether or not that mark ends a section.
   */
  const follower = (at: number): BlockContent | undefined =>
    blocks[at]?.type === "paragraph"
      ? blockFollower(blocks, at).block
      : undefined;
  const own = blocks[index];
  if (own?.type !== "paragraph") return undefined;
  if (side === "after") {
    const next = follower(index);
    return next?.type === "paragraph" ? next : undefined;
  }
  let previousAt = index - 1;
  for (let block = blocks[previousAt]; block !== undefined;) {
    if (!isBlockBoundary(block)) break;
    previousAt -= 1;
    block = blocks[previousAt];
  }
  const previous = blocks[previousAt];
  return previous?.type === "paragraph" && follower(previousAt) === own
    ? previous
    : undefined;
};

/** Every range boundary in `content`, at any depth, in document order. */
export const rangeBoundariesIn = (content: readonly InlineNode[]): Boundary[] =>
  content.flatMap((node) =>
    isBoundary(node) ? [node] : rangeBoundariesIn(childNodes(node) ?? []),
  );

const collectParagraphBoundaryCarriers = (
  content: readonly InlineNode[],
  carriers: (Boundary | CommentAnchor)[],
): void => {
  for (const node of content) {
    if (isCommentAnchor(node)) {
      carriers.push(node);
      continue;
    }
    if (isBoundary(node)) {
      carriers.push(node);
      continue;
    }
    collectParagraphBoundaryCarriers(childNodes(node) ?? [], carriers);
  }
};

const paragraphBoundaryCarriersIn = (
  content: readonly InlineNode[],
): (Boundary | CommentAnchor)[] => {
  const carriers: (Boundary | CommentAnchor)[] = [];
  collectParagraphBoundaryCarriers(content, carriers);
  return carriers;
};

type OrderedOccurrence = {
  key: string;
  side: "start" | "end";
  node: OrderedBoundary;
};

const isOrderedBoundary = (
  node: InlineNode | BlockContent,
): node is OrderedBoundary =>
  Object.hasOwn(BOUNDARY_SIDES, node.type) &&
  node.type !== "commentRangeStart" &&
  node.type !== "commentRangeEnd";

const orderedKey = (node: OrderedBoundary): string =>
  `${BOUNDARY_SIDES[node.type].family}:${node.id}`;

const orderedOccurrence = (node: OrderedBoundary): OrderedOccurrence => ({
  key: orderedKey(node),
  side: BOUNDARY_SIDES[node.type].side,
  node,
});

const bookmarkPositions = (
  markers: readonly PositionedBookmarkMarker[] | undefined,
  siblingCount: number,
): ReadonlyMap<number, readonly PositionedBookmarkMarker[]> => {
  const positions = new Map<number, PositionedBookmarkMarker[]>();
  for (const marker of markers ?? []) {
    if (
      !Number.isInteger(marker.index) ||
      marker.index < 0 ||
      marker.index > siblingCount
    )
      continue;
    const atPosition = positions.get(marker.index) ?? [];
    atPosition.push(marker);
    positions.set(marker.index, atPosition);
  }
  return positions;
};

const bookmarkMarkersAt = (
  positions: ReadonlyMap<number, readonly PositionedBookmarkMarker[]>,
  index: number,
): readonly PositionedBookmarkMarker[] => positions.get(index) ?? [];

type InsertsInvertedRangeOptions = {
  body: DocumentBody;
  paragraph: Paragraph;
  candidateContent: readonly InlineNode[];
  incomingContent: readonly InlineNode[];
};

export const insertsInvertedRange = ({
  body,
  paragraph,
  candidateContent,
  incomingContent,
}: InsertsInvertedRangeOptions): boolean => {
  const incoming = new WeakSet<OrderedBoundary>();
  const incomingKeys = new Set<string>();
  const occurrences: OrderedOccurrence[] = [];
  const rememberBoundary = (node: OrderedBoundary): void => {
    incomingKeys.add(orderedKey(node));
    incoming.add(node);
  };
  const rememberIncoming = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isOrderedBoundary(node)) rememberBoundary(node);
      rememberIncoming(childNodes(node) ?? []);
    }
  };
  rememberIncoming(incomingContent);
  if (incomingKeys.size === 0) return false;

  const appendBoundary = (node: OrderedBoundary): void => {
    const occurrence = orderedOccurrence(node);
    if (incomingKeys.has(occurrence.key)) occurrences.push(occurrence);
  };
  const visitInline = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isOrderedBoundary(node)) appendBoundary(node);
      visitInline(childNodes(node) ?? []);
    }
  };
  const visitBlocks = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (isOrderedBoundary(block)) {
        appendBoundary(block);
        continue;
      }
      switch (block.type) {
        case "paragraph":
          visitInline(block === paragraph ? candidateContent : block.content);
          break;
        case "table": {
          const tableBookmarkPositions = bookmarkPositions(
            block.bookmarks,
            block.rows.length,
          );
          for (let rowIndex = 0; rowIndex <= block.rows.length; rowIndex += 1) {
            for (const positioned of bookmarkMarkersAt(
              tableBookmarkPositions,
              rowIndex,
            ))
              appendBoundary(positioned.marker);
            if (rowIndex === block.rows.length) break;
            const row = block.rows[rowIndex];
            if (row === undefined) continue;
            const rowBookmarkPositions = bookmarkPositions(
              row.bookmarks,
              row.cells.length,
            );
            for (
              let cellIndex = 0;
              cellIndex <= row.cells.length;
              cellIndex += 1
            ) {
              for (const positioned of bookmarkMarkersAt(
                rowBookmarkPositions,
                cellIndex,
              ))
                appendBoundary(positioned.marker);
              const cell = row.cells[cellIndex];
              if (cell !== undefined) visitBlocks(cell.content);
            }
          }
          break;
        }
        case "blockSdt":
        case "blockCustomXml":
          visitBlocks(block.content);
          break;
        // A comment's range orders nothing here, between blocks or inside one.
        case "commentRangeStart":
        case "commentRangeEnd":
        case "preservedBlock":
          break;
        default: {
          const unreachable: never = block;
          return unreachable;
        }
      }
    }
  };
  visitBlocks(body.content);

  const byKey = new Map<string, OrderedOccurrence[]>();
  for (const occurrence of occurrences) {
    const group = byKey.get(occurrence.key) ?? [];
    group.push(occurrence);
    byKey.set(occurrence.key, group);
  }
  for (const group of byKey.values()) {
    if (group.length !== 2) continue;
    const start = group.findIndex(({ side }) => side === "start");
    const end = group.findIndex(({ side }) => side === "end");
    if (
      start >= 0 &&
      end >= 0 &&
      end < start &&
      group.some(({ node }) => incoming.has(node))
    )
      return true;
  }
  return false;
};

/**
 * What a paragraph that goes whole leaves for the nearest paragraph that
 * stays: every bookmark, move range boundary and comment anchor it holds, at
 * any depth, in source order. A comment with both anchors there becomes a
 * point there, so the comment and its anchor survive the paragraph.
 */
export const paragraphRemains = (
  content: readonly InlineNode[],
): (Boundary | CommentAnchor)[] =>
  paragraphBoundaryCarriersIn(rejectCopyOriginAncestorsInNodes(content, 0));

type ParagraphBoundaryRemovalOptions = {
  blocks: readonly BlockContent[];
  index: number;
};

type ParagraphBoundaryRemovalPlan =
  | { type: "blocked" }
  | {
      type: "removed";
      blocks: BlockContent[];
      effects: readonly {
        type: "retained-range-boundaries";
        receiver: Paragraph;
      }[];
    };

/** The paragraph in the same block list that can receive inline-only anchors. */
export const paragraphBoundaryReceiverIndex = ({
  blocks,
  start,
  end,
}: {
  blocks: readonly BlockContent[];
  start: number;
  end: number;
}): number =>
  blocks[start - 1]?.type === "paragraph"
    ? start - 1
    : blocks.findIndex(
        (block, position) => position >= end && block.type === "paragraph",
      );

/** Whether an inline receiver would move the range out of its original block gap. */
export const keepsParagraphBoundaryGap = ({
  blocks,
  gap,
  receiverIndex,
}: {
  blocks: readonly BlockContent[];
  /** The blocks before this index, if any, precede the removed paragraphs. */
  gap: number;
  receiverIndex: number;
}): boolean => {
  const receiver = blocks[receiverIndex];
  if (receiver?.type !== "paragraph") return false;
  return receiverIndex < gap
    ? receiver.sectionProperties !== undefined
    : blocks
        .slice(gap, receiverIndex)
        .some((block) => block.type !== "table" && !isBlockBoundary(block));
};

/**
 * `blocks` without the paragraph at `index`, which no paragraph follows to
 * join, and the nearest paragraph that stays holding what it leaves
 * ({@link paragraphRemains}): the one just before it, at its end, else the
 * first paragraph after it in the same list, at its start. Range boundaries
 * stay in the gap if moving them would cross a surviving opaque block or
 * section break. Inline-only anchors still need a paragraph host.
 * Blocked when no other paragraph stands in the list to receive the
 * removed paragraph's boundaries.
 */
export const planParagraphBoundaryRemoval = ({
  blocks,
  index,
}: ParagraphBoundaryRemovalOptions): ParagraphBoundaryRemovalPlan => {
  const paragraph = blocks[index];
  if (paragraph?.type !== "paragraph")
    return panic("Only a paragraph leaves its range boundaries.");
  const carriers = paragraphRemains(paragraph.content);
  const remaining = [...blocks.slice(0, index), ...blocks.slice(index + 1)];
  if (carriers.length === 0)
    return { type: "removed", blocks: remaining, effects: [] };
  const receiverIndex = paragraphBoundaryReceiverIndex({
    blocks: remaining,
    start: index,
    end: index,
  });
  const receiver = remaining[receiverIndex];
  if (receiver?.type !== "paragraph") return { type: "blocked" };
  // Moving the boundaries into this paragraph would cross a surviving
  // block or section boundary. The gap itself can hold the block markers.
  const keepsGap = keepsParagraphBoundaryGap({
    blocks: remaining,
    gap: index,
    receiverIndex,
  });
  const standing = keepsGap
    ? carriers.filter(isBoundary).map((boundary) => {
        if (!("keptCut" in boundary)) return boundary;
        const { keptCut: _cut, ...marker } = boundary;
        return marker;
      })
    : [];
  // When a paragraph precedes the gap, a block-level commentRangeEnd attaches
  // to it while a commentRangeStart waits for the next paragraph, inverting
  // any paired comment range left standing together in the gap.
  const hasParagraph = (items: readonly BlockContent[]): boolean =>
    items.some((block) => {
      switch (block.type) {
        case "paragraph":
          return true;
        case "blockSdt":
        case "blockCustomXml":
          return hasParagraph(block.content);
        case "table":
          return block.rows.some((row) =>
            row.cells.some((cell) => hasParagraph(cell.content)),
          );
        default:
          return false;
      }
    });
  if (
    pairedCommentRanges(standing).size > 0 &&
    hasParagraph(remaining.slice(0, index))
  )
    return { type: "blocked" };
  const incoming = keepsGap
    ? carriers.filter((carrier) => !isBoundary(carrier))
    : carriers;
  if (incoming.length > 0)
    remaining[receiverIndex] = {
      ...receiver,
      content:
        receiverIndex < index
          ? [...receiver.content, ...incoming]
          : [...incoming, ...receiver.content],
    };
  return {
    type: "removed",
    blocks:
      standing.length === 0
        ? remaining
        : [
            ...remaining.slice(0, index),
            ...standing,
            ...remaining.slice(index),
          ],
    effects:
      incoming.length === 0
        ? []
        : [{ type: "retained-range-boundaries", receiver }],
  };
};

/**
 * `nodes` with every deletion `created` names split around the range
 * boundaries directly in it, so they stand outside it, and those
 * boundaries, in document order. Deleting a paragraph takes its content,
 * not a position a user placed in it: accepting the deletion leaves these
 * boundaries where they were, as deleting directly does, and rejecting it
 * gives every piece back in place. A piece takes its deletion's own
 * resolution joins only at the deletion's outer edges.
 */
export const withBoundariesOutsideDeletion = (
  nodes: readonly InlineNode[],
  created: (node: InlineNode) => boolean,
): { nodes: InlineNode[]; standing: Boundary[] } => {
  const standing: Boundary[] = [];
  const visit = (items: readonly InlineNode[]): InlineNode[] =>
    items.flatMap((node) => {
      const children = childNodes(node);
      if (children === undefined) return [node];
      if (!created(node) || node.type !== "deletion") {
        const next = visit(children);
        return next.every((child, index) => child === children[index]) &&
          next.length === children.length
          ? [node]
          : [rebuildNode(node, next)];
      }
      const groups: InlineNode[][] = [[]];
      const between: Boundary[] = [];
      for (const child of children) {
        if (isBoundary(child)) {
          between.push(child);
          groups.push([]);
        } else groups.at(-1)?.push(child);
      }
      if (between.length === 0) return [node];
      standing.push(...between);
      const joins = node.resolutionJoins;
      const last = groups.length - 1;
      const out: InlineNode[] = [];
      for (const [index, group] of groups.entries()) {
        if (group.length > 0) {
          // SAFETY: rebuilding a deletion with other children keeps its type.
          const piece = rebuildNode(node, group) as typeof node;
          if (joins !== undefined)
            piece.resolutionJoins = {
              ...joins,
              before: index === 0 ? joins.before : 0,
              after: index === last ? joins.after : 0,
            };
          out.push(piece);
        }
        const boundary = between[index];
        if (boundary !== undefined) out.push(boundary);
      }
      return out;
    });
  return { nodes: visit(nodes), standing };
};

/**
 * What a rejection keeps where removed content was: a range boundary, or a
 * pending deletion the rejection leaves, holding only such keeps
 * ({@link removedContentBoundaries}). It is placed as the boundaries it holds.
 */
export const isKeptBoundaryCarrier = (node: InlineNode): boolean =>
  isBoundary(node) ||
  (node.type === "deletion" &&
    node.content.length > 0 &&
    node.content.every(isKeptBoundaryCarrier));

/** A marker recording a kept cut, or a deletion holding only such markers. */
export const standsInKeptCut = (node: InlineNode): boolean =>
  node.type === "deletion"
    ? node.content.length > 0 && node.content.every(standsInKeptCut)
    : isBoundary(node) && node.keptCut !== undefined;

/**
 * Which kept boundaries each container may hold, as its model declares. A
 * tracked change holds none: a kept boundary never lands inside a pending
 * change, it stands beside it, so the change is resolved without taking
 * away or adding a boundary it never held.
 */
const HOLDS: Partial<
  Record<InlineNode["type"], (boundary: Boundary) => boolean>
> = {
  inlineSdt: () => true,
  hyperlink: isHyperlinkChild,
  inlineWrapper: () => true,
};

export type PlaceBesideEdgeChange = (options: {
  children: readonly InlineNode[];
  boundaries: readonly InlineNode[];
  depth: number;
  edge: "start" | "end";
}) => InlineNode[] | undefined;

/**
 * `node` with `boundaries` at its start or end, as deep as `depth` containers
 * in as the containers on the way can hold them: where removed content that
 * cut those containers was, so the pieces it separated still join around the
 * boundaries, down to the level that holds them. `undefined` when `node`
 * itself cannot hold them, or `depth` is 0.
 */
export const withBoundariesAtEdge = (
  node: InlineNode,
  boundaries: readonly InlineNode[],
  depth: number,
  edge: "start" | "end",
  placeBesideChange?: PlaceBesideEdgeChange,
): InlineNode | undefined => {
  if (depth <= 0 || boundaries.length === 0) return undefined;
  const children = childNodes(node);
  const holds = HOLDS[node.type];
  const holdsKept = (kept: InlineNode): boolean => {
    if (holds === undefined) return false;
    if (isBoundary(kept)) return holds(kept);
    return (
      kept.type === "deletion" &&
      isKeptBoundaryCarrier(kept) &&
      (node.type !== "hyperlink" || isHyperlinkChild(kept)) &&
      kept.content.every(holdsKept)
    );
  };
  if (children === undefined || holds === undefined) return undefined;
  // As deep as the cut reaches first: a container on the way that cannot hold
  // a kept deletion itself, as a link, still passes it to one inside that can.
  const inner = edge === "start" ? children.at(0) : children.at(-1);
  const nested =
    depth > 1 && inner !== undefined
      ? withBoundariesAtEdge(
          inner,
          boundaries,
          depth - 1,
          edge,
          placeBesideChange,
        )
      : undefined;
  if (nested !== undefined)
    return rebuildNode(
      node,
      edge === "start"
        ? [nested, ...children.slice(1)]
        : [...children.slice(0, -1), nested],
    );
  if (!boundaries.every(holdsKept)) return undefined;
  if (depth > 1 && inner !== undefined && isTrackedWrapper(inner)) {
    const placed = placeBesideChange?.({
      children,
      boundaries,
      depth: depth - 1,
      edge,
    });
    if (placed !== undefined) return rebuildNode(node, placed);
  }
  return rebuildNode(
    node,
    edge === "start"
      ? [...boundaries, ...children]
      : [...children, ...boundaries],
  );
};

/**
 * Two lists a join meets at a seam `depth` containers deep, with the range
 * boundaries standing between them (at the end of `left` or the start of
 * `right`, held by no record) moved inside the piece the join merges: the
 * start of `right`'s first record, else the end of `left`'s last. A
 * boundary a rejection kept there then lands where it lands when the join
 * happens first. The records either side are pieces the join merges only
 * when they are alike, two pieces of one container its cut split; a record
 * beside the seam that is no such piece, as a content control after
 * pieces a rejection took away, never receives them. Matching containers
 * can hold a kept cut at their facing child edges. The one exception is a
 * rejected added mark that split a record: markers kept from an insertion
 * made inside that record, which name the mark as holding them, reach this
 * already placed by the caller in the record's piece across the mark, as
 * they belong to that record while the split is pending (reading B).
 */
export const withSeamBoundariesInside = (
  {
    left,
    right,
    depth,
  }: {
    left: readonly InlineNode[];
    right: readonly InlineNode[];
    depth: number;
  },
  isStanding: (node: InlineNode) => boolean = isKeptBoundaryCarrier,
): { left: readonly InlineNode[]; right: readonly InlineNode[] } => {
  const isStandingBoundary = (node: InlineNode | undefined): boolean =>
    node !== undefined && isStanding(node);
  let leftEnd = left.length;
  while (leftEnd > 0 && isStandingBoundary(left[leftEnd - 1])) leftEnd -= 1;
  let rightStart = 0;
  while (rightStart < right.length && isStandingBoundary(right[rightStart]))
    rightStart += 1;
  const boundaries = [...left.slice(leftEnd), ...right.slice(0, rightStart)];
  const before = itemBefore(left, leftEnd);
  const after = right.at(rightStart);
  if (
    before === undefined ||
    after === undefined ||
    !sameOwnFields(before, after)
  )
    return { left, right };
  if (boundaries.length === 0) {
    if (depth <= 1 || HOLDS[before.type] === undefined) return { left, right };
    const beforeChildren = childNodes(before);
    const afterChildren = childNodes(after);
    if (beforeChildren === undefined || afterChildren === undefined)
      return { left, right };
    // At a nested edge, only markers carrying a kept cut can move. An
    // authored boundary there is part of the source piece's own content.
    const nested = withSeamBoundariesInside(
      { left: beforeChildren, right: afterChildren, depth: depth - 1 },
      standsInKeptCut,
    );
    if (nested.left === beforeChildren && nested.right === afterChildren)
      return { left, right };
    return {
      left: [...left.slice(0, -1), rebuildNode(before, nested.left)],
      right: [rebuildNode(after, nested.right), ...right.slice(1)],
    };
  }
  // Pieces still held in a pending deletion or move source stand only once
  // it is rejected: the boundaries stand between them, as a seam inside the
  // paragraph leaves them beside such a piece, at whatever depth it is.
  const heldInRemoval = (node: InlineNode | undefined): boolean =>
    node?.type === "deletion" || node?.type === "moveFrom";
  let reach = 0;
  let beforeLevel: InlineNode | undefined = before;
  let afterLevel: InlineNode | undefined = after;
  while (
    reach < depth &&
    beforeLevel !== undefined &&
    afterLevel !== undefined &&
    !heldInRemoval(beforeLevel) &&
    !heldInRemoval(afterLevel)
  ) {
    reach += 1;
    beforeLevel = childNodes(beforeLevel)?.at(-1);
    afterLevel = childNodes(afterLevel)?.at(0);
  }
  if (reach === 0) return { left, right };
  const intoAfter = withBoundariesAtEdge(after, boundaries, reach, "start");
  if (intoAfter !== undefined)
    return {
      left: left.slice(0, leftEnd),
      right: [intoAfter, ...right.slice(rightStart + 1)],
    };
  const intoBefore = withBoundariesAtEdge(before, boundaries, reach, "end");
  if (intoBefore === undefined) return { left, right };
  return {
    left: [...left.slice(0, leftEnd - 1), intoBefore],
    right: right.slice(rightStart),
  };
};

type Occurrence = { paragraph: string; node: Boundary };

/**
 * `nodes` without `target`. A run or revision wrapper `target` was all of
 * goes with it, since the model holds no empty one; any other container, a
 * content control or a link, stays, emptied, with its own properties.
 */
const withoutNode = (
  nodes: readonly InlineNode[],
  target: InlineNode,
): readonly InlineNode[] =>
  nodes.flatMap((node) => {
    if (node === target) return [];
    const children = childNodes(node);
    if (
      children === undefined ||
      !children.some((child) => holds(child, target))
    )
      return [node];
    const rebuilt = rebuildNode(node, withoutNode(children, target));
    return isEmptyRecord(rebuilt) ? [] : [rebuilt];
  });

const holds = (node: InlineNode, target: InlineNode): boolean =>
  node === target ||
  (childNodes(node) ?? []).some((child) => holds(child, target));

const withBeside = (
  nodes: readonly InlineNode[],
  anchor: InlineNode,
  inserted: InlineNode,
  side: "before" | "after",
): readonly InlineNode[] =>
  nodes.flatMap((node) => {
    if (node === anchor)
      return side === "after" ? [node, inserted] : [inserted, node];
    const children = childNodes(node);
    if (children === undefined) return [node];
    const next = withBeside(children, anchor, inserted, side);
    return [next === children ? node : rebuildNode(node, next)];
  });

/** One range boundary in document order, as {@link planWellFormedRanges} reads it. */
export type BoundaryOccurrence = {
  /** The marker's element and id: what two copies of one boundary share. */
  boundary: string;
  /** The range it belongs to: its family and id. */
  range: string;
  side: "start" | "end";
  /** Whether a rejection kept it from removed content. */
  kept: boolean;
  /**
   * Whether it is a copy an added revision still owns (its
   * `copyOriginAncestors`): rejecting that revision takes it away, so it is
   * never the boundary itself.
   */
  copied: boolean;
  /**
   * Whether its kind records copies in copy ancestry, as bookmark and move
   * range boundaries do. Comment boundaries record none, so a kept one the
   * story holds otherwise is taken for a copy.
   */
  copiesMarked: boolean;
  /**
   * The date of the revision a kept boundary came from. Of a kept start and
   * end out of order, the one kept from the later revision moves: that edit
   * put it out of order, and the earlier one stays where it was.
   */
  keptFrom?: string;
};

/** What makes kept boundaries' ranges well-formed, by index into the occurrences. */
export type WellFormedRangePlan = {
  dropped: number[];
  /** Each kept boundary that moves to just before or after the other end of its range. */
  moved: { moving: number; anchor: number; side: "before" | "after" }[];
};

type RangeMultiplicity =
  | { type: "unpaired" }
  | { type: "ambiguous" }
  | { type: "pair"; start: number; end: number };

export const classifyRangeMultiplicity = (
  occurrences: readonly Pick<BoundaryOccurrence, "range" | "side">[],
  dropped: ReadonlySet<number> = new Set(),
): ReadonlyMap<string, RangeMultiplicity> => {
  const grouped = new Map<string, { starts: number[]; ends: number[] }>();
  for (const [index, occurrence] of occurrences.entries()) {
    if (dropped.has(index)) continue;
    let group = grouped.get(occurrence.range);
    if (group === undefined) {
      group = { starts: [], ends: [] };
      grouped.set(occurrence.range, group);
    }
    const side = occurrence.side === "start" ? group.starts : group.ends;
    side.push(index);
  }
  const classified = new Map<string, RangeMultiplicity>();
  for (const [range, { starts, ends }] of grouped) {
    const start = starts.at(0);
    const end = ends.at(0);
    if (starts.length > 1 || ends.length > 1) {
      classified.set(range, { type: "ambiguous" });
    } else if (start === undefined || end === undefined) {
      classified.set(range, { type: "unpaired" });
    } else {
      classified.set(range, { type: "pair", start, end });
    }
  }
  return classified;
};

/**
 * The one rule that makes every range a rejection kept boundaries of
 * well-formed, for the engine's model and the editor's document alike.
 *
 * A bookmark or move range boundary that records copies never goes here,
 * whatever else the story holds: one without copy ancestry is the boundary
 * itself, and one with it goes only when its owner is rejected. Dropping
 * either because another occurrence stands would make the result depend on
 * which resolution came first, since accepting a copy leaves it standing as
 * inserting it directly does. A comment boundary records no copies, so a
 * kept one goes where the story holds it otherwise (of several kept and
 * nothing else, the first stays).
 *
 * A copy an added revision still owns that stands counts for no range's
 * order. Then, where such a range's end comes before its start, the
 * half the rejection kept closes on the other: a kept end moves to just
 * after the start, or else a kept start to just before the end. A boundary
 * that was standing never moves, and a range still with more than one start
 * or end is left as it is.
 */
export const planWellFormedRanges = (
  occurrences: readonly BoundaryOccurrence[],
): WellFormedRangePlan => {
  const ranges = new Set(
    occurrences.filter(({ kept }) => kept).map(({ range }) => range),
  );
  const copies = new Map<string, number[]>();
  for (const [index, { boundary, range }] of occurrences.entries()) {
    if (!ranges.has(range)) continue;
    const group = copies.get(boundary);
    if (group === undefined) copies.set(boundary, [index]);
    else group.push(index);
  }
  const dropped = new Set<number>();
  for (const group of copies.values()) {
    if (group.length < 2) continue;
    if (group.some((member) => occurrences[member]?.copiesMarked === true))
      continue;
    const kept = group.filter((member) => occurrences[member]?.kept === true);
    const held = group.some((member) => occurrences[member]?.kept === false);
    const survivor = held ? undefined : kept.at(0);
    for (const member of kept) if (member !== survivor) dropped.add(member);
  }
  const ownedCopies = occurrences.flatMap(({ kept, copied }, index) =>
    !kept && copied ? [index] : [],
  );
  const moved: WellFormedRangePlan["moved"] = [];
  const multiplicities = classifyRangeMultiplicity(
    occurrences,
    new Set([...dropped, ...ownedCopies]),
  );
  for (const range of ranges) {
    const multiplicity = multiplicities.get(range);
    if (multiplicity?.type !== "pair") continue;
    const { start, end } = multiplicity;
    if (end > start) continue;
    const startOccurrence = occurrences[start];
    const endOccurrence = occurrences[end];
    const startIsLater =
      startOccurrence?.kept === true &&
      (endOccurrence?.kept !== true ||
        (startOccurrence.keptFrom ?? "") > (endOccurrence.keptFrom ?? ""));
    if (startIsLater)
      moved.push({ moving: start, anchor: end, side: "before" });
    else if (endOccurrence?.kept === true)
      moved.push({ moving: end, anchor: start, side: "after" });
  }
  return {
    dropped: [...dropped].toSorted((left, right) => left - right),
    moved,
  };
};

/**
 * The paragraphs' contents with every range a rejection kept boundaries of
 * well-formed, by {@link planWellFormedRanges}. `order` lists the story's
 * paragraph keys in document order. Returns only the paragraphs it changed.
 */
export const wellFormedRanges = ({
  contents,
  order,
  relocated,
}: {
  contents: ReadonlyMap<string, readonly InlineNode[]>;
  order: readonly string[];
  relocated: RelocatedBoundaries;
}): Map<string, readonly InlineNode[]> => {
  const changed = new Map<string, readonly InlineNode[]>();
  if (relocated.ranges.size === 0) return changed;
  const found: Occurrence[] = [];
  const visit = (paragraph: string, nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isBoundary(node)) {
        if (relocated.ranges.has(rangeKey(node)))
          found.push({ paragraph, node });
        continue;
      }
      visit(paragraph, childNodes(node) ?? []);
    }
  };
  for (const paragraph of order)
    visit(paragraph, contents.get(paragraph) ?? []);
  const plan = planWellFormedRanges(
    found.map(({ node }) => {
      const keptFrom = relocated.nodes.get(node);
      return {
        boundary: `${node.type}:${node.id}`,
        range: rangeKey(node),
        side: BOUNDARY_SIDES[node.type].side,
        kept: keptFrom !== undefined,
        copied: copyOriginAncestorsOf(node) !== undefined,
        copiesMarked: recordsCopyOrigin(node),
        ...(keptFrom === undefined ? {} : { keptFrom }),
      };
    }),
  );
  const current = (paragraph: string) =>
    changed.get(paragraph) ?? contents.get(paragraph) ?? [];
  for (const index of plan.dropped) {
    const occurrence = found[index];
    if (occurrence !== undefined)
      changed.set(
        occurrence.paragraph,
        withoutNode(current(occurrence.paragraph), occurrence.node),
      );
  }
  for (const { moving: movingIndex, anchor: anchorIndex, side } of plan.moved) {
    const moving = found[movingIndex];
    const anchor = found[anchorIndex];
    if (moving === undefined || anchor === undefined) continue;
    changed.set(
      moving.paragraph,
      withoutNode(current(moving.paragraph), moving.node),
    );
    changed.set(
      anchor.paragraph,
      withBeside(current(anchor.paragraph), anchor.node, moving.node, side),
    );
  }
  return changed;
};
