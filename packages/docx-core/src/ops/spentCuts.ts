/**
 * A tracked insertion made inside a record records how deep it cut it, so
 * that its rejection joins the two pieces again. Once an edit or a decision
 * takes one of the pieces whole, nothing is left there to join: the cut is
 * closed with it, or a later rejection would join the piece that stays to
 * whatever alike record stands next.
 */

import type { DocumentBody } from "../model/document";
import { maxOf } from "../model/extremes";
import { blockListAt, type ParagraphLocation } from "./blocks";
import { canonicalDeferredGroups } from "./identity";
import { sideJoin, withJoins } from "./keptJoins";
import {
  childNodes,
  compareGaps,
  coversContent,
  type Gap,
  type InlineNode,
  leafSpans,
  rebuildNode,
  sameOwnFields,
} from "./leaves";
import { itemBefore } from "./listItems";
import { edgeChain } from "./resolvedEdges";
import {
  isAddedRevision,
  isRemovedRevisionNode,
  isTrackedWrapper,
  type TrackedWrapper,
} from "./review";

/**
 * Whether rejecting an addition settles more than its own content: the cut it
 * made, one waiting on it, or a container left standing for it alone.
 */
const settlesMore = (node: InlineNode): boolean => {
  const joins = isAddedRevision(node) ? node.resolutionJoins : undefined;
  return (
    joins !== undefined &&
    (joins.remove > 0 ||
      joins.deferredRemove !== undefined ||
      joins.emptiedHolder !== undefined)
  );
};

const holdsSettlingMore = (node: InlineNode): boolean =>
  settlesMore(node) ||
  (node.type !== "run" && (childNodes(node)?.some(holdsSettlingMore) ?? false));

/**
 * The outermost pending additions a range covers whole, when the rejection of
 * one of them settles more than its own content. They go together, as one
 * rejection takes them.
 */
export const coveredCuts = (
  content: readonly InlineNode[],
  from: Gap,
  to: Gap,
): ReadonlySet<InlineNode> => {
  if (!content.some(holdsSettlingMore)) return new Set();
  const additions = leafSpans(content).map(({ ancestors, before, after }) => ({
    ancestors: ancestors.filter(isAddedRevision),
    inRange: compareGaps(from, before) <= 0 && compareGaps(after, to) <= 0,
  }));
  const partly = new Set(
    additions.flatMap(({ ancestors, inRange }) => (inRange ? [] : ancestors)),
  );
  const covered = new Set<InlineNode>(
    additions.flatMap(
      ({ ancestors }) =>
        ancestors.find((ancestor) => !partly.has(ancestor)) ?? [],
    ),
  );
  return [...covered].some(settlesMore) ? covered : new Set();
};

export type CloseSpentCutsOptions = {
  nodes: readonly InlineNode[];
  /**
   * Whether the edit or decision takes the leaf standing in `ancestors`. A
   * leaf without content, a range's end, may stay and counts as staying.
   */
  goes: (leaf: InlineNode, ancestors: readonly InlineNode[]) => boolean;
  /** Whether a break beside the list may hold a further piece at that edge. */
  open: { start: boolean; end: boolean };
  /**
   * Whether a piece an insertion was all of leaves the list, so that it does
   * not fold into the record past it. A caller holding paths into the list
   * keeps every place.
   */
  drops: boolean;
};

/** The edges of a paragraph where a break under review may hold a further piece. */
export const openEdges = (
  body: DocumentBody,
  { list, index, paragraph }: ParagraphLocation,
): CloseSpentCutsOptions["open"] => {
  const previous = itemBefore(blockListAt(body.content, list), index);
  return {
    start: previous?.type === "paragraph" && previous.pPrMark !== undefined,
    end: paragraph.pPrMark !== undefined,
  };
};

type Side = "before" | "after";

/** The container a node presents at `edge`: itself, or what a removal holds. */
const pieceAt = (
  node: InlineNode,
  edge: "start" | "end",
): InlineNode | undefined => {
  const piece = isRemovedRevisionNode(node)
    ? node.content.at(edge === "start" ? 0 : -1)
    : node;
  return piece === undefined ||
    piece.type === "run" ||
    isTrackedWrapper(piece) ||
    childNodes(piece) === undefined
    ? undefined
    : piece;
};

/** Whether a change at an edge of a piece cut on past it. */
const goesOn = (node: InlineNode, edge: "start" | "end"): boolean =>
  edgeChain(node, edge).some((record) => {
    if (!isTrackedWrapper(record)) return false;
    const joins = record.resolutionJoins;
    if (joins === undefined) return false;
    const depth = isAddedRevision(record)
      ? joins.remove
      : joins[edge === "start" ? "before" : "after"];
    return depth > 0 || (joins.deferredRemove?.length ?? 0) > 0;
  });

const isAddedAt = (items: readonly InlineNode[], index: number): boolean => {
  const node = index < 0 ? undefined : items.at(index);
  return node !== undefined && isAddedRevision(node);
};

const holdsRangeEnd = (node: InlineNode): boolean =>
  leafSpans([node]).some((leaf) => !coversContent(leaf.node));

/** How deep rejecting an insertion joins what stands beside it. */
const cutDepth = (node: InlineNode): number =>
  isAddedRevision(node)
    ? maxOf(
        [
          node.resolutionJoins?.remove ?? 0,
          ...(node.resolutionJoins?.deferredRemove ?? []).map(
            ({ depth }) => depth,
          ),
        ],
        0,
      )
    : 0;

/**
 * Whether exactly one of the insertions between two pieces cut them apart:
 * further cuts there were made in the inserted content, not in the record.
 * One that holds a range's end counts as none, as a rejection keeps that end
 * inside the record it stood in, which only the open cut still tells.
 */
const cutOnce = (between: readonly InlineNode[]): boolean =>
  between.filter((node) => cutDepth(node) > 0).length === 1 &&
  !between.some(holdsRangeEnd);

const holdsCut = (node: InlineNode): boolean =>
  cutDepth(node) > 0 ||
  waitingAt(node, "start") !== undefined ||
  waitingAt(node, "end") !== undefined ||
  (node.type !== "run" && (childNodes(node)?.some(holdsCut) ?? false));

/** An insertion with its cut closed, and its join to the piece on `side`. */
const withoutCut = (node: InlineNode, side: Side | undefined): InlineNode => {
  if (!isAddedRevision(node) || node.resolutionJoins === undefined) return node;
  const { deferredRemove: _waiting, ...joins } = node.resolutionJoins;
  return Object.assign({}, node, {
    resolutionJoins: {
      ...joins,
      ...(side === undefined ? {} : sideJoin(side, 0)),
      remove: 0,
    },
  });
};

type WaitingJoin = NonNullable<
  NonNullable<TrackedWrapper["resolutionJoins"]>["deferredRemove"]
>[number];

/** The join a rejected insertion left waiting on the removal at `edge` of its cut. */
const waitingAt = (
  node: InlineNode,
  edge: "start" | "end",
): WaitingJoin | undefined =>
  isRemovedRevisionNode(node)
    ? node.resolutionJoins?.deferredRemove?.find((join) => join.edge === edge)
    : undefined;

const withoutWaiting = (node: InlineNode, waiting: WaitingJoin): InlineNode => {
  if (!isRemovedRevisionNode(node) || node.resolutionJoins === undefined)
    return node;
  const { deferredRemove = [], ...joins } = node.resolutionJoins;
  const left = deferredRemove.filter((join) => join !== waiting);
  return Object.assign({}, node, {
    resolutionJoins: {
      ...joins,
      ...(left.length === 0 ? {} : { deferredRemove: left }),
    },
  });
};

/**
 * `nodes` with the pending insertions marked that stand alone in a piece an
 * accepted insertion cut off for good: rejecting the last of them removes the
 * piece, as rejecting them before the acceptance does.
 */
export const markLoneInsertions = (
  nodes: readonly InlineNode[],
  accepted: (node: InlineNode) => boolean,
): readonly InlineNode[] => {
  if (!nodes.some(holdsCut)) return nodes;
  const lone = (piece: InlineNode | undefined): boolean => {
    const children = piece === undefined ? undefined : childNodes(piece);
    return (
      children !== undefined &&
      children.length > 0 &&
      children.every(
        (child) =>
          isAddedRevision(child) &&
          child.resolutionJoins !== undefined &&
          !accepted(child),
      )
    );
  };
  const marked = (piece: InlineNode): InlineNode =>
    rebuildNode(
      piece,
      (childNodes(piece) ?? []).map((child) =>
        isTrackedWrapper(child)
          ? withJoins(child, { emptiedHolder: true as const })
          : child,
      ),
    );
  const mark = (items: readonly InlineNode[]): readonly InlineNode[] => {
    let changed = false;
    const list = items.map((node) => {
      const children = childNodes(node);
      if (children === undefined || node.type === "run") return node;
      const next = mark(children);
      if (next === children) return node;
      changed = true;
      return rebuildNode(node, next);
    });
    for (const [index, node] of items.entries()) {
      if (cutDepth(node) === 0 || !accepted(node)) continue;
      let left = index - 1;
      while (isAddedAt(items, left)) left -= 1;
      let right = index + 1;
      while (isAddedAt(items, right)) right += 1;
      const before = left < 0 ? undefined : items.at(left);
      const after = items.at(right);
      if (
        before === undefined ||
        after === undefined ||
        isTrackedWrapper(before) ||
        isTrackedWrapper(after) ||
        !sameOwnFields(before, after) ||
        !cutOnce(items.slice(left + 1, right)) ||
        lone(before) === lone(after)
      )
        continue;
      const at = lone(before) ? left : right;
      const piece = list.at(at);
      if (piece === undefined || goesOn(piece, at === left ? "start" : "end"))
        continue;
      changed = true;
      list[at] = marked(piece);
    }
    return changed ? list : items;
  };
  return mark(nodes);
};

/** `nodes` with every cut closed whose piece on one side goes; the same list when none does. */
export const closeSpentCuts = ({
  nodes,
  goes,
  open,
  drops,
}: CloseSpentCutsOptions): readonly InlineNode[] => {
  if (!nodes.some(holdsCut)) return nodes;
  const taken = new Set<InlineNode>();
  for (const { node, ancestors } of leafSpans(nodes))
    if (coversContent(node) && goes(node, ancestors)) taken.add(node);
  if (taken.size === 0) return nodes;
  const vanishes = (node: InlineNode): boolean => {
    const leaves = leafSpans([node]);
    return leaves.length > 0 && leaves.every((leaf) => taken.has(leaf.node));
  };
  const close = (
    items: readonly InlineNode[],
    edges: { start: boolean; end: boolean },
  ): readonly InlineNode[] => {
    let changed = false;
    const list: (InlineNode | undefined)[] = items.map((node, index) => {
      const children = childNodes(node);
      if (children === undefined || node.type === "run") return node;
      const next = close(children, {
        start: edges.start && index === 0,
        end: edges.end && index === items.length - 1,
      });
      if (next === children) return node;
      changed = true;
      return rebuildNode(node, next);
    });
    for (const [index, node] of items.entries()) {
      if (isAddedRevision(node) || !vanishes(node)) continue;
      for (const side of ["before", "after"] as const) {
        // The insertion that cut the piece off stands on `side` of it.
        const step = side === "before" ? -1 : 1;
        const near = side === "before" ? "start" : "end";
        const far = side === "before" ? "end" : "start";
        const piece = pieceAt(node, near);
        // The insertion was rejected already: its join waits on both pieces.
        const beside = list.at(index + step);
        if (
          index + step >= 0 &&
          beside !== undefined &&
          waitingAt(node, near) !== undefined
        ) {
          const waiting = waitingAt(beside, far);
          if (
            waiting !== undefined &&
            !vanishes(items.at(index + step) ?? node)
          ) {
            changed = true;
            list[index + step] = withoutWaiting(beside, waiting);
          }
          continue;
        }
        if (piece === undefined || goesOn(node, far)) continue;
        const cuts: number[] = [];
        let other = index + step;
        for (; isAddedAt(items, other); other += step) cuts.push(other);
        const partner = other < 0 ? undefined : items.at(other);
        const kept =
          partner === undefined
            ? undefined
            : pieceAt(partner, side === "before" ? "end" : "start");
        if (
          partner === undefined ||
          kept === undefined ||
          !sameOwnFields(kept, piece) ||
          !cutOnce(cuts.flatMap((at) => items.at(at) ?? []))
        )
          continue;
        // Past the piece, over others that go with it: a further cut goes on.
        let beyond = index - step;
        while (beyond >= 0 && beyond < items.length) {
          const next = items.at(beyond);
          if (next === undefined || isAddedRevision(next) || !vanishes(next))
            break;
          beyond -= step;
        }
        const next = beyond < 0 ? undefined : items.at(beyond);
        if (next === undefined ? edges[far] : cutDepth(next) > 0) continue;
        changed = true;
        for (const [distance, at] of cuts.entries()) {
          const cut = list.at(at);
          if (cut === undefined || cutDepth(cut) === 0) continue;
          const facing = side === "before" ? "after" : "before";
          list[at] = withoutCut(cut, distance === 0 ? facing : undefined);
        }
        if (node !== piece) continue;
        if (side === "before") {
          if (drops) list[index] = undefined;
          continue;
        }
        // The record goes on in the piece that stays, under its identity.
        const stays = list.at(other);
        const leaves = list.at(index);
        if (partner !== kept || vanishes(partner)) continue;
        if (stays === undefined || leaves === undefined) continue;
        list[other] = rebuildNode(leaves, childNodes(stays) ?? []);
        list[index] = drops
          ? undefined
          : rebuildNode(stays, childNodes(leaves) ?? []);
      }
    }
    return changed ? list.flatMap((node) => node ?? []) : items;
  };
  return close(nodes, open);
};

/** Every tracked change in the nodes that holds a join or may be waited on. */
const seamHolders = (nodes: readonly InlineNode[]): TrackedWrapper[] =>
  nodes.flatMap((node) => [
    ...(isTrackedWrapper(node) && node.resolutionJoins !== undefined
      ? [node]
      : []),
    ...(node.type === "run" ? [] : seamHolders(childNodes(node) ?? [])),
  ]);

const seamOf = ({ depth, blockers }: WaitingJoin): string =>
  `${depth}:${blockers.join(",")}`;

/** The changes that no longer stand, and the joins that lost a side with them. */
export type LostWaits = {
  ids: ReadonlySet<number>;
  spent: ReadonlySet<string>;
};

export type LostWaitsOptions = {
  before: readonly InlineNode[];
  /** The nodes once a direct deletion took its range. */
  after: readonly InlineNode[];
  /** Whether a change stands elsewhere in the story too. */
  standsElsewhere: (id: number) => boolean;
};

/**
 * What a deletion took whole that a join may wait on. Where a lost change
 * held one side of the join, nothing is left there to join.
 */
export const lostWaits = ({
  before,
  after,
  standsElsewhere,
}: LostWaitsOptions): LostWaits | undefined => {
  const waitedOn = seamHolders(before).filter(
    (node) => (node.resolutionJoins?.deferredRemove?.length ?? 0) > 0,
  );
  if (waitedOn.length === 0) return undefined;
  const standing = new Set(seamHolders(after).map((node) => node.info.id));
  const gone = waitedOn.filter(
    ({ info }) => !standing.has(info.id) && !standsElsewhere(info.id),
  );
  if (gone.length === 0) return undefined;
  return {
    ids: new Set(gone.map((node) => node.info.id)),
    spent: new Set(
      gone.flatMap((node) =>
        (node.resolutionJoins?.deferredRemove ?? []).flatMap((join) =>
          join.edge === undefined ? [] : [seamOf(join)],
        ),
      ),
    ),
  };
};

/**
 * `nodes` with no join waiting on a lost change; the same list when none
 * does. A join that lost a side goes from every change waiting with it, any
 * other waits on the changes left.
 */
export const closeLostWaits = (
  nodes: readonly InlineNode[],
  { ids, spent }: LostWaits,
): readonly InlineNode[] => {
  if (
    !seamHolders(nodes).some((node) =>
      node.resolutionJoins?.deferredRemove?.some(({ blockers }) =>
        blockers.some((id) => ids.has(id)),
      ),
    )
  )
    return nodes;
  return nodes.map((node) => {
    const children = node.type === "run" ? undefined : childNodes(node);
    const own =
      children === undefined
        ? node
        : rebuildNode(node, closeLostWaits(children, { ids, spent }));
    if (
      !isTrackedWrapper(own) ||
      own.resolutionJoins?.deferredRemove === undefined
    )
      return own;
    const { deferredRemove, ...joins } = own.resolutionJoins;
    const left = canonicalDeferredGroups(
      deferredRemove.flatMap((join) => {
        if (spent.has(seamOf(join))) return [];
        const blockers = join.blockers.filter((id) => !ids.has(id));
        return blockers.length === 0 ? [] : [{ ...join, blockers }];
      }),
    );
    return Object.assign({}, own, {
      resolutionJoins: {
        ...joins,
        ...(left.length === 0 ? {} : { deferredRemove: left }),
      },
    });
  });
};

/**
 * What the joins in `story` wait on that stands nowhere in it any more: a
 * deletion in another paragraph can take one change of a join and leave the
 * others naming it. The names are settled here, where a decision reads them,
 * rather than by the deletion, which would have to change paragraphs it does
 * not touch. An undo that puts the change back finds its name still there.
 *
 * Whether a lost change held a side of the record shows in the changes left:
 * only where they still hold both sides is there anything left to join.
 */
export const waitsLostIn = (
  story: readonly InlineNode[],
  isLost: (id: number) => boolean,
): LostWaits | undefined => {
  const ids = new Set<number>();
  const edges = new Map<string, Set<WaitingJoin["edge"]>>();
  const seams = seamHolders(story).flatMap(
    (node) => node.resolutionJoins?.deferredRemove ?? [],
  );
  const leftOf = ({ depth, blockers }: WaitingJoin): string =>
    `${depth}:${blockers.filter((id) => !isLost(id)).join(",")}`;
  for (const join of seams) {
    for (const id of join.blockers) if (isLost(id)) ids.add(id);
    const held = edges.get(leftOf(join)) ?? new Set();
    held.add(join.edge);
    edges.set(leftOf(join), held);
  }
  if (ids.size === 0) return undefined;
  return {
    ids,
    spent: new Set(
      seams.flatMap((join) => {
        const held = edges.get(leftOf(join));
        return join.blockers.some(isLost) &&
          !(held?.has("start") === true && held.has("end"))
          ? [seamOf(join)]
          : [];
      }),
    ),
  };
};
