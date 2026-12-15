/**
 * The joins a pending tracked change takes over from a resolved piece that
 * meets it.
 */

import { panic } from "better-result";

import type { Insertion } from "../model/content";
import type { InlineNode } from "./leaves";
import { isTrackedWrapper, type TrackedWrapper } from "./review";

/** `node`, recording `joins` beside what it already records of its cut. */
export const withJoins = <Node extends TrackedWrapper>(
  node: Node,
  joins: Partial<NonNullable<TrackedWrapper["resolutionJoins"]>>,
): Node =>
  Object.assign({}, node, {
    resolutionJoins: Object.assign(
      { before: 0, after: 0, remove: 0 },
      node.resolutionJoins,
      joins,
    ),
  });

/** The join `depth` levels deep on `side` alone. */
export const sideJoin = (
  side: "before" | "after",
  depth: number,
): { before?: number; after?: number } => ({ [side]: depth });

/** `node`, recording that it meets no source piece of its cut on `side`. */
export const withPlainSide = <Node extends TrackedWrapper>(
  node: Node,
  side: "before" | "after",
): Node =>
  withJoins(node, {
    plainSides: [
      ...new Set([...(node.resolutionJoins?.plainSides ?? []), side]),
    ],
  });

/**
 * A pending tracked change handed a seam's join (see {@link handJoin}), and
 * whether it takes the kept range markers standing at that seam.
 */
export type HandedJoin = { node: InlineNode; takesKept: boolean };

/** Whether a handed join came from a change made before or after its holder. */
type HandedJoinOrigin = NonNullable<
  NonNullable<NonNullable<Insertion["resolutionJoins"]>["handedFrom"]>["before"]
>;

type HandJoinOptions = {
  node: InlineNode;
  side: "before" | "after";
  depth: number;
  /** Where a seam's join came from, recorded on the side it deepens. */
  origin?: HandedJoinOrigin;
  /** Take kept boundaries at an existing join without deepening it. */
  markersOnly?: boolean;
};

/**
 * `node`, a pending tracked change, with its join on `side` at least `depth`
 * levels deep. A resolution keeping a piece of a record whose join meets a
 * pending insertion made inside that record hands the join to the
 * insertion: accepting the insertion later joins its content with the piece
 * as deep as accepting both at once does. A rejection removing content made
 * inside the record hands its seam on the same way, with the range markers
 * that content kept standing at the seam: they name the insertion's side as
 * their cut's piece, so the later join places them inside the record it
 * makes. An insertion whose join on that side is already as deep holds a
 * piece of that record, made inside it, and takes the markers all the same,
 * so accepting it places them inside its piece. One that takes no piece of
 * that record refuses the join (`takesKept: false`, `node` unchanged).
 */
export const handJoin = ({
  node,
  side,
  depth,
  origin,
  markersOnly,
}: HandJoinOptions): HandedJoin => {
  if (!isTrackedWrapper(node) || node.resolutionJoins === undefined)
    return panic("A blocking insertion is a pending change with joins.");
  const joins = node.resolutionJoins;
  // Inserted text whose acceptance joins only plain runs, or that meets
  // accepted new content on that side, is no piece of the record the join
  // belongs to and takes none.
  if (
    joins.acceptance !== undefined ||
    (joins.plainSides?.includes(side) === true &&
      !(markersOnly && depth > 0 && joins[side] === depth))
  )
    return { node, takesKept: false };
  if (joins[side] >= depth) return { node, takesKept: true };
  return {
    node: withJoins(node, {
      ...sideJoin(side, depth),
      ...(origin === undefined
        ? {}
        : { handedFrom: { ...joins.handedFrom, [side]: origin } }),
    }),
    takesKept: true,
  };
};

/**
 * Whether a seam this resolution records hands its join to a pending
 * insertion facing it, whose own join on that side is `facingJoin`. A kept
 * revision's join always does: the insertion was made inside the record the
 * join belongs to. A removal's seam belongs to the pieces of the record its
 * content cut. An insertion joined to the seam's side holds such a piece,
 * made inside that record, and takes the seam. One joined to nothing there
 * is new content: with pieces of the record beyond the pending insertions on
 * both sides, the seam is deferred on it, so rejecting it joins the pieces
 * and accepting it keeps them apart, as resolving both at once does. Only
 * without pieces beyond both are the insertions facing the seam its pieces.
 */
export const seamHandsOver = ({
  seam,
  piecesBeyond,
  facingJoin,
}: {
  seam: "keptJoin" | "removal";
  piecesBeyond: boolean;
  facingJoin: number;
}): boolean => seam === "keptJoin" || facingJoin > 0 || !piecesBeyond;

type FacingChange = TrackedWrapper & {
  resolutionJoins: NonNullable<TrackedWrapper["resolutionJoins"]>;
};

/** A change facing a seam is pending and records its joins. */
export const assertFacingChange: (
  node: InlineNode,
) => asserts node is FacingChange = (node) => {
  if (!isTrackedWrapper(node) || node.resolutionJoins === undefined)
    panic("A facing insertion is a pending change with joins.");
};

/**
 * `node`, a pending tracked change, with the join on `side` that faced
 * rejected content left `depth` levels deep: that content, made inside its
 * piece, leaves the join nothing to take (0), or the record it was itself
 * joined to beyond it.
 */
export const withJoinRetired = (
  node: InlineNode,
  side: "before" | "after",
  depth: number,
): InlineNode => {
  assertFacingChange(node);
  return node.resolutionJoins[side] <= depth
    ? node
    : withJoins(node, sideJoin(side, depth));
};

/**
 * `node`, a pending tracked change, with its join on `side` `depth` levels
 * deep and closed to records there (`plainSides`): it meets no record of the
 * cut on that side and takes only the kept markers naming its side.
 */
export const withJoinClosed = (
  node: InlineNode,
  side: "before" | "after",
  depth: number,
): InlineNode => {
  assertFacingChange(node);
  return withPlainSide(withJoins(node, sideJoin(side, depth)), side);
};
