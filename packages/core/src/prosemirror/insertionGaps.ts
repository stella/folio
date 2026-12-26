// Where a block put beside an anchor lands.
//
// Every block insertion (paragraphs, tables, signature tables) names a gap
// between blocks, read as accepting every change leaves the document
// (`insertionGap`). It holds in every mode: applied directly, as tracked
// changes and as suggestions, so accepting leaves the block where applying it
// directly does.

import type { Node as PMNode } from "prosemirror-model";

import { blockWithItsTextBoxesBefore } from "./anchoredTextBoxes";
import { expectParagraphAttrs } from "./attrs";
import { paragraphGoes, tableGoes } from "./tableRunIn";

const isTable = (node: PMNode): boolean =>
  node.type.spec["tableRole"] === "table";

/** Whether accepting every change removes `block` whole. */
const goesWhole = (block: PMNode): boolean =>
  isTable(block)
    ? tableGoes(block, { mode: "accept" })
    : paragraphGoes(block, "accept");

/**
 * Whether `paragraph` carries a comment range boundary or marked comment text.
 * Before a table or another non-paragraph block, deleting such a paragraph
 * directly leaves its comment boundary ahead of the block, so an insertion
 * before that block must stay after the pending-deleted paragraph rather than
 * jumping ahead of its boundary.
 */
const carriesCommentRange = (paragraph: PMNode): boolean => {
  let carries = false;
  paragraph.descendants((node) => {
    if (carries) return false;
    if (
      node.type.name === "commentRangeBoundary" ||
      node.type.name === "rangeAnchor" ||
      node.marks.some((mark) => mark.type.name === "comment")
    ) {
      carries = true;
      return false;
    }
    return true;
  });
  return carries;
};

/** The gap a block put on `side` of the block at `boundary` lands in. */
export const insertionGap = (
  doc: PMNode,
  boundary: number,
  side: "before" | "after",
): number => {
  // Put after a block, paragraph or table, it lands right after it, even
  // after one accepting removes: the batch named that place. Put before
  // one, it lands before the blocks right before `boundary` that accepting
  // removes whole, tables and paragraphs alike: accepted, the two sides of
  // those blocks are one gap, so blocks put on either side of them share
  // it, as they do once those blocks are removed directly. A paragraph a pending join runs into,
  // from words before it whose break goes, is part of that join rather than
  // the gap (`pendingJoinEnd` reads where the join ends), so the gap stops
  // after it, past the tables before it alone.
  if (side === "after") return boundary;
  const $boundary = doc.resolve(boundary);
  const removed = [];
  let reached = blockWithItsTextBoxesBefore($boundary);
  while (reached !== null && goesWhole(reached.node)) {
    removed.push(reached);
    reached = blockWithItsTextBoxesBefore(doc.resolve(reached.position));
  }
  // Accepting removes a break pending deletion, or a move's source.
  const reachedMark =
    reached?.node.type.name === "paragraph"
      ? expectParagraphAttrs(reached.node).pPrMark?.kind
      : undefined;
  const joinReaches = reachedMark === "del" || reachedMark === "moveFrom";
  const following = $boundary.nodeAfter;
  const beforeNonParagraph =
    following !== null && following.type.name !== "paragraph";
  let at = boundary;
  for (const { node, position } of removed) {
    if (
      !isTable(node) &&
      (joinReaches || (beforeNonParagraph && carriesCommentRange(node)))
    )
      return at;
    at = position;
  }
  return at;
};
