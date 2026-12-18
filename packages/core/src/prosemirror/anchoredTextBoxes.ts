/**
 * A text box and the paragraph it is drawn in.
 *
 * In DOCX a text box is run content: a `w:drawing` in a run of its paragraph.
 * The editor lifts it out into a `textBox` block after that paragraph and
 * leaves a zero-width `textBoxAnchor` where the run was; the save puts the box
 * back at its anchor, wherever the block has ended up. So the anchor, not the
 * block's position, says which paragraph owns the box, and two rules follow:
 *
 * - The box follows its anchor. A paragraph deleted, or its anchor deleted,
 *   takes the box with it: a drawing is content of the paragraph it is in.
 *   Left behind, the block was saved into whatever paragraph came before it.
 * - The box sits right after its paragraph. The reader lists the box's
 *   paragraphs where the block is, and a reopened package puts the block
 *   right after the paragraph holding its anchor, so a block written between
 *   the two is read in a different order once saved.
 *
 * Only a box placed `inlineWithPrevious` has an anchor: a `standalone` one
 * stands in for a paragraph that held nothing else.
 */

import {
  Fragment,
  type Node as PMNode,
  type ResolvedPos,
} from "prosemirror-model";
import type { Transaction } from "prosemirror-state";
import type { Transform } from "prosemirror-transform";

import { expectImageAttrs, expectTextBoxAttrs } from "./attrs";
import { TEXT_BOX_ANCHOR_NODE_NAME } from "./extensions/nodes/TextBoxAnchorExtension";
import { isBlockBoundaryNode } from "./keptRangeBoundaries";
import { readTextBoxAnchorAttrs } from "./textBoxAnchorAttrs";

/**
 * Add the anchor id of `node`, when it is an anchor that names one. An anchor
 * naming none ties no box to its paragraph.
 */
const collectAnchorId = (node: PMNode, ids: Set<string>): void => {
  const anchorId = textBoxAnchorIdOf(node);
  if (anchorId !== undefined) {
    ids.add(anchorId);
  }
};

/** The id a text box anchor names, or `undefined` for anything else. */
export const textBoxAnchorIdOf = (node: PMNode): string | undefined => {
  if (node.type.name !== TEXT_BOX_ANCHOR_NODE_NAME) {
    return undefined;
  }
  const attrs = readTextBoxAnchorAttrs(node);
  return attrs.ok ? attrs.value.anchorId : undefined;
};

/** The anchor ids of the text boxes drawn in `node`. */
export const textBoxAnchorIdsIn = (node: PMNode): Set<string> => {
  const ids = new Set<string>();
  node.descendants((child) => {
    collectAnchorId(child, ids);
    return true;
  });
  return ids;
};

/** The anchor id of a text box block drawn in a paragraph, or `undefined`. */
export const anchoredTextBoxId = (node: PMNode): string | undefined => {
  if (node.type.name !== "textBox") {
    return undefined;
  }
  const attrs = expectTextBoxAttrs(node);
  return attrs._docxPlacement === "inlineWithPrevious"
    ? attrs._docxAnchorId
    : undefined;
};

/**
 * The anchor ids of the text boxes after the paragraph `$in` is in that were
 * lifted out of a group drawing.
 */
const groupTextBoxAnchorIds = ($in: ResolvedPos): Set<string> => {
  const ids = new Set<string>();
  // The drawing may sit in an inline container, such as a content control,
  // inside the paragraph.
  let paragraph = $in.depth;
  while (paragraph > 0 && !$in.node(paragraph).isTextblock) paragraph -= 1;
  if (paragraph === 0) return ids;
  const container = $in.node(paragraph - 1);
  for (
    let index = $in.index(paragraph - 1) + 1;
    index < container.childCount;
    index += 1
  ) {
    const sibling = container.child(index);
    const anchorId = anchoredTextBoxId(sibling);
    if (anchorId === undefined) break;
    if (expectTextBoxAttrs(sibling)._docxGroupChild) ids.add(anchorId);
  }
  return ids;
};

/**
 * Whether `node` is the picture of a group drawing the parser lifted text
 * boxes out of: the picture they stand behind.
 */
const liftsTextBoxes = (node: PMNode): boolean =>
  node.type.name === "image" &&
  expectImageAttrs(node)._docxLiftedTextBoxes !== undefined;

/**
 * The picture of a group drawing and the anchors of the text boxes lifted out
 * of it, when `position` falls between the two or among the anchors: from
 * the picture's start to the last anchor's end. They are one drawing, which
 * the group's markup holds whole: nothing goes between them, and an edit
 * takes all of them or none.
 */
const groupDrawingAround = (
  doc: PMNode,
  position: number,
): { from: number; to: number } | undefined => {
  const $at = doc.resolve(position);
  const anchorId = $at.nodeAfter ? textBoxAnchorIdOf($at.nodeAfter) : undefined;
  if (anchorId === undefined) return undefined;
  const lifted = groupTextBoxAnchorIds($at);
  const isLifted = (node: PMNode | null): node is PMNode => {
    const id = node ? textBoxAnchorIdOf(node) : undefined;
    return id !== undefined && lifted.has(id);
  };
  const { parent } = $at;
  let from = position;
  let first = $at.index();
  for (;;) {
    const before = parent.maybeChild(first - 1);
    if (!isLifted(before)) break;
    from -= before.nodeSize;
    first -= 1;
  }
  const picture = parent.maybeChild(first - 1);
  if (picture === null || !lifted.has(anchorId) || !liftsTextBoxes(picture))
    return undefined;
  let to = position;
  for (let index = $at.index(); ; index += 1) {
    const node = parent.maybeChild(index);
    if (!isLifted(node)) return { from: from - picture.nodeSize, to };
    to += node.nodeSize;
  }
};

/**
 * `position`, or, where it falls between the picture of a group drawing and
 * the anchors of its text boxes, the place after the last of them.
 */
export const outsideGroupDrawing = (doc: PMNode, position: number): number =>
  groupDrawingAround(doc, position)?.to ?? position;

/**
 * The range an edit of `from` to `to` takes: an edge falling between a group
 * drawing's picture and the anchors of its text boxes moves past the anchors.
 * A range starting there does not hold the picture and leaves the drawing
 * whole; one ending there holds it and takes the anchors along.
 */
export const rangeAcrossGroupDrawings = (
  doc: PMNode,
  { from, to }: { from: number; to: number },
): { from: number; to: number } => ({
  from: outsideGroupDrawing(doc, from),
  to: outsideGroupDrawing(doc, to),
});

/**
 * The range a deletion toward the start takes over `from` to `to`, as a
 * Backspace does: a start falling among a group drawing's text box anchors
 * moves back to its picture, which shows them, and an end falling there
 * moves past them.
 */
export const backwardRangeAcrossGroupDrawings = (
  doc: PMNode,
  { from, to }: { from: number; to: number },
): { from: number; to: number } => ({
  from: groupDrawingAround(doc, from)?.from ?? from,
  to: outsideGroupDrawing(doc, to),
});

/**
 * The anchor ids in `content` that follow the picture of a group drawing the
 * parser lifted text boxes out of, past nothing but other anchors. A picture
 * pasted without its group's markup lifts none.
 */
export const groupDrawingAnchorIdsIn = (content: Fragment): Set<string> => {
  const ids = new Set<string>();
  const collect = (fragment: Fragment): void => {
    let inGroup = false;
    fragment.forEach((node) => {
      if (!node.isLeaf) {
        inGroup = false;
        collect(node.content);
        return;
      }
      const anchorId = textBoxAnchorIdOf(node);
      if (anchorId !== undefined) {
        if (inGroup) ids.add(anchorId);
        return;
      }
      inGroup = liftsTextBoxes(node);
    });
  };
  collect(content);
  return ids;
};

/**
 * Whether the editor holds `node` beside a container's blocks while the file
 * holds no block there: a range boundary, or a text box drawn in the
 * paragraph before it. A walk from one block to its neighbour passes these.
 */
export const standsBesideBlocks = (node: PMNode): boolean =>
  isBlockBoundaryNode(node) || anchoredTextBoxId(node) !== undefined;

/**
 * Where the paragraph at `position` ends together with the text boxes drawn
 * in it that follow it: the place for a block inserted after the paragraph.
 */
export const endOfParagraphWithItsTextBoxes = (
  doc: PMNode,
  position: number,
): number => {
  const paragraph = doc.nodeAt(position);
  if (!paragraph) {
    return position;
  }
  let end = position + paragraph.nodeSize;
  const anchors = textBoxAnchorIdsIn(paragraph);
  if (anchors.size === 0) {
    return end;
  }
  const after = doc.resolve(end);
  for (let index = after.index(); index < after.parent.childCount; index += 1) {
    const sibling = after.parent.child(index);
    const anchorId = anchoredTextBoxId(sibling);
    if (anchorId === undefined || !anchors.has(anchorId)) {
      break;
    }
    end += sibling.nodeSize;
  }
  return end;
};

/**
 * The block right before `$at` in its container: before text boxes, the
 * paragraph they are drawn in, right after which they sit.
 */
export const blockWithItsTextBoxesBefore = (
  $at: ResolvedPos,
): { node: PMNode; position: number } | null => {
  let position = $at.pos;
  for (let index = $at.index() - 1; index >= 0; index -= 1) {
    const node = $at.parent.child(index);
    position -= node.nodeSize;
    if (anchoredTextBoxId(node) === undefined) {
      return { node, position };
    }
  }
  return null;
};

/** Anchor ids `before` holds and `after` does not. */
export const droppedTextBoxAnchorIds = (
  before: PMNode,
  after: PMNode,
): Set<string> => {
  const dropped = textBoxAnchorIdsIn(before);
  if (dropped.size === 0) {
    return dropped;
  }
  for (const anchorId of textBoxAnchorIdsIn(after)) {
    dropped.delete(anchorId);
  }
  return dropped;
};

/**
 * Delete the text box blocks whose anchors are in `anchorIds`. Returns whether
 * any went.
 */
export const deleteTextBoxesAnchoredAt = (
  tr: Transaction,
  anchorIds: ReadonlySet<string>,
): boolean => {
  if (anchorIds.size === 0) {
    return false;
  }
  const ranges: { from: number; to: number }[] = [];
  tr.doc.descendants((node, position) => {
    const anchorId = anchoredTextBoxId(node);
    if (anchorId !== undefined && anchorIds.has(anchorId)) {
      ranges.push({ from: position, to: position + node.nodeSize });
      return false;
    }
    return !node.isTextblock;
  });
  for (const { from, to } of ranges.toReversed()) {
    tr.delete(from, to);
  }
  return ranges.length > 0;
};

/**
 * Put every text box drawn in the paragraph at `position` right after it,
 * keeping the boxes' order. For a paragraph just split: the boxes follow the
 * second half, and those anchored in the first half move up to it.
 */
export const gatherTextBoxesAfterParagraph = (
  tr: Transaction,
  position: number,
): void => {
  const paragraph = tr.doc.nodeAt(position);
  if (!paragraph) {
    return;
  }
  const anchors = textBoxAnchorIdsIn(paragraph);
  if (anchors.size === 0) {
    return;
  }
  const boxesEnd = endOfParagraphWithItsTextBoxes(tr.doc, position);
  const at = tr.doc.resolve(boxesEnd);
  const moved: { node: PMNode; from: number }[] = [];
  let offset = boxesEnd;
  for (let index = at.index(); index < at.parent.childCount; index += 1) {
    const sibling = at.parent.child(index);
    const anchorId = anchoredTextBoxId(sibling);
    if (anchorId !== undefined && anchors.has(anchorId)) {
      moved.push({ node: sibling, from: offset });
    }
    offset += sibling.nodeSize;
  }
  if (moved.length === 0) {
    return;
  }
  // Every box moved sits after `boxesEnd`, so deleting them leaves it where
  // it is.
  for (const { node, from } of moved.toReversed()) {
    tr.delete(from, from + node.nodeSize);
  }
  tr.insert(boxesEnd, Fragment.fromArray(moved.map(({ node }) => node)));
};

/** The anchor ids of the text boxes drawn between `from` and `to`. */
export const textBoxAnchorIdsBetween = (
  doc: PMNode,
  from: number,
  to: number,
): Set<string> => {
  const ids = new Set<string>();
  doc.nodesBetween(from, to, (node) => {
    collectAnchorId(node, ids);
    return true;
  });
  return ids;
};

/**
 * Before the paragraph at `position` joins the one after it: move the text
 * boxes drawn in it, which stand between the two, past that paragraph, where
 * they follow the joined one. Returns whether any moved.
 */
export const moveTextBoxesPastNextParagraph = (
  tr: Transform,
  position: number,
): boolean => {
  const paragraph = tr.doc.nodeAt(position);
  if (!paragraph) {
    return false;
  }
  const paragraphEnd = position + paragraph.nodeSize;
  const boxesEnd = endOfParagraphWithItsTextBoxes(tr.doc, position);
  const next = boxesEnd > paragraphEnd ? tr.doc.nodeAt(boxesEnd) : null;
  if (!next || next.type !== paragraph.type) {
    return false;
  }
  const boxes = tr.doc.slice(paragraphEnd, boxesEnd).content;
  tr.delete(paragraphEnd, boxesEnd);
  tr.insert(paragraphEnd + next.nodeSize, boxes);
  return true;
};
