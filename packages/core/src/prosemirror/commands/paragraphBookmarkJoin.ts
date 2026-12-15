import { Fragment, type Node as PMNode } from "prosemirror-model";
import { canJoin } from "prosemirror-transform";

import { endOfParagraphWithItsTextBoxes } from "../anchoredTextBoxes";
import {
  inlineBoundariesOf,
  isBlockBoundaryNode,
} from "../keptRangeBoundaries";

type InlineBookmarksForParagraphJoinOptions = {
  first: PMNode;
  boundaries: readonly PMNode[];
  second: PMNode;
};

/** The inline form of boundaries whose enclosing paragraph break was removed. */
export const inlineBookmarksOf = (
  boundaries: readonly PMNode[],
): PMNode[] | null => inlineBoundariesOf(boundaries);

/** Inline boundaries that can replace the paragraph break without replacing either paragraph's content. */
export const inlineBookmarksForParagraphJoin = ({
  first,
  boundaries,
  second,
}: InlineBookmarksForParagraphJoinOptions): PMNode[] | null => {
  if (first.type.name !== "paragraph" || second.type !== first.type)
    return null;
  const inline = inlineBookmarksOf(boundaries);
  if (!inline) return null;
  const content = Fragment.fromArray([
    ...first.content.content,
    ...inline,
    ...second.content.content,
  ]);
  return first.type.validContent(content) ? inline : null;
};

type ParagraphJoin = {
  next: PMNode;
  nextPosition: number;
  inlineBookmarks: PMNode[];
};

/** The paragraph after `first` from `position` on, past typed range boundaries. */
const paragraphAfterBoundaries = (
  doc: PMNode,
  first: PMNode,
  position: number,
): ParagraphJoin | null => {
  const at = doc.resolve(position);
  const boundaries: PMNode[] = [];
  let nextPosition = position;
  let index = at.index();
  while (index < at.parent.childCount) {
    const boundary = at.parent.child(index);
    if (!isBlockBoundaryNode(boundary)) break;
    boundaries.push(boundary);
    nextPosition += boundary.nodeSize;
    index++;
  }
  const next = index < at.parent.childCount ? at.parent.child(index) : null;
  if (next === null || next.type !== first.type) return null;
  if (boundaries.length === 0)
    return { next, nextPosition, inlineBookmarks: [] };
  const inlineBookmarks = inlineBookmarksForParagraphJoin({
    first,
    boundaries,
    second: next,
  });
  return inlineBookmarks ? { next, nextPosition, inlineBookmarks } : null;
};

/** Paragraph siblings separated only by typed range boundaries. */
export const paragraphJoinAfter = (
  doc: PMNode,
  position: number,
): ParagraphJoin | null => {
  const first = doc.resolve(position).nodeBefore;
  if (first?.type.name !== "paragraph") return null;
  const join = paragraphAfterBoundaries(doc, first, position);
  return join?.nextPosition === position && !canJoin(doc, position)
    ? null
    : join;
};

/**
 * Where the paragraph is that the one at `paragraphPos` runs into once its
 * break goes. Unlike `paragraphJoinAfter`, it reads past the text boxes drawn
 * in that paragraph, which are its content in the package, so the two need
 * not stand side by side here.
 */
export const joinedParagraphPosition = (
  doc: PMNode,
  paragraphPos: number,
): number | null => {
  const first = doc.nodeAt(paragraphPos);
  if (first?.type.name !== "paragraph") return null;
  const join = paragraphAfterBoundaries(
    doc,
    first,
    endOfParagraphWithItsTextBoxes(doc, paragraphPos),
  );
  return join?.nextPosition ?? null;
};
