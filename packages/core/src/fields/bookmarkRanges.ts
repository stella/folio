import type { Node as PMNode } from "prosemirror-model";

import { subtreeHolds } from "../internal/subtreeHolds";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import { expectBookmarkBoundaryAttrs } from "../prosemirror/bookmarkBoundaryAttrs";
import { bookmarkKey } from "./referenceText";

/** A bookmark a REF field can repeat, over document positions. */
export type BookmarkRange = {
  readonly name: string;
  readonly from: number;
  readonly to: number;
  /** Positions of the paragraphs it touches, in document order. */
  readonly paragraphs: readonly number[];
};

type OpenRange = {
  name: string;
  from: number;
  to?: number;
  /** The paragraph the range starts in, unless it starts between blocks. */
  host?: { node: PMNode; pos: number };
};

const isField = (node: PMNode): boolean =>
  node.type.name === "field" || node.type.name === "structuredField";

const isBoundary = (node: PMNode): boolean =>
  node.type.name === "bookmarkBoundary" ||
  node.type.name === "blockBookmarkBoundary";

const holdsBookmark = subtreeHolds(
  (node) =>
    isBoundary(node) ||
    (node.type.name === "paragraph" &&
      (expectParagraphAttrs(node).bookmarks?.length ?? 0) > 0),
);

/** Inline nodes that are text, or stand in it without being shown. */
const REPEATABLE_INLINE: ReadonlySet<string> = new Set([
  "text",
  "tab",
  "field",
  "structuredField",
  "sdt",
  "bookmarkBoundary",
  "commentRangeBoundary",
  "commentReference",
  "moveRangeBoundary",
  "rangeAnchor",
  "renderedPageBreak",
]);

/** Blocks a bookmark may pass without adding content of their own. */
const REPEATABLE_BLOCKS: ReadonlySet<string> = new Set([
  "paragraph",
  "blockSdt",
  "blockCustomXml",
  "blockBookmarkBoundary",
  "blockCommentRangeBoundary",
  "blockMoveRangeBoundary",
]);

const isShown = (node: PMNode): boolean =>
  !node.marks.some(
    ({ type }) => type.name === "deletion" || type.name === "hidden",
  );

const paragraphsOf = (
  doc: PMNode,
  { from, to, host }: Required<Pick<OpenRange, "from" | "to">> & OpenRange,
): number[] | undefined => {
  const paragraphs: number[] = [];
  const range = { repeatable: true };
  let withText = 0;
  let countedText = false;
  const visit = (node: PMNode, pos: number): boolean => {
    if (!range.repeatable) return false;
    if (node.isInline) {
      if (node.type.name === "sdt") return true;
      if (!isShown(node)) return false;
      if (!REPEATABLE_INLINE.has(node.type.name)) range.repeatable = false;
      if (!countedText && node.isText && node.text?.trim()) {
        countedText = true;
        withText += 1;
        if (withText > 1) range.repeatable = false;
      }
      return false;
    }
    const holdsRange = pos < from && to < pos + node.nodeSize;
    if (!holdsRange && !REPEATABLE_BLOCKS.has(node.type.name)) {
      range.repeatable = false;
      return false;
    }
    if (node.type.name === "paragraph") {
      paragraphs.push(pos);
      countedText = false;
    }
    return true;
  };
  const end = host && host.pos + host.node.nodeSize;
  if (host && end !== undefined && to <= end) {
    visit(host.node, host.pos);
    const start = host.pos + 1;
    host.node.nodesBetween(
      Math.max(from - start, 0),
      Math.min(to - start, host.node.content.size),
      visit,
      start,
    );
  } else {
    doc.nodesBetween(from, to, visit);
  }
  return range.repeatable ? paragraphs : undefined;
};

const collectRanges = (doc: PMNode): BookmarkRange[] => {
  const ranges: OpenRange[] = [];
  const visitStory = (
    story: PMNode,
    contentStart: number,
    open: Map<number, OpenRange>,
  ): void => {
    const visit = (
      parent: PMNode,
      start: number,
      host: OpenRange["host"],
    ): void => {
      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      parent.forEach((node, offset) => {
        const pos = start + offset;
        if (isBoundary(node)) {
          const marker = expectBookmarkBoundaryAttrs(node);
          if (marker.type === "start") {
            const range: OpenRange = {
              name: marker.name,
              from: pos + node.nodeSize,
              ...(host ? { host } : {}),
            };
            ranges.push(range);
            open.set(marker.id, range);
          } else {
            const range = open.get(marker.id);
            if (range) range.to = pos;
            open.delete(marker.id);
          }
          return;
        }
        if (!holdsBookmark(node) || isField(node)) return;
        if (node.type.name === "textBox") {
          visitStory(node, pos + 1, new Map());
          return;
        }
        if (node.type.name !== "paragraph") {
          visit(node, pos + 1, host);
          return;
        }
        const paragraph = { node, pos };
        for (const { name } of expectParagraphAttrs(node).bookmarks ?? []) {
          ranges.push({
            name,
            from: pos + 1,
            to: pos + node.nodeSize - 1,
            host: paragraph,
          });
        }
        visit(node, pos + 1, paragraph);
      });
    };
    visit(story, contentStart, undefined);
  };
  visitStory(doc, 0, new Map());

  const names = new Set<string>();
  const result: BookmarkRange[] = [];
  for (const range of ranges) {
    const { name, from, to } = range;
    const key = bookmarkKey(name);
    if (names.has(key)) continue;
    names.add(key);
    if (to === undefined) continue;
    const paragraphs = paragraphsOf(doc, { ...range, from, to });
    if (paragraphs) result.push({ name, from, to, paragraphs });
  }
  return result;
};

const rangesByDocument = new WeakMap<PMNode, readonly BookmarkRange[]>();

/**
 * The bookmarks of a story whose text a REF field can repeat: the first of
 * each name. A bookmark no end closes, or over content no field result of
 * plain text holds, is left out. A text box is a story of its own.
 */
export const bookmarkRanges = (doc: PMNode): readonly BookmarkRange[] => {
  const known = rangesByDocument.get(doc);
  if (known) return known;
  const ranges = collectRanges(doc);
  rangesByDocument.set(doc, ranges);
  return ranges;
};
