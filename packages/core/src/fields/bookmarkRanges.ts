import type { Node as PMNode } from "prosemirror-model";

import { subtreeHolds } from "../internal/subtreeHolds";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import { expectBookmarkBoundaryAttrs } from "../prosemirror/bookmarkBoundaryAttrs";
import {
  type BookmarkedTextBuilder,
  bookmarkKey,
  createBookmarkedText,
} from "./referenceText";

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
  paragraphs: number[];
  /** What it covers so far, but for the fields: they come with the layout. */
  text: BookmarkedTextBuilder;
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

/** A note reference is text that holds the note's id, which it never shows. */
const isNoteReference = (node: PMNode): boolean =>
  node.marks.some(({ type }) => type.name === "footnoteRef");

/**
 * One walk of the document, as updating fields takes one: every range that is
 * open takes in what the walk passes, until no field result can hold it.
 */
const collectRanges = (doc: PMNode): BookmarkRange[] => {
  const ranges: OpenRange[] = [];

  const visitStory = (story: PMNode, contentStart: number): void => {
    const open = new Map<number, OpenRange>();
    const repeatable = new Set<OpenRange>();
    // A start between blocks takes its place from the paragraph after it,
    // however deep in a table that stands.
    const pending: { id: number; name: string }[] = [];

    const start = (name: string, from: number, paragraph?: number) => {
      const range: OpenRange = {
        name,
        from,
        paragraphs: paragraph === undefined ? [] : [paragraph],
        text: createBookmarkedText(),
      };
      ranges.push(range);
      repeatable.add(range);
      return range;
    };
    const startPending = (from: number, paragraph?: number): void => {
      for (const { id, name } of pending.splice(0)) {
        open.set(id, start(name, from, paragraph));
      }
    };
    const end = (id: number, to: number): void => {
      const range = open.get(id);
      if (!range) return;
      open.delete(id);
      range.to = to;
      repeatable.delete(range);
    };
    const addUnrepeatable = (): void => {
      for (const { text } of repeatable) text.addUnrepeatable();
      repeatable.clear();
    };

    const visitInline = (
      parent: PMNode,
      contentStartsAt: number,
      paragraph: number,
    ): void => {
      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      parent.forEach((node, offset) => {
        const pos = contentStartsAt + offset;
        if (isBoundary(node)) {
          const marker = expectBookmarkBoundaryAttrs(node);
          if (marker.type === "end") end(marker.id, pos);
          else {
            open.set(
              marker.id,
              start(marker.name, pos + node.nodeSize, paragraph),
            );
          }
          return;
        }
        if (isField(node)) return;
        if (node.type.name === "sdt") {
          visitInline(node, pos + 1, paragraph);
          return;
        }
        if (isShown(node)) {
          if (!REPEATABLE_INLINE.has(node.type.name)) addUnrepeatable();
          else if (node.isText && !isNoteReference(node)) {
            for (const range of repeatable) {
              range.text.addText(node.text ?? "");
              if (!range.text.isRepeatable()) repeatable.delete(range);
            }
          }
        }
        if (node.type.name === "textBox" && holdsBookmark(node)) {
          visitStory(node, pos + 1);
        }
      });
    };

    const visitParagraph = (node: PMNode, pos: number): void => {
      for (const range of repeatable) {
        range.text.endParagraph();
        range.paragraphs.push(pos);
      }
      startPending(pos + 1, pos);
      const whole = (expectParagraphAttrs(node).bookmarks ?? []).map(
        ({ name }) => start(name, pos + 1, pos),
      );
      if (repeatable.size > 0 || holdsBookmark(node)) {
        visitInline(node, pos + 1, pos);
      }
      for (const range of whole) {
        range.to = pos + node.nodeSize - 1;
        repeatable.delete(range);
      }
    };

    const visitBlocks = (parent: PMNode, contentStartsAt: number): void => {
      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      parent.forEach((node, offset) => {
        const pos = contentStartsAt + offset;
        if (isBoundary(node)) {
          const marker = expectBookmarkBoundaryAttrs(node);
          if (marker.type === "end") end(marker.id, pos);
          else pending.push(marker);
          return;
        }
        if (node.type.name === "paragraph") {
          visitParagraph(node, pos);
          return;
        }
        if (node.type.name === "textBox") {
          // The paragraph that holds it may not stand beside it.
          startPending(pos);
          addUnrepeatable();
          if (holdsBookmark(node)) visitStory(node, pos + 1);
          return;
        }
        // No field result holds the edge of a table or a cell.
        const passable = REPEATABLE_BLOCKS.has(node.type.name);
        if (!passable) addUnrepeatable();
        if (repeatable.size > 0 || pending.length > 0 || holdsBookmark(node)) {
          visitBlocks(node, pos + 1);
        }
        if (!passable) addUnrepeatable();
      });
    };
    visitBlocks(story, contentStart);
  };
  visitStory(doc, 0);

  const names = new Set<string>();
  const result: BookmarkRange[] = [];
  for (const { name, from, to, paragraphs, text } of ranges) {
    const key = bookmarkKey(name);
    if (names.has(key)) continue;
    names.add(key);
    if (to !== undefined && text.isRepeatable()) {
      result.push({ name, from, to, paragraphs });
    }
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
