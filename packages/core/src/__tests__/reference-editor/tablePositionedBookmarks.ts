/**
 * A bookmark between a table's rows, or between a row's cells, has nowhere in
 * the schema to stand. The node carries it in `_bookmarks`, addressed by the
 * row's index in the table or the cell's in the row, and that index has to
 * follow the children as they come and go. A row's index counts the cells a
 * merge continues into it too, which are no children. Every change to them
 * passes here, whichever path made it.
 */

import type { Node as PMNode, ResolvedPos } from "prosemirror-model";
import { Plugin, PluginKey } from "prosemirror-state";
import type { EditorState, Transaction } from "prosemirror-state";
import { Mapping } from "prosemirror-transform";

import { tableRowCells } from "../../prosemirror/tableRowCells";

type PositionedBookmark = { index: number; marker: unknown };

const positionedBookmarksOf = (
  node: PMNode,
): readonly PositionedBookmark[] | null => {
  const role = node.type.spec["tableRole"];
  if (role !== "table" && role !== "row") return null;
  const bookmarks: unknown = node.attrs["_bookmarks"];
  return Array.isArray(bookmarks) && bookmarks.length > 0
    ? (bookmarks as PositionedBookmark[])
    : null;
};

/** Where a boundary between the source's children falls among the new ones. */
const childIndexAt = (node: PMNode, nodePosition: number, at: number) => {
  let index = 0;
  let end = nodePosition + 1;
  while (index < node.childCount) {
    end += node.child(index).nodeSize;
    if (end > at) break;
    index += 1;
  }
  return index;
};

/**
 * The marker index on either side of each child, and the last one there is. A
 * continued cell takes an index and no child; a filler is a child without one.
 */
const markerIndexes = ($node: ResolvedPos, node: PMNode) => {
  const before: number[] = [];
  const after: number[] = [];
  let count = 0;
  const cells =
    node.type.spec["tableRole"] === "row"
      ? (tableRowCells($node.parent)[$node.index()] ?? [])
      : node.children.map(() => ({ type: "own" }) as const);
  for (const { type } of cells) {
    if (type !== "continued") before.push(count);
    if (type !== "omitted") count += 1;
    if (type !== "continued") after.push(count);
  }
  return { before, after, count };
};

const followingIndex = ({
  $source,
  $node,
  node,
  index,
  mapping,
}: {
  $source: ResolvedPos;
  $node: ResolvedPos;
  node: PMNode;
  index: number;
  mapping: Mapping;
}): number => {
  const source = $source.nodeAfter;
  const to = markerIndexes($node, node);
  if (!source || source.type !== node.type) return Math.min(index, to.count);
  const from = markerIndexes($source, source);
  // After the last cell it stays after the last cell, whatever that is now.
  if (index >= from.count) return to.count;
  const passed = from.after.filter((end) => end <= index).length;
  let boundary = $source.pos + 1;
  for (let child = 0; child < passed; child += 1) {
    boundary += source.child(child).nodeSize;
  }
  const behind = index - (from.after[passed - 1] ?? 0);
  const ahead = (from.before[passed] ?? from.count) - index;
  const { pos, deletedBefore } = mapping.mapResult(boundary, -1);
  // Continued cells can stand in its gap. It keeps its distance from the cell
  // before it or, right after a continued cell or with that cell gone, from
  // the cell after it.
  if (deletedBefore || (behind > 0 && ahead === 0)) {
    const child = childIndexAt(node, $node.pos, mapping.map(boundary, 1));
    return Math.max((to.before[child] ?? to.count) - ahead, 0);
  }
  const child = childIndexAt(node, $node.pos, pos);
  return Math.min(
    (to.after[child - 1] ?? 0) + behind,
    to.before[child] ?? to.count,
  );
};

const repairChanged = ({
  before,
  after,
  offset,
  mapping,
  back,
  sourceDoc,
  tr,
}: {
  before: PMNode;
  after: PMNode;
  offset: number;
  mapping: Mapping;
  back: Mapping;
  sourceDoc: PMNode;
  tr: Transaction;
}): void => {
  // Only what the transaction changed: a document's other tables cost nothing.
  after.forEach((child, childOffset, index) => {
    if (child.isTextblock) return;
    const unchanged = child === before.maybeChild(index);
    // A row can gain or lose a continued cell without a change of its own.
    if (unchanged && child.type.spec["tableRole"] !== "row") return;
    const position = offset + childOffset;
    const bookmarks = positionedBookmarksOf(child);
    if (bookmarks) {
      const $source = sourceDoc.resolve(back.map(position, 1));
      const $node = tr.doc.resolve(position);
      const repaired = bookmarks.map((bookmark) => ({
        ...bookmark,
        index: followingIndex({
          $source,
          $node,
          node: child,
          index: bookmark.index,
          mapping,
        }),
      }));
      if (repaired.some(({ index: at }, i) => at !== bookmarks[i]?.index)) {
        tr.setNodeAttribute(position, "_bookmarks", repaired);
      }
    }
    if (unchanged) return;
    repairChanged({
      before: before.maybeChild(index) ?? child.type.create(),
      after: child,
      offset: position + 1,
      mapping,
      back,
      sourceDoc,
      tr,
    });
  });
};

export const tablePositionedBookmarksPlugin = (): Plugin =>
  new Plugin({
    key: new PluginKey("tablePositionedBookmarks"),
    appendTransaction(
      transactions: readonly Transaction[],
      oldState: EditorState,
      newState: EditorState,
    ) {
      if (!transactions.some(({ docChanged }) => docChanged)) return null;
      const mapping = new Mapping();
      for (const { mapping: each } of transactions) {
        mapping.appendMapping(each);
      }
      const tr = newState.tr;
      repairChanged({
        before: oldState.doc,
        after: newState.doc,
        offset: 0,
        mapping,
        back: mapping.invert(),
        sourceDoc: oldState.doc,
        tr,
      });
      if (!tr.docChanged) return null;
      return tr.setMeta("addToHistory", false);
    },
  });
