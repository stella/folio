/**
 * Where text stands after a transaction. A commit replaces every block it
 * changes whole, so its own mapping loses each position inside those blocks;
 * the text that is the same on both sides still says where they went.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";
import { Mapping, StepMap } from "prosemirror-transform";

import { CANONICAL_PROJECTION_META } from "./canonicalProjectionMeta";

/** One character for each position, whatever marks and attributes are there. */
const positionText = (nodes: readonly PMNode[]): string => {
  let text = "";
  for (const node of nodes) {
    if (node.isText) text += node.text ?? "";
    else if (node.isLeaf) text += "\uFFFC".repeat(node.nodeSize);
    else text += `\uE000${positionText(node.children)}\uE001`;
  }
  return text;
};

type Changed = {
  before: readonly PMNode[];
  after: readonly PMNode[];
  /** Where `before` starts in the old document and `after` in the new one. */
  start: number;
  startAfter: number;
};

type ChangedSpans = {
  /** Start, old size and new size of each span, as a step map holds them. */
  ranges: number[];
  /** The caret the edit left, which places an insertion among equal characters. */
  head: number;
};

const collectText = (
  { before, after, start, startAfter }: Changed,
  { ranges, head }: ChangedSpans,
): void => {
  const old = positionText(before);
  const next = positionText(after);
  const shorter = Math.min(old.length, next.length);
  let from = 0;
  while (from < shorter && old[from] === next[from]) from += 1;
  let tail = 0;
  while (
    tail < shorter - from &&
    old[old.length - 1 - tail] === next[next.length - 1 - tail]
  )
    tail += 1;
  let nextEnd = next.length - tail;
  const longer = old.length < next.length ? next : old;
  let end = longer.length - tail;
  // One side is empty: the span may stand anywhere among equal characters.
  while (
    shorter - from - tail === 0 &&
    from > 0 &&
    startAfter + nextEnd > head &&
    longer[from - 1] === longer[end - 1]
  ) {
    from -= 1;
    tail += 1;
    nextEnd -= 1;
    end -= 1;
  }
  const oldSize = old.length - tail - from;
  const newSize = next.length - tail - from;
  if (oldSize > 0 || newSize > 0) ranges.push(start + from, oldSize, newSize);
};

const collectSpans = (
  { before, after, start, startAfter }: Changed,
  spans: ChangedSpans,
): void => {
  let first = 0;
  let oldAt = start;
  let nextAt = startAfter;
  let oldEnd = before.length;
  let nextEnd = after.length;
  for (; first < Math.min(oldEnd, nextEnd); first += 1) {
    const node = before[first];
    const other = after[first];
    if (!node || !other?.eq(node)) break;
    oldAt += node.nodeSize;
    nextAt += node.nodeSize;
  }
  while (oldEnd > first && nextEnd > first) {
    const node = before[oldEnd - 1];
    if (!node || !after[nextEnd - 1]?.eq(node)) break;
    oldEnd -= 1;
    nextEnd -= 1;
  }
  const olds = before.slice(first, oldEnd);
  const nexts = after.slice(first, nextEnd);
  const isPaired =
    olds.length === nexts.length &&
    olds.every((node, index) => {
      const other = nexts[index];
      return !node.isInline && !node.isLeaf && node.type === other?.type;
    });
  if (!isPaired) {
    collectText(
      { before: olds, after: nexts, start: oldAt, startAfter: nextAt },
      spans,
    );
    return;
  }
  for (const [index, node] of olds.entries()) {
    const other = nexts[index];
    if (!other) continue;
    collectSpans(
      {
        before: node.children,
        after: other.children,
        start: oldAt + 1,
        startAfter: nextAt + 1,
      },
      spans,
    );
    oldAt += node.nodeSize;
    nextAt += other.nodeSize;
  }
};

const mappings = new WeakMap<Transaction, Mapping>();

/** The positions of a transaction, by the text a commit leaves in place. */
export const committedPositions = (transaction: Transaction): Mapping => {
  if (transaction.getMeta(CANONICAL_PROJECTION_META) === undefined)
    return transaction.mapping;
  const known = mappings.get(transaction);
  if (known) return known;
  const ranges: number[] = [];
  collectSpans(
    {
      before: transaction.before.children,
      after: transaction.doc.children,
      start: 0,
      startAfter: 0,
    },
    { ranges, head: transaction.selection.head },
  );
  const mapping = new Mapping([new StepMap(ranges)]);
  mappings.set(transaction, mapping);
  return mapping;
};
