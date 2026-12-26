import type { Node as PMNode } from "prosemirror-model";

/**
 * One character for each position, whatever marks and attributes are there: a
 * text node's own, the object replacement character for an atom, and a
 * private-use character for each edge of a node holding content.
 */
export const positionText = (nodes: readonly PMNode[]): string => {
  let text = "";
  for (const node of nodes) {
    if (node.isText) text += node.text ?? "";
    else if (node.isLeaf) text += "\uFFFC".repeat(node.nodeSize);
    else text += `\uE000${positionText(node.children)}\uE001`;
  }
  return text;
};

type Change = { from: number; oldEnd: number; nextEnd: number };

/** What differs between two texts, inside a span known to hold the change. */
export const changeWithin = (
  old: string,
  next: string,
  { from, oldEnd, nextEnd }: Change = {
    from: 0,
    oldEnd: old.length,
    nextEnd: next.length,
  },
): Change => {
  let start = from;
  let end = oldEnd;
  const grown = nextEnd - oldEnd;
  while (start < end && start < end + grown && old[start] === next[start])
    start += 1;
  while (
    end > start &&
    end + grown > start &&
    old[end - 1] === next[end + grown - 1]
  )
    end -= 1;
  return { from: start, oldEnd: end, nextEnd: end + grown };
};
