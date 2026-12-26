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
