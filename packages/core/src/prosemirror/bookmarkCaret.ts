import type { Node as PMNode } from "prosemirror-model";
import { Selection } from "prosemirror-state";

import { expectParagraphAttrs } from "./attrs";
import { expectBookmarkBoundaryAttrs } from "./bookmarkBoundaryAttrs";

/** Resolve an authored bookmark start to a caret, never to a block gap or atom. */
export function bookmarkCaret(doc: PMNode, name: string): number | null {
  if (!name) return null;
  const start = bookmarkStart(doc, name);
  if (start === null) return null;
  const after = doc.resolve(start);
  return (
    Selection.findFrom(after, 1, true)?.from ??
    Selection.findFrom(after, -1, true)?.from ??
    null
  );
}

function bookmarkStart(doc: PMNode, name: string): number | null {
  let start: number | null = null;
  doc.descendants((node, pos) => {
    if (start !== null) return false;
    if (node.type.name === "paragraph") {
      // Unpaired starts are paragraph metadata in the editor projection.
      if (
        expectParagraphAttrs(node).bookmarks?.some((item) => item.name === name)
      ) {
        start = pos + 1;
        return false;
      }
    } else if (
      node.type.name === "bookmarkBoundary" ||
      node.type.name === "blockBookmarkBoundary"
    ) {
      const marker = expectBookmarkBoundaryAttrs(node);
      if (marker.type === "start" && marker.name === name)
        start = pos + node.nodeSize;
    }
    return true;
  });
  return start;
}
