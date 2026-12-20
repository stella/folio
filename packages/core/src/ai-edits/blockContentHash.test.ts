import { expect, test } from "bun:test";

import { schema } from "../prosemirror/schema";
import {
  blockContentHash,
  editingBookmarksOf,
  INLINE_NODE_CONTENT,
  MARK_CONTENT,
} from "./blockContentHash";

// The hash panics on an unclassified name; this keeps a new node or mark from
// reaching that panic in a reader's document first.
test("the content records classify every inline node and mark of the schema", () => {
  const inlineNodes = Object.values(schema.nodes)
    .filter((type) => type.isInline)
    .map(({ name }) => name)
    .toSorted();
  expect(Object.keys(INLINE_NODE_CONTENT).toSorted()).toEqual(inlineNodes);
  expect(Object.keys(MARK_CONTENT).toSorted()).toEqual(
    Object.keys(schema.marks).toSorted(),
  );
});

test("the hash pairs each bookmark end with its start", () => {
  const boundary = (attrs: Record<string, unknown>) =>
    schema.node("bookmarkBoundary", attrs);
  const paragraph = (ends: readonly number[]) =>
    schema.node("paragraph", { paraId: "10000001" }, [
      boundary({ type: "start", id: 1, name: "Clause" }),
      boundary({ type: "start", id: 2, name: "Schedule" }),
      schema.text("Terms"),
      ...ends.map((id) => boundary({ type: "end", id })),
    ]);
  const hashOf = (ends: readonly number[]) => {
    const node = paragraph(ends);
    return blockContentHash(node, editingBookmarksOf(node));
  };
  expect(hashOf([2, 1])).not.toBe(hashOf([1, 2]));
});
