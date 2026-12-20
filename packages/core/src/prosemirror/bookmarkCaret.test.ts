import { expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { bookmarkCaret } from "./bookmarkCaret";
import { schema } from "./schema";

const boundary = (
  type: "bookmarkBoundary" | "blockBookmarkBoundary",
  name: string,
  id: number,
) =>
  [
    schema.node(type, { type: "start", name, id }),
    schema.node(type, { type: "end", id }),
  ] as const;

test("bookmark links repeatedly land inside text without changing the document", () => {
  const [inlineStart, inlineEnd] = boundary("bookmarkBoundary", "inline", 2);
  const [blockStart, blockEnd] = boundary("blockBookmarkBoundary", "block", 3);
  const doc = schema.node("doc", null, [
    schema.node("paragraph", { bookmarks: [{ id: 1, name: "legacy" }] }, [
      schema.text("One"),
    ]),
    schema.node("paragraph", null, [
      schema.text("prefix"),
      inlineStart,
      schema.text("Two"),
      inlineEnd,
    ]),
    blockStart,
    schema.node("paragraph", null, [schema.text("Three")]),
    blockEnd,
  ]);
  let state = EditorState.create({ doc });
  const targets = [
    ["block", "Three"],
    ["legacy", "One"],
    ["inline", "Two"],
    ["block", "Three"],
  ] as const;
  for (const [name, text] of targets) {
    const caret = bookmarkCaret(state.doc, name);
    expect(caret).not.toBeNull();
    if (caret === null) return;
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, caret)),
    );
    expect(state.selection.$from.parent.inlineContent).toBe(true);
    expect(state.selection.$from.nodeAfter?.text).toBe(text);
    expect(state.selection.empty).toBe(true);
    expect(state.doc).toBe(doc);
  }
  expect(bookmarkCaret(doc, "unknown")).toBeNull();
});

test("a terminal block marker resolves backwards instead of selecting the marker", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("One")]),
    ...boundary("blockBookmarkBoundary", "end", 1),
  ]);
  expect(bookmarkCaret(doc, "end")).toBe(4);
});
