import { expect, test } from "bun:test";
import { EditorState, NodeSelection, TextSelection } from "prosemirror-state";

import {
  commentTextSelection,
  resolveCommentCreationRange,
} from "@stll/folio-core/prosemirror/commentSelection";
import { schema } from "@stll/folio-core/prosemirror/schema";

import { toolbarSelectionToRestore } from "./commentAnchors";

const story = () =>
  schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("Hello")]),
  ]);

test("formatting restores a lost selection only on toolbar blur in the original document", () => {
  const doc = story();
  const original = TextSelection.create(doc, 4, 1);
  const collapsed = EditorState.create({
    doc,
    selection: TextSelection.create(doc, 5),
  });
  expect(toolbarSelectionToRestore(collapsed, original, false)).toBe(original);
  expect(toolbarSelectionToRestore(collapsed, original, true)).toBeNull();
  const moved = EditorState.create({
    doc,
    selection: TextSelection.create(doc, 2, 4),
  });
  expect(toolbarSelectionToRestore(moved, original, false)).toBeNull();
  expect(
    toolbarSelectionToRestore(
      EditorState.create({ doc: story() }),
      original,
      false,
    ),
  ).toBeNull();
});

test("a floating comment action cannot follow a collapsed or moved selection", () => {
  const doc = story();
  const placement = { from: 1, to: 4 };
  expect(
    resolveCommentCreationRange(TextSelection.create(doc, 1, 4), placement),
  ).toEqual(placement);
  expect(
    resolveCommentCreationRange(TextSelection.create(doc, 1), placement),
  ).toBeNull();
  expect(
    resolveCommentCreationRange(TextSelection.create(doc, 2, 5), placement),
  ).toBeNull();
  expect(commentTextSelection(NodeSelection.create(doc, 0))).toBeNull();
});

test("positions containing only inline atoms do not offer text comments", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("bookmarkBoundary", { type: "start", name: "marker", id: 1 }),
      schema.node("bookmarkBoundary", { type: "end", id: 1 }),
    ]),
  ]);
  expect(commentTextSelection(TextSelection.create(doc, 1, 3))).toBeNull();
});
