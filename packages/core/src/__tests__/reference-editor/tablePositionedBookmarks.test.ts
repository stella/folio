import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { schema } from "../../prosemirror/schema";
import { tablePositionedBookmarksPlugin } from "./tablePositionedBookmarks";

const cell = (rowspan = 1) =>
  schema.node("tableCell", { rowspan }, [schema.node("paragraph")]);

/** A row that continues a merge, then holds two cells, with one bookmark. */
const stateWith = (index: number) => {
  const marker = { type: "bookmarkStart", id: 1, name: "range" };
  return EditorState.create({
    doc: schema.node("doc", {}, [
      schema.node("table", {}, [
        schema.node("tableRow", {}, [cell(2), cell(), cell()]),
        schema.node("tableRow", { _bookmarks: [{ index, marker }] }, [
          cell(),
          cell(),
        ]),
      ]),
      schema.node("paragraph"),
    ]),
    plugins: [tablePositionedBookmarksPlugin()],
  });
};

const positionsIn = (state: EditorState) => {
  const table = state.doc.child(0);
  const row = 1 + table.child(0).nodeSize;
  return { row, first: row + 1, size: table.child(1).child(0).nodeSize };
};

const indexIn = (state: EditorState): unknown =>
  state.doc.child(0).child(1).attrs["_bookmarks"][0].index;

test.each([
  // The continued cell, then the two cells the row holds.
  { index: 0, inserted: 0, deleted: 0 },
  { index: 1, inserted: 1, deleted: 1 },
  { index: 2, inserted: 2, deleted: 1 },
  { index: 3, inserted: 4, deleted: 2 },
])(
  "a bookmark at $index of a row with a continued cell follows its cells",
  ({ index, inserted, deleted }) => {
    const state = stateWith(index);
    const { first, size } = positionsIn(state);

    expect(indexIn(state.apply(state.tr.insert(first + size, cell())))).toBe(
      inserted,
    );
    expect(indexIn(state.apply(state.tr.delete(first, first + size)))).toBe(
      deleted,
    );
  },
);

/** Two rows, the middle cell of the first merged down into the second. */
const mergedState = (index: number) =>
  EditorState.create({
    doc: schema.node("doc", {}, [
      schema.node("table", {}, [
        schema.node("tableRow", {}, [cell(), cell(2), cell()]),
        schema.node(
          "tableRow",
          {
            _bookmarks: [
              {
                index,
                marker: { type: "bookmarkStart", id: 1, name: "range" },
              },
            ],
          },
          [cell(), cell()],
        ),
      ]),
      schema.node("paragraph"),
    ]),
    plugins: [tablePositionedBookmarksPlugin()],
  });

test.each([
  { index: 0, left: 0 },
  { index: 1, left: 1 },
  { index: 2, left: 1 },
  { index: 3, left: 2 },
])(
  "a bookmark at $index follows when the merge above its row goes",
  ({ index, left }) => {
    const state = mergedState(index);
    const { size } = positionsIn(state);
    const merged = 2 + size;

    expect(indexIn(state.apply(state.tr.delete(merged, merged + size)))).toBe(
      left,
    );
  },
);

test("a bookmark after a continued cell stays before the cell it precedes", () => {
  const state = mergedState(2);
  const { first, size } = positionsIn(state);

  expect(indexIn(state.apply(state.tr.insert(first + size, cell())))).toBe(3);
});
