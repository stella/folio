import { describe, expect, test } from "bun:test";
import {
  AllSelection,
  EditorState,
  type Selection,
  TextSelection,
} from "prosemirror-state";
import type { DecorationSet } from "prosemirror-view";

import { schema } from "../schema";
import { createHiddenEditorLayoutWindowPlugin } from "./hiddenEditorLayoutWindow";

const BLOCKS = 40;

const doc = schema.node(
  "doc",
  null,
  Array.from({ length: BLOCKS }, (_, index) =>
    schema.node("paragraph", null, [schema.text(`Block ${String(index)}`)]),
  ),
);

/** Where the text of block `index` starts. */
const inBlock = (index: number): number => {
  let position = 0;
  for (let at = 0; at < index; at += 1) position += doc.child(at).nodeSize;
  return position + 1;
};

const plugin = createHiddenEditorLayoutWindowPlugin();
const stateAt = (selection: (state: EditorState) => Selection) => {
  const state = EditorState.create({ doc, plugins: [plugin] });
  return state.apply(state.tr.setSelection(selection(state)));
};

const decorationsOf = (state: EditorState): DecorationSet => {
  const decorations = plugin.props.decorations?.call(plugin, state);
  if (
    decorations === undefined ||
    decorations === null ||
    !("find" in decorations)
  )
    throw new Error("the plugin gives no decoration set");
  return decorations as DecorationSet;
};

/** The indexes of the blocks the plugin marks laid out. */
const laidOut = (state: EditorState): number[] =>
  decorationsOf(state)
    .find()
    .map((decoration) => state.doc.resolve(decoration.from).index(0))
    .sort((a, b) => a - b);

/** Blocks `from` to `to`, both included. */
const blocks = (from: number, to: number): number[] =>
  Array.from({ length: to - from + 1 }, (_, index) => from + index);

describe("hidden editor layout window", () => {
  test("a caret lays out its block and eight on either side", () => {
    expect(
      laidOut(
        stateAt((state) => TextSelection.create(state.doc, inBlock(20) + 2)),
      ),
    ).toEqual(blocks(12, 28));
  });

  test("a range lays out every block it reaches, and eight either side", () => {
    expect(
      laidOut(
        stateAt((state) =>
          TextSelection.create(state.doc, inBlock(13) + 1, inBlock(17) + 1),
        ),
      ),
    ).toEqual(blocks(5, 25));
  });

  test("the window stops at the first and last blocks", () => {
    expect(
      laidOut(stateAt((state) => TextSelection.create(state.doc, inBlock(0)))),
    ).toEqual(blocks(0, 8));
    expect(
      laidOut(
        stateAt((state) =>
          TextSelection.create(state.doc, inBlock(BLOCKS - 1)),
        ),
      ),
    ).toEqual(blocks(BLOCKS - 9, BLOCKS - 1));
  });

  test("a caret stepping a block at a time moves the window once in eight steps", () => {
    let state = stateAt((at) => TextSelection.create(at.doc, inBlock(10)));
    const moves: number[] = [];
    for (let block = 11; block <= 26; block += 1) {
      const before = decorationsOf(state);
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, inBlock(block))),
      );
      if (decorationsOf(state) !== before) moves.push(block);
    }
    expect(moves).toEqual([18, 26]);
    expect(laidOut(state)).toEqual(blocks(18, 34));
  });

  test("selecting everything lays out every block", () => {
    expect(laidOut(stateAt((state) => new AllSelection(state.doc)))).toEqual(
      Array.from({ length: BLOCKS }, (_, index) => index),
    );
  });

  test("a caret moving inside its block keeps the same window", () => {
    const first = stateAt((state) =>
      TextSelection.create(state.doc, inBlock(5) + 1),
    );
    const moved = first.apply(
      first.tr.setSelection(TextSelection.create(first.doc, inBlock(5) + 4)),
    );
    expect(decorationsOf(moved)).toBe(decorationsOf(first));
  });

  test("a window laid out for a wider selection does not outlive it", () => {
    const wide = stateAt((state) => new AllSelection(state.doc));
    const caret = wide.apply(
      wide.tr.setSelection(TextSelection.create(wide.doc, inBlock(20))),
    );
    expect(laidOut(caret)).toEqual(blocks(12, 28));
  });

  test("an edit keeps the window on the same blocks", () => {
    const first = stateAt((state) =>
      TextSelection.create(state.doc, inBlock(20) + 1),
    );
    const edited = first.apply(first.tr.insertText("typed ", inBlock(1)));
    expect(laidOut(edited)).toEqual(blocks(12, 28));
  });
});
