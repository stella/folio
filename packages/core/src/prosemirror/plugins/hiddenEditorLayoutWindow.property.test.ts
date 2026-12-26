import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { AllSelection, EditorState, TextSelection } from "prosemirror-state";
import { DecorationSet } from "prosemirror-view";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { schema } from "../schema";
import {
  createHiddenEditorLayoutWindowPlugin,
  WINDOW_SLACK,
} from "./hiddenEditorLayoutWindow";

/** The widest a window may be beyond the selection's own blocks. */
const MOST_BLOCKS_BEYOND = 2 * WINDOW_SLACK;

const plugin = createHiddenEditorLayoutWindowPlugin();

const laidOut = (state: EditorState): number[] => {
  const decorations = plugin.props.decorations?.call(plugin, state);
  if (!(decorations instanceof DecorationSet))
    throw new TypeError("The plugin gives no decoration set.");
  return decorations
    .find()
    .map((decoration) => state.doc.resolve(decoration.from).index(0))
    .sort((a, b) => a - b);
};

/** Where the text of block `index` starts. */
const inBlock = (state: EditorState, index: number): number => {
  let position = 0;
  for (let at = 0; at < index; at += 1)
    position += state.doc.child(at).nodeSize;
  return position + 1;
};

type Step =
  | { type: "caret"; block: number }
  | { type: "range"; from: number; to: number }
  | { type: "all" }
  | { type: "type"; block: number }
  | { type: "split"; block: number }
  | { type: "remove"; block: number };

const block = fc.nat({ max: 200 });
const step: fc.Arbitrary<Step> = fc.oneof(
  {
    weight: 6,
    arbitrary: block.map(
      (at) =>
        ({
          type: "caret",
          block: at,
        }) as const,
    ),
  },
  {
    weight: 2,
    arbitrary: fc.tuple(block, block).map(
      ([from, to]) =>
        ({
          type: "range",
          from,
          to,
        }) as const,
    ),
  },
  { weight: 1, arbitrary: fc.constant({ type: "all" } as const) },
  {
    weight: 2,
    arbitrary: block.map(
      (at) =>
        ({
          type: "type",
          block: at,
        }) as const,
    ),
  },
  {
    weight: 2,
    arbitrary: block.map(
      (at) =>
        ({
          type: "split",
          block: at,
        }) as const,
    ),
  },
  {
    weight: 2,
    arbitrary: block.map(
      (at) =>
        ({
          type: "remove",
          block: at,
        }) as const,
    ),
  },
);

const apply = (state: EditorState, next: Step): EditorState => {
  const count = state.doc.childCount;
  const { tr } = state;
  switch (next.type) {
    case "caret":
      return state.apply(
        tr.setSelection(
          TextSelection.create(state.doc, inBlock(state, next.block % count)),
        ),
      );
    case "range":
      return state.apply(
        tr.setSelection(
          TextSelection.create(
            state.doc,
            inBlock(state, Math.min(next.from, next.to) % count),
            inBlock(state, Math.max(next.from, next.to) % count),
          ),
        ),
      );
    case "all":
      return state.apply(tr.setSelection(new AllSelection(state.doc)));
    case "type":
      return state.apply(
        tr.insertText("x", inBlock(state, next.block % count)),
      );
    case "split":
      return state.apply(tr.split(inBlock(state, next.block % count)));
    case "remove": {
      if (count === 1) return state;
      const at = inBlock(state, next.block % count) - 1;
      return state.apply(
        tr.delete(at, at + state.doc.child(next.block % count).nodeSize),
      );
    }
    default:
      next satisfies never;
      throw new TypeError("unknown step");
  }
};

test(
  "the laid-out blocks always hold the selection's blocks and their neighbours, and only a bounded slack more",
  async () => {
    await assertProperty(
      fc.property(
        fc.integer({ min: 1, max: 60 }),
        fc.array(step, { minLength: 1, maxLength: 40 }),
        (blocks, steps) => {
          const doc = schema.node(
            "doc",
            null,
            Array.from({ length: blocks }, (_, index) =>
              schema.node("paragraph", null, [
                schema.text(`Block ${String(index)}`),
              ]),
            ),
          );
          let state = EditorState.create({ doc, plugins: [plugin] });
          for (const next of steps) {
            state = apply(state, next);
            const { selection } = state;
            const first = state.doc.resolve(selection.from).index(0);
            const last = state.doc.resolve(selection.to).index(0);
            const count = state.doc.childCount;
            const window = laidOut(state);
            const low = window.at(0) ?? 0;
            const high = window.at(-1) ?? -1;
            expect(window).toEqual(
              Array.from({ length: high - low + 1 }, (_, index) => low + index),
            );
            expect(low).toBeLessThanOrEqual(Math.max(0, first - 1));
            expect(high).toBeGreaterThanOrEqual(Math.min(count - 1, last + 1));
            expect(high).toBeLessThan(count);
            expect(high - low).toBeLessThanOrEqual(
              last - first + MOST_BLOCKS_BEYOND,
            );
          }
        },
      ),
      {
        id: "hidden editor layout window holds the selection with bounded slack",
        numRuns: 100,
      },
    );
  },
  propertyTestTimeout(10_000),
);
