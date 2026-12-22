/**
 * Natural block geometry in the hidden body editor.
 *
 * The pages paint the document. The hidden editor keeps natural block
 * geometry around the selection for native editing, composition and caret
 * movement. The shared stylesheet gives other blocks a fixed height while
 * keeping their text available to assistive technology.
 *
 * Moving {@link HIDDEN_EDITOR_LAID_OUT_CLASS} reflows the editor root. The
 * window keeps {@link WINDOW_SLACK} blocks either side when it moves and
 * stays put while the selection's blocks and their neighbours are inside it.
 */

import type { Node as PMNode } from "prosemirror-model";
import { type EditorState, Plugin } from "prosemirror-state";
import { Decoration, DecorationSet } from "prosemirror-view";

import { createPluginKeyOwner } from "../pluginKeyOwner";

/** The class of a hidden editor block with natural geometry. */
export const HIDDEN_EDITOR_LAID_OUT_CLASS = "folio-hidden-laid-out";

/**
 * Blocks with natural geometry on each side of the selection's own when the window moves.
 * A caret then steps seven blocks either way before the window moves again.
 */
export const WINDOW_SLACK = 8;

type LayoutWindow = {
  /** Index of the first top-level block laid out. */
  first: number;
  /** Index of the last top-level block laid out. */
  last: number;
  decorations: DecorationSet;
};

const layoutWindowOwner = createPluginKeyOwner<LayoutWindow>(
  "hiddenEditorLayoutWindow",
);

const LAID_OUT = { class: HIDDEN_EDITOR_LAID_OUT_CLASS };

/** The index of the top-level block holding, or following, `position`. */
const blockIndexAt = (doc: PMNode, position: number): number =>
  doc.resolve(position).index(0);

const windowOf = (
  state: EditorState,
  previous: LayoutWindow | undefined,
  docChanged: boolean,
): LayoutWindow => {
  const { doc } = state;
  if (doc.childCount === 0)
    return { first: 0, last: -1, decorations: DecorationSet.empty };
  let from = state.selection.from;
  let to = state.selection.to;
  for (const range of state.selection.ranges) {
    from = Math.min(from, range.$from.pos);
    to = Math.max(to, range.$to.pos);
  }
  const $from = doc.resolve(from);
  const selectionFirst = $from.index(0);
  const selectionLast = blockIndexAt(doc, to);
  // The window stays while it holds the selection's blocks and their
  // neighbours and is no wider than a window moved to this selection would be,
  // so one laid out for a wider selection does not outlive it. It is kept by
  // index across an edit: a block inserted above shifts it by one, which the
  // edit's own reflow already pays for.
  const kept =
    previous !== undefined &&
    previous.first <= Math.max(0, selectionFirst - 1) &&
    previous.last >= Math.min(doc.childCount - 1, selectionLast + 1) &&
    previous.last < doc.childCount &&
    previous.last - previous.first <=
      selectionLast - selectionFirst + 2 * WINDOW_SLACK;
  if (kept && !docChanged) return previous;
  const first = kept
    ? previous.first
    : Math.max(0, selectionFirst - WINDOW_SLACK);
  const last = kept
    ? previous.last
    : Math.min(doc.childCount - 1, selectionLast + WINDOW_SLACK);
  // Where the block at `first` starts, stepping back from the one at `from`.
  let index = $from.index(0);
  let position = $from.depth > 0 ? $from.before(1) : from;
  while (index > first) {
    index -= 1;
    position -= doc.child(index).nodeSize;
  }
  const decorations: Decoration[] = [];
  for (; index <= last; index += 1) {
    const block = doc.child(index);
    decorations.push(
      Decoration.node(position, position + block.nodeSize, LAID_OUT),
    );
    position += block.nodeSize;
  }
  return { first, last, decorations: DecorationSet.create(doc, decorations) };
};

/** Keep natural geometry around the selection. */
export const createHiddenEditorLayoutWindowPlugin =
  (): Plugin<LayoutWindow> => {
    const key = layoutWindowOwner.createKey();
    return new Plugin<LayoutWindow>({
      key,
      state: {
        init: (_config, state) => windowOf(state, undefined, true),
        apply: (transaction, previous, _before, state) =>
          transaction.docChanged || transaction.selectionSet
            ? windowOf(state, previous, transaction.docChanged)
            : previous,
      },
      props: {
        decorations: (state) => key.getState(state)?.decorations,
      },
    });
  };
