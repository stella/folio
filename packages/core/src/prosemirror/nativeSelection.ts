import { Plugin, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { moveToLineBoundary } from "./commands/lineBoundary";
import { executeEditorCommand } from "./executeEditorCommand";

/** Take the caret the browser shows into the editor state before input. */
export const adoptNativeSelection = (view: EditorView): void => {
  // Keys the browser handles itself (End, Home, the arrows, the page keys) move
  // the DOM selection, and ProseMirror reads that move from the asynchronous
  // `selectionchange` event, which can arrive after the next key. Input the
  // editor applies at its own selection (typed text, Enter, Backspace) would
  // then land where the caret was before the move. Every key and text input
  // takes the caret the browser shows first.
  //
  // A text selection follows the DOM. Any other selection (select-all, a node,
  // table cells) follows it only to a collapsed caret in text, which a
  // navigation key leaves and which cannot show that selection; the range the
  // browser paints for it keeps it. ProseMirror reads the end of one run and the
  // start of the next as one position, so a caret on either side of a mark
  // boundary leaves the selection, and its stored marks, as they are.
  if (view.composing || view.isDestroyed) return;
  const { selection } = view.state;
  const native = view.dom.ownerDocument.getSelection();
  const follows =
    selection instanceof TextSelection || native?.isCollapsed === true;
  if (
    !follows ||
    !native?.anchorNode ||
    !native.focusNode ||
    !view.dom.contains(native.anchorNode) ||
    !view.dom.contains(native.focusNode)
  )
    return;
  const anchor = view.posAtDOM(native.anchorNode, native.anchorOffset);
  const head = view.posAtDOM(native.focusNode, native.focusOffset);
  if (anchor === selection.anchor && head === selection.head) return;
  const { doc } = view.state;
  if (
    !doc.resolve(anchor).parent.inlineContent ||
    !doc.resolve(head).parent.inlineContent
  )
    return;
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(doc, anchor, head)),
  );
};

/** Whether a keydown belongs to an input method composition. */
export const isCompositionKeyDown = (event: KeyboardEvent): boolean =>
  event.isComposing || event.key === "Process";

/** Keys whose caret move the browser makes itself. */
const NAVIGATION_KEY = /^(?:Arrow|Home$|End$|Page)/u;

/** Whether a key moves the caret, rather than belonging to an input method. */
export const isNavigationKey = (event: KeyboardEvent): boolean =>
  NAVIGATION_KEY.test(event.key) &&
  !isCompositionKeyDown(event) &&
  // oxlint-disable-next-line typescript/no-deprecated -- key code 229 can be the only sign of an input method's key
  event.keyCode !== 229;

/** Home or End alone or with Shift; with Ctrl, Cmd or Alt they mean more. */
const isLineEdgeKey = (event: KeyboardEvent): boolean =>
  (event.key === "Home" || event.key === "End") &&
  !event.ctrlKey &&
  !event.metaKey &&
  !event.altKey;

/**
 * Takes the caret a navigation key moved into the editor state when the
 * browser reports the move, before ProseMirror reads it.
 *
 * ProseMirror reads a caret that arrives at the start of the document within
 * 200 ms of the editor taking focus, with no click in the editor, as the
 * browser resetting the selection on focus, and puts its own selection back.
 * These editors take focus from a click on the painted page, never in the
 * editor, so Home pressed just after a header, footer or note opens would be
 * undone. A capturing listener on the window hears `selectionchange` before
 * the editor's own listener on the document, and the editor then reads the
 * caret it already holds.
 *
 * Home and End (with Shift, extending) go to the rendered line's edges on
 * every platform, set in the state as the key is handled: on some platforms
 * the browser's own Home and End scroll and leave the caret where it was.
 */
export const createNativeNavigationPlugin = (): Plugin =>
  new Plugin({
    view: (view) => {
      const owner = view.dom.ownerDocument;
      const global = owner.defaultView;
      let navigating = false;
      const keydown = (event: KeyboardEvent) => {
        navigating = isNavigationKey(event);
        // A key the editor's own handlers took is theirs.
        if (!navigating || event.defaultPrevented || !isLineEdgeKey(event))
          return;
        const move = moveToLineBoundary(
          event.key === "Home" ? "backward" : "forward",
          event.shiftKey,
        );
        if (executeEditorCommand(view, move)) event.preventDefault();
      };
      const settle = () => {
        navigating = false;
      };
      const follow = () => {
        if (navigating && view.hasFocus()) adoptNativeSelection(view);
      };
      view.dom.addEventListener("keydown", keydown);
      view.dom.addEventListener("keyup", settle);
      view.dom.addEventListener("blur", settle);
      global?.addEventListener("selectionchange", follow, true);
      return {
        destroy: () => {
          view.dom.removeEventListener("keydown", keydown);
          view.dom.removeEventListener("keyup", settle);
          view.dom.removeEventListener("blur", settle);
          global?.removeEventListener("selectionchange", follow, true);
        },
      };
    },
  });

const nativeRange = (view: EditorView): Range | null => {
  const native = view.dom.ownerDocument.getSelection();
  return native !== null && native.rangeCount > 0 ? native.getRangeAt(0) : null;
};

/**
 * Where a browser caret for the editor's collapsed selection belongs: in the
 * text before it, or at a paragraph's start in the first text. ProseMirror
 * treats the end of one text node and the start of the next run as one
 * position, but the browser types and composes into the node it holds.
 * `null` when the selection is not a caret in text.
 */
export const textCaretOf = (
  view: EditorView,
): { node: Node; offset: number } | null => {
  const { selection } = view.state;
  if (!selection.empty) return null;
  const before = view.domAtPos(selection.from, -1);
  const { node, offset } =
    before.node.nodeType === before.node.TEXT_NODE
      ? before
      : view.domAtPos(selection.from, 1);
  return node.nodeType === node.TEXT_NODE ? { node, offset } : null;
};

/**
 * Sets the browser's selection again after an update that changed the
 * document, unless it was just set where it belongs.
 *
 * ProseMirror leaves a DOM selection it reads as the same position, such as
 * the start of the next run instead of the end of the previous one, or a
 * caret beside a redrawn paragraph. Chromium's input method then resolves the
 * next composition's start from the start of the editable content, and it
 * picks the text node to compose into before `compositionstart`, so the
 * text in progress shows elsewhere. A caret goes into the text before it,
 * where a composition continues the run it follows. A caret with no text
 * beside it, such as one before a bookmark boundary at a paragraph's start,
 * is set again where it is.
 *
 * A selection the browser or ProseMirror set during the update has a new
 * range; one left alone keeps its range and is set again. The range held is
 * the one the last update or the last `selectionchange` left, so a caret set
 * between updates, by focus or a click, counts as left alone too.
 */
export const createNativeSelectionRefreshPlugin = (): Plugin =>
  new Plugin({
    view: (view) => {
      // Avoid reading document.getSelection() while the view is unfocused: right
      // after mounting a large DOM tree, getRangeAt(0) forces a synchronous style
      // and layout pass. `focus` and `selectionchange` refresh `held` once focus enters.
      let held = view.hasFocus() ? nativeRange(view) : null;
      const owner = view.dom.ownerDocument;
      const hold = () => {
        held = view.hasFocus() ? nativeRange(view) : null;
      };
      owner.addEventListener("selectionchange", hold);
      view.dom.addEventListener("focus", hold);
      return {
        destroy: () => {
          owner.removeEventListener("selectionchange", hold);
          view.dom.removeEventListener("focus", hold);
        },
        update: (current, previous) => {
          if (!current.hasFocus()) {
            held = null;
            return;
          }
          const native = current.dom.ownerDocument.getSelection();
          const range = nativeRange(current);
          if (
            native !== null &&
            range !== null &&
            current.state.doc !== previous.doc &&
            !current.composing &&
            current.dom.contains(range.startContainer) &&
            current.dom.contains(range.endContainer)
          ) {
            const stale = range === held;
            const caret = native.isCollapsed ? textCaretOf(current) : null;
            const { anchorNode, anchorOffset, focusNode, focusOffset } = native;
            if (
              caret !== null &&
              (stale ||
                anchorNode !== caret.node ||
                anchorOffset !== caret.offset)
            ) {
              native.removeAllRanges();
              native.collapse(caret.node, caret.offset);
            } else if (caret === null && stale && anchorNode && focusNode) {
              // The same selection set again counts only after a change.
              native.removeAllRanges();
              native.setBaseAndExtent(
                anchorNode,
                anchorOffset,
                focusNode,
                focusOffset,
              );
            }
          }
          held = nativeRange(current);
        },
      };
    },
  });
