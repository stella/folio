/**
 * After an update that changes the document, the browser caret sits in the
 * text before the editor's caret, set again by the editor, so an input
 * method composes into the run the caret follows. That holds for a caret
 * set between updates, by focus or a click, and for one with no text beside
 * it, before an anchor at a paragraph's start. A caret a navigation key moves
 * stays where the browser put it, also just after the editor takes focus.
 */
import { afterAll, afterEach, beforeAll, expect, test } from "bun:test";
import { Schema } from "prosemirror-model";
import { EditorState, Plugin, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  createNativeNavigationPlugin,
  createNativeSelectionRefreshPlugin,
} from "./nativeSelection";

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: { content: "inline*", group: "block", toDOM: () => ["p", 0] },
    text: { group: "inline" },
    // An inline node that shows nothing, drawn the way bookmark boundaries are.
    anchor: {
      inline: true,
      group: "inline",
      atom: true,
      selectable: false,
      toDOM: () => ["span", { contenteditable: "false" }],
    },
  },
  marks: { strong: { toDOM: () => ["strong", 0] } },
});

const views: EditorView[] = [];
let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterEach(() => {
  for (const view of views.splice(0)) {
    const mount = view.dom.parentElement;
    view.destroy();
    mount?.remove();
  }
});
afterAll(() => releaseDom());

const placeCaretInSecondRun = (view: EditorView): Selection => {
  const second = view.dom.firstElementChild?.lastChild;
  const native = document.getSelection();
  if (
    !native ||
    !second ||
    second.nodeType !== second.TEXT_NODE ||
    second.textContent !== "Second"
  )
    throw new TypeError("The rig needs a caret at the second run's start.");
  // Model the browser moving its existing range before selectionchange.
  // Happy DOM dispatches selectionchange synchronously from Selection.collapse.
  expect(view.posAtDOM(second, 0)).toBe(view.state.selection.from);
  const range = native.getRangeAt(0);
  range.setStart(second, 0);
  range.collapse(true);
  expect(native.anchorNode === second).toBe(true);
  return native;
};

// Model an equivalent caret that the browser holds after a document update.
// Run before the refresh plugin so ProseMirror's own sync cannot satisfy it.
const browserCaretAfterUpdate = () =>
  new Plugin({ view: () => ({ update: placeCaretInSecondRun }) });

/** "First" in bold, then "Second", with the caret between them. */
const rig = (plugins: readonly Plugin[]) => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.text("First", [schema.mark("strong")]),
      schema.text("Second"),
    ]),
    schema.node("paragraph", null, schema.text("Other")),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, {
    state: EditorState.create({
      doc,
      plugins: [...plugins],
      selection: TextSelection.create(doc, 6),
    }),
  });
  views.push(view);
  view.focus();
  const native = placeCaretInSecondRun(view);
  return { view, native };
};

/** Change the document away from the caret, keeping the selection. */
const editElsewhere = (view: EditorView) =>
  view.updateState(view.state.apply(view.state.tr.insertText("!", 15)));

test("an update that changes the document puts the caret in the text before it", () => {
  const { view, native } = rig([
    browserCaretAfterUpdate(),
    createNativeSelectionRefreshPlugin(),
  ]);
  editElsewhere(view);
  expect(view.state.selection.from).toBe(6);
  expect(native.anchorNode?.textContent).toBe("First");
  expect(native.anchorOffset).toBe(5);
});

test("the browser-held caret stays in the second run without the refresh plugin", () => {
  const { view, native } = rig([browserCaretAfterUpdate()]);
  editElsewhere(view);
  expect(native.anchorNode?.textContent).toBe("Second");
  expect(native.anchorOffset).toBe(0);
});

test("an update without a document change leaves the browser's caret alone", () => {
  const { view, native } = rig([createNativeSelectionRefreshPlugin()]);
  view.updateState(view.state.apply(view.state.tr.setMeta("noop", true)));
  expect(native.anchorNode?.textContent).toBe("Second");
  expect(native.anchorOffset).toBe(0);
});

/**
 * A caret the browser holds since the last update, set the way focus or a
 * click sets it, and reported by `selectionchange` as the browser does.
 */
const holdCaret = (node: Node, offset: number) => {
  const native = document.getSelection();
  if (!native) throw new TypeError("The rig needs a selection.");
  native.removeAllRanges();
  native.collapse(node, offset);
  document.dispatchEvent(new Event("selectionchange"));
  const held = native.getRangeAt(0);
  // The browser keeps one range for a selection nobody sets again.
  expect(native.getRangeAt(0)).toBe(held);
  return { native, held };
};

/** Paragraphs inserted before the caret's paragraph, as a pasted list does. */
const pasteBefore = (view: EditorView) =>
  view.updateState(
    view.state.apply(
      view.state.tr.insert(0, schema.node("paragraph", null, schema.text("!"))),
    ),
  );

test("a caret set after the last update and left alone by the next is set again", () => {
  const { view } = rig([createNativeSelectionRefreshPlugin()]);
  const first = view.domAtPos(6, -1);
  const { native, held } = holdCaret(first.node, first.offset);
  pasteBefore(view);
  expect(native.getRangeAt(0)).not.toBe(held);
  expect(native.anchorNode).toBe(first.node);
  expect(native.anchorOffset).toBe(first.offset);
});

test("a caret with no text beside it, before an anchor, is set again where it is", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("anchor"),
      schema.text("Text"),
    ]),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, {
    state: EditorState.create({
      doc,
      plugins: [createNativeSelectionRefreshPlugin()],
      selection: TextSelection.create(doc, 1),
    }),
  });
  views.push(view);
  view.focus();
  const paragraph = view.dom.firstElementChild;
  if (!paragraph) throw new TypeError("The rig needs the paragraph.");
  const { native, held } = holdCaret(paragraph, 0);
  pasteBefore(view);
  expect(view.state.selection.from).toBe(4);
  expect(native.getRangeAt(0)).not.toBe(held);
  expect(native.anchorNode).toBe(paragraph);
  expect(native.anchorOffset).toBe(0);
});

/**
 * One paragraph with the caret at its end, focused the way a click on the
 * painted page focuses an editor: with no click in the editor itself.
 */
const navigationRig = (plugins: readonly Plugin[]) => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, schema.text("Header seed")),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, {
    state: EditorState.create({
      doc,
      plugins: [...plugins],
      selection: TextSelection.atEnd(doc),
    }),
  });
  views.push(view);
  view.focus();
  const text = view.dom.firstElementChild?.firstChild;
  if (!text || text.nodeType !== text.TEXT_NODE)
    throw new TypeError("The rig needs the paragraph's text.");
  return { view, text };
};

/**
 * Home as the browser runs it: the key, the caret it moves, the move's report
 * and the key's release.
 */
const pressHome = (view: EditorView, text: Node) => {
  const native = document.getSelection();
  if (!native) throw new TypeError("The rig needs a selection.");
  view.dom.dispatchEvent(
    new KeyboardEvent("keydown", { key: "Home", bubbles: true }),
  );
  native.collapse(text, 0);
  document.dispatchEvent(new Event("selectionchange"));
  view.dom.dispatchEvent(
    new KeyboardEvent("keyup", { key: "Home", bubbles: true }),
  );
  return native;
};

test("Home pressed just after the editor takes focus puts the caret at the start", () => {
  const { view, text } = navigationRig([createNativeNavigationPlugin()]);
  const native = pressHome(view, text);
  expect(view.state.selection.from).toBe(1);
  expect(native.anchorNode).toBe(text);
  expect(native.anchorOffset).toBe(0);
});

test("without the plugin ProseMirror reads that Home as a focus reset and undoes it", () => {
  const { view, text } = navigationRig([]);
  const native = pressHome(view, text);
  expect(view.state.selection.from).toBe(12);
  expect(native.anchorNode).toBe(text);
  expect(native.anchorOffset).toBe(11);
});

/**
 * Stand in for the browser's line-boundary move: `modify` puts the DOM caret
 * at the paragraph text's start or end, and records the calls.
 */
const stubLineBoundary = (text: Node) => {
  const native = document.getSelection();
  if (!native) throw new TypeError("The rig needs a selection.");
  const calls: string[] = [];
  const length = text.textContent?.length ?? 0;
  Object.defineProperty(native, "modify", {
    configurable: true,
    value: (alter: string, direction: string, granularity: string) => {
      calls.push(`${alter} ${direction} ${granularity}`);
      const offset = direction === "backward" ? 0 : length;
      if (alter === "extend") native.extend(text, offset);
      else native.collapse(text, offset);
    },
  });
  return { native, calls };
};

const keyDown = (
  view: EditorView,
  key: string,
  init: KeyboardEventInit = {},
) => {
  const event = new KeyboardEvent("keydown", {
    key,
    bubbles: true,
    cancelable: true,
    ...init,
  });
  view.dom.dispatchEvent(event);
  return event;
};

test("Home sets the line's start in the state as the key is handled, before any selectionchange", () => {
  const { view, text } = navigationRig([createNativeNavigationPlugin()]);
  const { calls } = stubLineBoundary(text);
  const event = keyDown(view, "Home");
  expect(calls).toEqual(["move backward lineboundary"]);
  expect(event.defaultPrevented).toBe(true);
  expect(view.state.selection.from).toBe(1);
  expect(view.state.selection.empty).toBe(true);
  // A write of the editor's selection afterwards keeps the moved caret.
  view.dispatch(view.state.tr);
  expect(view.state.selection.from).toBe(1);
});

test("End and Shift+Home move and extend from the caret", () => {
  const { view, text } = navigationRig([createNativeNavigationPlugin()]);
  const { calls } = stubLineBoundary(text);
  keyDown(view, "Home");
  keyDown(view, "End");
  expect(view.state.selection.from).toBe(12);
  keyDown(view, "Home", { shiftKey: true });
  expect(calls).toEqual([
    "move backward lineboundary",
    "move forward lineboundary",
    "extend backward lineboundary",
  ]);
  expect(view.state.selection.anchor).toBe(12);
  expect(view.state.selection.head).toBe(1);
});

test("Home with Ctrl, Cmd or Alt is left to its own command", () => {
  const { view, text } = navigationRig([createNativeNavigationPlugin()]);
  const { calls } = stubLineBoundary(text);
  for (const init of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }]) {
    const event = keyDown(view, "Home", init);
    expect(event.defaultPrevented).toBe(false);
  }
  expect(calls).toEqual([]);
  expect(view.state.selection.from).toBe(12);
});

test("Home and End of an input method are left to the browser", () => {
  const { view, text } = navigationRig([createNativeNavigationPlugin()]);
  const { calls } = stubLineBoundary(text);
  const leavesBoth = (init: KeyboardEventInit) => {
    for (const key of ["Home", "End"])
      expect(keyDown(view, key, init).defaultPrevented).toBe(false);
  };
  leavesBoth({ isComposing: true });
  leavesBoth({ keyCode: 229 });
  expect(calls).toEqual([]);
  expect(view.state.selection.from).toBe(12);
});

test("mounting an unfocused view does not read document.getSelection", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("Hello")]),
  ]);
  const measure = (plugins: readonly Plugin[]) => {
    const mount = document.createElement("div");
    document.body.append(mount);
    const original = document.getSelection.bind(document);
    let mountReads = 0;
    let updateReads = 0;
    let phase: "mount" | "update" = "mount";
    document.getSelection = () => {
      if (phase === "mount") mountReads += 1;
      else updateReads += 1;
      return original();
    };
    try {
      const view = new EditorView(mount, {
        state: EditorState.create({ doc, plugins: [...plugins] }),
      });
      views.push(view);
      phase = "update";
      view.updateState(view.state.apply(view.state.tr.insertText("!", 6)));
      return { mountReads, updateReads };
    } finally {
      document.getSelection = original;
    }
  };
  const without = measure([]);
  const withPlugin = measure([createNativeSelectionRefreshPlugin()]);
  expect(withPlugin.mountReads).toBe(0);
  expect(withPlugin.updateReads).toBe(without.updateReads);
});

test("focus followed immediately by a document change refreshes a stale native range", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("anchor"),
      schema.text("Hello"),
    ]),
    schema.node("paragraph", null, [schema.text("Other")]),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, {
    state: EditorState.create({
      doc,
      plugins: [createNativeSelectionRefreshPlugin()],
      selection: TextSelection.create(doc, 1),
    }),
  });
  views.push(view);

  // Place a native range at the paragraph start (no preceding text, so
  // refresh depends on `stale === true`) while unfocused, then clear `held`
  // via an unfocused update, refocus without a selectionchange, and edit.
  const paragraph = view.dom.firstElementChild;
  const native = document.getSelection();
  if (!paragraph || !native)
    throw new TypeError("Missing paragraph or selection.");
  native.removeAllRanges();
  const range = document.createRange();
  range.setStart(paragraph, 0);
  range.collapse(true);
  native.addRange(range);
  view.updateState(view.state.apply(view.state.tr.insertText("!", 10)));

  let refreshed = 0;
  const originalRemoveAllRanges = native.removeAllRanges.bind(native);
  native.removeAllRanges = () => {
    refreshed += 1;
    originalRemoveAllRanges();
  };
  try {
    view.focus();
    view.updateState(view.state.apply(view.state.tr.insertText("?", 11)));
  } finally {
    native.removeAllRanges = originalRemoveAllRanges;
  }
  expect(refreshed).toBeGreaterThan(0);
});
