import { describe, expect, test } from "bun:test";
import { Schema } from "prosemirror-model";
import {
  EditorState,
  type Plugin,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { InputRule, inputRules, undoInputRule } from "./inputRules";

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: { group: "block", content: "text*" },
    code_block: { group: "block", content: "text*", code: true },
    text: {},
  },
});

/** A view stand-in: enough for `handleTextInput` and `dispatch`. */
const fakeView = (state: EditorState) => {
  const view = {
    state,
    composing: false,
    dispatch(tr: Transaction) {
      view.state = view.state.apply(tr);
    },
  };
  return view;
};

const stateWith = (text: string, plugin: Plugin, node = "paragraph") => {
  const doc = schema.node("doc", null, [
    schema.node(node, null, text ? [schema.text(text)] : []),
  ]);
  const state = EditorState.create({ doc, plugins: [plugin] });
  return state.apply(state.tr.setSelection(TextSelection.atEnd(state.doc)));
};

/** Type `text` at the caret the way the view does: rules first, then plain insertion. */
const type = (
  view: ReturnType<typeof fakeView>,
  plugin: Plugin,
  text: string,
) => {
  const { from, to } = view.state.selection;
  const handled = plugin.props.handleTextInput?.call(
    plugin,
    view as unknown as EditorView,
    from,
    to,
    text,
    () => view.state.tr,
  );
  if (!handled) {
    view.dispatch(view.state.tr.insertText(text, from, to));
  }
  return handled;
};

const arrowRule = (options?: ConstructorParameters<typeof InputRule>[2]) =>
  new InputRule(
    /->$/,
    (state, _match, start, end) =>
      state.tr.replaceWith(start, end, schema.text("→")),
    options,
  );

describe("inputRules", () => {
  test("replaces the matched text when the typed character completes it", () => {
    const plugin = inputRules({ rules: [arrowRule()] });
    const view = fakeView(stateWith("a -", plugin));
    expect(type(view, plugin, ">")).toBe(true);
    expect(view.state.doc.textContent).toBe("a →");
  });

  test("leaves typing alone when nothing matches", () => {
    const plugin = inputRules({ rules: [arrowRule()] });
    const view = fakeView(stateWith("a", plugin));
    expect(type(view, plugin, ">")).toBe(false);
    expect(view.state.doc.textContent).toBe("a>");
  });

  test("undoInputRule restores the typed text right after a conversion", () => {
    const plugin = inputRules({ rules: [arrowRule()] });
    const view = fakeView(stateWith("a -", plugin));
    type(view, plugin, ">");
    expect(undoInputRule(view.state, view.dispatch)).toBe(true);
    expect(view.state.doc.textContent).toBe("a ->");
  });

  test("undoInputRule does nothing once the selection or document moved on", () => {
    const plugin = inputRules({ rules: [arrowRule()] });
    const view = fakeView(stateWith("a -", plugin));
    type(view, plugin, ">");
    view.dispatch(view.state.tr.insertText("b"));
    expect(undoInputRule(view.state, view.dispatch)).toBe(false);
    expect(view.state.doc.textContent).toBe("a →b");
  });

  test("a rule marked not undoable leaves nothing to undo", () => {
    const plugin = inputRules({ rules: [arrowRule({ undoable: false })] });
    const view = fakeView(stateWith("a -", plugin));
    type(view, plugin, ">");
    expect(undoInputRule(view.state)).toBe(false);
  });

  test("rules stay out of code blocks unless they ask for them", () => {
    const plain = inputRules({ rules: [arrowRule()] });
    const plainView = fakeView(stateWith("-", plain, "code_block"));
    expect(type(plainView, plain, ">")).toBe(false);

    const codeOnly = inputRules({ rules: [arrowRule({ inCode: "only" })] });
    const codeView = fakeView(stateWith("-", codeOnly, "code_block"));
    expect(type(codeView, codeOnly, ">")).toBe(true);
    const paragraphView = fakeView(stateWith("-", codeOnly));
    expect(type(paragraphView, codeOnly, ">")).toBe(false);
  });

  test("a conversion stored by another plugin's transaction can be undone", () => {
    const plugin = inputRules({ rules: [] });
    const view = fakeView(stateWith("ab", plugin));
    const tr = view.state.tr.delete(1, 3);
    tr.setMeta(plugin, { transform: tr, from: 1, to: 1, text: "" });
    view.dispatch(tr);
    expect(view.state.doc.textContent).toBe("");
    expect(undoInputRule(view.state, view.dispatch)).toBe(true);
    expect(view.state.doc.textContent).toBe("ab");
  });
});
