import { GlobalRegistrator } from "@happy-dom/global-registrator";
import { afterAll, afterEach, beforeAll, expect, test } from "bun:test";
import * as fc from "fast-check";
import { Schema } from "prosemirror-model";
import { AllSelection, EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import type { OpStory } from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { transformPastedHTML } from "../prosemirror/extensions/features/PasteStyleInlinerExtension";
import { createCanonicalStoryEditor } from "./canonicalStoryEditor";

const schema = new Schema({
  nodes: {
    doc: { content: "paragraph+" },
    paragraph: { content: "text*", toDOM: () => ["p", 0] },
    text: {},
  },
});
const stories = [
  { kind: "footnote", id: 1 },
  { kind: "endnote", id: 1 },
  { kind: "header", rId: "rId1" },
  { kind: "footer", rId: "rId2" },
] as const satisfies readonly OpStory[];
const views: EditorView[] = [];

beforeAll(() => GlobalRegistrator.register());
afterEach(() => {
  for (const view of views.splice(0)) {
    const mount = view.dom.parentElement;
    view.destroy();
    mount?.remove();
  }
});
afterAll(() => GlobalRegistrator.unregister());

for (const story of stories)
  test(`${story.kind} paste prepares pasted revisions as the body does`, () => {
    const canonical = createCanonicalStoryEditor({
      story,
      getView: () => {
        throw new TypeError("Transforming pasted markup reads no view.");
      },
      getApi: () => null,
      onSelectionChange: () => {},
      onRefusal: (message) => {
        throw new TypeError(message);
      },
    });
    const html = '<p><ins cite="mailto:Ann">added</ins></p>';
    expect(canonical.props.transformPastedHTML(html)).toBe(
      transformPastedHTML(html),
    );
    expect(canonical.props.transformPastedHTML(html)).toContain(
      'class="docx-insertion" data-revision-id="1"',
    );
  });

for (const story of stories) {
  test(
    `${story.kind} typing addresses the native caret before selection observation`,
    async () => {
      await assertProperty(
        fc.property(
          fc.integer({ min: 0, max: 13 }),
          fc.integer({ min: 0, max: 13 }),
          (modelOffset, nativeOffset) => {
            const doc = schema.node("doc", null, [
              schema.node("paragraph", null, schema.text("Footnote seed")),
            ]);
            const mount = document.createElement("div");
            document.body.append(mount);
            const canonical = createCanonicalStoryEditor({
              story,
              getView: () => view,
              getApi: () => null,
              onSelectionChange: () => {},
              onRefusal: (message) => {
                throw new TypeError(message);
              },
            });
            const view = new EditorView(mount, {
              state: EditorState.create({
                doc,
                selection: TextSelection.create(doc, modelOffset + 1),
              }),
              ...canonical.props,
              dispatchTransaction: (transaction) =>
                canonical.dispatch(transaction),
            });
            views.push(view);
            const caret = view.domAtPos(nativeOffset + 1);
            const range = document.createRange();
            range.setStart(caret.node, caret.offset);
            range.collapse(true);
            const selection = document.getSelection();
            selection?.removeAllRanges();
            selection?.addRange(range);
            view.dom.dispatchEvent(new KeyboardEvent("keyup", { key: "End" }));
            const typeText = () => {
              const event = new InputEvent("beforeinput", {
                inputType: "insertText",
                data: "x",
                cancelable: true,
              });
              Object.defineProperty(event, "getTargetRanges", {
                value: () => [range],
              });
              return canonical.props.handleDOMEvents.beforeinput(view, event);
            };
            expect(typeText()).toBe(true);
            expect(view.state.selection.from).toBe(nativeOffset + 1);
            expect(view.state.selection.to).toBe(nativeOffset + 1);
            expect(view.state.doc).toBe(doc);
            // Select-all remains a model selection spanning block boundaries,
            // painted as a native range over the whole story.
            view.dispatch(view.state.tr.setSelection(new AllSelection(doc)));
            const fullRange = document.createRange();
            fullRange.selectNodeContents(view.dom);
            selection?.removeAllRanges();
            selection?.addRange(fullRange);
            expect(typeText()).toBe(true);
            expect(view.state.selection).toBeInstanceOf(AllSelection);
            // A native navigation collapse must leave the select-all model.
            selection?.removeAllRanges();
            selection?.addRange(range);
            view.dom.dispatchEvent(new KeyboardEvent("keyup", { key: "End" }));
            expect(typeText()).toBe(true);
            expect(view.state.selection.from).toBe(nativeOffset + 1);
            expect(view.state.selection.to).toBe(nativeOffset + 1);
            // Navigation with the full native selection keeps select-all.
            view.dispatch(view.state.tr.setSelection(new AllSelection(doc)));
            selection?.removeAllRanges();
            selection?.addRange(fullRange);
            view.dom.dispatchEvent(new KeyboardEvent("keyup", { key: "End" }));
            expect(view.state.selection).toBeInstanceOf(AllSelection);
            view.destroy();
            mount.remove();
            views.pop();
          },
        ),
        {
          numRuns: 60,
          seed: 2392,
          id: "${story.kind} typing addresses the native caret before selection observation",
        },
      );
    },
    propertyTestTimeout(30_000),
  );
}
