import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";

import { createDocx } from "@stll/folio-core/docx/rezip";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

const { createApp, defineComponent, h, shallowRef } = await import("vue");
const { useDocxEditor } = await import("./useDocxEditor");

afterAll(() => GlobalRegistrator.unregister());

const CHAR_WIDTH = 8;

const box = (left: number, width: number): DOMRect =>
  new DOMRect(left, 0, width, 18);

/** The text "one two three" painted on lines of 8, 1 and 4 letters. */
const LINES = [
  { text: "one two ", start: 1 },
  { text: "t", start: 9 },
  { text: "hree", start: 10 },
];

/** Paints the lines with a fixed width per letter; happy-dom has no layout. */
const paintLines = (pages: HTMLElement): void => {
  const content = document.createElement("div");
  content.className = "layout-page-content";
  for (const { text, start } of LINES) {
    const line = document.createElement("div");
    line.className = "layout-line";
    const run = document.createElement("span");
    run.className = "layout-run layout-run-text";
    run.dataset["pmStart"] = String(start);
    run.dataset["pmEnd"] = String(start + text.length);
    run.textContent = text;
    run.getBoundingClientRect = () => box(0, text.length * CHAR_WIDTH);
    line.append(run);
    content.append(line);
  }
  const sheet = document.createElement("div");
  sheet.className = "layout-page";
  sheet.append(content);
  pages.replaceChildren(sheet);
};

test("keys pressed before the next redraw keep the caret's column", async () => {
  const measureRange = Range.prototype.getBoundingClientRect;
  Range.prototype.getBoundingClientRect = function (this: Range) {
    return box(this.startOffset * CHAR_WIDTH, 0);
  };
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
    editor: null,
  };
  const app = createApp(
    defineComponent({
      setup() {
        holder.editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    const editor = holder.editor ?? panic("Expected mounted Vue editor");
    await editor.loadBuffer(
      await createDocx(createEmptyDocument({ initialText: "one two three" })),
    );
    const view = editor.editorView.value ?? panic("Expected body editor view");
    paintLines(pages);
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, 4)),
    );
    const press = (key: string, init: KeyboardEventInit = {}) => {
      const event = new KeyboardEvent("keydown", {
        bubbles: true,
        cancelable: true,
        key,
        ...init,
      });
      view.dom.dispatchEvent(event);
      return {
        head: view.state.selection.head,
        handled: event.defaultPrevented,
      };
    };

    expect(
      ["ArrowDown", "ArrowDown", "ArrowUp", "ArrowUp"].map((key) => press(key)),
    ).toEqual([
      { head: 10, handled: true },
      { head: 13, handled: true },
      { head: 10, handled: true },
      { head: 4, handled: true },
    ]);
    expect(press("ArrowDown", { isComposing: true })).toEqual({
      head: 4,
      handled: false,
    });
    press("ArrowDown", { shiftKey: true });
    expect(view.state.selection.anchor).toBe(4);
    expect(view.state.selection.head).toBe(10);
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
    Range.prototype.getBoundingClientRect = measureRange;
  }
});
