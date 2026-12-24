import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";

import {
  checkLineKeysAfterLoad,
  checkLineKeysAfterTyping,
  checkPagesWhileOpening,
  installEqualLetters,
  type LineKeyEditor,
} from "@stll/folio-core/__tests__/typedLineKeys";
import * as fontReadiness from "@stll/folio-core/controller/fontReadiness";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

const { createApp, defineComponent, h, shallowRef } = await import("vue");
const { useDocxEditor } = await import("./useDocxEditor");

let restoreLetters = () => {};
beforeAll(() => {
  restoreLetters = installEqualLetters();
});
afterAll(async () => {
  restoreLetters();
  await GlobalRegistrator.unregister();
});

const withEditor = async (
  use: (
    editor: LineKeyEditor & { loaded: ReturnType<typeof useDocxEditor> },
  ) => Promise<void> | void,
): Promise<void> => {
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
    await editor.loadBuffer(await createDocx(createEmptyDocument()));
    const view = editor.editorView.value ?? panic("Expected body editor view");
    await use({ view, pages, step: async (step) => step(), loaded: editor });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
};

test("a key right after a typed letter lands where it does after the redraw", () =>
  withEditor(checkLineKeysAfterTyping));

test("Down in a second document starts from its own caret", () =>
  withEditor(({ loaded, ...editor }) =>
    checkLineKeysAfterLoad({
      ...editor,
      load: async () => {
        await loaded.loadBuffer(await createDocx(createEmptyDocument()));
        return loaded.editorView.value ?? panic("Expected body editor view");
      },
    }),
  ));

const fontWait = spyOn(fontReadiness, "waitForInitialLayoutFonts");
afterAll(() => fontWait.mockRestore());
const holdFonts = (fonts: Promise<boolean>): void => {
  fontWait.mockImplementation(async () => await fonts);
};

test(
  "keys and presses while a document opens act on its own pages",
  () =>
    withEditor(({ loaded, pages, step }) =>
      checkPagesWhileOpening({
        holdFonts,
        relayout: () => loaded.editor.relayout(),
        pages,
        step,
        open: async (document) => {
          await loaded.loadBuffer(await createDocx(document));
          return loaded.editorView.value ?? panic("Expected body editor view");
        },
      }),
    ),
  30_000,
);

test("a key of an input method stays with it", () =>
  withEditor(({ view }) => {
    const { state } = view;
    const event = new KeyboardEvent("keydown", {
      bubbles: true,
      cancelable: true,
      key: "ArrowUp",
      isComposing: true,
    });
    view.dom.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(false);
    expect(view.state.selection).toEqual(state.selection);
  }));
