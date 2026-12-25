import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";

import {
  checkLineKeysAfterLoad,
  checkLineKeysAfterTyping,
  checkPageSetupWhileOpening,
  checkPagesWhileOpening,
  installEqualLetters,
  type LineKeyEditor,
} from "@stll/folio-core/__tests__/typedLineKeys";
import * as fontReadiness from "@stll/folio-core/controller/fontReadiness";
import * as openingPreview from "@stll/folio-core/controller/openingPreview";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { DocxEditorRef } from "../components/DocxEditor/types";

registerVueSfcLoader();

const { createApp, defineComponent, h, shallowRef } = await import("vue");
const { useDocxEditor } = await import("./useDocxEditor");
const { default: DocxEditor } = await import("../components/DocxEditor.vue");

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
  onOpeningPreview?: (preview: HTMLDivElement) => void,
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
          openingPreview: () => onOpeningPreview,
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

test("a preview lays out what was typed while the fonts loaded", async () => {
  const laidOut: string[] = [];
  // The preview itself needs a browser; what it is given does not.
  const paint = spyOn(openingPreview, "paintOpening").mockImplementation(
    (run) => {
      run((_deps, state) => {
        laidOut.push(state.doc.textContent);
        return {};
      });
      return null;
    },
  );
  try {
    await withEditor(
      async ({ loaded }) => {
        laidOut.length = 0;
        const fonts = Promise.withResolvers<boolean>();
        holdFonts(fonts.promise);
        const document = createEmptyDocument({ initialText: "Opened" });
        const [paragraph] = document.package.document.content;
        if (paragraph?.type !== "paragraph") panic("Expected a paragraph");
        document.package.document.content.push({
          ...structuredClone(paragraph),
          paraId: "0A0B0C0D",
        });
        await loaded.loadBuffer(await createDocx(document));
        const view = loaded.editorView.value ?? panic("Expected body view");
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: "M",
          }),
        );
        fonts.resolve(true);
        const deadline = Date.now() + 2000;
        while (laidOut.length === 0 && Date.now() < deadline)
          await new Promise((resolve) => setTimeout(resolve, 5));
      },
      () => {},
    );
    expect(laidOut).toEqual(["MOpenedOpened"]);
  } finally {
    paint.mockRestore();
  }
});

test("a document that differs in its page setup only gets its own pages", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const editor = shallowRef<DocxEditorRef | null>(null);
  const first = createEmptyDocument();
  const app = createApp(
    defineComponent({
      setup: () => () =>
        h(DocxEditor, {
          ref: editor,
          accessibleName: "Document editor",
          document: first,
          showToolbar: false,
        }),
    }),
  );
  app.mount(container);
  const task = () => new Promise((resolve) => setTimeout(resolve, 0));
  try {
    await task();
    const mounted = editor.value ?? panic("Expected mounted Vue editor");
    await checkPageSetupWhileOpening({
      holdFonts,
      surface: container,
      focus: () => mounted.focus(),
      step: async (step) => {
        const result = await step();
        await task();
        return result;
      },
      load: async (document) => {
        mounted.loadDocument(document);
        await task();
      },
    });
  } finally {
    app.unmount();
    container.remove();
  }
});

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
