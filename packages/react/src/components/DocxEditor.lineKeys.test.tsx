import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";
import type { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import {
  checkLineKeysAfterLoad,
  checkLineKeysAfterTyping,
  checkPageSetupWhileOpening,
  checkPagesWhileOpening,
  installEqualLetters,
  type LineKeyEditor,
} from "@stll/folio-core/__tests__/typedLineKeys";
import type { CanonicalRoomCollaboration } from "@stll/folio-core/controller/canonicalRoomEditor";
import {
  type CanonicalMemoryRoom,
  createCanonicalMemoryRoom,
} from "@stll/folio-core/controller/canonicalRoomTransport";
import * as fontReadiness from "@stll/folio-core/controller/fontReadiness";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
let restoreLetters = () => {};
beforeAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
  restoreLetters = installEqualLetters();
});
afterAll(async () => {
  restoreLetters();
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  await GlobalRegistrator.unregister();
});

type MountedEditor = {
  view: EditorView;
  pages: HTMLElement;
  editor: DocxEditorRef;
};

const withEditor = async (
  use: (mounted: MountedEditor) => Promise<void>,
): Promise<void> => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  try {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            document={createEmptyDocument()}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    const mounted = editor.current ?? panic("Expected a mounted editor");
    const view =
      mounted.getEditor()?.getView() ?? panic("Expected a body view");
    const pages =
      container.querySelector<HTMLElement>(".paged-editor") ??
      panic("Expected the page surface");
    await use({ view, pages, editor: mounted });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
};

const inOneTask: LineKeyEditor["step"] = async (step) =>
  await act(async () => step());

test("a key right after a typed letter lands where it does after the redraw", () =>
  withEditor(({ view, pages }) =>
    checkLineKeysAfterTyping({ view, pages, step: inOneTask }),
  ));

test("Down in a second document starts from its own caret", () =>
  withEditor(({ view, pages, editor }) =>
    checkLineKeysAfterLoad({
      view,
      pages,
      step: inOneTask,
      load: async () => {
        await act(async () => editor.loadDocument(createEmptyDocument()));
        return editor.getEditor()?.getView() ?? panic("Expected a body view");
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
    withEditor(({ pages, editor }) =>
      checkPagesWhileOpening({
        holdFonts,
        relayout: () => editor.getEditor()?.relayout(),
        pages,
        step: inOneTask,
        open: async (document) => {
          await act(async () => editor.loadDocument(document));
          await act(async () => editor.ensureEditorView({ focus: false }));
          return editor.getEditor()?.getView() ?? panic("Expected a body view");
        },
      }),
    ),
  30_000,
);

test("a document that differs in its page setup only gets its own pages", () =>
  withEditor(({ pages, editor }) =>
    checkPageSetupWhileOpening({
      holdFonts,
      surface: pages,
      step: inOneTask,
      focus: () => editor.focus(),
      load: async (document) => {
        await act(async () => editor.loadDocument(document));
      },
    }),
  ));

test("the boxes around the pages fit them in the pass that paints them", () =>
  withEditor(async ({ pages, editor }) => {
    const sizes = () => ({
      page: pages.querySelector<HTMLElement>(".layout-page")?.style.width,
      viewport: pages.querySelector<HTMLElement>(".paged-editor__viewport")
        ?.style.width,
    });
    const before = sizes();
    expect(before.viewport).toBe(before.page);
    const fonts = Promise.withResolvers<boolean>();
    holdFonts(fonts.promise);
    await act(async () =>
      editor.loadDocument(
        createEmptyDocument({ initialText: "MM", pageWidth: 7200 }),
      ),
    );
    await act(async () => editor.ensureEditorView({ focus: false }));
    const atOnce = await inOneTask(() => {
      editor.getEditor()?.relayout();
      return sizes();
    });
    expect(atOnce).toEqual({ page: "480px", viewport: "480px" });
    fonts.resolve(true);
  }));

const createRoomCollaboration = (): CanonicalRoomCollaboration => {
  let room: CanonicalMemoryRoom | undefined;
  return {
    snapshot: "opening-in-a-room",
    actor: "opening",
    connect: (base) => {
      room ??= createCanonicalMemoryRoom(base);
      const connection = room.connect();
      return Object.assign(connection, { close: connection.disconnect });
    },
  };
};

for (const askForView of [false, true]) {
  test(`a document opened in a room is painted, a view asked for during its font wait: ${askForView}`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const fonts = Promise.withResolvers<boolean>();
    holdFonts(fonts.promise);
    try {
      await act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              ref={editor}
              accessibleName="Document editor"
              collaboration={createRoomCollaboration()}
              document={createEmptyDocument({ initialText: "MMMM" })}
              showToolbar={false}
            />
          </IntlProvider>,
        );
      });
      const painted = () =>
        container.querySelector(".layout-page-content")?.textContent ?? null;
      expect(painted()).toBeNull();
      if (askForView)
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      await act(async () => {
        fonts.resolve(true);
        await new Promise((resolve) => setTimeout(resolve, 150));
      });
      expect(painted()).toBe("MMMM");
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  });
}
