import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";

import { delayedPasswordFixture } from "../../../../test/passwordRetries";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const isDialogLoaded = () =>
  Object.keys(require.cache).some((path) => path.includes("PasswordDialog"));

// One test only: the dialog stays loaded for the rest of the file.
test("the open document stays mounted while the password dialog loads", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const render = (buffer: ArrayBuffer) =>
    act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            documentBuffer={buffer}
            showToolbar={false}
          />
        </IntlProvider>,
      ),
    );
  const currentView = () =>
    editor.current?.getEditor()?.getView() ?? panic("Expected editor view");
  try {
    await render(fixture.previous);
    await act(async () => {
      await fixture.open.mock.results.at(-1)?.value;
    });
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    const view = currentView();
    const select = (from: number, to: number) =>
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, from, to),
        ),
      );
    await act(async () => {
      view.focus();
      select(8, 8);
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: " edited",
        }),
      );
      select(3, 7);
    });
    const edited = view.state.doc.textContent;
    expect(edited).toContain("edited");
    expect(editor.current?.hasPendingChanges()).toBe(true);
    expect(view.dom.contains(document.activeElement)).toBe(true);
    const focused = document.activeElement;

    expect(isDialogLoaded()).toBe(false);
    await render(fixture.locked);
    for (let i = 0; i < 100 && !container.querySelector("dialog"); i += 1) {
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 10));
      });
    }
    expect(isDialogLoaded()).toBe(true);
    const dialog =
      container.querySelector("dialog") ?? panic("Expected password dialog");
    await act(async () => {
      dialog.dispatchEvent(new Event("cancel"));
    });
    expect(container.querySelector("dialog")).toBeNull();

    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    expect(editor.current?.hasPendingChanges()).toBe(true);
    expect(currentView() === view).toBe(true);
    expect(view.state.doc.textContent).toBe(edited);
    expect([view.state.selection.from, view.state.selection.to]).toEqual([
      3, 7,
    ]);
    // happy-dom focuses a field in a closed dialog, which a browser does not,
    // so only the element that focus returns to is checked here.
    expect(focused?.isConnected).toBe(true);
    await act(async () => {
      editor.current?.getEditor()?.undo();
    });
    expect(view.state.doc.textContent).toBe("Earlier work");
  } finally {
    fixture.dispose();
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);
