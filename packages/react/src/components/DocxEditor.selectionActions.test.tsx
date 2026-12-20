import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { itemAt } from "../../../../test/itemAt";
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

const selectionAction = {
  id: "inspect",
  label: "Inspect",
  requiresSelection: true,
  allowInReadOnly: true,
};

const menuItems = () => [
  ...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]'),
];

const customContextMenuItems = [
  selectionAction,
  { id: "edit", label: "Edit", requiresSelection: true },
  { id: "insert", label: "Insert", allowInReadOnly: true },
  { id: "replace", label: "Replace" },
];

const createProbe = () => {
  const views: EditorView[] = [];
  const calls: unknown[] = [];
  return {
    views,
    calls,
    onEditorViewReady: (view: EditorView | null) => {
      if (view) views.push(view);
    },
    onCustomContextAction: (
      id: string,
      range: { from: number; to: number },
    ) => {
      calls.push({ id, range });
    },
  };
};

for (const mode of ["viewing", "readOnly"] as const) {
  test(`${mode} allows only opt-in selection actions and retains the opening range`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const { views, calls, onEditorViewReady, onCustomContextAction } =
      createProbe();
    try {
      await act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              accessibleName="Document editor"
              ref={editor}
              document={createEmptyDocument({ initialText: "Hello" })}
              mode={mode === "viewing" ? "viewing" : "editing"}
              readOnly={mode === "readOnly"}
              onEditorViewReady={onEditorViewReady}
              showToolbar={false}
              customContextMenuItems={customContextMenuItems}
              onCustomContextAction={onCustomContextAction}
            />
          </IntlProvider>,
        );
      });
      await act(async () => {
        editor.current?.ensureEditorView({ focus: false });
      });
      const view = itemAt(views, -1);
      const select = async (to: number) => {
        await act(async () => {
          view.dispatch(
            view.state.tr.setSelection(
              TextSelection.create(view.state.doc, 1, to),
            ),
          );
        });
      };
      const open = async () => {
        // The menu is a lazy chunk. Resolve it before flushing the event.
        await import("./TextContextMenu");
        await act(async () => {
          view.dom.dispatchEvent(
            new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
          );
        });
      };
      await select(4);
      await open();
      const items = menuItems();
      expect(items.map((item) => item.textContent)).toEqual([
        "Inspect",
        expect.stringContaining("Copy"),
        expect.stringMatching(/Select All/i),
      ]);
      await select(1);
      await act(async () => {
        itemAt(items, 0).click();
      });
      expect(calls).toEqual([{ id: "inspect", range: { from: 1, to: 4 } }]);
      await open();
      expect(menuItems().map((item) => item.textContent)).toEqual([
        expect.stringContaining("Copy"),
        expect.stringMatching(/Select All/i),
      ]);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  });
}
