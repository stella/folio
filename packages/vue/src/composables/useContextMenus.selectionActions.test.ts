import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { schema } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import type { UseContextMenusReturn } from "./useContextMenus";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

const { createApp, ref, shallowRef } = await import("vue");
const { useContextMenus } = await import("./useContextMenus");

test("read-only host dispatch requires a current selection action in an open menu", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("Hello")]),
  ]);
  const view = new EditorView(document.body, {
    state: EditorState.create({
      doc,
      selection: TextSelection.create(doc, 1, 4),
    }),
  });
  const calls: unknown[] = [];
  const readOnly = ref(true);
  const items = ref([
    {
      id: "inspect",
      label: "Inspect",
      requiresSelection: true,
      allowInReadOnly: true,
    },
    { id: "replace", label: "Replace", requiresSelection: true },
    { id: "insert", label: "Insert", allowInReadOnly: true },
  ]);
  const requests: unknown[] = [];
  let story: "body" | "headerFooter" = "headerFooter";
  let replaceMenu = true;
  let menus: UseContextMenusReturn | undefined;
  const app = createApp({
    setup() {
      menus = useContextMenus({
        onClipboardReadFailed: () => {},
        readOnly,
        getActiveStory: () => story,
        onContextMenuRequest: (request) => {
          requests.push(request);
          return replaceMenu ? "handled" : "default";
        },
        editorView: shallowRef(view),
        selectedImage: shallowRef(null),
        showImageProperties: ref(false),
        showNumberingValue: ref(false),
        getCommands: () => ({}),
        clearOverlay: () => {},
        reportError: (error) => panic(error.message),
        setPmSelection: () => {},
        resolvePos: () => null,
        customContextMenuItems: () => items.value,
        onCustomContextAction: (id, range) => calls.push({ id, range }),
      });
      return () => null;
    },
  });
  app.mount(document.createElement("div"));
  try {
    const menu = menus ?? panic("Expected the editor context menu");
    const open = () => menu.handleContextMenu(new MouseEvent("contextmenu"));
    const ids = () => menu.customTextMenuItems.value.map((item) => item.id);
    open();
    expect(menu.contextMenu.value.isOpen).toBe(false);
    expect(requests).toEqual([
      {
        story: "headerFooter",
        x: 0,
        y: 0,
        position: null,
        selection: { from: 1, to: 4 },
        readOnly: true,
      },
    ]);
    replaceMenu = false;
    open();
    expect(ids()).toEqual(["inspect"]);
    for (const id of ["replace", "insert", "unknown"]) {
      menu.handleContextMenuAction("custom:" + id);
    }
    expect(calls).toEqual([]);

    view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, 1)));
    menu.handleContextMenuAction("custom:inspect");
    expect(calls).toEqual([{ id: "inspect", range: { from: 1, to: 4 } }]);

    menu.contextMenu.value.isOpen = false;
    menu.handleContextMenuAction("custom:inspect");
    open();
    expect(ids()).toEqual([]);
    menu.handleContextMenuAction("custom:inspect");
    readOnly.value = false;
    expect(ids()).toEqual(["insert"]);
    view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, 1, 4)));
    open();
    expect(ids()).toEqual(["inspect", "replace", "insert"]);
    story = "body";
    menu.handleContextMenuAction("custom:inspect");
    expect(calls).toHaveLength(1);
    story = "headerFooter";
    view.dispatch(view.state.tr.insertText("NEW", 1));
    menu.handleContextMenuAction("custom:inspect");
    expect(calls).toHaveLength(1);
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 4)),
    );
    open();
    readOnly.value = true;
    items.value = [];
    menu.handleContextMenuAction("custom:inspect");
    expect(calls).toHaveLength(1);
  } finally {
    app.unmount();
    view.destroy();
  }
});
