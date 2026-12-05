/**
 * Controls act on their click, so a keyboard press (Enter, Space) or an
 * assistive technology click reaches the same action as a pointer, and a
 * pointer press acts once.
 */
import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import type { VNode } from "vue";

import { schema } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  keyboardPress,
  mouse,
  pointerPress,
  spacePress,
} from "../../test/controlPress";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { UseFindReplaceReturn } from "../composables/useFindReplace";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const {
  computed,
  createApp,
  effectScope,
  h,
  nextTick,
  ref,
  render,
  shallowRef,
  withDirectives,
} = await import("vue");
const { useFindReplace } = await import("../composables/useFindReplace");
const { default: ToolbarEditButton } = await import("./ToolbarEditButton.vue");
const { default: PrintButton } = await import("./PrintButton.vue");
const { default: TextContextMenu } = await import("./TextContextMenu.vue");
const { default: InsertSymbolDialog } =
  await import("./dialogs/InsertSymbolDialog.vue");
const { recentSymbols } = await import("./dialogs/recentSymbols");
const { default: InsertTableDialog } =
  await import("./dialogs/InsertTableDialog.vue");
const { default: FindReplaceDialog } =
  await import("./dialogs/FindReplaceDialog.vue");
const { default: ImagePropertiesDialog } =
  await import("./dialogs/ImagePropertiesDialog.vue");
const { default: HyperlinkDialog } =
  await import("./dialogs/HyperlinkDialog.vue");
const { default: SplitCellDialog } =
  await import("./dialogs/SplitCellDialog.vue");
const { default: SetNumberingValueDialog } =
  await import("./dialogs/SetNumberingValueDialog.vue");
const { default: PageSetupDialog } =
  await import("./dialogs/PageSetupDialog.vue");
const { default: TablePropertiesDialog } =
  await import("./dialogs/TablePropertiesDialog.vue");

const PRESSES = [
  ["pointer", pointerPress],
  ["Enter", keyboardPress],
  ["Space", spacePress],
] as const;

// Vue creates nodes in the document it captured when it loaded (the
// package's DOM preload installs one), so a `<Teleport to="body">` lands in
// that document's body. A node is adopted when inserted, so read its
// document before insertion.
const vueDocument = await new Promise<Document>((resolve) => {
  const probe = document.createElement("div");
  // Directives bind only inside a component's render.
  const created = (node: HTMLElement) => resolve(node.ownerDocument);
  render(h({ render: () => withDirectives(h("div"), [[{ created }]]) }), probe);
  render(null, probe);
});

const unmounts: (() => void)[] = [];
/** Where mounted controls live: the mount container, and teleport targets. */
const roots: ParentNode[] = [];
afterEach(() => {
  for (const unmount of unmounts.splice(0)) unmount();
  roots.length = 0;
});

const mount = async (content: () => VNode): Promise<void> => {
  const container = document.createElement("div");
  document.body.append(container);
  const app = createApp({ render: content });
  app.mount(container);
  await nextTick();
  roots.push(
    ...(vueDocument === document
      ? [document.body]
      : [container, vueDocument.body]),
  );
  // Vue drops an event at a listener attached in the same millisecond the
  // event's target first saw it; let the clock move past the mount.
  await new Promise((resolve) => setTimeout(resolve, 2));
  unmounts.push(() => {
    app.unmount();
    container.remove();
  });
};

const all = (selector: string): HTMLElement[] =>
  roots.flatMap((root) =>
    Array.from(root.querySelectorAll<HTMLElement>(selector)),
  );

const one = (selector: string): HTMLElement =>
  all(selector).at(0) ?? panic(`Expected ${selector}`);

const editorView = (
  doc: ReturnType<typeof schema.node>,
  cursor: number,
  onDispatch: () => void = () => {},
): EditorView => {
  const base = EditorState.create({ doc });
  const host = document.createElement("div");
  document.body.append(host);
  const view: EditorView = new EditorView(host, {
    state: base.apply(
      base.tr.setSelection(TextSelection.create(base.doc, cursor)),
    ),
    dispatchTransaction: (transaction) => {
      onDispatch();
      view.updateState(view.state.apply(transaction));
    },
  });
  unmounts.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
};

test("ToolbarEditButton: each press acts once and keeps the editor's focus", async () => {
  let activations = 0;
  await mount(() =>
    h(
      ToolbarEditButton,
      { gate: null, title: "Bold", onActivate: () => (activations += 1) },
      () => "B",
    ),
  );
  const button = one("button");
  const mousedown = mouse("mousedown");
  button.dispatchEvent(mousedown);
  expect(mousedown.defaultPrevented).toBe(true);
  expect(activations).toBe(0);
  button.dispatchEvent(mouse("click"));
  expect(activations).toBe(1);

  for (const [press, run] of PRESSES) {
    activations = 0;
    await run(button);
    expect({ press, activations }).toEqual({ press, activations: 1 });
  }

  // A double-click is two presses, as on a native button.
  activations = 0;
  for (const detail of [1, 2]) {
    button.dispatchEvent(mouse("mousedown", detail));
    button.dispatchEvent(mouse("click", detail));
  }
  expect(activations).toBe(2);
});

test("ToolbarEditButton: a gated press reports one attempt and does not act", async () => {
  let activations = 0;
  let attempts = 0;
  await mount(() =>
    h(
      ToolbarEditButton,
      {
        gate: {
          description: "Read-only",
          onEditAttempt: () => (attempts += 1),
        },
        title: "Bold",
        onActivate: () => (activations += 1),
      },
      () => "B",
    ),
  );
  const button = one("button");
  for (const [press, run] of PRESSES) {
    attempts = 0;
    await run(button);
    expect({ press, attempts, activations }).toEqual({
      press,
      attempts: 1,
      activations: 0,
    });
  }
  attempts = 0;
  for (const detail of [1, 2]) {
    button.dispatchEvent(mouse("mousedown", detail));
    button.dispatchEvent(mouse("click", detail));
  }
  expect({ attempts, activations }).toEqual({ attempts: 1, activations: 0 });
});

for (const [press, run] of PRESSES) {
  test(`PrintButton prints on a ${press} press`, async () => {
    // happy-dom has no print dialog.
    const original = window.print;
    let dialogs = 0;
    window.print = () => {
      dialogs += 1;
    };
    unmounts.push(() => {
      window.print = original;
    });
    let printed = 0;
    await mount(() => h(PrintButton, { onPrint: () => (printed += 1) }));
    await run(one(".print-btn"));
    expect({ printed, dialogs }).toEqual({ printed: 1, dialogs: 1 });
  });

  test(`TextContextMenu runs an item on a ${press} press`, async () => {
    const actions: string[] = [];
    let closed = 0;
    await mount(() =>
      h(TextContextMenu, {
        isOpen: true,
        position: { x: 0, y: 0 },
        hasSelection: true,
        isEditable: true,
        onAction: (action: string) => actions.push(action),
        onClose: () => (closed += 1),
      }),
    );
    const item =
      all(".ctx-menu__item").find(
        (candidate) =>
          !candidate.hasAttribute("disabled") &&
          candidate.querySelector(".ctx-menu__label")?.textContent?.trim(),
      ) ?? panic("Expected an enabled menu item");
    await run(item);
    expect({ actions: actions.length, closed }).toEqual({
      actions: 1,
      closed: 1,
    });
  });

  test(`InsertSymbolDialog switches category and inserts on a ${press} press`, async () => {
    const inserted: string[] = [];
    // Inserting records a recent symbol for the whole session; leave none.
    const recent = recentSymbols.value;
    unmounts.push(() => {
      recentSymbols.value = recent;
    });
    await mount(() =>
      h(InsertSymbolDialog, {
        isOpen: true,
        onInsert: (symbol: string) => inserted.push(symbol),
      }),
    );
    const tab = all(".symbol-tab").at(1) ?? panic("Expected a second tab");
    await run(tab);
    expect(tab.classList.contains("active")).toBe(true);

    const cell = one(".symbol-grid .symbol-cell");
    await run(cell);
    await run(one(".dialog__btn--primary"));
    expect(inserted).toEqual([cell.textContent?.trim() ?? ""]);
  });

  test(`InsertTableDialog picks a style, inserts and cancels on a ${press} press`, async () => {
    const inserted: (string | null)[] = [];
    let closed = 0;
    await mount(() =>
      h(InsertTableDialog, {
        isOpen: true,
        onInsert: ({ styleId }: { styleId: string | null }) =>
          inserted.push(styleId),
        onClose: () => (closed += 1),
      }),
    );
    const style = all(".tsg__item").at(1) ?? panic("Expected a second style");
    await run(style);
    expect(style.classList.contains("tsg__item--selected")).toBe(true);

    await run(one(".dialog__footer .dialog__btn--primary"));
    expect(inserted).toHaveLength(1);
    expect(inserted[0]).not.toBeNull();

    closed = 0;
    await run(one(".dialog__footer .dialog__btn:not(.dialog__btn--primary)"));
    expect(closed).toBe(1);
  });

  test(`FindReplaceDialog navigates, toggles and replaces on a ${press} press`, async () => {
    const calls: string[] = [];
    const scope = effectScope();
    unmounts.push(() => scope.stop());
    const real =
      scope.run(() =>
        useFindReplace({
          editorView: shallowRef(null),
          pagesRef: shallowRef(null),
          layout: shallowRef(null),
          getDocument: () => null,
          displayMode: ref("all-markup"),
          readOnly: ref(false),
          onResultChange: () => {},
        }),
      ) ?? panic("Expected the find composable");
    const search: UseFindReplaceReturn = {
      ...real,
      canReplaceCurrent: computed(() => true),
      findNext: () => {
        calls.push("findNext");
        return real.findNext();
      },
      findPrevious: () => {
        calls.push("findPrevious");
        return real.findPrevious();
      },
      replaceCurrent: () => {
        calls.push("replaceCurrent");
        return real.replaceCurrent();
      },
      replaceAll: () => {
        calls.push("replaceAll");
        return real.replaceAll();
      },
    };
    await mount(() => h(FindReplaceDialog, { isOpen: true, search }));
    const [previous, next] = all(".find-replace-dialog__row button");
    await run(previous ?? panic("Expected the previous-match button"));
    await run(next ?? panic("Expected the next-match button"));
    await run(one('[data-testid="find-replace-toggle"]'));
    await run(one('[data-testid="replace-current"]'));
    await run(one('[data-testid="replace-all"]'));
    expect(calls).toEqual([
      "findPrevious",
      "findNext",
      "replaceCurrent",
      "replaceAll",
    ]);
  });

  test(`ImagePropertiesDialog applies on a ${press} press`, async () => {
    let dispatches = 0;
    let closed = 0;
    const view = editorView(
      schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.node("image", { src: "image.png" }),
        ]),
      ]),
      1,
      () => (dispatches += 1),
    );
    await mount(() =>
      h(ImagePropertiesDialog, {
        isOpen: true,
        view,
        pmPos: 1,
        onClose: () => (closed += 1),
      }),
    );
    await run(one(".dialog__btn--primary"));
    expect({ dispatches, closed }).toEqual({ dispatches: 1, closed: 1 });
  });

  test(`HyperlinkDialog switches tabs, submits and removes on a ${press} press`, async () => {
    const link = schema.mark("hyperlink", { href: "https://example.com" });
    const view = editorView(
      schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("link", [link])]),
      ]),
      2,
    );
    const events: string[] = [];
    await mount(() =>
      h(HyperlinkDialog, {
        isOpen: true,
        view,
        bookmarks: [{ name: "intro" }],
        onSubmit: ({ url }: { url?: string }) =>
          events.push(`submit:${url ?? ""}`),
        onRemove: () => events.push("remove"),
      }),
    );
    const [web, bookmark] = all(".link-tab");
    await run(bookmark ?? panic("Expected the bookmark tab"));
    expect(all("select.field__input")).toHaveLength(1);
    await run(web ?? panic("Expected the web address tab"));
    expect(all("select.field__input")).toHaveLength(0);

    await run(one(".dialog__btn--primary"));
    await run(one(".dialog__btn--danger"));
    expect(events).toEqual(["submit:https://example.com", "remove"]);
  });
}

type DialogListeners = { submit: () => void; close: () => void };

// Dialogs that submit on Enter from anywhere inside them: how to mount one
// with its submit and close listeners, its Cancel button and a field.
const ENTER_SUBMIT_DIALOGS = [
  {
    name: "InsertTableDialog",
    render: (listeners: DialogListeners) =>
      h(InsertTableDialog, {
        isOpen: true,
        onInsert: listeners.submit,
        onClose: listeners.close,
      }),
    cancel: ".dialog__footer .dialog__btn:not(.dialog__btn--primary)",
    field: ".table-manual__input",
  },
  {
    name: "SplitCellDialog",
    render: (listeners: DialogListeners) =>
      h(SplitCellDialog, {
        isOpen: true,
        onSplit: listeners.submit,
        onClose: listeners.close,
      }),
    cancel: ".dialog__btn:not(.dialog__btn--primary)",
    field: "input.field__input",
  },
  {
    name: "SetNumberingValueDialog",
    render: (listeners: DialogListeners) =>
      h(SetNumberingValueDialog, {
        isOpen: true,
        onApply: listeners.submit,
        onClose: listeners.close,
      }),
    cancel: ".dialog__btn:not(.dialog__btn--primary)",
    field: "input.field__input",
  },
  {
    name: "PageSetupDialog",
    render: (listeners: DialogListeners) =>
      h(PageSetupDialog, {
        isOpen: true,
        onApply: listeners.submit,
        onClose: listeners.close,
      }),
    cancel: ".ps-btn:not(.ps-btn--primary)",
    field: "input.ps-input",
  },
  {
    name: "TablePropertiesDialog",
    render: (listeners: DialogListeners) =>
      h(TablePropertiesDialog, {
        isOpen: true,
        onApply: listeners.submit,
        onClose: listeners.close,
      }),
    cancel: ".tpd-btn:not(.tpd-btn--primary)",
    field: "select.tpd-select",
  },
] as const;

const mountEnterDialog = async ({
  render: renderDialog,
}: (typeof ENTER_SUBMIT_DIALOGS)[number]) => {
  const events = { submits: 0, closes: 0 };
  await mount(() =>
    renderDialog({
      submit: () => {
        events.submits += 1;
      },
      close: () => {
        events.closes += 1;
      },
    }),
  );
  return events;
};

for (const dialog of ENTER_SUBMIT_DIALOGS) {
  test(`${dialog.name}: Enter on Cancel closes without submitting`, async () => {
    const events = await mountEnterDialog(dialog);
    await keyboardPress(one(dialog.cancel));
    expect(events).toEqual({ submits: 0, closes: 1 });
  });

  test(`${dialog.name}: Enter in a field submits`, async () => {
    const events = await mountEnterDialog(dialog);
    const field = one(dialog.field);
    field.focus();
    const enter = new KeyboardEvent("keydown", {
      key: "Enter",
      bubbles: true,
      cancelable: true,
    });
    field.dispatchEvent(enter);
    await nextTick();
    expect({
      submits: events.submits,
      prevented: enter.defaultPrevented,
    }).toEqual({ submits: 1, prevented: true });
  });
}

test("InsertTableDialog: Enter on a style preset picks it without inserting", async () => {
  const events = await mountEnterDialog(ENTER_SUBMIT_DIALOGS[0]);
  const style = all(".tsg__item").at(1) ?? panic("Expected a second style");
  await keyboardPress(style);
  expect({
    selected: style.classList.contains("tsg__item--selected"),
    ...events,
  }).toEqual({ selected: true, submits: 0, closes: 0 });
});
