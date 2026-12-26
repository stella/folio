import { acquireHarnessDom } from "../../../../test/harnessDom";

// PM keymaps capture the host platform at import time. Keep the DOM fixture on
// that same platform when another test has already imported the editor schema.
const hostPlatform = typeof navigator === "undefined" ? "" : navigator.platform;
const releaseDom = acquireHarnessDom();
Object.defineProperty(navigator, "platform", {
  configurable: true,
  value: hostPlatform,
});

import { panic } from "better-result";
import { afterAll, expect, jest, test } from "bun:test";

const {
  createApp,
  defineComponent,
  effectScope,
  h,
  isProxy,
  nextTick,
  reactive,
  shallowRef,
} = await import("vue");

import {
  DOCUMENT_OP_TYPES,
  withCanonicalParagraphIds,
} from "@stll/folio-core/canonical/canonicalOperations";
import { DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS } from "@stll/folio-core/controller/documentChangeNotification";
import { cloneDocumentWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import { createDocx } from "@stll/folio-core/docx/rezip";
import type { Document } from "@stll/folio-core/types/document";
import { readModel } from "@stll/folio-core/types/documentModel";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

const { useDocxEditor } = await import("./useDocxEditor");
const { useViewportPages } = await import("./useViewportPages");

afterAll(releaseDom);

/** A deep copy of a whole document, as opposed to a copy of some content. */
const isDocument = (value: unknown): boolean =>
  typeof value === "object" &&
  value !== null &&
  "package" in value &&
  typeof value.package === "object" &&
  value.package !== null &&
  "document" in value.package;

/** Counts whole-document copies made from now until `stop` is called. */
const countDocumentCopies = () => {
  const original = globalThis.structuredClone;
  let copies = 0;
  globalThis.structuredClone = ((
    value: unknown,
    options?: StructuredSerializeOptions,
  ) => {
    if (isDocument(value)) copies += 1;
    return original(value, options);
  }) as typeof structuredClone;
  return {
    copies: () => copies,
    stop: () => {
      globalThis.structuredClone = original;
    },
  };
};

/** Between two keys of somebody who types without a pause. */
const KEY_INTERVAL_MS = 100;

const typeInto = (dom: HTMLElement, data: string) =>
  dom.dispatchEvent(
    new InputEvent("beforeinput", {
      bubbles: true,
      cancelable: true,
      inputType: "insertText",
      data,
    }),
  );

test.each(["note", "body"] as const)(
  "typing in a canonical %s copies the document only for the host, once per settled change",
  async (story) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    const notes = document.createElement("div");
    document.body.append(container, hidden, pages, notes);
    const changes: Document[] = [];
    const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
      editor: null,
    };
    const app = createApp(
      defineComponent({
        setup() {
          holder.editor = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            noteEditorContainer: shallowRef(notes),
            onChange: (document) => changes.push(document),
            onError: (error) => panic(error.message),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    const counter = { stop: () => {} };
    try {
      const adapter = holder.editor ?? panic("Expected mounted Vue editor");
      await adapter.loadBuffer(
        await createDocx(createEmptyDocument({ initialText: "Body" })),
      );
      const before =
        adapter.getDocument() ?? panic("Expected canonical document");
      const paragraph = before.package.document.content.at(0);
      if (paragraph?.type !== "paragraph" || !paragraph.paraId)
        panic("Expected addressed body paragraph");
      expect(
        adapter.editor.applyCanonicalOperations([
          {
            type: DOCUMENT_OP_TYPES.ADD_NOTE,
            at: { story: "main", blockId: paragraph.paraId, offset: 4 },
            note: {
              type: "footnote",
              id: 1,
              content: withCanonicalParagraphIds(
                [{ type: "paragraph", content: [] }],
                before,
              ),
            },
          },
        ]),
      ).toBe(true);
      const view =
        story === "note"
          ? (adapter.openNoteStory({ kind: "footnote", noteId: 1 }),
            adapter.getActiveNoteView())
          : adapter.editorView.value;
      if (!view) panic(`Expected the ${story} view`);
      await new Promise((resolve) => setTimeout(resolve, 600));
      const emitted: Document[] = [];
      const off = adapter.editor.on("docChange", (document) =>
        emitted.push(document),
      );
      changes.length = 0;

      const typing = countDocumentCopies();
      counter.stop = typing.stop;
      typeInto(view.dom, "N");
      typeInto(view.dom, "O");
      typeInto(view.dom, "P");
      // The keystrokes themselves copy nothing: the editor reads the
      // session's document where it stands, and the host hears of the edits
      // once they settle.
      expect(typing.copies()).toBe(0);
      expect(changes).toHaveLength(0);
      await new Promise((resolve) => setTimeout(resolve, 600));
      typing.stop();
      off();

      expect(view.state.doc.textContent).toContain("NOP");
      expect(changes).toHaveLength(1);
      expect(emitted).toHaveLength(1);
      // Both listeners get one copy, the same one, showing the edit.
      expect(typing.copies()).toBe(1);
      expect(emitted[0]).toBe(changes[0]);
      const notified = changes[0] ?? panic("Expected a notified document");
      expect(notified).toEqual(
        adapter.getDocument() ?? panic("Expected canonical document"),
      );

      // Without a pause it reaches the host once per longest wait.
      changes.length = 0;
      jest.useFakeTimers();
      const typeFor = (ms: number) => {
        for (let typed = 0; typed < ms; typed += KEY_INTERVAL_MS) {
          typeInto(view.dom, "Q");
          jest.advanceTimersByTime(KEY_INTERVAL_MS);
        }
      };
      typeFor(DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS - KEY_INTERVAL_MS);
      expect(changes).toHaveLength(0);
      typeFor(KEY_INTERVAL_MS);
      expect(changes).toHaveLength(1);
      typeFor(2 * DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
      expect(changes).toHaveLength(3);
      jest.useRealTimers();

      // And the host owns it: emptying it leaves the editor's document alone.
      notified.package.document.content.length = 0;
      expect(
        adapter.getDocument()?.package.document.content.length,
      ).toBeGreaterThan(0);
    } finally {
      jest.useRealTimers();
      counter.stop();
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
      notes.remove();
    }
  },
);

test("a reactive document a host loads is held raw, so the host's copies can clone it", () => {
  const container = document.createElement("div");
  document.body.append(container);
  const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
    editor: null,
  };
  const app = createApp(
    defineComponent({
      setup() {
        holder.editor = useDocxEditor({
          hiddenContainer: shallowRef(null),
          pagesContainer: shallowRef(null),
          onError: (error) => panic(error.message),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    const adapter = holder.editor ?? panic("Expected mounted Vue editor");
    const hosted = reactive(createEmptyDocument({ initialText: "Body" }));
    adapter.loadDocument(hosted);
    const model = adapter.modelDocument.value ?? panic("Expected a model");
    expect(isProxy(model)).toBe(false);
    expect(() =>
      cloneDocumentWithParagraphPropertySources(model),
    ).not.toThrow();
  } finally {
    app.unmount();
    container.remove();
  }
});

/** Mounts a Vue editor in the legacy session, loaded with `text`. */
const mountDefaultEditor = async (
  text: string,
  notifications: "callback" | "events-only" = "callback",
) => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const changes: Document[] = [];
  const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
    editor: null,
  };
  const app = createApp(
    defineComponent({
      setup() {
        holder.editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          ...(notifications === "callback"
            ? { onChange: (changed: Document) => changes.push(changed) }
            : {}),
          onError: (error) => panic(error.message),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  const adapter = holder.editor ?? panic("Expected mounted Vue editor");
  await adapter.loadBuffer(
    await createDocx(createEmptyDocument({ initialText: text })),
  );
  await new Promise((resolve) => setTimeout(resolve, 600));
  changes.length = 0;
  return {
    adapter,
    changes,
    unmount: () => {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    },
  };
};

test("a replacement reports its first measured page even with the same page count", async () => {
  const { adapter, unmount } = await mountDefaultEditor("First");
  const scope = effectScope();
  const events: { current: number; total: number }[] = [];
  try {
    const viewport =
      scope.run(() =>
        useViewportPages({
          scrollRootRef: shallowRef(document.createElement("div")),
          zoom: shallowRef(1),
          layout: adapter.layout,
          onPagesChange: (pages) => events.push(pages),
        }),
      ) ?? panic("Expected viewport");
    expect(events).toEqual([{ current: 1, total: 1 }]);
    const replacement = await createDocx(
      createEmptyDocument({ initialText: "Second" }),
    );
    const completed = new Promise<void>((resolve) => {
      const off = adapter.editor.on("layoutComplete", () => {
        off();
        resolve();
      });
    });
    await adapter.loadBuffer(replacement);
    await completed;
    await nextTick();
    viewport.handleViewportScroll();
    expect(events).toEqual([
      { current: 1, total: 1 },
      { current: 1, total: 1 },
    ]);
  } finally {
    scope.stop();
    unmount();
  }
});

test("the composable copies settled edits only when a consumer listens", async () => {
  const { adapter, unmount } = await mountDefaultEditor("Body", "events-only");
  const counter = countDocumentCopies();
  try {
    const view = adapter.editorView.value ?? panic("Expected the body view");
    typeInto(view.dom, "N");
    await new Promise((resolve) => setTimeout(resolve, 600));
    expect(counter.copies()).toBe(0);
    const received: Document[] = [];
    const stop = adapter.editor.on("docChange", (doc) => received.push(doc));
    typeInto(view.dom, "O");
    await new Promise((resolve) => setTimeout(resolve, 600));
    expect(counter.copies()).toBe(1);
    expect(received).toHaveLength(1);
    expect(received[0]).toEqual(
      readModel(adapter.modelDocument.value ?? panic("Expected a model")),
    );
    stop();
    typeInto(view.dom, "P");
    await new Promise((resolve) => setTimeout(resolve, 600));
    expect(counter.copies()).toBe(1);
    expect(view.state.doc.textContent).toContain("NOP");
  } finally {
    counter.stop();
    unmount();
  }
});

test("typing in the legacy session's body hands the host one copy per settled change, never the model", async () => {
  const mounted = await mountDefaultEditor("Body");
  const counter = { stop: () => {} };
  try {
    const { adapter, changes } = mounted;
    const view = adapter.editorView.value ?? panic("Expected the body view");
    const typing = countDocumentCopies();
    counter.stop = typing.stop;
    typeInto(view.dom, "N");
    typeInto(view.dom, "O");
    typeInto(view.dom, "P");
    expect(typing.copies()).toBe(0);
    await new Promise((resolve) => setTimeout(resolve, 600));
    typing.stop();

    expect(changes).toHaveLength(1);
    expect(typing.copies()).toBe(1);
    const notified = changes[0] ?? panic("Expected a notified document");
    const model = adapter.modelDocument.value ?? panic("Expected a model");
    expect(notified).toEqual(readModel(model));
    // The host owns its copy: emptying it leaves the model alone.
    notified.package.document.content.length = 0;
    expect(model.package.document.content.length).toBeGreaterThan(0);
  } finally {
    counter.stop();
    mounted.unmount();
  }
});

test("an edit still unreported when another document opens is not reported", async () => {
  const { adapter, changes, unmount } = await mountDefaultEditor("First");
  const second = await createDocx(
    createEmptyDocument({ initialText: "Second" }),
  );
  jest.useFakeTimers();
  try {
    const view = adapter.editorView.value ?? panic("Expected the body view");
    typeInto(view.dom, "N");
    jest.advanceTimersByTime(KEY_INTERVAL_MS);
    await adapter.loadBuffer(second);
    expect(adapter.editorView.value?.state.doc.textContent).toBe("Second");
    expect(changes).toHaveLength(0);
    jest.advanceTimersByTime(2 * DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
    expect(changes).toHaveLength(0);
  } finally {
    jest.useRealTimers();
    unmount();
  }
});

test("a model that cannot be read leaves the running load alone", async () => {
  const { adapter, unmount } = await mountDefaultEditor("First");
  try {
    const running = adapter.loadBuffer(
      await createDocx(createEmptyDocument({ initialText: "Second" })),
    );
    const malformed = createEmptyDocument();
    Reflect.deleteProperty(malformed, "package");
    expect(() => adapter.loadDocument(malformed)).toThrow();
    await running;
    expect(adapter.editorView.value?.state.doc.textContent).toBe("Second");
  } finally {
    unmount();
  }
});

test("an edit is reported after a composition that began before its report was due", async () => {
  const { adapter, changes, unmount } = await mountDefaultEditor("Body");
  jest.useFakeTimers();
  try {
    const view = adapter.editorView.value ?? panic("Expected the body view");
    typeInto(view.dom, "N");
    view.dom.dispatchEvent(
      new CompositionEvent("compositionstart", { bubbles: true }),
    );
    view.dispatch(view.state.tr.insertText("x", 1).setMeta("composition", 1));
    jest.advanceTimersByTime(2 * DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
    expect(changes).toHaveLength(0);
    view.dom.dispatchEvent(
      new CompositionEvent("compositionend", { bubbles: true }),
    );
    jest.advanceTimersByTime(2 * DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
    const reported = JSON.stringify(
      changes.at(-1)?.package.document.content ?? panic("Expected a report"),
    );
    expect(reported).toContain("N");
    expect(reported).toContain("x");
  } finally {
    jest.useRealTimers();
    unmount();
  }
});

test("the editor's readers read the document without a copy; the host's getDocument makes one", async () => {
  const mounted = await mountDefaultEditor("Body");
  const counter = { stop: () => {} };
  try {
    const { adapter } = mounted;
    const reading = countDocumentCopies();
    counter.stop = reading.stop;
    const read = adapter.readDocument() ?? panic("Expected a document");
    adapter.readDocument();
    adapter.readDocument();
    expect(reading.copies()).toBe(0);
    const copy = adapter.getDocument() ?? panic("Expected a document");
    reading.stop();
    expect(reading.copies()).toBe(1);
    expect(copy).toEqual(readModel(read));
  } finally {
    counter.stop();
    mounted.unmount();
  }
});

test("the controller's getDocument in the legacy session is read-only: a host writes its own copy, and the editor's model stays", async () => {
  const mounted = await mountDefaultEditor("Body");
  try {
    const { adapter } = mounted;
    const model = adapter.modelDocument.value ?? panic("Expected a model");
    const margin = () =>
      model.package.document.finalSectionProperties?.marginLeft;
    const before = margin();
    expect(before).toBeNumber();

    // The document shares the editor's model, so it is handed out read-only
    // (writing it is a type error): a host that writes copies it first.
    const handed =
      adapter.editor.getDocument() ??
      panic("Expected the controller's document");
    const owned = cloneDocumentWithParagraphPropertySources(handed);
    const sections =
      owned.package.document.finalSectionProperties ??
      panic("Expected section properties");
    sections.marginLeft = 4321;

    expect(margin()).toBe(before);
    expect(
      adapter.getDocument()?.package.document.finalSectionProperties
        ?.marginLeft,
    ).toBe(before);
  } finally {
    mounted.unmount();
  }
});
