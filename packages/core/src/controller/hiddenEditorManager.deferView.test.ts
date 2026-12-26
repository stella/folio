import {
  afterAll,
  afterEach,
  beforeAll,
  describe,
  expect,
  spyOn,
  test,
} from "bun:test";
import { Plugin, PluginKey } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { createHeaderFooterProofDocument } from "../../../../test/deferViewProofTable";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import { DOCUMENT_SHAPES } from "../__tests__/documentShapes";
import * as canonicalSessionModule from "../canonical/canonicalSession";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import * as conversion from "../prosemirror/conversion/toProseDoc";
import type { ReadonlyDocument } from "../types/documentModel";
import { createEmptyDocument } from "../utils/createDocument";
import { NO_ANONYMIZATION_TERMS } from "./anonymizationHighlights";
import { createHeaderFooterEditorManager } from "./headerFooterEditorManager";
import {
  createHiddenEditorManager,
  type HiddenEditorManager,
} from "./hiddenEditorManager";

const buildDoc = async (): Promise<ReadonlyDocument> => {
  const shape = DOCUMENT_SHAPES.find(
    (candidate) => candidate.id === "comments",
  );
  if (!shape) throw new Error("Missing comments document shape.");
  const prepared = await prepareCanonicalDocxInput(
    (await shape.build()).slice().buffer,
  );
  return parseDocx(prepared.unwrap(), {
    preloadFonts: false,
    detectVariables: false,
  });
};

describe("HiddenEditorManager deferView and prepareSession reuse", () => {
  let releaseDom: ReturnType<typeof acquireHarnessDom>;
  const managers: HiddenEditorManager[] = [];

  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });

  afterEach(() => {
    for (const manager of managers.splice(0)) {
      manager.destroyView();
    }
  });

  afterAll(() => {
    releaseDom();
  });

  test("defers EditorView on syncExternalDocument and reuses prepared session state on ensureView", async () => {
    const doc = await buildDoc();
    const host = document.createElement("div");
    document.body.append(host);
    let readyCount = 0;

    const manager = createHiddenEditorManager({
      getHost: () => host,
      getDocument: () => doc,
      getStyles: () => doc.package.styles,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => [],
      getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
      getReadOnly: () => false,
      getDocumentIdentity: () => "doc-1",
      getDocumentContext: () => doc,
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      getEmbeddedFontFamilyMap: () => undefined,
      onSelectionChange: () => {},
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {
        readyCount += 1;
      },
      onEditorViewDestroy: () => {},
      onRemoteSelectionsChange: () => {},
      deferView: () => true,
    });
    managers.push(manager);

    const conversions = spyOn(conversion, "toProseDoc");
    try {
      manager.syncExternalDocument();
      expect(manager.getView()).toBeNull();
      expect(readyCount).toBe(0);
      expect(conversions).toHaveBeenCalledTimes(1);

      const prepared = manager.prepareSession();
      expect(prepared).not.toBeNull();
      if (prepared === null)
        throw new Error("Expected prepared session state.");
      expect(manager.prepareSession()).toBe(prepared);
      expect(manager.getView()).toBeNull();
      expect(manager.isViewRequested()).toBe(false);
      expect(manager.api.hasCanonicalPendingChanges()).toBe(false);
      expect(conversions).toHaveBeenCalledTimes(1);

      manager.ensureView();
      const view = manager.getView();
      expect(view).not.toBeNull();
      expect(readyCount).toBe(1);
      expect(view?.state).toBe(prepared);
      expect(conversions).toHaveBeenCalledTimes(1);
    } finally {
      conversions.mockRestore();
      host.remove();
    }
  });

  test("invalidates prepared state when document identity changes before ensureView", async () => {
    const doc = await buildDoc();
    const host = document.createElement("div");
    document.body.append(host);
    let docId = "doc-1";

    const manager = createHiddenEditorManager({
      getHost: () => host,
      getDocument: () => doc,
      getStyles: () => doc.package.styles,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => [],
      getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
      getReadOnly: () => false,
      getDocumentIdentity: () => docId,
      getDocumentContext: () => doc,
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      getEmbeddedFontFamilyMap: () => undefined,
      onSelectionChange: () => {},
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {},
      onEditorViewDestroy: () => {},
      onRemoteSelectionsChange: () => {},
      deferView: () => true,
    });
    managers.push(manager);

    const conversions = spyOn(conversion, "toProseDoc");
    try {
      const firstPrepared = manager.prepareSession();
      expect(firstPrepared).not.toBeNull();
      expect(conversions).toHaveBeenCalledTimes(1);

      docId = "doc-2";
      manager.syncExternalDocument();
      manager.ensureView();
      expect(manager.getView()).not.toBeNull();
      expect(manager.getView()?.state).not.toBe(firstPrepared);
      expect(conversions).toHaveBeenCalledTimes(2);
    } finally {
      conversions.mockRestore();
      host.remove();
    }
  });

  test.each(["deferred", "eager"] as const)(
    "a composition open when another document replaces its own ends unheard (%s)",
    async (mounting) => {
      const first = await buildDoc();
      const second = await buildDoc();
      const untouched = structuredClone(second.package.document.content);
      const container = document.createElement("div");
      const host = document.createElement("div");
      container.append(host);
      document.body.append(container);
      let doc = first;
      let docId = "doc-1";
      const heard: string[] = [];
      const manager = createHiddenEditorManager({
        getHost: () => host,
        getDocument: () => doc,
        getStyles: () => doc.package.styles,
        getExtensionManager: () => undefined,
        getExternalPlugins: () => [],
        getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
        getReadOnly: () => false,
        getDocumentIdentity: () => docId,
        getDocumentContext: () => doc,
        onTransaction: ({ docChanged }) => {
          if (docChanged) heard.push(`change of ${docId}`);
        },
        onCanonicalHistory: (effect) => heard.push(`${effect} in ${docId}`),
        onSessionRefusal: (message) => heard.push(message),
        onCanonicalCompositionLayout: () => {
          if (docId !== "doc-1") heard.push(`layout of ${docId}`);
        },
        getEmbeddedFontFamilyMap: () => undefined,
        onSelectionChange: () => {},
        onKeyDown: () => false,
        onReadOnlyEditAttempt: () => {},
        onEditorViewReady: () => {},
        onEditorViewDestroy: () => {},
        onRemoteSelectionsChange: () => {},
        deferView: () => mounting === "deferred",
        getInteractionContainer: () => container,
      });
      managers.push(manager);
      try {
        manager.ensureView();
        const view = manager.getView();
        if (!view) throw new Error("Expected the first document's view.");
        view.focus();
        view.dom.dispatchEvent(
          new CompositionEvent("compositionstart", { bubbles: true }),
        );
        view.dispatch(
          view.state.tr.insertText("\u3042", 1).setMeta("composition", 1),
        );
        expect(manager.isCanonicalComposing()).toBe(true);
        expect(heard).toEqual([]);

        doc = second;
        docId = "doc-2";
        manager.syncExternalDocument();
        // Past the time a composition waits for its final input.
        await new Promise((resolve) => setTimeout(resolve, 60));
        expect(heard).toEqual([]);
        expect(manager.isCanonicalComposing()).toBe(false);
        expect(
          manager.readCanonicalDocument()?.package.document.content,
        ).toEqual(untouched);
        manager.ensureView();
        expect(manager.getView()?.state.doc.textContent).not.toContain(
          "\u3042",
        );
      } finally {
        container.remove();
      }
    },
  );

  test("refused document reports once and attempts open once across ten syncs (deferred and eager)", async () => {
    const base = createEmptyDocument({ initialText: "Dup paraId" });
    const firstBlock = base.package.document.content[0];
    if (!firstBlock) throw new Error("Expected initial paragraph.");
    const refusedDoc: ReadonlyDocument = {
      ...base,
      package: {
        ...base.package,
        document: {
          ...base.package.document,
          content: [firstBlock, firstBlock],
        },
      },
    };
    for (const defer of [true, false]) {
      const host = document.createElement("div");
      document.body.append(host);
      const refusals: string[] = [];
      let doc: ReadonlyDocument | null = refusedDoc;
      let docId = "refused-1";

      const manager = createHiddenEditorManager({
        getHost: () => host,
        getDocument: () => doc,
        getStyles: () => doc?.package.styles ?? null,
        getExtensionManager: () => undefined,
        getExternalPlugins: () => [],
        getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
        getReadOnly: () => false,
        getDocumentIdentity: () => docId,
        getDocumentContext: () => doc,
        onTransaction: () => {},
        onCanonicalCompositionLayout: () => {},
        getEmbeddedFontFamilyMap: () => undefined,
        onSelectionChange: () => {},
        onKeyDown: () => false,
        onReadOnlyEditAttempt: () => {},
        onEditorViewReady: () => {},
        onEditorViewDestroy: () => {},
        onRemoteSelectionsChange: () => {},
        onSessionRefusal: (reason) => refusals.push(reason),
        deferView: () => defer,
      });
      managers.push(manager);

      const openSpy = spyOn(canonicalSessionModule, "createCanonicalSession");
      try {
        for (let i = 0; i < 10; i += 1) {
          manager.syncExternalDocument();
        }
        expect(refusals).toHaveLength(1);
        expect(openSpy).toHaveBeenCalledTimes(1);

        // Going to null clears the refusal; a new identity attempts open once more.
        doc = null;
        docId = "none";
        manager.syncExternalDocument();
        doc = refusedDoc;
        docId = "refused-2";
        manager.syncExternalDocument();
        expect(refusals).toHaveLength(2);
        expect(openSpy).toHaveBeenCalledTimes(2);
      } finally {
        openSpy.mockRestore();
        host.remove();
      }
    }
  });

  test("destroyView preserves session and requested after mount (main behavior), resets session before mount", async () => {
    const doc = await buildDoc();
    const host = document.createElement("div");
    document.body.append(host);
    try {
      // Pre-mount destroyView resets session to unopened.
      const preMount = createHiddenEditorManager({
        getHost: () => host,
        getDocument: () => doc,
        getStyles: () => doc.package.styles,
        getExtensionManager: () => undefined,
        getExternalPlugins: () => [],
        getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
        getReadOnly: () => false,
        getDocumentIdentity: () => "doc-pre",
        getDocumentContext: () => doc,
        onTransaction: () => {},
        onCanonicalCompositionLayout: () => {},
        getEmbeddedFontFamilyMap: () => undefined,
        onSelectionChange: () => {},
        onKeyDown: () => false,
        onReadOnlyEditAttempt: () => {},
        onEditorViewReady: () => {},
        onEditorViewDestroy: () => {},
        onRemoteSelectionsChange: () => {},
        deferView: () => true,
      });
      managers.push(preMount);
      preMount.syncExternalDocument();
      expect(preMount.readCanonicalDocument()).not.toBeNull();
      preMount.destroyView();
      expect(preMount.readCanonicalDocument()).toBeNull();
      expect(preMount.isViewRequested()).toBe(false);

      // Post-mount destroyView without deferView keeps main's behavior (session + requested stay).
      const postMount = createHiddenEditorManager({
        getHost: () => host,
        getDocument: () => doc,
        getStyles: () => doc.package.styles,
        getExtensionManager: () => undefined,
        getExternalPlugins: () => [],
        getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
        getReadOnly: () => false,
        getDocumentIdentity: () => "doc-post",
        getDocumentContext: () => doc,
        onTransaction: () => {},
        onCanonicalCompositionLayout: () => {},
        getEmbeddedFontFamilyMap: () => undefined,
        onSelectionChange: () => {},
        onKeyDown: () => false,
        onReadOnlyEditAttempt: () => {},
        onEditorViewReady: () => {},
        onEditorViewDestroy: () => {},
        onRemoteSelectionsChange: () => {},
        deferView: () => false,
      });
      managers.push(postMount);
      postMount.ensureView();
      expect(postMount.getView()).not.toBeNull();
      postMount.destroyView();
      expect(postMount.getView()).toBeNull();
      expect(postMount.isViewRequested()).toBe(true);
      expect(postMount.readCanonicalDocument()).not.toBeNull();

      // With deferView, destroyView resets requested so a second document starts unrequested.
      const deferredPostMount = createHiddenEditorManager({
        getHost: () => host,
        getDocument: () => doc,
        getStyles: () => doc.package.styles,
        getExtensionManager: () => undefined,
        getExternalPlugins: () => [],
        getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
        getReadOnly: () => false,
        getDocumentIdentity: () => "doc-deferred-post",
        getDocumentContext: () => doc,
        onTransaction: () => {},
        onCanonicalCompositionLayout: () => {},
        getEmbeddedFontFamilyMap: () => undefined,
        onSelectionChange: () => {},
        onKeyDown: () => false,
        onReadOnlyEditAttempt: () => {},
        onEditorViewReady: () => {},
        onEditorViewDestroy: () => {},
        onRemoteSelectionsChange: () => {},
        deferView: () => true,
      });
      managers.push(deferredPostMount);
      deferredPostMount.ensureView();
      expect(deferredPostMount.isViewRequested()).toBe(true);
      deferredPostMount.destroyView();
      expect(deferredPostMount.getView()).toBeNull();
      expect(deferredPostMount.isViewRequested()).toBe(false);
    } finally {
      host.remove();
    }
  });

  test("modeOverride survives re-preparing for new styles and plugins in the gap", async () => {
    const doc = await buildDoc();
    const host = document.createElement("div");
    document.body.append(host);
    let styles = doc.package.styles;
    let plugins: Plugin[] = [];
    const extraPlugin = new Plugin({
      key: new PluginKey("mode-override-test"),
    });

    const manager = createHiddenEditorManager({
      getHost: () => host,
      getDocument: () => doc,
      getStyles: () => styles,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => plugins,
      getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
      getReadOnly: () => false,
      getDocumentIdentity: () => "doc-mode-1",
      getDocumentContext: () => doc,
      getEditingMode: () => "editing",
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      getEmbeddedFontFamilyMap: () => undefined,
      onSelectionChange: () => {},
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {},
      onEditorViewDestroy: () => {},
      onRemoteSelectionsChange: () => {},
      deferView: () => true,
    });
    managers.push(manager);

    try {
      manager.syncExternalDocument();
      manager.api.setCanonicalMode({
        type: "suggesting",
        author: "HostOverride",
      });

      // Change styles and plugins in the gap -> triggers re-prepare.
      styles = { styles: [] };
      plugins = [extraPlugin];
      manager.syncExternalDocument();
      expect(manager.getView()).toBeNull();

      // Mount and verify an edit still records a suggestion by HostOverride.
      manager.ensureView();
      const view = manager.getView();
      expect(view).not.toBeNull();
      if (!view) throw new Error("Expected mounted view.");
      manager.api.setSelection(1);
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "Z",
          cancelable: true,
          bubbles: true,
        }),
      );
      const saved = manager.readCanonicalDocument();
      const hasInsertion = JSON.stringify(
        saved?.package.document.content,
      ).includes("HostOverride");
      expect(hasInsertion).toBe(true);
    } finally {
      host.remove();
    }
  });

  const openEditor = (
    initial: ReadonlyDocument,
    plugins: Plugin[] = [],
    { deferView = false, onEditorViewDestroy = () => {} } = {},
  ) => {
    const host = document.createElement("div");
    document.body.append(host);
    const shown = { document: initial, identity: "first" };
    const refusals: string[] = [];
    const manager = createHiddenEditorManager({
      getHost: () => host,
      getDocument: () => shown.document,
      getStyles: () => shown.document.package.styles,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => plugins,
      getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
      getReadOnly: () => false,
      getDocumentIdentity: () => shown.identity,
      getDocumentContext: () => shown.document,
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      getEmbeddedFontFamilyMap: () => undefined,
      onSelectionChange: () => {},
      onSessionRefusal: (message) => refusals.push(message),
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {},
      onEditorViewDestroy,
      onRemoteSelectionsChange: () => {},
      deferView: () => deferView,
    });
    managers.push(manager);
    manager.ensureView();
    return { host, manager, shown, refusals };
  };

  const compose = (view: EditorView, text: string): void => {
    view.dom.dispatchEvent(
      new CompositionEvent("compositionstart", { bubbles: true }),
    );
    view.dispatch(
      view.state.tr
        .insertText(text, view.state.selection.from)
        .setMeta("composition", 1),
    );
  };

  test("a host told that the replaced view is gone reads nothing of its document", async () => {
    const read: unknown[] = [];
    const { host, manager, shown } = openEditor(await buildDoc(), [], {
      deferView: true,
      onEditorViewDestroy: () => {
        read.push(
          manager.api.getCanonicalDocument(),
          manager.readCanonicalDocument(),
        );
      },
    });
    try {
      expect(manager.readCanonicalDocument()).not.toBeNull();
      shown.document = createEmptyDocument({ initialText: "Second" });
      shown.identity = "second";
      manager.syncExternalDocument();
      expect(read).toEqual([null, null]);
      expect(JSON.stringify(manager.readCanonicalDocument())).toContain(
        "Second",
      );
    } finally {
      host.remove();
    }
  });

  test("a host plugin that throws while the composition ends leaves the editor open to the next sync", async () => {
    let failing = false;
    const throwing = new Plugin({
      view: () => ({
        update: () => {
          if (!failing) return;
          failing = false;
          throw new TypeError("The plugin failed.");
        },
      }),
    });
    const { host, manager, shown } = openEditor(await buildDoc(), [throwing]);
    try {
      const view = manager.getView();
      if (!view) throw new Error("Expected the editor's view.");
      manager.api.setSelection(1);
      compose(view, "\u3042");
      shown.document = createEmptyDocument({ initialText: "Second" });
      shown.identity = "second";
      failing = true;
      expect(() => manager.syncExternalDocument()).toThrow(
        "The plugin failed.",
      );
      expect(manager.isCanonicalComposing()).toBe(false);
      manager.syncExternalDocument();
      expect(manager.getView()?.state.doc.textContent).toBe("Second");
    } finally {
      host.remove();
    }
  });

  test.each([
    { source: "plugin view", deferView: false },
    { source: "plugin view", deferView: true },
    { source: "host callback", deferView: false },
    { source: "host callback", deferView: true },
  ])(
    "a $source that throws while the view closes leaves the next document free to open (deferView: $deferView)",
    async ({ source, deferView }) => {
      const failure = new TypeError("The teardown failed.");
      let failing = true;
      const fail = (from: string): void => {
        if (!failing || source !== from) return;
        failing = false;
        throw failure;
      };
      let laterDestroyed = 0;
      const plugins = [
        new Plugin({ view: () => ({ destroy: () => (laterDestroyed += 1) }) }),
        new Plugin({ view: () => ({ destroy: () => fail("plugin view") }) }),
      ];
      const { host, manager, shown } = openEditor(await buildDoc(), plugins, {
        deferView,
        onEditorViewDestroy: () => fail("host callback"),
      });
      try {
        const first = manager.getView();
        if (!first) throw new Error("Expected the editor's view.");
        let thrown: unknown;
        try {
          manager.destroyView();
        } catch (error) {
          thrown = error;
        }
        expect(thrown).toBe(failure);

        shown.document = createEmptyDocument({ initialText: "Second" });
        shown.identity = "second";
        manager.syncExternalDocument();
        manager.ensureView();
        expect(manager.getView()?.state.doc.textContent).toBe("Second");
        expect(manager.getView()).not.toBe(first);
        expect(first.isDestroyed).toBe(true);
        expect(laterDestroyed).toBe(1);
        expect(host.childElementCount).toBe(1);
      } finally {
        host.remove();
      }
    },
  );

  test("a header composition open during the swap reaches no text of the new document", async () => {
    const first = await createHeaderFooterProofDocument("First header");
    const second = await createHeaderFooterProofDocument("Second header");
    expect(second.headerRId).toBe(first.headerRId);
    for (const event of ["compositionend", "input", "nothing"] as const) {
      const { host, manager, shown, refusals } = openEditor(first.document);
      const parts = document.createElement("div");
      document.body.append(parts);
      const headers = createHeaderFooterEditorManager({
        getHost: () => parts,
        getCanonicalApi: () => manager.api,
        readCanonicalDocument: () => manager.readCanonicalDocument(),
        getStyles: () => shown.document.package.styles,
        onSessionRefusal: (message) => refusals.push(message),
      });
      try {
        headers.sync();
        const view = headers.getView(first.headerRId);
        if (!view) throw new Error("Expected the header's view.");
        compose(view, "\u3042");
        expect(view.state.doc.textContent).toContain("\u3042");
        expect(manager.isCanonicalComposing()).toBe(true);

        shown.document = second.document;
        shown.identity = "second";
        manager.retireReplacedView();
        expect(manager.isCanonicalComposing()).toBe(false);
        manager.syncExternalDocument();
        headers.sync();
        const surviving = headers.getView(first.headerRId);
        if (event === "compositionend")
          surviving?.dom.dispatchEvent(
            new CompositionEvent("compositionend", {
              bubbles: true,
              data: "\u3042",
            }),
          );
        else if (event === "input" && surviving) {
          surviving.dispatch(
            surviving.state.tr
              .insertText("\u3044", surviving.state.selection.from)
              .setMeta("composition", 1),
          );
          surviving.dom.dispatchEvent(
            new CompositionEvent("compositionend", { bubbles: true }),
          );
        }
        await new Promise((resolve) => setTimeout(resolve, 200));
        const saved = JSON.stringify([
          ...(manager.readCanonicalDocument()?.package.headers?.values() ?? []),
        ]);
        expect(saved).toContain("Second header");
        expect(saved, event).not.toMatch(/[\u3042\u3044]/u);
        // The surviving view may show the replaced header until its next sync;
        // the session refuses what is typed there.
        surviving?.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            inputType: "insertText",
            data: "Z",
            cancelable: true,
            bubbles: true,
          }),
        );
        const edited = JSON.stringify([
          ...(manager.readCanonicalDocument()?.package.headers?.values() ?? []),
        ]);
        expect(edited, event).not.toContain("First");
        expect(edited, event).not.toMatch(/[\u3042\u3044]/u);
      } finally {
        headers.destroy();
        parts.remove();
        host.remove();
      }
    }
  });
});
