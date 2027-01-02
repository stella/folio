import { GlobalRegistrator } from "@happy-dom/global-registrator";

import { itemAt } from "../../../../test/itemAt";

GlobalRegistrator.register();

import { act, Activity, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, spyOn, test } from "bun:test";
import { readFileSync } from "node:fs";
import { TextSelection } from "prosemirror-state";
import { IntlProvider } from "use-intl";

import {
  createCanonicalHeaderFooterOperation,
  DOCUMENT_OP_TYPES,
  withCanonicalParagraphIds,
} from "@stll/folio-core/canonical/canonicalOperations";
import { CanonicalSaveDiagnosticError } from "@stll/folio-core/docx/canonicalSave";
import { openCanonicalDocx } from "@stll/folio-core/docx/canonicalSessionInput";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx, validateDocx } from "@stll/folio-core/docx/rezip";
import type { SaveDiagnostic } from "@stll/folio-core/docx/saveDiagnostics";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { AutoSaveManager } from "@stll/folio-core/managers/AutoSaveManager";
import { toProseDoc } from "@stll/folio-core/prosemirror/conversion/toProseDoc";
import { paragraphChangeTrackerKey } from "@stll/folio-core/prosemirror/paragraphChangeTrackerMeta";
import type { Comment } from "@stll/folio-core/types/content";
import type { Document } from "@stll/folio-core/types/document";
import type { FolioDocxSerializationPath } from "@stll/folio-core/types/docxSerialization";
import type { SelectiveSaveDecline } from "@stll/folio-core/types/selectiveSaveDecline";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { describePackageDifferences } from "../../../../scripts/lib/corpus-invariants/model-equality";
import { CANONICAL_SAVE_FALLBACK_DIAGNOSTIC } from "../../../../test/canonicalSaveDiagnostics";
import {
  CANONICAL_SAVE_SEEDS,
  canonicalSaveFeatureFlags,
  canonicalSaveFixture,
  canonicalSaveParagraphXml,
  canonicalSaveSequence,
} from "../../../../test/canonicalSaveSequence";
import {
  checkDecryptionChunkFailure,
  checkPasswordNoLeakage,
  checkPasswordPreservesEditingState,
  checkPasswordRetries,
  checkRepeatedWrongPasswordCap,
  checkRepeatingWrongPasswordStopsOnSourceChange,
  delayedPasswordFixture,
  openFixtureWithFixedClock,
} from "../../../../test/passwordRetries";
import { propertyTestTimeout } from "../../../../test/property-testing";
import { reviewDifferences } from "../../../../test/reviewDifferences";
import {
  SERIALIZATION_PATH_CASES,
  serializationPathSource,
} from "../../../../test/serializationPaths";
import { PLAIN_SELECT } from "../ui/plainSelect.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";
import * as editorDialogs from "./DocxEditorDialogs";
import type { FootnotePropertiesMount } from "./DocxEditorDialogs";
import * as headerFooterHook from "./hooks/useHeaderFooterEditor";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const PLAIN_COMPONENTS = { Select: PLAIN_SELECT };

const createHostMutationObserver = () => {
  let count = 0;
  return {
    onChange: (document: Document) => {
      count++;
      document.package.document.content = [];
    },
    get count() {
      return count;
    },
  };
};

const createSaveObserver = () => {
  const errors: Error[] = [];
  let saves = 0;
  return {
    errors,
    onError: (error: Error) => errors.push(error),
    onSave: () => {
      saves++;
    },
    get saves() {
      return saves;
    },
  };
};

test("password changes retry only the waiting source", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const observer = createSaveObserver();
  try {
    await checkPasswordRetries({
      errors: observer.errors,
      view: () =>
        editor.current?.getEditor()?.getView() ?? panic("Expected body editor"),
      render: async (buffer, password) => {
        await act(async () =>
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
                password={password}
                onError={observer.onError}
                showToolbar={false}
              />
            </IntlProvider>,
          ),
        );
      },
      flush: async (work) => {
        await act(work);
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      },
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

test("password input permits reading but no save, export or autosave", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const observer = createSaveObserver();
  const key = "protected-docx-test";
  const auto = new AutoSaveManager({ storageKey: key });
  try {
    const bytes = readFileSync(
      new URL(
        "../../../core/src/docx/encryption/fixtures/encrypted-agile-example.docx",
        import.meta.url,
      ),
    );
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            mode="editing"
            password="Password1234_"
            onSave={observer.onSave}
            onError={observer.onError}
            showToolbar={false}
          />
        </IntlProvider>,
      ),
    );
    await openFixtureWithFixedClock(async () =>
      act(async () => editor.current?.loadDocumentBuffer(bytes)),
    );
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    const api = editor.current?.getEditor() ?? panic("Expected editor");
    const view = api.getView() ?? panic("Expected view");
    expect(view.editable).toBe(false);
    expect(view.state.doc.textContent.length).toBeGreaterThan(0);
    expect(await editor.current?.save()).toBeNull();
    expect(await api.getDocx()).toBeNull();
    expect(observer.saves).toBe(0);
    const model = editor.current?.getDocument() ?? panic("Expected model");
    auto.onDocumentChanged(model);
    expect(auto.save()).toBe(false);
    expect(localStorage.getItem(key)).toBeNull();
    expect(observer.errors).toEqual([]);
    const plain = await createDocx(
      createEmptyDocument({ initialText: "Plain" }),
    );
    await act(async () => editor.current?.loadDocumentBuffer(plain));
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    expect(editor.current?.getEditor()?.getView()?.editable).toBe(true);
    expect(await editor.current?.save()).not.toBeNull();
    expect(observer.saves).toBe(1);
  } finally {
    auto.destroy();
    localStorage.removeItem(key);
    await act(async () => root.unmount());
    container.remove();
  }
}, 120000);

test("document history shortcuts leave canonical history to the editor", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const initialDocument = createEmptyDocument({ initialText: "Start" });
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
            document={initialDocument}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    for (const shortcut of [
      { key: "z", ctrlKey: true },
      { key: "y", ctrlKey: true },
      { key: "Z", metaKey: true, shiftKey: true },
    ]) {
      const event = new KeyboardEvent("keydown", {
        ...shortcut,
        cancelable: true,
      });
      await act(async () => {
        document.dispatchEvent(event);
      });
      expect(event.defaultPrevented).toBe(false);
    }
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

test("canonical edits save and reopen the canonical text and paragraph identity", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const errors: Error[] = [];
  const footnoteAction: { apply: FootnotePropertiesMount["onApply"] | null } = {
    apply: null,
  };
  const renderDialogs = editorDialogs.DocxEditorDialogs;
  const dialogs = spyOn(editorDialogs, "DocxEditorDialogs").mockImplementation(
    (props) => {
      footnoteAction.apply = props.footnoteProperties.onApply;
      return renderDialogs(props);
    },
  );
  const hostChanges = createHostMutationObserver();
  // oxlint-disable-next-line react-perf/jsx-no-new-function-as-prop -- This test renders the editor once.
  const onError = (error: Error) => errors.push(error);
  const bytes = await createDocx(createEmptyDocument({ initialText: "Start" }));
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
            documentBuffer={bytes}
            onChange={hostChanges.onChange}
            onError={onError}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    await act(async () => editor.current?.loadDocumentBuffer(bytes));
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    const view =
      editor.current?.getEditor()?.getView() ??
      panic("Expected body editor view");
    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 6)),
      );
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: " edited",
        }),
      );
    });
    const canonical =
      editor.current?.getDocument() ?? panic("Expected canonical document");
    expect(view.state.doc.textContent).toBe("Start edited");
    expect(editor.current?.hasPendingChanges()).toBe(true);
    await act(
      async () =>
        await new Promise((resolve) => window.setTimeout(resolve, 300)),
    );
    expect(hostChanges.count).toBeGreaterThan(0);
    await act(async () => {
      expect(await editor.current?.getEditor()?.getDocx()).toBeInstanceOf(
        ArrayBuffer,
      );
    });
    expect(editor.current?.hasPendingChanges()).toBe(true);
    let saved: ArrayBuffer | null | undefined;
    await act(async () => {
      saved = await editor.current?.save();
    });
    expect(errors).toEqual([]);
    if (!saved) panic("Expected saved canonical DOCX");
    const reopened = await parseDocx(saved, {
      preloadFonts: false,
      detectVariables: false,
    });
    expect(reviewDifferences(canonical, reopened)).toEqual({
      messages: [],
      omitted: 0,
    });
    expect(editor.current?.hasPendingChanges()).toBe(false);
    await act(async () => {
      if (!footnoteAction.apply)
        panic("Expected mounted footnote properties action");
      footnoteAction.apply({ numStart: 3 }, { numStart: 4 });
    });
    expect(errors).toEqual([]);
    expect(
      editor.current?.getDocument()?.package.document.finalSectionProperties,
    ).toMatchObject({
      footnotePr: { numStart: 3 },
      endnotePr: { numStart: 4 },
    });
    expect(editor.current?.hasPendingChanges()).toBe(true);
    const toolbarButton = document.createElement("button");
    container.append(toolbarButton);
    await act(async () => {
      view.focus();
      toolbarButton.focus();
    });
    expect(document.activeElement).toBe(toolbarButton);
    expect(view.hasFocus()).toBe(false);
    await act(async () => {
      expect(editor.current?.undo()).toBe(true);
    });
    expect(editor.current?.getDocument()).toEqual(canonical);
    await act(async () => {
      expect(editor.current?.redo()).toBe(true);
    });
    const sectionPropertiesCanonical =
      editor.current?.getDocument() ??
      panic("Expected canonical section properties");
    expect(
      sectionPropertiesCanonical.package.document.finalSectionProperties,
    ).toMatchObject({
      footnotePr: { numStart: 3 },
      endnotePr: { numStart: 4 },
    });
    let sectionPropertiesSaved: ArrayBuffer | null | undefined;
    await act(async () => {
      sectionPropertiesSaved = await editor.current?.save();
    });
    if (!sectionPropertiesSaved)
      panic("Expected saved canonical section properties");
    const reopenedSectionProperties = await parseDocx(sectionPropertiesSaved, {
      preloadFonts: false,
      detectVariables: false,
    });
    expect(
      reviewDifferences(sectionPropertiesCanonical, reopenedSectionProperties),
    ).toEqual({
      messages: [],
      omitted: 0,
    });
  } finally {
    await act(async () => root.unmount());
    dialogs.mockRestore();
    container.remove();
  }
});

/** A replacement comment paragraph keeps the paragraph id of the one it replaces. */
const paraIdOf = (block: Comment["content"][number] | undefined) =>
  block?.type === "paragraph" && block.paraId !== undefined
    ? { paraId: block.paraId }
    : {};

const collectCommentChanges =
  (changes: Comment[][], onChange: (next: Comment[]) => void) =>
  (next: Comment[]) => {
    changes.push(structuredClone(next));
    onChange(next);
  };
const collectCommentErrors = (errors: Error[]) => (error: Error) =>
  errors.push(error);

test.each(["immediate", "deferred"] as const)(
  "canonical comments preserve %s host feedback through undo and save",
  async (feedback) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const errors: Error[] = [];
    const changes: Comment[][] = [];
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Comment anchor" }),
    );
    const initialComments: Comment[] = [];
    const messages = getFolioMessages("en");
    const onError = collectCommentErrors(errors);
    let controlledComments = initialComments;
    const onCommentsChange = collectCommentChanges(changes, (next) => {
      if (feedback === "immediate") {
        controlledComments = structuredClone(next);
        root.render(renderEditor());
      }
    });
    const renderEditor = () => (
      <IntlProvider locale="en" timeZone="UTC" messages={messages}>
        <DocxEditor
          accessibleName="Document editor"
          ref={editor}
          documentBuffer={bytes}
          comments={controlledComments}
          onCommentsChange={onCommentsChange}
          onError={onError}
          showToolbar={false}
        />
      </IntlProvider>
    );
    try {
      await act(async () => root.render(renderEditor()));
      await act(async () => editor.current?.loadDocumentBuffer(bytes));
      await act(async () => editor.current?.ensureEditorView({ focus: false }));

      const mirrored: number[] = [];
      const mirror =
        editor.current?.observeCanonicalSaves({
          onCommit: ({ version }) => {
            mirrored.push(version);
          },
          onError: (reason) => {
            panic("Unexpected mirror failure", reason);
          },
        }) ?? panic("Expected canonical save mirror");

      const created = await act(
        async () =>
          editor.current?.getEditor()?.applyCanonicalComment({
            type: "create",
            text: "Review this",
            author: "Reviewer",
            anchor: { kind: "selection", from: 1, to: 8, story: "main" },
          }) ?? null,
      );
      expect(created?.status).toBe("applied");
      if (created?.status !== "applied" || created.commentId === undefined) {
        panic("Expected canonical comment creation");
      }
      // Host notifications follow the coalesced document-change notification.
      await act(
        async () =>
          await new Promise((resolve) => window.setTimeout(resolve, 300)),
      );
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        created.comments,
      );
      expect(changes.at(-1)).toEqual(created.comments);
      const committed = itemAt(mirrored, -1);
      expect(mirror.acknowledge(mirror.snapshot.version)).toBe(false);
      expect(editor.current?.hasPendingChanges()).toBe(true);
      expect(mirror.acknowledge(committed)).toBe(true);
      expect(editor.current?.hasPendingChanges()).toBe(false);
      mirror.dispose();
      // New array identity without a host value change must not undo creation.
      controlledComments = [...controlledComments];
      await act(async () => root.render(renderEditor()));
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        created.comments,
      );
      controlledComments = created.comments;
      await act(async () => root.render(renderEditor()));
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        controlledComments,
      );

      const revisedContent: Comment["content"] = [
        {
          type: "paragraph",
          ...paraIdOf(created.comments[0]?.content[0]),
          formatting: {},
          content: [
            {
              type: "run",
              formatting: {},
              content: [{ type: "text", text: "Updated" }],
            },
          ],
        },
      ];
      controlledComments = controlledComments.map((comment) =>
        comment.id === created.commentId
          ? { ...comment, done: true, content: revisedContent }
          : comment,
      );
      await act(async () => root.render(renderEditor()));
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        controlledComments,
      );

      await act(async () => {
        expect(editor.current?.undo()).toBe(true);
      });
      const undoneComments =
        editor.current?.getDocument()?.package.document.comments ?? [];
      expect(undoneComments.at(0)?.done).toBeFalsy();
      expect(undoneComments.at(0)?.content).toEqual(
        created.comments.at(0)?.content,
      );
      expect(changes.at(-1)).toEqual(undoneComments);
      // A stale controlled value must not replay the edit after journal undo.
      controlledComments = [...controlledComments];
      await act(async () => root.render(renderEditor()));
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        undoneComments,
      );
      await act(async () => {
        expect(editor.current?.redo()).toBe(true);
        expect(
          editor.current?.getDocument()?.package.document.comments?.at(0)?.done,
        ).toBe(true);
      });
      await act(async () => {
        expect(editor.current?.undo()).toBe(true);
      });
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        undoneComments,
      );
      await act(async () => {
        expect(editor.current?.undo()).toBe(true);
      });
      expect(
        editor.current?.getDocument()?.package.document.comments ?? [],
      ).toEqual([]);
      await act(async () => {
        expect(editor.current?.redo()).toBe(true);
      });
      expect(editor.current?.getDocument()?.package.document.comments).toEqual(
        undoneComments,
      );

      const expected =
        editor.current?.getDocument() ??
        panic("Expected canonical comments model");
      for (const selective of [false, true]) {
        await act(async () => {
          const saved = await editor.current?.save({ selective });
          if (!saved) panic("Expected saved canonical comments");
          expect((await validateDocx(saved)).valid).toBe(true);
          const reopened = await parseDocx(saved, {
            preloadFonts: false,
            detectVariables: false,
          });
          expect(reopened.package.document.comments).toEqual(undoneComments);
          expect(describePackageDifferences(expected, reopened)).toEqual({
            messages: [],
            omitted: 0,
          });
        });
        if (!selective) expect(errors).toEqual([]);
      }
      expect(errors).toEqual([]);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
);

test.each(["resolution", "content"] as const)(
  "a controlled comment %s change during composition applies once composition settles",
  async (change) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const errors: Error[] = [];
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Comment anchor" }),
    );
    const messages = getFolioMessages("en");
    const initialComments: Comment[] = [];
    let controlledComments = initialComments;
    const renderEditor = () => (
      <IntlProvider locale="en" timeZone="UTC" messages={messages}>
        <DocxEditor
          accessibleName="Document editor"
          ref={editor}
          documentBuffer={bytes}
          comments={controlledComments}
          onError={collectCommentErrors(errors)}
          showToolbar={false}
        />
      </IntlProvider>
    );
    try {
      await act(async () => root.render(renderEditor()));
      await act(async () => editor.current?.loadDocumentBuffer(bytes));
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      const api =
        editor.current?.getEditor() ?? panic("Expected canonical editor");
      const created = await act(async () =>
        api.applyCanonicalComment({
          type: "create",
          text: "Review this",
          author: "Reviewer",
          anchor: { kind: "selection", from: 1, to: 8, story: "main" },
        }),
      );
      if (created?.status !== "applied" || created.commentId === undefined)
        panic("Expected canonical comment creation");
      const commentId = created.commentId;
      controlledComments = created.comments;
      await act(async () => root.render(renderEditor()));

      const view = api.getView() ?? panic("Expected mounted canonical view");
      await act(async () => {
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, 9, 9),
          ),
        );
        view.dom.dispatchEvent(
          new CompositionEvent("compositionstart", { bubbles: true }),
        );
        view.dispatch(
          view.state.tr.insertText("x", 9, 9).setMeta("composition", 1),
        );
      });
      const requested = structuredClone(controlledComments);
      const changed =
        requested.find(({ id }) => id === commentId) ??
        panic("Expected comment");
      if (change === "resolution") changed.done = true;
      else
        changed.content = [
          {
            type: "paragraph",
            ...paraIdOf(changed.content[0]),
            formatting: {},
            content: [
              {
                type: "run",
                formatting: {},
                content: [{ type: "text", text: "Later" }],
              },
            ],
          },
        ];
      controlledComments = requested;
      await act(async () => root.render(renderEditor()));
      // The update waits for the composition; the host does not render again.
      const pending = api.getCanonicalComments() ?? [];
      expect(pending.find(({ id }) => id === commentId)?.done).toBeFalsy();
      await act(async () => {
        view.dom.dispatchEvent(
          new CompositionEvent("compositionend", { bubbles: true }),
        );
        await new Promise<void>((resolve) => setTimeout(resolve, 80));
      });
      const settled =
        editor.current?.getDocument()?.package.document.comments ?? [];
      const target = settled.find(({ id }) => id === commentId);
      const expected = requested.find(({ id }) => id === commentId);
      if (change === "resolution") expect(target?.done).toBe(true);
      else expect(target?.content).toEqual(expected?.content);
      // A deferral the adapter retries is not reported as a refusal.
      expect(errors).toEqual([]);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
);

test("canonical header edits and new footer and note stories survive adapter save and reopen", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const errors: Error[] = [];
  const bindings: {
    current: ReturnType<typeof headerFooterHook.useHeaderFooterEditor> | null;
  } = {
    current: null,
  };
  const bindHeaderFooter = headerFooterHook.useHeaderFooterEditor;
  const hook = spyOn(
    headerFooterHook,
    "useHeaderFooterEditor",
  ).mockImplementation((options) => {
    const value = bindHeaderFooter(options);
    bindings.current = value;
    return value;
  });
  // oxlint-disable-next-line react-perf/jsx-no-new-function-as-prop -- This test renders the editor once.
  const onError = (error: Error) => errors.push(error);
  const seed = createEmptyDocument({ initialText: "Body" });
  const body = seed.package.document.content.at(0);
  if (!body || body.type !== "paragraph") panic("Expected seed paragraph");
  body.content.push({ type: "run", content: [{ type: "footnoteRef", id: 1 }] });
  seed.package.footnotes = [
    {
      type: "footnote",
      id: 1,
      content: [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "Existing note" }] },
          ],
        },
      ],
    },
  ];
  seed.package.headers = new Map([
    [
      "rIdCanonicalHeader",
      {
        type: "header",
        hdrFtrType: "default",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "run", content: [{ type: "text", text: "Header" }] },
            ],
          },
        ],
      },
    ],
  ]);
  seed.package.document.finalSectionProperties = {
    ...seed.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: "rIdCanonicalHeader" }],
  };
  const bytes = await createDocx(seed);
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
            documentBuffer={bytes}
            onError={onError}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    await act(async () => editor.current?.loadDocumentBuffer(bytes));
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    await act(async () =>
      bindings.current?.handleHeaderFooterDoubleClick("header"),
    );
    expect(
      editor.current?.getEditorRef()?.getHfView("rIdCanonicalHeader"),
    ).not.toBeNull();
    const headerView =
      container.querySelector(".paged-editor__hidden-hf-pm .ProseMirror") ??
      panic("Expected mounted header editor");
    await act(async () => {
      headerView.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "Edited ",
          bubbles: true,
          cancelable: true,
        }),
      );
    });
    const api = editor.current?.getEditor() ?? panic("Expected editor API");
    const canonical =
      api.getCanonicalDocument() ?? panic("Expected canonical document");
    const mainParagraph = canonical.package.document.content.at(0);
    if (
      !mainParagraph ||
      mainParagraph.type !== "paragraph" ||
      !mainParagraph.paraId
    )
      panic("Expected identified body paragraph");
    const bodyParagraphId = mainParagraph.paraId;
    const newNote = withCanonicalParagraphIds(
      [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "New note" }] },
          ],
        },
      ],
      canonical,
    );
    const footer = createCanonicalHeaderFooterOperation({
      document: canonical,
      position: "footer",
      referenceType: "first",
    });
    await act(async () => {
      expect(
        api.applyCanonicalOperations([
          {
            ...footer,
            content: withCanonicalParagraphIds(
              [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "First footer" }],
                    },
                  ],
                },
              ],
              canonical,
            ),
          },
          {
            type: DOCUMENT_OP_TYPES.ADD_NOTE,
            at: { story: "main", blockId: bodyParagraphId, offset: 1 },
            note: { type: "footnote", id: 2, content: newNote },
          },
        ]),
      ).toBe(true);
    });
    expect(editor.current?.hasPendingChanges()).toBe(true);
    const snapshot =
      editor.current?.getDocument() ?? panic("Expected snapshot");
    const header = snapshot.package.headers
      ?.get("rIdCanonicalHeader")
      ?.content.at(0);
    expect(header?.type === "paragraph" ? header.content : null).toMatchObject([
      { type: "run", content: [{ type: "text", text: "Edited Header" }] },
    ]);
    expect(snapshot.package.document.finalSectionProperties?.titlePg).toBe(
      true,
    );
    let saved: ArrayBuffer | null | undefined;
    await act(async () => {
      saved = await editor.current?.save();
    });
    if (!saved) panic("Expected saved stories");
    const reopened = await parseDocx(saved, {
      preloadFonts: false,
      detectVariables: false,
    });
    expect(reviewDifferences(snapshot, reopened)).toEqual({
      messages: [],
      omitted: 0,
    });
    for (const collection of ["headers", "footers"] as const) {
      expect([...(reopened.package[collection]?.keys() ?? [])].sort()).toEqual(
        [...(snapshot.package[collection]?.keys() ?? [])].sort(),
      );
      for (const [rId, story] of snapshot.package[collection] ?? []) {
        const savedStory =
          reopened.package[collection]?.get(rId) ??
          panic("Expected reopened story");
        expect(savedStory.type).toBe(story.type);
        expect(savedStory.hdrFtrType).toBe(story.hdrFtrType);
        expect(
          reviewDifferences(
            { package: { document: { content: story.content } } },
            { package: { document: { content: savedStory.content } } },
          ),
        ).toEqual({ messages: [], omitted: 0 });
      }
    }
    for (const collection of ["footnotes", "endnotes"] as const) {
      expect(reopened.package[collection]?.map(({ id }) => id) ?? []).toEqual(
        snapshot.package[collection]?.map(({ id }) => id) ?? [],
      );
      for (const story of snapshot.package[collection] ?? []) {
        const savedStory =
          reopened.package[collection]?.find(({ id }) => id === story.id) ??
          panic("Expected reopened note");
        expect(
          reviewDifferences(
            { package: { document: { content: story.content } } },
            { package: { document: { content: savedStory.content } } },
          ),
        ).toEqual({ messages: [], omitted: 0 });
      }
    }
    expect(reopened.package.document.finalSectionProperties).toEqual(
      snapshot.package.document.finalSectionProperties,
    );
    expect(reopened.package.footnotes?.map(({ id }) => id)).toEqual([1, 2]);
    expect(reopened.package.footers?.size).toBe(1);
    expect(errors).toHaveLength(1);
    for (const error of errors) {
      expect(error).toBeInstanceOf(CanonicalSaveDiagnosticError);
      if (!(error instanceof CanonicalSaveDiagnosticError))
        panic("Expected typed save diagnostic");
      expect(error.diagnostic).toEqual(CANONICAL_SAVE_FALLBACK_DIAGNOSTIC);
    }
    expect(editor.current?.hasPendingChanges()).toBe(false);
  } finally {
    await act(async () => root.unmount());
    hook.mockRestore();
    container.remove();
  }
});

test("canonical toolbar capture shortcuts publish formatting and break intents with exact undo", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const errors: Error[] = [];
  // oxlint-disable-next-line react-perf/jsx-no-new-function-as-prop -- This test renders the editor once.
  const onError = (error: Error) => errors.push(error);
  const initialDocument = createEmptyDocument({ initialText: "ab" });
  const paragraph = initialDocument.package.document.content.at(0);
  if (paragraph?.type !== "paragraph")
    panic("Expected keyboard fixture paragraph");
  paragraph.paraId = "12345678";
  let executed = 0;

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
            document={initialDocument}
            onError={onError}
            showToolbar
          />
        </IntlProvider>,
      );
    });
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    const api =
      editor.current?.getEditor() ?? panic("Expected mounted editor API");
    const view = api.getView() ?? panic("Expected mounted body view");
    const expectProjection = () => {
      const projection = api.getCanonicalStoryProjection("main");
      if (!projection) panic("Expected canonical body projection");
      expect(view.state.doc.eq(projection)).toBe(true);
      expect(errors).toEqual([]);
    };
    const select = async (to: number) => {
      await act(async () => {
        api.setSelection(to === 3 ? 1 : 2, to);
        api.focus();
      });
      expect(view.hasFocus()).toBe(true);
    };
    const press = async (options: KeyboardEventInit) => {
      const event = new KeyboardEvent("keydown", {
        ...options,
        bubbles: true,
        cancelable: true,
      });
      await act(async () => {
        view.dom.dispatchEvent(event);
      });
      expect(event.defaultPrevented).toBe(true);
      executed++;
    };
    const undo = async (before: {
      document: ReturnType<typeof api.getCanonicalDocument>;
      selection: ReturnType<typeof view.state.selection.toJSON>;
    }) => {
      await act(async () => {
        expect(api.undo()).toBe(true);
      });
      expect(api.getCanonicalDocument()).toEqual(before.document);
      expect(view.state.selection.toJSON()).toEqual(before.selection);
      expectProjection();
    };

    for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
      for (const { key, property } of [
        { key: "b", property: "bold" },
        { key: "i", property: "italic" },
        { key: "u", property: "underline" },
      ] as const) {
        await select(3);
        const before = {
          document: api.getCanonicalDocument(),
          selection: view.state.selection.toJSON(),
        };
        await press({ key, ...modifier });
        expectProjection();
        const formatted = api
          .getCanonicalDocument()
          ?.package.document.content.at(0);
        expect(
          formatted?.type === "paragraph" &&
            formatted.content.some(
              (run) =>
                run.type === "run" &&
                (property === "underline"
                  ? run.formatting?.underline?.style === "single"
                  : run.formatting?.[property] === true),
            ),
        ).toBe(true);
        await undo(before);
      }
    }

    for (const shortcut of [
      { key: "Enter", shiftKey: true, breakType: "textWrapping" },
      { key: "Enter", ctrlKey: true, breakType: "page" },
      { key: "Enter", metaKey: true, breakType: "page" },
    ] as const) {
      await select(2);
      const before = {
        document: api.getCanonicalDocument(),
        selection: view.state.selection.toJSON(),
      };
      await press(shortcut);
      expectProjection();
      const content = api.getCanonicalDocument()?.package.document.content;
      expect(content).toHaveLength(1);
      const first = content?.at(0);
      const breaks =
        first?.type === "paragraph"
          ? first.content.flatMap((run) =>
              run.type === "run"
                ? run.content.filter((leaf) => leaf.type === "break")
                : [],
            )
          : [];
      expect(breaks).toEqual([
        { type: "break", breakType: shortcut.breakType },
      ]);
      await undo(before);
    }
    expect(executed).toBe(9);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

const createModeControlObserver = () => {
  const modes: string[] = [];
  const errors: Error[] = [];
  return {
    modes,
    errors,
    onModeChange: (mode: string) => {
      modes.push(mode);
    },
    onError: (error: Error) => {
      errors.push(error);
    },
  };
};

test.each(["uncontrolled", "controlled"] as const)(
  "canonical track-changes control follows effective %s mode and saves authored revisions",
  async (control) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const { modes, errors, onModeChange, onError } =
      createModeControlObserver();
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Start" }),
    );
    const render = (mode: "editing" | "suggesting", readOnly = false) => (
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <DocxEditor
          accessibleName="Document editor"
          ref={editor}
          documentBuffer={bytes}
          mode={control === "controlled" ? mode : undefined}
          author="Control author"
          readOnly={readOnly}
          onModeChange={onModeChange}
          onError={onError}
          components={PLAIN_COMPONENTS}
          showReviewControls
        />
      </IntlProvider>
    );
    try {
      await act(async () => root.render(render("editing")));
      await act(async () => editor.current?.loadDocumentBuffer(bytes));
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      const view =
        editor.current?.getEditor()?.getView() ??
        panic("Expected canonical view");
      if (control === "uncontrolled") {
        expect(
          editor.current?.getEditor()?.setCanonicalMode({
            type: "suggesting",
            author: "Explicit author",
          }),
        ).toBe(true);
        // A later effective mode change replaces the stable host props.
        await act(async () => root.render(render("editing")));
        await act(async () => {
          view.dispatch(
            view.state.tr.setSelection(TextSelection.create(view.state.doc, 6)),
          );
          view.dom.dispatchEvent(
            new InputEvent("beforeinput", {
              bubbles: true,
              cancelable: true,
              inputType: "insertText",
              data: "override",
            }),
          );
        });
        expect(
          view.state.doc
            .nodeAt(6)
            ?.marks.some((mark) => mark.attrs["author"] === "Explicit author"),
        ).toBe(true);
        await act(async () => {
          editor.current?.getEditor()?.undo();
        });
        expect(view.state.doc.textContent).toBe("Start");
      }
      const shownMode = () =>
        container
          .querySelector(".folio-tracking-mode")
          ?.getAttribute("aria-label");
      expect(shownMode()).toBe("Editing mode: Editing");
      await act(async () =>
        (
          container.querySelector<HTMLButtonElement>(
            '[data-option="suggesting"]',
          ) ?? panic("Expected the Suggesting option")
        ).click(),
      );
      expect(modes).toEqual(["suggesting"]);
      if (control === "controlled") {
        // An unacknowledged host request must not change the authoritative mode.
        expect(shownMode()).toBe("Editing mode: Editing");
        await act(async () => {
          view.dispatch(
            view.state.tr.setSelection(TextSelection.create(view.state.doc, 6)),
          );
          view.dom.dispatchEvent(
            new InputEvent("beforeinput", {
              bubbles: true,
              cancelable: true,
              inputType: "insertText",
              data: "!",
            }),
          );
        });
        expect(
          view.state.doc
            .nodeAt(6)
            ?.marks.some((mark) => mark.type.name === "insertion"),
        ).toBe(false);
        await act(async () => root.render(render("suggesting")));
      }
      expect(shownMode()).toBe("Editing mode: Suggesting");
      const end = view.state.doc.content.size - 1;
      await act(async () => {
        view.dispatch(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, end)),
        );
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: "😀 tracked",
          }),
        );
      });
      expect(view.state.doc.nodeAt(end)?.marks).toContainEqual(
        expect.objectContaining({
          attrs: expect.objectContaining({ author: "Control author" }),
        }),
      );
      const tracked =
        editor.current?.getDocument() ?? panic("Expected tracked document");
      await act(async () => {
        editor.current?.getEditor()?.undo();
      });
      expect(view.state.doc.textContent).toBe(
        control === "controlled" ? "Start!" : "Start",
      );
      await act(async () => {
        editor.current?.getEditor()?.redo();
      });
      expect(editor.current?.getDocument()).toEqual(tracked);
      let saved: ArrayBuffer | null | undefined;
      await act(async () => {
        saved = await editor.current?.save();
      });
      if (!saved) panic("Expected tracked save");
      const reopened = await parseDocx(saved, {
        preloadFonts: false,
        detectVariables: false,
      });
      expect(reviewDifferences(tracked, reopened)).toEqual({
        messages: [],
        omitted: 0,
      });
      expect(errors).toEqual([]);
      await act(async () => root.render(render("suggesting", true)));
      expect(container.querySelector(".folio-tracking-mode")).toBeNull();
      await act(async () => {
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: "blocked",
          }),
        );
      });
      expect(editor.current?.getDocument()).toEqual(tracked);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
);

for (const mode of ["editing", "suggesting"] as const) {
  test.each(["footnote", "endnote"] as const)(
    `canonical painted note double-click routes active views and shared ${mode} history`,
    async (kind) => {
      const container = document.createElement("div");
      document.body.append(container);
      const root = createRoot(container);
      const editor = createRef<DocxEditorRef>();
      const source = createEmptyDocument({ initialText: "Body" });
      const paragraph = source.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") panic("Expected note body fixture");
      paragraph.content.push({
        type: "run",
        content: [
          { type: "footnoteRef", id: 1 },
          { type: "endnoteRef", id: 1 },
        ],
      });
      const noteContent = (text: string) =>
        [
          {
            type: "paragraph",
            content: [{ type: "run", content: [{ type: "text", text }] }],
          },
        ] satisfies typeof source.package.document.content;
      source.package.footnotes = [
        { type: "footnote", id: 1, content: noteContent("Footnote") },
      ];
      source.package.endnotes = [
        { type: "endnote", id: 1, content: noteContent("Endnote") },
      ];
      const bytes = await createDocx(source);
      try {
        await act(async () =>
          root.render(
            <IntlProvider
              locale="en"
              timeZone="UTC"
              messages={getFolioMessages("en")}
            >
              <DocxEditor
                accessibleName="Document editor"
                ref={editor}
                documentBuffer={bytes}
                mode={mode}
                author="Note reviewer"
                showToolbar={false}
              />
            </IntlProvider>,
          ),
        );
        await act(async () => editor.current?.loadDocumentBuffer(bytes));
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
        const paged =
          editor.current?.getEditorRef() ?? panic("Expected paged adapter ref");
        const body = paged.getView() ?? panic("Expected canonical body view");
        // Paint identity fixture: happy-dom cannot paint pages, but this is the real delegated click path.
        const pages =
          container.querySelector(".paged-editor__pages") ??
          panic("Expected pages container");
        const target = document.createElement("span");
        target.dataset["noteKind"] = kind;
        target.dataset["noteId"] = "1";
        pages.append(target);
        await act(async () =>
          target.dispatchEvent(
            new MouseEvent("click", {
              detail: 2,
              bubbles: true,
              cancelable: true,
            }),
          ),
        );
        const note =
          paged.getActiveView() ?? panic("Expected active canonical note view");
        expect(note).not.toBe(body);
        expect(note.state.doc.textContent).toContain(
          kind === "footnote" ? "Footnote" : "Endnote",
        );
        const before =
          editor.current?.getDocument() ?? panic("Expected canonical snapshot");
        const end = note.state.doc.content.size - 1;
        await act(async () => {
          note.dispatch(
            note.state.tr.setSelection(
              TextSelection.create(note.state.doc, end),
            ),
          );
          note.dom.dispatchEvent(
            new InputEvent("beforeinput", {
              bubbles: true,
              cancelable: true,
              inputType: "insertText",
              data: "😀 edited",
            }),
          );
        });
        const after =
          editor.current?.getDocument() ?? panic("Expected note edit");
        expect(after.package.document.content).toEqual(
          before.package.document.content,
        );
        expect(
          after.package[kind === "footnote" ? "endnotes" : "footnotes"],
        ).toEqual(
          before.package[kind === "footnote" ? "endnotes" : "footnotes"],
        );
        expect(
          note.state.doc
            .nodeAt(end)
            ?.marks.some((mark) => mark.attrs["author"] === "Note reviewer"),
        ).toBe(mode === "suggesting");
        await act(async () => {
          expect(paged.undo()).toBe(true);
        });
        expect(editor.current?.getDocument()).toEqual(before);
        // Undo restores the selection immediately preceding the native edit.
        expect(note.state.selection.toJSON()).toEqual({
          type: "text",
          anchor: end,
          head: end,
        });
        await act(async () => {
          expect(paged.redo()).toBe(true);
        });
        expect(editor.current?.getDocument()).toEqual(after);
        let saved: ArrayBuffer | null | undefined;
        await act(async () => {
          saved = await editor.current?.save();
        });
        if (!saved) panic("Expected canonical note save");
        // A canonical editor reopens the package with the paragraph ids it
        // mints again for the part the save left as the package held it.
        const opened = await openCanonicalDocx(saved, {
          preloadFonts: false,
          detectVariables: false,
        });
        if (opened.isErr()) throw opened.error;
        const reopened = opened.value.document;
        expect(reviewDifferences(after, reopened)).toEqual({
          messages: [],
          omitted: 0,
        });
        for (const collection of ["footnotes", "endnotes"] as const) {
          const authored = after.package[collection]?.find(
            (value) => value.id === 1,
          );
          const parsed = reopened.package[collection]?.find(
            (value) => value.id === 1,
          );
          if (!authored || !parsed)
            panic("Expected both saved note namespaces");
          expect(
            reviewDifferences(
              { package: { document: { content: authored.content } } },
              { package: { document: { content: parsed.content } } },
            ),
          ).toEqual({ messages: [], omitted: 0 });
        }
        await act(async () => paged.closeNoteStory());
        expect(paged.getActiveView()).toBe(body);
      } finally {
        await act(async () => root.unmount());
        container.remove();
      }
    },
  );
}
test.each(CANONICAL_SAVE_SEEDS)(
  "generated canonical history %s saves independently of PM trackers",
  async (seed) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const errors: Error[] = [];
    const flags = canonicalSaveFeatureFlags(seed);
    let callbackCount = 0;
    // oxlint-disable-next-line react-perf/jsx-no-new-function-as-prop -- Each generated case mounts once.
    const onError = (error: Error) => errors.push(error);
    const bytes = await createDocx(canonicalSaveFixture(seed));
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
              documentBuffer={bytes}
              onError={onError}
              featureFlags={flags}
              showToolbar={false}
            />
          </IntlProvider>,
        );
      });
      await act(async () => editor.current?.loadDocumentBuffer(bytes));
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      const adapter = editor.current ?? panic("Expected React adapter");
      const api = adapter.getEditor() ?? panic("Expected canonical controller");
      const view = api.getView() ?? panic("Expected canonical body view");
      const untouchedId = (seed + 3)
        .toString(16)
        .padStart(8, "0")
        .toUpperCase();
      const baselineParagraphs = new Map<string, string>();
      for (let index = 0; index < 4; index++) {
        const paraId = (seed + index)
          .toString(16)
          .padStart(8, "0")
          .toUpperCase();
        baselineParagraphs.set(
          paraId,
          await canonicalSaveParagraphXml(bytes, paraId),
        );
      }
      await act(async () => {
        // A paragraph untouched since the last save keeps that save's bytes.
        let previousSave: ArrayBuffer = bytes;
        for (const [index, operations] of canonicalSaveSequence(
          seed,
        ).entries()) {
          const before = adapter.getDocument();
          await act(async () => {
            expect(api.applyCanonicalOperations(operations)).toBe(true);
          });
          const canonical =
            adapter.getDocument() ?? panic("Expected canonical snapshot");
          await act(async () => {
            expect(api.undo()).toBe(true);
          });
          expect(adapter.getDocument()).toEqual(before);
          await act(async () => {
            expect(api.redo()).toBe(true);
          });
          expect(adapter.getDocument()).toEqual(canonical);
          // The save reads the session's journal: the canonical view carries
          // no paragraph change tracker.
          expect(
            paragraphChangeTrackerKey.getState(view.state),
          ).toBeUndefined();
          const changedIds = new Set(
            api.captureCanonicalSave()?.changedBlockIds ??
              panic("Expected canonical save capture"),
          );
          expect(changedIds.has(untouchedId)).toBe(false);
          const saved = await act(async () =>
            adapter.save({ selective: index % 2 === 0 }),
          );
          if (!saved) panic("Expected generated canonical save");
          const reopened = await parseDocx(saved, {
            preloadFonts: false,
            detectVariables: false,
          });
          expect(describePackageDifferences(canonical, reopened)).toEqual({
            messages: [],
            omitted: 0,
          });
          for (const paraId of baselineParagraphs.keys()) {
            if (!changedIds.has(paraId))
              expect(await canonicalSaveParagraphXml(saved, paraId)).toBe(
                await canonicalSaveParagraphXml(previousSave, paraId),
              );
          }
          // Saving is not a history boundary: the same canonical journal remains reversible.
          await act(async () => {
            expect(api.undo()).toBe(true);
          });
          expect(adapter.getDocument()).toEqual(before);
          await act(async () => {
            expect(api.redo()).toBe(true);
          });
          const diagnostics: SaveDiagnostic[] = [];
          const errorsBeforeSerialization = errors.length;
          const repeated = await api.getDocx({
            mode: index % 2 === 0 ? "full" : "prefer-selective",
            onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
          });
          expect(errors.length).toBe(errorsBeforeSerialization);
          callbackCount += diagnostics.length;
          for (const diagnostic of diagnostics) {
            expect(diagnostic).toEqual(CANONICAL_SAVE_FALLBACK_DIAGNOSTIC);
          }
          // The host-facing save hands the same fallbacks to its caller
          // instead of reporting them as errors.
          const savedDiagnostics: SaveDiagnostic[] = [];
          await act(async () => {
            const savedWithDiagnostics = await adapter.save({
              selective: index % 2 !== 0,
              onDiagnostic: (diagnostic) => savedDiagnostics.push(diagnostic),
            });
            if (!savedWithDiagnostics)
              panic("Expected canonical save with diagnostics");
          });
          expect(errors.length).toBe(errorsBeforeSerialization);
          expect(savedDiagnostics).toEqual(diagnostics);
          if (!repeated) panic("Expected repeated canonical serialization");
          expect(
            describePackageDifferences(
              canonical,
              await parseDocx(repeated, {
                preloadFonts: false,
                detectVariables: false,
              }),
            ),
          ).toEqual({ messages: [], omitted: 0 });
          for (const paraId of baselineParagraphs.keys()) {
            if (!changedIds.has(paraId))
              expect(await canonicalSaveParagraphXml(repeated, paraId)).toBe(
                await canonicalSaveParagraphXml(saved, paraId),
              );
          }
          previousSave = saved;
        }
      });
      await act(async () => {
        const captured =
          api.captureCanonicalSave() ?? panic("Expected save snapshot");
        const pendingSave = adapter.save({ selective: false });
        expect(api.updateCanonicalInputLifecycle("beginComposition")).toBe(
          true,
        );
        expect(api.isCanonicalSaveCurrent(captured.version)).toBe(false);
        const capturedSave = await pendingSave;
        if (!capturedSave)
          panic("Expected captured save during later composition");
        const capturedBytes = capturedSave;
        expect(
          describePackageDifferences(
            captured.document,
            await parseDocx(capturedBytes, {
              preloadFonts: false,
              detectVariables: false,
            }),
          ),
        ).toEqual({ messages: [], omitted: 0 });
        expect(api.updateCanonicalInputLifecycle("endComposition")).toBe(true);
      });
      if (seed % 2 !== 0) {
        expect(errors.length).toBeGreaterThan(0);
        expect(callbackCount).toBeGreaterThan(0);
      }
      for (const error of errors) {
        expect(error).toBeInstanceOf(CanonicalSaveDiagnosticError);
        if (!(error instanceof CanonicalSaveDiagnosticError))
          panic("Expected typed save diagnostic");
        expect(error.diagnostic).toEqual(CANONICAL_SAVE_FALLBACK_DIAGNOSTIC);
      }
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
  // Each generated history saves and reparses several committed versions.
  propertyTestTimeout(30_000),
);

const createSaveNotifications = () => {
  const errors: Error[] = [];
  const saved: ArrayBuffer[] = [];
  return {
    errors,
    saved,
    onError: (error: Error) => errors.push(error),
    onSave: (buffer: ArrayBuffer) => saved.push(buffer),
  };
};

test.each(SERIALIZATION_PATH_CASES)(
  `React $kind reports the returned write path through save`,
  async (scenario) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const notifications = createSaveNotifications();
    const model = serializationPathSource();
    const bytes = await createDocx(model);
    try {
      await act(async () =>
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              ref={editor}
              accessibleName="Document editor"
              {...(scenario.source === "model"
                ? { document: model }
                : { documentBuffer: bytes })}
              featureFlags={scenario.flags}
              onError={notifications.onError}
              onSave={notifications.onSave}
              showToolbar={false}
            />
          </IntlProvider>,
        ),
      );
      const adapter = editor.current ?? panic("Expected React editor");
      if (scenario.source === "package")
        await act(async () => adapter.loadDocumentBuffer(bytes));
      await act(async () => adapter.ensureEditorView({ focus: false }));
      const api = adapter.getEditor() ?? panic("Expected controller");
      await act(async () => {
        expect(
          api.applyCanonicalOperations([
            {
              type: DOCUMENT_OP_TYPES.INSERT_TEXT,
              at: { story: "main", blockId: "12345678", offset: 1 },
              text: "x",
              runProps: "inherit",
            },
          ]),
        ).toBe(true);
      });
      const paths: FolioDocxSerializationPath[] = [];
      const declines: SelectiveSaveDecline[] = [];
      const diagnostics: SaveDiagnostic[] = [];
      const saved = await act(async () =>
        adapter.save({
          selective: scenario.mode !== "full",
          onSerializationPath: (path) => paths.push(path),
          onSelectiveDecline: (decline) => declines.push(decline),
          onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
        }),
      );
      if (!saved) panic("Expected saved React package");
      expect(paths).toEqual([scenario.expectedPath]);
      expect(declines).toEqual(scenario.expectedDeclines);
      expect(diagnostics).toEqual(
        scenario.kind === "declined"
          ? [CANONICAL_SAVE_FALLBACK_DIAGNOSTIC]
          : [],
      );
      expect(notifications.errors).toEqual([]);
      expect(notifications.saved).toEqual([saved]);
      const reopened = await parseDocx(saved, { preloadFonts: false });
      expect(reopened.package.document.content.at(0)).toMatchObject({
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text: "Bxody" }] }],
      });
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
);

test(`a fresh model saves without a source package`, async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const model = createEmptyDocument({ initialText: "Fresh" });
  try {
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            document={model}
            showToolbar={false}
          />
        </IntlProvider>,
      ),
    );
    const adapter = editor.current ?? panic("Expected React editor");
    await act(async () => adapter.ensureEditorView({ focus: false }));
    const view =
      adapter.getEditor()?.getView() ?? panic("Expected editable view");
    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)),
      );
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "!",
        }),
      );
    });
    const saved = await act(async () => adapter.save());
    if (!saved) panic("Expected a saved package from the fresh model");
    const reopened = await parseDocx(saved, { preloadFonts: false });
    expect(toProseDoc(reopened).textContent).toBe("F!resh");
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

for (const callback of [
  "onSerializationPath",
  "onSelectiveDecline",
  "onDiagnostic",
] as const)
  test(`React ${callback} failure leaves the edited snapshot unsaved`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const notifications = createSaveNotifications();
    const scenario =
      SERIALIZATION_PATH_CASES.find((item) => item.kind === "declined") ??
      panic("Missing refusal case");
    const bytes = await createDocx(serializationPathSource());
    const declines: SelectiveSaveDecline[] = [];
    try {
      await act(async () =>
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              ref={editor}
              accessibleName="Document editor"
              documentBuffer={bytes}
              featureFlags={scenario.flags}
              onError={notifications.onError}
              onSave={notifications.onSave}
              showToolbar={false}
            />
          </IntlProvider>,
        ),
      );
      const adapter = editor.current ?? panic("Expected React editor");
      await act(async () => adapter.loadDocumentBuffer(bytes));
      await act(async () => adapter.ensureEditorView({ focus: false }));
      const api = adapter.getEditor() ?? panic("Expected controller");
      await act(async () => {
        expect(
          api.applyCanonicalOperations([
            {
              type: DOCUMENT_OP_TYPES.INSERT_TEXT,
              at: { story: "main", blockId: "12345678", offset: 1 },
              text: "x",
              runProps: "inherit",
            },
          ]),
        ).toBe(true);
      });
      expect(adapter.hasPendingChanges()).toBe(true);
      await act(async () => {
        expect(
          await adapter.save({
            onDiagnostic: () => {},
            onSelectiveDecline: (decline) => declines.push(decline),
            [callback]: () => {
              panic("Host save callback failed");
            },
          }),
        ).toBeNull();
      });
      expect(notifications.errors).toHaveLength(1);
      expect(notifications.errors.at(0)?.message).toBe(
        "Host save callback failed",
      );
      expect(notifications.saved).toEqual([]);
      expect(adapter.hasPendingChanges()).toBe(true);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  });

const failHostTripwire = () => panic("Host tripwire failed");
const tripwireFeatureFlags = {
  selectiveSave: true,
  selectiveSaveTripwire: true,
};

test(`React host tripwire exceptions propagate after save acknowledgement`, async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const notifications = createSaveNotifications();
  const bytes = await createDocx(serializationPathSource());
  const paths: FolioDocxSerializationPath[] = [];
  try {
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            documentBuffer={bytes}
            featureFlags={tripwireFeatureFlags}
            onSelectiveSaveTripwire={failHostTripwire}
            onError={notifications.onError}
            onSave={notifications.onSave}
            showToolbar={false}
          />
        </IntlProvider>,
      ),
    );
    const adapter = editor.current ?? panic("Expected React editor");
    await act(async () => adapter.loadDocumentBuffer(bytes));
    await act(async () => adapter.ensureEditorView({ focus: false }));
    const api = adapter.getEditor() ?? panic("Expected controller");
    await act(async () => {
      expect(
        api.applyCanonicalOperations([
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: "main", blockId: "12345678", offset: 1 },
            text: "x",
            runProps: "inherit",
          },
        ]),
      ).toBe(true);
    });
    await act(async () => {
      await expect(
        adapter.save({ onSerializationPath: (path) => paths.push(path) }),
      ).rejects.toThrow("Host tripwire failed");
    });
    expect(paths).toEqual(["selective"]);
    expect(notifications.errors).toEqual([]);
    expect(notifications.saved).toEqual([]);
    expect(adapter.hasPendingChanges()).toBe(false);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

test.each(["cancel", "replace", "open", "host", "retry"] as const)(
  "password opening handles %s and commits only the current result",
  async (action) => {
    const fixture = await delayedPasswordFixture();
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const observer = createSaveObserver();
    const reasons: string[] = [];
    const ask = ({ reason }: { reason: string }) => {
      reasons.push(reason);
      return fixture.secret;
    };
    const render = async (buffer: ArrayBuffer) => {
      await act(async () =>
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              ref={editor}
              accessibleName="test"
              documentBuffer={buffer}
              onError={observer.onError}
              requestPassword={action === "host" ? ask : undefined}
              showToolbar={false}
            />
          </IntlProvider>,
        ),
      );
      if (buffer !== fixture.locked) {
        await act(async () => {
          await fixture.open.mock.results.at(-1)?.value;
        });
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      }
    };
    const submit = async (value: string) => {
      const field = container.querySelector("input[type=password]");
      if (!(field instanceof HTMLInputElement))
        panic("Expected password input");
      expect(document.activeElement === field).toBe(true);
      expect(field.value).toBe("");
      field.value = value;
      await act(async () => {
        field.form?.dispatchEvent(
          new Event("submit", { bubbles: true, cancelable: true }),
        );
      });
      expect(field.value).toBe("");
    };
    try {
      if (action !== "retry") await render(fixture.previous);
      await render(fixture.locked);
      if (action === "retry") {
        await act(async () => {
          container.querySelector("dialog")?.dispatchEvent(new Event("cancel"));
        });
        expect(container.querySelector("dialog")).toBeNull();
        expect(container.textContent).toContain("Document not opened.");
        await act(async () => {
          container.querySelector("button")?.click();
        });
      }
      if (action === "host") {
        expect(container.querySelector("dialog")).toBeNull();
        expect(reasons).toEqual(["required"]);
      } else {
        expect(container.querySelector("dialog")?.open).toBe(true);
        await submit("wrong");
        expect(container.querySelector("dialog")?.textContent).toContain(
          "Incorrect password",
        );
        await submit("slow");
        expect(container.querySelector("dialog")?.textContent).toContain(
          "Opening took too long",
        );
        await submit(fixture.secret);
        expect(container.querySelector("dialog")?.textContent).toContain(
          "Loading document",
        );
      }
      await fixture.started;
      if (action === "cancel")
        await act(async () => {
          container
            .querySelector("dialog button")
            ?.dispatchEvent(new MouseEvent("click", { bubbles: true }));
        });
      if (action === "replace") await render(fixture.next);
      await act(fixture.finish);
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      expect(container.querySelector("dialog")).toBeNull();
      const view = editor.current?.getEditor()?.getView();
      const expected = {
        replace: "New document",
        cancel: "Earlier work",
        retry: "Previous protected file",
        open: "Previous protected file",
        host: "Previous protected file",
      };
      expect(view?.state.doc.textContent).toBe(expected[action]);
      expect(view?.editable).toBe(action === "replace" || action === "cancel");
      expect(JSON.stringify(observer.errors)).not.toContain(fixture.secret);
    } finally {
      fixture.dispose();
      await act(async () => root.unmount());
      container.remove();
    }
  },
  15000,
);

test.each([
  "terminal",
  "host",
  "unsupported switch",
  "locked switch",
  "prop",
  "imperative",
  "clear dialog",
  "clear host",
] as const)(
  "password review: %s",
  async (action) => {
    const fixture = await delayedPasswordFixture();
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const observer = createSaveObserver();
    const answer = Promise.withResolvers<string | null>();
    const signals: AbortSignal[] = [];
    const ask = ({ signal }: { signal: AbortSignal }) => {
      signals.push(signal);
      return answer.promise;
    };
    const render = async (buffer: ArrayBuffer, password?: string) => {
      await act(async () =>
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              accessibleName="test"
              ref={editor}
              documentBuffer={action === "imperative" ? null : buffer}
              password={password}
              onError={observer.onError}
              requestPassword={
                action === "host" ||
                action === "prop" ||
                action === "clear host" ||
                action === "imperative"
                  ? ask
                  : undefined
              }
              showToolbar={false}
            />
          </IntlProvider>,
        ),
      );
    };
    const field = () => {
      const input = container.querySelector("input[type=password]");
      if (!(input instanceof HTMLInputElement))
        panic("Expected password input");
      return input;
    };
    try {
      if (action === "clear dialog" || action === "clear host") {
        await render(fixture.locked, "wrong");
        if (action === "clear dialog") field().value = "partially typed";
        await render(fixture.locked);
        if (action === "clear host") {
          expect(signals.at(0)?.aborted).toBe(false);
          expect(signals).toHaveLength(1);
        } else {
          expect(field().value).toBe("partially typed");
          expect(container.querySelector("dialog")?.textContent).toContain(
            "Incorrect password",
          );
        }
        expect(fixture.open).toHaveBeenCalledTimes(1);
        return;
      }
      if (action === "host") {
        await render(fixture.unsupported);
        expect(observer.errors.at(0)).toMatchObject({
          code: "DOCX_ENCRYPTION_UNSUPPORTED",
        });
        expect(signals).toHaveLength(0);
        expect(container.querySelector("dialog") === null).toBe(true);
        expect(container.textContent).toContain("Cannot open this file");
        return;
      }
      await render(
        action === "unsupported switch" ? fixture.unsupported : fixture.locked,
      );
      if (action === "imperative") {
        await act(async () => {
          void editor.current?.loadDocumentBuffer(fixture.locked);
        });
      }
      if (action === "prop" || action === "imperative") {
        expect(signals).toHaveLength(1);
        await render(fixture.locked, fixture.secret);
        expect(signals.at(0)?.aborted).toBe(true);
        await fixture.started;
        await act(async () => {
          answer.resolve("wrong");
          await fixture.finish();
          await fixture.open.mock.results.at(-1)?.value;
        });
        expect(fixture.open).toHaveBeenCalledTimes(2);
        expect(observer.errors).toEqual([]);
        expect(container.querySelector("dialog") === null).toBe(true);
        return;
      }
      if (action === "locked switch") field().value = "discard me";
      if (action !== "terminal") await render(fixture.other);
      const input = field();
      expect(input.value).toBe("");
      input.value = "over-limit";
      await act(async () => {
        input.form?.dispatchEvent(
          new Event("submit", { bubbles: true, cancelable: true }),
        );
      });
      if (action !== "terminal") {
        expect(fixture.open.mock.calls.at(-1)?.[0] === fixture.other).toBe(
          true,
        );
        return;
      }
      const dialog = container.querySelector("dialog");
      expect(dialog?.textContent).toContain("exceeds the limits");
      expect(dialog?.querySelectorAll("input")).toHaveLength(0);
      expect(
        Array.from(
          dialog?.querySelectorAll("button") ?? [],
          (button) => button.textContent,
        ),
      ).toEqual(["Close"]);
    } finally {
      answer.resolve(null);
      fixture.dispose();
      await act(async () => root.unmount());
      container.remove();
    }
  },
  15000,
);

test("password never appears in logs, errors, storage, or room messages", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const observer = createSaveObserver();
  try {
    await checkPasswordNoLeakage({
      errors: observer.errors,
      flush: (work) => act(work),
      render: async (buffer, options) => {
        await act(async () => {
          root.render(
            <IntlProvider
              locale="en"
              timeZone="UTC"
              messages={getFolioMessages("en")}
            >
              <DocxEditor
                accessibleName="Document editor"
                documentBuffer={buffer}
                password={options?.password}
                requestPassword={options?.requestPassword}
                onError={observer.onError}
                showToolbar={false}
              />
            </IntlProvider>,
          );
        });
      },
    });
    // Also exercise typing into the built-in PasswordDialog input.
    const fixture = await delayedPasswordFixture();
    const captured: string[] = [];
    const origLog = console.log;
    const origWarn = console.warn;
    const origError = console.error;
    console.log = (...args: unknown[]) =>
      captured.push(args.map(String).join(" "));
    console.warn = (...args: unknown[]) =>
      captured.push(args.map(String).join(" "));
    console.error = (...args: unknown[]) =>
      captured.push(args.map(String).join(" "));
    try {
      await act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              key="dialog-leak"
              accessibleName="Document editor"
              documentBuffer={fixture.locked}
              onError={observer.onError}
              showToolbar={false}
            />
          </IntlProvider>,
        );
      });
      await act(async () => {
        await new Promise((r) => setTimeout(r, 30));
      });
      const typedWrong = "TypedDialogWrong_9f2a!";
      const input = container.querySelector<HTMLInputElement>("dialog input");
      expect(input).not.toBeNull();
      if (input) {
        input.value = typedWrong;
        await act(async () => {
          input.form?.dispatchEvent(
            new Event("submit", { bubbles: true, cancelable: true }),
          );
        });
      }
      await act(async () => {
        await new Promise((r) => setTimeout(r, 30));
      });
      const blob = JSON.stringify({
        captured,
        errors: observer.errors.map((e) => [e.message, e.stack]),
        html: container.innerHTML,
      });
      expect(blob).not.toContain(typedWrong);
    } finally {
      console.log = origLog;
      console.warn = origWarn;
      console.error = origError;
      fixture.dispose();
    }
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("wrong password, cancel, and file change preserve unsaved typing, selection, and undo", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  try {
    await checkPasswordPreservesEditingState({
      flush: async (work) => {
        await act(work);
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      },
      render: async (buffer, options) => {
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
                documentBuffer={buffer}
                password={options?.password}
                requestPassword={options?.requestPassword}
                showToolbar={false}
              />
            </IntlProvider>,
          );
        });
      },
      view: () =>
        editor.current?.getEditor()?.getView() ?? panic("Expected editor view"),
      undo: async () => {
        await act(async () => {
          editor.current?.getEditor()?.undo();
        });
      },
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("repeating wrong password callback stops immediately on a new source", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  try {
    await checkRepeatingWrongPasswordStopsOnSourceChange({
      flush: async (work) => {
        await act(work);
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      },
      render: async (buffer, options) => {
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
                documentBuffer={buffer}
                password={options?.password}
                requestPassword={options?.requestPassword}
                showToolbar={false}
              />
            </IntlProvider>,
          );
        });
      },
      view: () =>
        editor.current?.getEditor()?.getView() ?? panic("Expected editor view"),
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("corrupt plain file shows error view even when a protected document is open", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const observer = createSaveObserver();
  const corrupt = new ArrayBuffer(4);
  const render = async (buffer: ArrayBuffer, password?: string) => {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            accessibleName="Document editor"
            documentBuffer={buffer}
            password={password}
            onError={observer.onError}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
  };
  try {
    await render(fixture.locked, fixture.secret);
    await fixture.started;
    await act(fixture.finish);
    await render(corrupt);
    await act(async () => {
      await fixture.open.mock.results.at(-1)?.value;
    });
    expect(observer.errors).toHaveLength(1);
    expect(container.textContent).toContain(observer.errors[0]?.message ?? "");
    expect(container.textContent).not.toContain("Previous protected file");
  } finally {
    fixture.dispose();
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("two editors on one page: cancelling a password prompt in one leaves the other untouched", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editorA = createRef<DocxEditorRef>();
  const editorB = createRef<DocxEditorRef>();
  const plainA = fixture.previous;
  const plainB = fixture.next;
  const signalsB: AbortSignal[] = [];
  const answerB = Promise.withResolvers<string | null>();
  const promptedB = Promise.withResolvers<void>();
  const prompts = {
    a: () => null,
    b: ({ signal }: { signal: AbortSignal }) => {
      signalsB.push(signal);
      promptedB.resolve();
      return answerB.promise;
    },
  };
  const renderPair = async (bufA: ArrayBuffer, bufB: ArrayBuffer) => {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editorA}
            accessibleName="Editor A"
            documentBuffer={bufA}
            requestPassword={prompts.a}
            showToolbar={false}
          />
          <DocxEditor
            ref={editorB}
            accessibleName="Editor B"
            documentBuffer={bufB}
            requestPassword={prompts.b}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      await Promise.all(fixture.open.mock.results.map(({ value }) => value));
    });
    await act(async () => {
      editorA.current?.ensureEditorView({ focus: false });
      editorB.current?.ensureEditorView({ focus: false });
    });
  };
  try {
    await renderPair(plainA, plainB);
    expect(editorA.current?.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Earlier work",
    );
    expect(editorB.current?.getEditor()?.getView()?.state.doc.textContent).toBe(
      "New document",
    );
    await renderPair(fixture.locked, fixture.other);
    await promptedB.promise;
    // Editor A cancelled immediately; Editor B's prompt is still active and untouched.
    expect(editorA.current?.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Earlier work",
    );
    expect(signalsB.at(0)?.aborted).toBe(false);
    expect(editorB.current?.getEditor()?.getView()?.state.doc.textContent).toBe(
      "New document",
    );
  } finally {
    answerB.resolve(null);
    fixture.dispose();
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("same wrong password stops after 5 repeated attempts and a different password resets the count", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const observer = createSaveObserver();
  try {
    await checkRepeatedWrongPasswordCap({
      errors: observer.errors,
      flush: (work) => act(work),
      render: async (buffer, options) => {
        await act(async () => {
          root.render(
            <IntlProvider
              locale="en"
              timeZone="UTC"
              messages={getFolioMessages("en")}
            >
              <DocxEditor
                accessibleName="Document editor"
                documentBuffer={buffer}
                password={options?.password}
                requestPassword={options?.requestPassword}
                onError={observer.onError}
                showToolbar={false}
              />
            </IntlProvider>,
          );
        });
      },
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("decryption failure keeps open document and reports DECRYPTION_FAILED", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const observer = createSaveObserver();
  try {
    await checkDecryptionChunkFailure({
      errors: observer.errors,
      flush: async (work) => {
        await act(work);
        await act(async () =>
          editor.current?.ensureEditorView({ focus: false }),
        );
      },
      render: async (buffer, options) => {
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
                documentBuffer={buffer}
                requestPassword={options?.requestPassword}
                onError={observer.onError}
                showToolbar={false}
              />
            </IntlProvider>,
          );
        });
      },
      view: () =>
        editor.current?.getEditor()?.getView() ?? panic("Expected editor view"),
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("Activity hide/show during swap loads plain B and keeps password field for protected B", async () => {
  const fixture = await delayedPasswordFixture();
  const realOpen = fixture.open.getMockImplementation();
  if (!realOpen) throw new Error("Expected open mock implementation");
  const settle = () =>
    act(async () => {
      for (let i = 0; i < 15; i += 1)
        await new Promise((r) => setTimeout(r, 10));
    });
  const mount = () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const render = (
      buffer: ArrayBuffer | null,
      mode: "visible" | "hidden" = "visible",
    ) =>
      act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <Activity mode={mode}>
              <DocxEditor
                ref={editor}
                accessibleName="Document editor"
                documentBuffer={buffer}
                showToolbar={false}
              />
            </Activity>
          </IntlProvider>,
        );
      });
    const text = async () => {
      await act(async () => {
        editor.current?.ensureEditorView({ focus: false });
      });
      return editor.current?.getEditor()?.getView()?.state.doc.textContent;
    };
    const done = async () => {
      await act(async () => root.unmount());
      container.remove();
    };
    return { container, render, text, done };
  };
  try {
    // Plain A -> plain B interrupted by Activity hide/show before B finishes
    const gate = Promise.withResolvers<void>();
    fixture.open.mockImplementation(async (input, opts) => {
      if (input === fixture.next) await gate.promise;
      return realOpen(input, opts);
    });
    const plain = mount();
    try {
      await plain.render(fixture.previous);
      await settle();
      expect(await plain.text()).toBe("Earlier work");
      await plain.render(fixture.next);
      await plain.render(fixture.next, "hidden");
      await plain.render(fixture.next, "visible");
      gate.resolve();
      await settle();
      expect(await plain.text()).toBe("New document");
    } finally {
      await plain.done();
    }

    // Plain A -> protected B interrupted by Activity hide/show while dialog waits
    fixture.open.mockImplementation(realOpen);
    const locked = mount();
    try {
      await locked.render(fixture.previous);
      await settle();
      await locked.render(fixture.locked);
      await settle();
      expect(locked.container.querySelector("dialog input")).not.toBeNull();
      await locked.render(fixture.locked, "hidden");
      await locked.render(fixture.locked, "visible");
      await settle();
      expect(locked.container.querySelector("dialog input")).not.toBeNull();
    } finally {
      await locked.done();
    }
  } finally {
    fixture.dispose();
  }
}, 20000);

test("new password prop while built-in dialog is open clears prompt and opens document", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const render = (password?: string) =>
    act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            documentBuffer={fixture.locked}
            password={password}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
  try {
    await render();
    await act(async () => {
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(container.querySelector("dialog input")).not.toBeNull();
    await render(fixture.secret);
    await fixture.started;
    await act(async () => {
      await new Promise((r) => setTimeout(r, 20));
    });
    // Prompt is cleared during decrypt (no inputless Close-only dialog).
    expect(container.querySelector("dialog")).toBeNull();
    await act(fixture.finish);
    await act(async () => {
      editor.current?.ensureEditorView({ focus: false });
    });
    expect(editor.current?.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Previous protected file",
    );
  } finally {
    fixture.dispose();
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);

test("PasswordDialog wrong password uses role=alert and wires aria-invalid and aria-describedby", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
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
            documentBuffer={fixture.locked}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      await new Promise((r) => setTimeout(r, 30));
    });
    const input = container.querySelector<HTMLInputElement>("dialog input");
    expect(input).not.toBeNull();
    if (input) {
      input.value = "wrong";
      await act(async () => {
        input.form?.dispatchEvent(
          new Event("submit", { bubbles: true, cancelable: true }),
        );
      });
    }
    await act(async () => {
      await new Promise((r) => setTimeout(r, 30));
    });
    const alert = container.querySelector("dialog [role='alert']");
    const inputAfter =
      container.querySelector<HTMLInputElement>("dialog input");
    expect(alert?.textContent).toContain("Incorrect password");
    expect(alert?.id).toBeTruthy();
    expect(inputAfter?.getAttribute("aria-invalid")).toBe("true");
    expect(inputAfter?.getAttribute("aria-describedby")).toBe(alert?.id ?? "");
  } finally {
    fixture.dispose();
    await act(async () => root.unmount());
    container.remove();
  }
}, 15000);
