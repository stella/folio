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
import { afterAll, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { closeHistory } from "prosemirror-history";
import { TextSelection } from "prosemirror-state";

const {
  createApp,
  defineComponent,
  effectScope,
  h,
  ref,
  shallowRef,
  nextTick,
  toRaw,
} = await import("vue");

import { CanonicalSessionError } from "@stll/folio-core/canonical/canonicalSession";
import {
  CanonicalDocxInputError,
  openCanonicalDocx,
} from "@stll/folio-core/docx/canonicalSessionInput";
import { DocxEncryptionError } from "@stll/folio-core/docx/encryption/errors";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx, validateDocx } from "@stll/folio-core/docx/rezip";
import type { Comment } from "@stll/folio-core/types/content";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";
import { createEmptyHeaderFooter } from "@stll/folio-core/utils/headerFooter";

const { isMacPlatform } =
  await import("@stll/folio-core/managers/editorShortcuts");
import {
  createCanonicalHeaderFooterOperation,
  DOCUMENT_OP_TYPES,
  removeCanonicalHeaderFooterOperations,
  withCanonicalParagraphIds,
} from "@stll/folio-core/canonical/canonicalOperations";

const { usePageSetupControls } = await import("./usePageSetupControls");
import { CanonicalSaveDiagnosticError } from "@stll/folio-core/docx/canonicalSave";
import type { SaveDiagnostic } from "@stll/folio-core/docx/saveDiagnostics";
import { paragraphChangeTrackerKey } from "@stll/folio-core/prosemirror/paragraphChangeTrackerMeta";
import type { FolioDocxSerializationPath } from "@stll/folio-core/types/docxSerialization";
import type { SelectiveSaveDecline } from "@stll/folio-core/types/selectiveSaveDecline";

import { describePackageDifferences } from "../../../../scripts/lib/corpus-invariants/model-equality";
import { CANONICAL_SAVE_FALLBACK_DIAGNOSTIC } from "../../../../test/canonicalSaveDiagnostics";
import {
  CANONICAL_SAVE_SEEDS,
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

const { useDocumentLifecycle } = await import("./useDocumentLifecycle");
import { itemAt } from "../../../../test/itemAt";
import { reviewDifferences } from "../../../../test/reviewDifferences";
import { canonicalReviewBlocks } from "../../../../test/reviewProjection";
import {
  SERIALIZATION_PATH_CASES,
  serializationPathSource,
} from "../../../../test/serializationPaths";
import { saveDocumentForHost } from "./useDocxEditorRefApi";

const { useDocxEditor } = await import("./useDocxEditor");
const { useCommentManagement } = await import("./useCommentManagement");
const { useKeyboardShortcuts } = await import("./useKeyboardShortcuts");

// The save oracle exercises the composable's real hidden manager and serialization,
// rather than rebuilding the expected document from its PM projection.
afterAll(releaseDom);

test.each(["buffer", "model", "dispose"] as const)(
  "a pending byte load cannot publish a document or error after %s",
  async (next) => {
    const scope = effectScope();
    const errors: Error[] = [];
    const editor =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(null),
          pagesContainer: shallowRef(null),
          onError: (error) => errors.push(error),
        }),
      ) ?? panic("Expected active editor scope");
    const start = () => {
      const input = new Blob();
      const bytes = Promise.withResolvers<ArrayBuffer>();
      input.arrayBuffer = () => bytes.promise;
      return { bytes, done: editor.loadBuffer(input) };
    };
    try {
      const old = start();
      const invalid = start();
      const fresh = await createDocx(
        createEmptyDocument({ initialText: "Current" }),
      );
      if (next === "dispose") {
        scope.stop();
      } else if (next === "model") {
        const opened = await openCanonicalDocx(fresh);
        if (opened.isErr()) throw opened.error;
        editor.loadDocument(opened.value.document);
      } else {
        await editor.loadBuffer(fresh);
      }
      const current = editor.modelDocument.value;
      if (next === "dispose") expect(current).toBeNull();
      else expect(current).not.toBeNull();

      invalid.bytes.resolve(new ArrayBuffer(4));
      await invalid.done;
      old.bytes.resolve(
        await createDocx(createEmptyDocument({ initialText: "Older" })),
      );
      await old.done;
      if (next === "dispose") {
        await editor.loadBuffer(fresh);
        editor.loadDocument(
          createEmptyDocument({ initialText: "After disposal" }),
        );
      }
      expect(editor.modelDocument.value).toBe(current);
      expect(editor.parseError.value).toBeNull();
      expect(errors).toEqual([]);
    } finally {
      scope.stop();
    }
  },
);

test.each([
  {
    kind: "encrypted",
    errorType: DocxEncryptionError,
    bytes: new Uint8Array(
      readFileSync(
        new URL(
          "../../../core/src/docx/encryption/fixtures/encrypted-agile-example.docx",
          import.meta.url,
        ),
      ),
    ),
    message: "A password is required to open this document.",
  },
  {
    kind: "malformed",
    errorType: CanonicalDocxInputError,
    bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
    message: "Failed to normalize paragraph IDs: Failed to parse DOCX archive",
  },
])(
  "canonical $kind loads preserve the typed input error",
  async ({ bytes, message, errorType }) => {
    const container = document.createElement("div");
    document.body.append(container);
    const errors: Error[] = [];
    const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
      editor: null,
    };
    const app = createApp(
      defineComponent({
        setup() {
          holder.editor = useDocxEditor({
            hiddenContainer: shallowRef(null),
            pagesContainer: shallowRef(null),
            onError: (error) => errors.push(error),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const editor = holder.editor ?? panic("Expected mounted Vue editor");
      await editor.loadBuffer(bytes);
      expect(errors).toHaveLength(1);
      expect(errors.at(0)).toBeInstanceOf(errorType);
      expect(errors.at(0)?.message).toBe(message);
      expect(editor.parseError.value).toBe(message);
      expect(editor.isReady.value).toBe(false);
      expect(editor.getDocument()).toBeNull();
    } finally {
      app.unmount();
      container.remove();
    }
  },
);
test("password changes retry only the waiting source", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const password = ref<string>();
  const errors: Error[] = [];
  const holder: { editor?: ReturnType<typeof useDocxEditor> } = {};
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          onError: (error) => errors.push(error),
        });
        holder.editor = editor;
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkPasswordRetries({
      errors,
      view: () =>
        holder.editor?.editorView.value ?? panic("Expected body editor"),
      render: async (input, secret) => {
        buffer.value = input;
        password.value = secret;
        await nextTick();
      },
      flush: async (work) => {
        await work();
        await nextTick();
      },
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
});

test("password input opens for reading until a plain document replaces it", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
    editor: null,
  };
  const password = ref<string | undefined>("Password1234_");
  const errors: Error[] = [];
  const app = createApp(
    defineComponent({
      setup() {
        holder.editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          onError: (error) => errors.push(error),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    const editor = holder.editor ?? panic("Expected mounted editor");
    const bytes = readFileSync(
      new URL(
        "../../../core/src/docx/encryption/fixtures/encrypted-agile-example.docx",
        import.meta.url,
      ),
    );
    await openFixtureWithFixedClock(() => editor.loadBuffer(bytes));
    const view = editor.editorView.value ?? panic("Expected body editor");
    expect(view.editable).toBe(false);
    expect(view.state.doc.textContent.length).toBeGreaterThan(0);
    expect(editor.sourceBuffer.value).toBeNull();
    expect(await editor.save()).toBeNull();
    expect(await editor.editor.getDocx()).toBeNull();
    password.value = undefined;
    await editor.loadBuffer(bytes);
    expect(errors.at(-1)).toMatchObject({ code: "DOCX_PASSWORD_REQUIRED" });
    expect(editor.editorView.value).toBe(view);
    expect(editor.isReady.value).toBe(true);
    expect(view.editable).toBe(false);
    expect(await editor.save()).toBeNull();
    await editor.loadBuffer(
      await createDocx(createEmptyDocument({ initialText: "Plain" })),
    );
    expect(editor.editorView.value?.editable).toBe(true);
    expect(await editor.save()).not.toBeNull();
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 120000);

test("history keys have one editor owner and no document-level owner", async () => {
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
        useKeyboardShortcuts({
          showFindReplace: shallowRef(false),
          showHyperlink: shallowRef(false),
          handleZoomKeyDown: () => {},
          scope: () => "document",
          roots: [shallowRef(container)],
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    const editor = holder.editor ?? panic("Expected mounted Vue editor");
    await editor.loadBuffer(
      await createDocx(createEmptyDocument({ initialText: "Start" })),
    );
    const view = editor.editorView.value ?? panic("Expected body editor view");
    const insert = (text: string) => {
      view.dispatch(
        closeHistory(
          view.state.tr.setSelection(
            TextSelection.create(
              view.state.doc,
              view.state.doc.content.size - 1,
            ),
          ),
        ),
      );
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: text,
        }),
      );
    };
    insert("1");
    insert("2");
    const key = (chord: string) =>
      new KeyboardEvent("keydown", {
        bubbles: true,
        cancelable: true,
        ctrlKey: !isMacPlatform(),
        metaKey: isMacPlatform(),
        key: chord,
      });
    for (const chord of ["z", "y"]) {
      const event = key(chord);
      document.dispatchEvent(event);
      expect(event.defaultPrevented).toBe(false);
      expect(view.state.doc.textContent).toBe("Start12");
    }
    const undo = key("z");
    view.dom.dispatchEvent(undo);
    expect(undo.defaultPrevented).toBe(true);
    expect(view.state.doc.textContent).toBe("Start1");
    const redo = key("y");
    view.dom.dispatchEvent(redo);
    expect(redo.defaultPrevented).toBe(true);
    expect(view.state.doc.textContent).toBe("Start12");
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
});

test("canonical edits save and reopen the canonical text and paragraph identity", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const errors: Error[] = [];
  let hostChanges = 0;
  let hostInputs = 0;
  const holder: {
    editor: ReturnType<typeof import("./useDocxEditor").useDocxEditor> | null;
  } = {
    editor: null,
  };
  const app = createApp(
    defineComponent({
      setup() {
        holder.editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          onError: (error) => errors.push(error),
          onChange: (document) => {
            hostChanges++;
            document.package.document.content = [];
          },
        });
        return () =>
          h("div", {
            onInput: () => {
              hostInputs++;
            },
          });
      },
    }),
  );
  app.mount(container);
  try {
    const rendered =
      container.firstElementChild ?? panic("Expected mounted Vue DOM");
    expect(rendered.ownerDocument).toBe(document);
    expect(rendered instanceof HTMLElement).toBe(true);
    rendered.dispatchEvent(new InputEvent("input", { bubbles: true }));
    expect(hostInputs).toBe(1);
    const editor = holder.editor ?? panic("Expected mounted Vue editor");
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Start" }),
    );
    await editor.loadBuffer(bytes);
    expect(editor.isReady.value).toBe(true);
    const ordinaryReload = editor.loadBuffer(bytes);
    expect(editor.isReady.value).toBe(false);
    await ordinaryReload;
    expect(editor.isReady.value).toBe(true);
    const detachedRead =
      editor.getDocument() ?? panic("Expected canonical document snapshot");
    detachedRead.package.document.content = [];
    expect(editor.getDocument()?.package.document.content).not.toHaveLength(0);
    // setDocument opens the given document, as loadDocument does.
    const replacement = await openCanonicalDocx(
      await createDocx(createEmptyDocument({ initialText: "Start" })),
    );
    if (replacement.isErr()) throw replacement.error;
    editor.setDocument(replacement.value.document);
    expect(errors).toEqual([]);
    expect(editor.editorView.value?.state.doc.textContent).toBe("Start");
    expect(editor.parseError.value).toBeNull();
    expect(editor.isReady.value).toBe(true);
    const view = editor.editorView.value ?? panic("Expected body editor view");
    // Exercise the hidden manager's refusal callback as well as model writes.
    const bold = view.state.schema.marks["bold"] ?? panic("Expected bold mark");
    view.dispatch(view.state.tr.addMark(1, 6, bold.create()));
    expect(errors.at(-1)?.message).toContain("unavailable");
    expect(editor.parseError.value).toBeNull();
    expect(editor.isReady.value).toBe(true);
    expect(view.state.doc.rangeHasMark(1, 6, bold)).toBe(false);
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
    const canonical =
      editor.getDocument() ?? panic("Expected canonical document");
    expect(view.state.doc.textContent).toBe("Start edited");
    expect(editor.isDirty.value).toBe(true);
    await new Promise((resolve) => window.setTimeout(resolve, 300));
    expect(hostChanges).toBeGreaterThan(0);
    const saved = await editor.save();
    expect(errors).toHaveLength(1);
    expect(editor.parseError.value).toBeNull();
    if (!saved) panic("Expected saved canonical DOCX");
    const reopened = await parseDocx(await saved.arrayBuffer(), {
      preloadFonts: false,
      detectVariables: false,
    });
    expect(reviewDifferences(canonical, reopened)).toEqual({
      messages: [],
      omitted: 0,
    });
    expect(editor.isDirty.value).toBe(false);
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
});

test.each(["immediate", "deferred"] as const)(
  "Vue canonical comments with %s host feedback preserve edits, undo, callbacks, and save",
  async (feedback) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Comment anchor" }),
    );
    const holder: {
      editor: ReturnType<typeof useDocxEditor> | null;
      comments: ReturnType<typeof useCommentManagement> | null;
    } = { editor: null, comments: null };
    const controlledComments = ref<Comment[] | undefined>([]);
    const stateTick = ref(0);
    const changes: Comment[][] = [];
    const app = createApp(
      defineComponent({
        setup() {
          const editor = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
          });
          holder.editor = editor;
          editor.editor.on("docChange", () => {
            stateTick.value += 1;
          });
          holder.comments = useCommentManagement({
            editor: editor.editor,
            editorView: editor.editorView,
            getDocument: editor.getDocument,
            author: () => "Reviewer",
            commentsProp: () => controlledComments.value,
            canonicalTick: stateTick,
            onCommentsChange: (next) => {
              changes.push(structuredClone(next));
              if (feedback === "immediate")
                controlledComments.value = structuredClone(next);
            },
            reLayout: () => undefined,
            readOnly: () => false,
            onReadOnlyEditAttempt: () => undefined,
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const adapter = holder.editor ?? panic("Expected Vue editor");
      const management =
        holder.comments ?? panic("Expected Vue comment management");
      await adapter.loadBuffer(bytes);
      stateTick.value += 1;
      await nextTick();
      const created = adapter.editor.applyCanonicalComment({
        type: "create",
        text: "Review this",
        author: "Reviewer",
        anchor: { kind: "selection", from: 1, to: 8, story: "main" },
      });
      expect(created?.status).toBe("applied");
      if (created?.status !== "applied" || created.commentId === undefined) {
        panic("Expected canonical comment creation");
      }
      await new Promise((resolve) => setTimeout(resolve, 275));
      await nextTick();
      expect(management.comments.value).toEqual(created.comments);
      expect(changes.at(-1)).toEqual(created.comments);
      if (feedback === "deferred") {
        expect(controlledComments.value).toEqual([]);
        controlledComments.value = [];
        await nextTick();
        expect(management.comments.value).toEqual(created.comments);
        controlledComments.value = structuredClone(created.comments);
        await nextTick();
        expect(management.comments.value).toEqual(created.comments);
      }

      const revisedContent: Comment["content"] = [
        {
          type: "paragraph",
          paraId:
            created.comments[0]?.content[0]?.type === "paragraph"
              ? created.comments[0].content[0].paraId
              : undefined,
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
      controlledComments.value = created.comments.map((comment) =>
        comment.id === created.commentId
          ? { ...comment, done: true, content: revisedContent }
          : comment,
      );
      await nextTick();
      await new Promise((resolve) => setTimeout(resolve, 275));
      await nextTick();
      expect(adapter.getDocument()?.package.document.comments).toEqual(
        controlledComments.value,
      );

      expect(adapter.editor.undo()).toBe(true);
      await new Promise((resolve) => setTimeout(resolve, 275));
      await nextTick();
      const undone = adapter.getDocument()?.package.document.comments ?? [];
      expect(undone.at(0)?.done).toBeFalsy();
      expect(undone.at(0)?.content).toEqual(created.comments.at(0)?.content);
      expect(changes.at(-1)).toEqual(undone);
      if (feedback === "deferred") {
        expect(controlledComments.value?.at(0)?.done).toBe(true);
        controlledComments.value = structuredClone(
          toRaw(controlledComments.value),
        );
        await nextTick();
        expect(management.comments.value).toEqual(undone);
        expect(adapter.editor.redo()).toBe(true);
        expect(adapter.editor.undo()).toBe(true);
        await nextTick();
        expect(management.comments.value).toEqual(undone);
        controlledComments.value = structuredClone(undone);
        await nextTick();
      }
      expect(controlledComments.value).toEqual(undone);

      const view =
        adapter.editorView.value ?? panic("Expected Vue canonical view");
      const committedDoc = view.state.doc;
      view.dom.dispatchEvent(
        new CompositionEvent("compositionstart", { bubbles: true }),
      );
      expect(adapter.editor.getCanonicalDocument).toThrow(
        "Composition must finish before taking a snapshot.",
      );
      // Every selection tick recomputes the comment projection while IME blocks snapshots.
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
      );
      stateTick.value += 1;
      controlledComments.value = [...undone];
      await nextTick();
      expect(management.comments.value).toEqual(undone);
      expect(adapter.editor.getCanonicalDocument).toThrow(
        "Composition must finish before taking a snapshot.",
      );
      view.dom.dispatchEvent(
        new CompositionEvent("compositionend", { bubbles: true }),
      );
      await new Promise((resolve) => setTimeout(resolve, 40));
      await nextTick();
      expect(view.state.doc.eq(committedDoc)).toBe(true);
      expect(
        adapter.editor.getCanonicalDocument()?.package.document.comments,
      ).toEqual(undone);

      const expected =
        adapter.editor.getCanonicalDocument() ??
        panic("Expected canonical comments model");
      for (const selective of [false, true]) {
        const saved = await adapter.save({ selective });
        if (!saved) panic("Expected saved canonical comments");
        const buffer = await saved.arrayBuffer();
        expect((await validateDocx(buffer)).valid).toBe(true);
        const reopened = await parseDocx(buffer, {
          preloadFonts: false,
          detectVariables: false,
        });
        expect(reopened.package.document.comments).toEqual(undone);
        expect(describePackageDifferences(expected, reopened)).toEqual({
          messages: [],
          omitted: 0,
        });
      }
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  },
);

test.each([
  "in-place resolution",
  "in-place content",
  "during composition",
] as const)(
  "Vue controlled comments apply a %s host change",
  async (change) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const bytes = await createDocx(
      createEmptyDocument({ initialText: "Comment anchor" }),
    );
    const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
      editor: null,
    };
    const controlledComments = ref<Comment[] | undefined>([]);
    const stateTick = ref(0);
    const app = createApp(
      defineComponent({
        setup() {
          const editor = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
          });
          holder.editor = editor;
          editor.editor.on("docChange", () => {
            stateTick.value += 1;
          });
          useCommentManagement({
            editor: editor.editor,
            editorView: editor.editorView,
            getDocument: editor.getDocument,
            author: () => "Reviewer",
            commentsProp: () => controlledComments.value,
            canonicalTick: stateTick,
            onCommentsChange: () => undefined,
            reLayout: () => undefined,
            readOnly: () => false,
            onReadOnlyEditAttempt: () => undefined,
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    const settle = async () => {
      await nextTick();
      await new Promise((resolve) => setTimeout(resolve, 80));
      await nextTick();
    };
    try {
      const adapter = holder.editor ?? panic("Expected Vue editor");
      await adapter.loadBuffer(bytes);
      stateTick.value += 1;
      await nextTick();
      const created = adapter.editor.applyCanonicalComment({
        type: "create",
        text: "Review this",
        author: "Reviewer",
        anchor: { kind: "selection", from: 1, to: 8, story: "main" },
      });
      if (created?.status !== "applied" || created.commentId === undefined)
        panic("Expected canonical comment creation");
      controlledComments.value = structuredClone(created.comments);
      await settle();
      const committed = () =>
        adapter.editor
          .getCanonicalDocument()
          ?.package.document.comments?.find(
            ({ id }) => id === created.commentId,
          );
      const hostComment = () =>
        controlledComments.value?.find(({ id }) => id === created.commentId) ??
        panic("Expected the host comment");

      switch (change) {
        case "in-place resolution":
          hostComment().done = true;
          await settle();
          expect(committed()?.done).toBe(true);
          break;
        case "in-place content": {
          const paragraph = hostComment().content[0];
          const run =
            paragraph?.type === "paragraph" ? paragraph.content[0] : undefined;
          const text = run?.type === "run" ? run.content[0] : undefined;
          if (text?.type !== "text") panic("Expected comment text");
          text.text = "Changed in place";
          await settle();
          expect(committed()?.content).toEqual(hostComment().content);
          break;
        }
        case "during composition": {
          const view =
            adapter.editorView.value ?? panic("Expected Vue canonical view");
          view.dispatch(
            view.state.tr.setSelection(TextSelection.create(view.state.doc, 9)),
          );
          view.dom.dispatchEvent(
            new CompositionEvent("compositionstart", { bubbles: true }),
          );
          view.dispatch(
            view.state.tr.insertText("x", 9, 9).setMeta("composition", 1),
          );
          const requested = structuredClone(
            toRaw(controlledComments.value) ?? [],
          );
          const resolved =
            requested.find(({ id }) => id === created.commentId) ??
            panic("Expected comment");
          resolved.done = true;
          controlledComments.value = requested;
          await nextTick();
          // Deferred while composing; the host does not change the value again.
          expect(
            adapter.editor.getCanonicalComments()?.at(0)?.done,
          ).toBeFalsy();
          view.dom.dispatchEvent(
            new CompositionEvent("compositionend", { bubbles: true }),
          );
          await settle();
          expect(committed()?.done).toBe(true);
          break;
        }
        default:
          change satisfies never;
      }
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  },
);

test.each([
  { source: "provided", author: "Vue reviewer" },
  { source: "omitted", author: "User" },
])(
  "Vue canonical stories with $source author share history and save headers, first-page footer, notes and section properties",
  async (fixture) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    const notes = document.createElement("div");
    document.body.append(container, hidden, pages, notes);
    const errors: Error[] = [];
    const editorMode = shallowRef<"editing" | "suggesting" | "viewing">(
      "editing",
    );
    const author = shallowRef(fixture.author);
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
            editorMode,
            ...(fixture.source === "provided" ? { author } : {}),
            featureFlags: () => ({ selectiveSave: true }),
            onError: (error) => errors.push(error),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const adapter = holder.editor ?? panic("Expected mounted Vue editor");
      const source =
        createEmptyHeaderFooter(
          createEmptyDocument({ initialText: "Body" }),
          "header",
          false,
        ) ?? panic("Expected document with header");
      const rId = itemAt([...(source.package.headers?.keys() ?? [])], 0);
      await adapter.loadBuffer(await createDocx(source));
      editorMode.value = "suggesting";
      await nextTick();
      const bodyView =
        adapter.editorView.value ?? panic("Expected canonical body view");
      bodyView.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "!",
        }),
      );
      let foundSuggestion = false;
      bodyView.state.doc.descendants((node) => {
        if (
          node.isText &&
          node.marks.some((mark) => mark.attrs["author"] === fixture.author)
        ) {
          foundSuggestion = true;
        }
      });
      expect(foundSuggestion).toBe(true);
      const header =
        adapter.getHeaderFooterView(rId) ??
        panic("Expected canonical header view");
      expect(
        header.state.doc.eq(
          adapter.editor.getCanonicalStoryProjection({ kind: "header", rId }) ??
            panic("Expected header projection"),
        ),
      ).toBe(true);
      header.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "Header",
        }),
      );
      expect(errors).toEqual([]);
      expect(header.state.doc.textContent).toBe("Header");
      expect(adapter.isDirty.value).toBe(true);
      expect(
        adapter.editor.applyCanonicalStoryHistory({
          view: header,
          story: { kind: "header", rId },
          direction: "undo",
        }),
      ).toBe(true);
      expect(header.state.doc.textContent).toBe("");
      expect(
        adapter.editor.applyCanonicalStoryHistory({
          view: header,
          story: { kind: "header", rId },
          direction: "redo",
        }),
      ).toBe(true);
      expect(header.state.doc.textContent).toBe("Header");

      const beforeFooter =
        adapter.getDocument() ?? panic("Expected canonical document");
      const footerOp = createCanonicalHeaderFooterOperation({
        document: beforeFooter,
        position: "footer",
        referenceType: "first",
      });
      expect(adapter.editor.applyCanonicalOperations([footerOp])).toBe(true);
      const footer =
        adapter.getHeaderFooterView(footerOp.story.rId) ??
        panic("Expected first-page footer view");
      footer.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "First footer",
        }),
      );
      expect(footer.state.doc.textContent).toBe("First footer");

      const beforeNote =
        adapter.getDocument() ?? panic("Expected canonical document");
      const paragraph = beforeNote.package.document.content.at(0);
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
                beforeNote,
              ),
            },
          },
        ]),
      ).toBe(true);
      adapter.openNoteStory({ kind: "footnote", noteId: 1 });
      const note =
        adapter.getActiveNoteView() ??
        panic("Expected canonical footnote view");
      note.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "Note",
        }),
      );
      expect(note.state.doc.textContent).toBe("Note");
      expect(
        adapter.editor.applyCanonicalStoryHistory({
          view: note,
          story: { kind: "footnote", id: 1 },
          direction: "undo",
        }),
      ).toBe(true);
      expect(note.state.doc.textContent).toBe("");
      expect(
        adapter.editor.applyCanonicalStoryHistory({
          view: note,
          story: { kind: "footnote", id: 1 },
          direction: "redo",
        }),
      ).toBe(true);
      expect(note.state.doc.textContent).toBe("Note");

      const controls = usePageSetupControls({
        editorView: adapter.editorView,
        getDocument: adapter.getDocument,
        readOnly: shallowRef(false),
        stateTick: shallowRef(0),
        reLayout: adapter.reLayout,
        onChange: () => panic("Canonical section writes must use the journal"),
        applySectionProperties: (properties) => {
          const result =
            adapter.editor.applyCanonicalSectionProperties(properties);
          if (result === null) return "unhandled";
          return result.status;
        },
      });
      controls.handlePageSetupApply({
        marginLeft: 720,
        footnotePr: { numStart: 2 },
      });
      const canonical =
        adapter.getDocument() ?? panic("Expected canonical document");
      expect(
        canonical.package.document.finalSectionProperties?.marginLeft,
      ).toBe(720);
      expect(canonical.package.document.finalSectionProperties?.titlePg).toBe(
        true,
      );
      expect(adapter.editor.undo()).toBe(true);
      expect(
        adapter.getDocument()?.package.document.finalSectionProperties
          ?.marginLeft,
      ).not.toBe(720);
      expect(adapter.editor.redo()).toBe(true);
      expect(
        adapter.getDocument()?.package.document.finalSectionProperties
          ?.marginLeft,
      ).toBe(720);
      const saved = await adapter.save();
      if (!saved) panic("Expected canonical story save");
      const reopened = await parseDocx(await saved.arrayBuffer(), {
        preloadFonts: false,
        detectVariables: false,
      });
      expect(reviewDifferences(canonical, reopened)).toEqual({
        messages: [],
        omitted: 0,
      });
      expect(reopened.package.document.content).toEqual(
        canonical.package.document.content,
      );
      expect(reopened.package.document.finalSectionProperties).toEqual(
        canonical.package.document.finalSectionProperties,
      );
      expect([...(reopened.package.headers?.keys() ?? [])].sort()).toEqual(
        [...(canonical.package.headers?.keys() ?? [])].sort(),
      );
      expect([...(reopened.package.footers?.keys() ?? [])].sort()).toEqual(
        [...(canonical.package.footers?.keys() ?? [])].sort(),
      );
      for (const [identity, part] of canonical.package.headers ?? []) {
        expect(
          canonicalReviewBlocks(
            reopened.package.headers?.get(identity)?.content ?? [],
          ),
        ).toEqual(canonicalReviewBlocks(part.content));
      }
      for (const [identity, part] of canonical.package.footers ?? []) {
        expect(
          canonicalReviewBlocks(
            reopened.package.footers?.get(identity)?.content ?? [],
          ),
        ).toEqual(canonicalReviewBlocks(part.content));
      }
      expect((reopened.package.footnotes ?? []).map(({ id }) => id)).toEqual(
        (canonical.package.footnotes ?? []).map(({ id }) => id),
      );
      for (const part of canonical.package.footnotes ?? []) {
        expect(
          canonicalReviewBlocks(
            reopened.package.footnotes?.find(({ id }) => id === part.id)
              ?.content ?? [],
          ),
        ).toEqual(canonicalReviewBlocks(part.content));
      }
      expect(adapter.isDirty.value).toBe(false);
      expect(
        adapter.editor.applyCanonicalOperations(
          removeCanonicalHeaderFooterOperations({
            document: canonical,
            position: "header",
            rId,
          }),
        ),
      ).toBe(true);
      const withoutHeader = await adapter.save();
      if (!withoutHeader) panic("Expected saved header removal");
      const removed = await parseDocx(await withoutHeader.arrayBuffer(), {
        preloadFonts: false,
        detectVariables: false,
      });
      expect(removed.package.headers?.has(rId) ?? false).toBe(false);
      expect(
        removed.package.document.finalSectionProperties?.headerReferences ?? [],
      ).toEqual([]);
      expect(errors).toHaveLength(2);
      for (const error of errors) {
        expect(error).toBeInstanceOf(CanonicalSaveDiagnosticError);
        if (!(error instanceof CanonicalSaveDiagnosticError))
          panic("Expected typed save diagnostic");
        expect(error.diagnostic).toEqual({
          type: "selectiveSaveRefused",
          part: "word/document.xml",
        });
      }
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
      notes.remove();
    }
  },
);

test.each(CANONICAL_SAVE_SEEDS)(
  "generated canonical history %s saves independently of PM trackers",
  async (seed) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const errors: Error[] = [];
    const flags = {
      selectiveSave: true,
      selectiveSaveMaxBytes: seed % 2 === 0 ? undefined : 1,
    };
    let callbackCount = 0;
    const holder: { editor: ReturnType<typeof useDocxEditor> | null } = {
      editor: null,
    };
    const app = createApp(
      defineComponent({
        setup() {
          holder.editor = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            featureFlags: () => flags,
            onError: (error) => errors.push(error),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const adapter = holder.editor ?? panic("Expected Vue adapter");
      const bytes = await createDocx(canonicalSaveFixture(seed));
      await adapter.loadBuffer(bytes);
      const api = adapter.editor;
      const view =
        adapter.editorView.value ?? panic("Expected canonical body view");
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
      // A paragraph untouched since the last save keeps that save's bytes.
      let previousSave: ArrayBuffer = bytes;
      for (const [index, operations] of canonicalSaveSequence(seed).entries()) {
        const before = adapter.getDocument();
        expect(api.applyCanonicalOperations(operations)).toBe(true);
        const canonical =
          adapter.getDocument() ?? panic("Expected canonical snapshot");
        expect(api.undo()).toBe(true);
        expect(adapter.getDocument()).toEqual(before);
        expect(api.redo()).toBe(true);
        expect(adapter.getDocument()).toEqual(canonical);
        // The save reads the session's journal: the canonical view carries no
        // paragraph change tracker.
        expect(paragraphChangeTrackerKey.getState(view.state)).toBeUndefined();
        const changedIds = new Set(
          api.captureCanonicalSave()?.changedBlockIds ??
            panic("Expected canonical save capture"),
        );
        expect(changedIds.has(untouchedId)).toBe(false);
        const saved = await adapter.save({ selective: index % 2 === 0 });
        if (!saved) panic("Expected generated canonical save");
        const savedBytes = await saved.arrayBuffer();
        const reopened = await parseDocx(savedBytes, {
          preloadFonts: false,
          detectVariables: false,
        });
        expect(describePackageDifferences(canonical, reopened)).toEqual({
          messages: [],
          omitted: 0,
        });
        for (const paraId of baselineParagraphs.keys()) {
          if (!changedIds.has(paraId))
            expect(await canonicalSaveParagraphXml(savedBytes, paraId)).toBe(
              await canonicalSaveParagraphXml(previousSave, paraId),
            );
        }
        expect(api.undo()).toBe(true);
        expect(adapter.getDocument()).toEqual(before);
        expect(api.redo()).toBe(true);
        const diagnostics: SaveDiagnostic[] = [];
        const errorsBeforeSerialization = errors.length;
        const repeated = await api.getDocx({
          mode: index % 2 === 0 ? "full" : "prefer-selective",
          onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
        });
        expect(errors.length).toBe(errorsBeforeSerialization);
        callbackCount += diagnostics.length;
        for (const diagnostic of diagnostics) {
          expect(diagnostic).toEqual({
            type: "selectiveSaveRefused",
            part: "word/document.xml",
          });
        }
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
              await canonicalSaveParagraphXml(savedBytes, paraId),
            );
        }
        previousSave = savedBytes;
      }
      const captured =
        api.captureCanonicalSave() ?? panic("Expected save snapshot");
      const pendingSave = adapter.save({ selective: false });
      expect(api.updateCanonicalInputLifecycle("beginComposition")).toBe(true);
      expect(api.isCanonicalSaveCurrent(captured.version)).toBe(false);
      const capturedSave = await pendingSave;
      if (!capturedSave)
        panic("Expected captured save during later composition");
      const capturedBytes = await capturedSave.arrayBuffer();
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
      if (seed % 2 !== 0) {
        expect(errors.length).toBeGreaterThan(0);
        expect(callbackCount).toBeGreaterThan(0);
      }
      for (const error of errors) {
        expect(error).toBeInstanceOf(CanonicalSaveDiagnosticError);
        if (!(error instanceof CanonicalSaveDiagnosticError))
          panic("Expected typed save diagnostic");
        expect(error.diagnostic).toEqual({
          type: "selectiveSaveRefused",
          part: "word/document.xml",
        });
      }
      // The prior sequence began composition after capture; also cover capture during composition.
      const errorsBeforeComposition = errors.length;
      expect(api.updateCanonicalInputLifecycle("beginComposition")).toBe(true);
      expect(await adapter.save()).toBeNull();
      expect(await api.getDocx()).toBeNull();
      const compositionErrors = errors.slice(errorsBeforeComposition);
      expect(compositionErrors).toHaveLength(2);
      for (const error of compositionErrors) {
        expect(error).toBeInstanceOf(CanonicalSessionError);
        if (!(error instanceof CanonicalSessionError))
          panic("Expected composition save refusal");
        expect(error.ground).toEqual({ condition: "composing" });
        expect(error.reason).toBe("refused");
      }
      expect(api.updateCanonicalInputLifecycle("endComposition")).toBe(true);
      expect(api.captureCanonicalSave()?.document).toEqual(captured.document);
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  },
);

test.each(SERIALIZATION_PATH_CASES)(
  `Vue $kind reports the returned write path through save`,
  async (scenario) => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const errors: Error[] = [];
    const savedCallbacks: ArrayBuffer[] = [];
    let clears = 0;
    const holder: { adapter: ReturnType<typeof useDocxEditor> | null } = {
      adapter: null,
    };
    const app = createApp(
      defineComponent({
        setup() {
          holder.adapter = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            featureFlags: scenario.flags,
            onError: (error) => errors.push(error),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const adapter = holder.adapter ?? panic("Expected Vue composable");
      const model = serializationPathSource();
      if (scenario.source === "package")
        await adapter.loadBuffer(await createDocx(model));
      else adapter.loadDocument(model);
      expect(
        adapter.editor.applyCanonicalOperations([
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: "main", blockId: "12345678", offset: 1 },
            text: "x",
            runProps: "inherit",
          },
        ]),
      ).toBe(true);
      const paths: FolioDocxSerializationPath[] = [];
      const declines: SelectiveSaveDecline[] = [];
      const diagnostics: SaveDiagnostic[] = [];
      const saved = await saveDocumentForHost(
        {
          saveDocument: adapter.save,
          clearCommentsDirty: () => {
            clears += 1;
          },
          onSave: (buffer) => savedCallbacks.push(buffer),
        },
        {
          selective: scenario.mode !== "full",
          onSerializationPath: (path) => paths.push(path),
          onSelectiveDecline: (decline) => declines.push(decline),
          onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
        },
      );
      if (!saved) panic("Expected saved Vue package");
      expect(paths).toEqual([scenario.expectedPath]);
      expect(declines).toEqual(scenario.expectedDeclines);
      expect(diagnostics).toEqual(
        scenario.kind === "declined"
          ? [CANONICAL_SAVE_FALLBACK_DIAGNOSTIC]
          : [],
      );
      expect(errors).toEqual([]);
      expect(savedCallbacks).toEqual([saved]);
      expect(clears).toBe(1);
      const reopened = await parseDocx(saved, { preloadFonts: false });
      expect(reopened.package.document.content.at(0)).toMatchObject({
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text: "Bxody" }] }],
      });
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  },
);

for (const callback of [
  "onSerializationPath",
  "onSelectiveDecline",
  "onDiagnostic",
] as const)
  test(`Vue ${callback} failure leaves the edited snapshot unsaved`, async () => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const errors: Error[] = [];
    let saves = 0;
    let clears = 0;
    const holder: { adapter: ReturnType<typeof useDocxEditor> | null } = {
      adapter: null,
    };
    const scenario =
      SERIALIZATION_PATH_CASES.find((item) => item.kind === "declined") ??
      panic("Missing refusal case");
    const app = createApp(
      defineComponent({
        setup() {
          holder.adapter = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            featureFlags: scenario.flags,
            onError: (error) => errors.push(error),
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    const declines: SelectiveSaveDecline[] = [];
    try {
      const adapter = holder.adapter ?? panic("Expected Vue editor");
      await adapter.loadBuffer(await createDocx(serializationPathSource()));
      expect(
        adapter.editor.applyCanonicalOperations([
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: "main", blockId: "12345678", offset: 1 },
            text: "x",
            runProps: "inherit",
          },
        ]),
      ).toBe(true);
      expect(adapter.isDirty.value).toBe(true);
      expect(
        await saveDocumentForHost(
          {
            saveDocument: adapter.save,
            clearCommentsDirty: () => {
              clears += 1;
            },
            onSave: () => {
              saves += 1;
            },
          },
          {
            onDiagnostic: () => {},
            onSelectiveDecline: (decline) => declines.push(decline),
            [callback]: () => {
              panic("Host save callback failed");
            },
          },
        ),
      ).toBeNull();
      expect(errors).toHaveLength(1);
      expect(errors.at(0)?.message).toBe("Host save callback failed");
      expect(saves).toBe(0);
      expect(clears).toBe(0);
      expect(adapter.isDirty.value).toBe(true);
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  });

for (const operation of ["save", "getDocx"] as const)
  test(`Vue host tripwire exceptions propagate after ${operation}`, async () => {
    const container = document.createElement("div");
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(container, hidden, pages);
    const errors: Error[] = [];
    let comparisons = 0;
    const paths: FolioDocxSerializationPath[] = [];
    const holder: { adapter: ReturnType<typeof useDocxEditor> | null } = {
      adapter: null,
    };
    const app = createApp(
      defineComponent({
        setup() {
          holder.adapter = useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            featureFlags: {
              selectiveSave: true,
              selectiveSaveTripwire: true,
            },
            onError: (error) => errors.push(error),
            onSelectiveSaveTripwire: () => {
              comparisons += 1;
              panic("Host tripwire failed");
            },
          });
          return () => h("div");
        },
      }),
    );
    app.mount(container);
    try {
      const adapter = holder.adapter ?? panic("Expected Vue editor");
      await adapter.loadBuffer(await createDocx(serializationPathSource()));
      expect(
        adapter.editor.applyCanonicalOperations([
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: "main", blockId: "12345678", offset: 1 },
            text: "x",
            runProps: "inherit",
          },
        ]),
      ).toBe(true);
      await expect(
        operation === "save"
          ? adapter.save({ onSerializationPath: (path) => paths.push(path) })
          : adapter.editor.getDocx({
              onSerializationPath: (path) => paths.push(path),
            }),
      ).rejects.toThrow("Host tripwire failed");
      expect(comparisons).toBe(1);
      expect(paths).toEqual(["selective"]);
      expect(errors).toEqual([]);
      expect(adapter.isDirty.value).toBe(operation === "getDocx");
    } finally {
      app.unmount();
      container.remove();
      hidden.remove();
      pages.remove();
    }
  });

test("a late password success from the callback cannot replace the next file", async () => {
  const fixture = await delayedPasswordFixture();
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(hidden, pages);
  const scope = effectScope();
  const reasons: string[] = [];
  const errors: Error[] = [];
  const signals: AbortSignal[] = [];
  try {
    const editor =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          onError: (e) => errors.push(e),
          requestPassword: ({ reason, signal }) => {
            signals.push(signal);
            reasons.push(reason);
            if (reason === "required") return "wrong";
            if (reason === "incorrect") return "slow";
            return Promise.resolve(fixture.secret);
          },
        }),
      ) ?? panic("Expected editor");
    const load = editor.loadBuffer(fixture.locked);
    await fixture.started;
    expect(reasons).toEqual(["required", "incorrect", "timeout"]);
    await editor.loadBuffer(fixture.next);
    expect(signals.every((signal) => signal.aborted)).toBe(true);
    await fixture.finish();
    await load;
    await nextTick();
    expect(editor.editorView.value?.state.doc.textContent).toBe("New document");
    expect(editor.editorView.value?.editable).toBe(true);
    expect(errors).toEqual([]);
  } finally {
    fixture.dispose();
    scope.stop();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("password review: clearing preserves a host prompt and a new password aborts it", async () => {
  const fixture = await delayedPasswordFixture();
  const scope = effectScope();
  const password = ref<string | undefined>("wrong");
  const signals: AbortSignal[] = [];
  const answer = Promise.withResolvers<string>();
  const prompted = Promise.withResolvers<void>();
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(hidden, pages);
  try {
    const editor =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          requestPassword: ({ signal }) => {
            signals.push(signal);
            prompted.resolve();
            return answer.promise;
          },
        }),
      ) ?? panic("Expected editor");
    const load = editor.loadBuffer(fixture.locked);
    await prompted.promise;
    password.value = undefined;
    await nextTick();
    expect(signals.at(0)?.aborted).toBe(false);
    expect(fixture.open).toHaveBeenCalledTimes(1);
    password.value = fixture.secret;
    await nextTick();
    expect(signals.at(0)?.aborted).toBe(true);
    await fixture.started;
    answer.resolve("wrong");
    await fixture.finish();
    await load;
    await fixture.open.mock.results.at(-1)?.value;
    await nextTick();
    expect(fixture.open).toHaveBeenCalledTimes(2);
    expect(editor.editorView.value?.state.doc.textContent).toBe(
      "Previous protected file",
    );
  } finally {
    scope.stop();
    answer.resolve("wrong");
    fixture.dispose();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("password never appears in logs, errors, storage, or room messages", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const password = ref<string>();
  const requestPassword =
    shallowRef<
      (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>
    >();
  const errors: Error[] = [];
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          requestPassword: (request) =>
            requestPassword.value ? requestPassword.value(request) : null,
          onError: (error) => errors.push(error),
        });
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkPasswordNoLeakage({
      errors,
      flush: async (work) => {
        await work();
        await nextTick();
      },
      render: async (input, options) => {
        requestPassword.value = options?.requestPassword;
        password.value = options?.password;
        buffer.value = input;
        await nextTick();
      },
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("wrong password, cancel, and file change preserve unsaved typing, selection, and undo", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const password = ref<string>();
  const requestPassword =
    shallowRef<
      (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>
    >();
  const holder: { editor?: ReturnType<typeof useDocxEditor> } = {};
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          requestPassword: (request) =>
            requestPassword.value ? requestPassword.value(request) : null,
        });
        holder.editor = editor;
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkPasswordPreservesEditingState({
      flush: async (work) => {
        await work();
        await nextTick();
      },
      render: async (input, options) => {
        requestPassword.value = options?.requestPassword;
        password.value = options?.password;
        buffer.value = input;
        await nextTick();
      },
      view: () =>
        holder.editor?.editorView.value ?? panic("Expected editor view"),
      undo: async () => {
        holder.editor?.editor.undo();
        await nextTick();
      },
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("repeating wrong password callback stops immediately on a new source", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const password = ref<string>();
  const requestPassword =
    shallowRef<
      (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>
    >();
  const holder: { editor?: ReturnType<typeof useDocxEditor> } = {};
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          requestPassword: (request) =>
            requestPassword.value ? requestPassword.value(request) : null,
        });
        holder.editor = editor;
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkRepeatingWrongPasswordStopsOnSourceChange({
      flush: async (work) => {
        await work();
        await nextTick();
      },
      render: async (input, options) => {
        requestPassword.value = options?.requestPassword;
        password.value = options?.password;
        buffer.value = input;
        await nextTick();
      },
      view: () =>
        holder.editor?.editorView.value ?? panic("Expected editor view"),
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("corrupt plain file sets parseError even when a protected document is open", async () => {
  const fixture = await delayedPasswordFixture();
  const scope = effectScope();
  const password = ref<string | undefined>(fixture.secret);
  const errors: Error[] = [];
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(hidden, pages);
  try {
    const editor =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          onError: (error) => errors.push(error),
        }),
      ) ?? panic("Expected editor");
    const first = editor.loadBuffer(fixture.locked);
    await fixture.started;
    await fixture.finish();
    await first;
    expect(editor.isReady.value).toBe(true);
    expect(editor.parseError.value).toBeNull();
    await editor.loadBuffer(new ArrayBuffer(4));
    expect(errors).toHaveLength(1);
    expect(editor.isReady.value).toBe(false);
    expect(editor.parseError.value).toBeTruthy();
  } finally {
    scope.stop();
    fixture.dispose();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("two editors on one page: cancelling a password prompt in one leaves the other untouched", async () => {
  const fixture = await delayedPasswordFixture();
  const scope = effectScope();
  const hiddenA = document.createElement("div");
  const pagesA = document.createElement("div");
  const hiddenB = document.createElement("div");
  const pagesB = document.createElement("div");
  document.body.append(hiddenA, pagesA, hiddenB, pagesB);
  const signalsB: AbortSignal[] = [];
  const answerB = Promise.withResolvers<string | null>();
  const promptedB = Promise.withResolvers<void>();
  try {
    const editorA =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(hiddenA),
          pagesContainer: shallowRef(pagesA),
          requestPassword: () => null,
        }),
      ) ?? panic("Expected editor A");
    const editorB =
      scope.run(() =>
        useDocxEditor({
          hiddenContainer: shallowRef(hiddenB),
          pagesContainer: shallowRef(pagesB),
          requestPassword: ({ signal }) => {
            signalsB.push(signal);
            promptedB.resolve();
            return answerB.promise;
          },
        }),
      ) ?? panic("Expected editor B");
    await editorA.loadBuffer(fixture.previous);
    await editorB.loadBuffer(fixture.next);
    expect(editorA.editorView.value?.state.doc.textContent).toBe(
      "Earlier work",
    );
    expect(editorB.editorView.value?.state.doc.textContent).toBe(
      "New document",
    );
    const loadB = editorB.loadBuffer(fixture.other);
    await promptedB.promise;
    await editorA.loadBuffer(fixture.locked);
    expect(editorA.editorView.value?.state.doc.textContent).toBe(
      "Earlier work",
    );
    expect(signalsB.at(0)?.aborted).toBe(false);
    expect(editorB.editorView.value?.state.doc.textContent).toBe(
      "New document",
    );
    answerB.resolve(null);
    await loadB;
  } finally {
    answerB.resolve(null);
    scope.stop();
    fixture.dispose();
    hiddenA.remove();
    pagesA.remove();
    hiddenB.remove();
    pagesB.remove();
  }
}, 15000);

test("same wrong password stops after 5 repeated attempts and a different password resets the count", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const password = ref<string>();
  const requestPassword =
    shallowRef<
      (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>
    >();
  const errors: Error[] = [];
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          password,
          requestPassword: (request) =>
            requestPassword.value ? requestPassword.value(request) : null,
          onError: (error) => errors.push(error),
        });
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkRepeatedWrongPasswordCap({
      errors,
      flush: async (work) => {
        await work();
        await nextTick();
      },
      render: async (input, options) => {
        requestPassword.value = options?.requestPassword;
        password.value = options?.password;
        buffer.value = input;
        await nextTick();
      },
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test("decryption failure keeps open document and reports DECRYPTION_FAILED", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const buffer = shallowRef<ArrayBuffer | null>(null);
  const requestPassword =
    shallowRef<
      (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>
    >();
  const errors: Error[] = [];
  const holder: { editor?: ReturnType<typeof useDocxEditor> } = {};
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
          requestPassword: (request) =>
            requestPassword.value ? requestPassword.value(request) : null,
          onError: (error) => errors.push(error),
        });
        holder.editor = editor;
        useDocumentLifecycle({
          documentBuffer: () => buffer.value,
          document: () => null,
          loadDocumentBuffer: editor.loadBuffer,
          loadDocument: editor.loadDocument,
          sidebarAutoOpenedRef: ref(false),
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await checkDecryptionChunkFailure({
      errors,
      flush: async (work) => {
        await work();
        await nextTick();
      },
      render: async (input, options) => {
        requestPassword.value = options?.requestPassword;
        buffer.value = input;
        await nextTick();
      },
      view: () =>
        holder.editor?.editorView.value ?? panic("Expected editor view"),
    });
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
}, 15000);

test.each([
  { opened: "open", kind: "plain" },
  { opened: "open", kind: "protected" },
  { opened: "no", kind: "plain" },
  { opened: "no", kind: "protected" },
] as const)(
  "cancelLoad settles a $kind load with $opened document",
  async ({ opened, kind }) => {
    const fixture = await delayedPasswordFixture();
    const scope = effectScope();
    const hidden = document.createElement("div");
    const pages = document.createElement("div");
    document.body.append(hidden, pages);
    const answer = Promise.withResolvers<string | null>();
    const prompted = Promise.withResolvers<void>();
    try {
      const editor =
        scope.run(() =>
          useDocxEditor({
            hiddenContainer: shallowRef(hidden),
            pagesContainer: shallowRef(pages),
            requestPassword: () => {
              prompted.resolve();
              return answer.promise;
            },
          }),
        ) ?? panic("Expected editor");
      const isOpen = opened === "open";
      if (isOpen) {
        await editor.loadBuffer(fixture.previous);
        expect(editor.isReady.value).toBe(true);
      }
      const load = editor.loadBuffer(
        kind === "plain" ? fixture.next : fixture.locked,
      );
      if (kind === "protected") await prompted.promise;
      editor.cancelLoad();
      const settled = () => [editor.isReady.value, editor.loadCancelled.value];
      expect(settled()).toEqual([isOpen, !isOpen]);
      answer.resolve(fixture.secret);
      await load;
      expect(settled()).toEqual([isOpen, !isOpen]);
      // Nothing is left to cancel.
      editor.cancelLoad();
      expect(settled()).toEqual([isOpen, !isOpen]);
      expect(editor.editorView.value?.state.doc.textContent).toBe(
        isOpen ? "Earlier work" : undefined,
      );
    } finally {
      answer.resolve(null);
      scope.stop();
      fixture.dispose();
      hidden.remove();
      pages.remove();
    }
  },
  15000,
);
