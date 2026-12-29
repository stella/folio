import { GlobalRegistrator } from "@happy-dom/global-registrator";
import { panic } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";
import * as fc from "fast-check";
import { Fragment, type Node as PMNode, Slice } from "prosemirror-model";
import {
  AllSelection,
  type Command,
  EditorState,
  NodeSelection,
  Plugin,
  TextSelection,
} from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import * as documentOps from "@stll/docx-core/ops";
import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";

import { assertExactModel } from "../../../../test/exactModel";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { requireMarkType } from "../../../../test/schemaTypes";
import { editorAccess } from "../../typecheck/protectedAccess.typecheck";
import { createSuggestionModePlugin } from "../__tests__/reference-editor/suggestionMode";
import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import type { FolioDocumentOperationStory } from "../document-operations";
import { parseDocx } from "../docx/parser";
import { protectDocument } from "../docx/protectedDocument";
import { createDocx } from "../docx/rezip";
import { isViewStatePlugin } from "../internal/viewStatePlugins";
import {
  editingFontContextOf,
  editingFontFamily,
} from "../layout-bridge/convert/editingFont";
import { withCanonicalCommand } from "../prosemirror/canonicalCommands";
import { pasteWithoutFormatting } from "../prosemirror/commands/pastePlainText";
import { expectCommentRangeBoundaryAttrs } from "../prosemirror/commentRangeBoundaryAttrs";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { insertTableOfContentsInView } from "../prosemirror/insertOperations";
import {
  aiCitationDecorationsKey,
  createAICitationDecorationsPlugin,
  setAICitationsMeta,
} from "../prosemirror/plugins/aiCitationDecorations";
import {
  aiSuggestionDecorationsKey,
  createAISuggestionDecorationsPlugin,
  setAISuggestionsMeta,
} from "../prosemirror/plugins/aiSuggestionDecorations";
import {
  createTemplateDirectivesPlugin,
  getTemplateDirectives,
  templateDirectivesKey,
} from "../prosemirror/plugins/templateDirectives";
import {
  createTemplatePreviewValuesPlugin,
  setTemplatePreviewValues,
  templatePreviewValuesKey,
} from "../prosemirror/plugins/templatePreviewValues";
import {
  getTemplateSlashMenu,
  templateSlashMenuKey,
  templateSlashMenuPlugin,
  type TemplateSlashMenuState,
} from "../prosemirror/plugins/templateSlashMenu";
import { singletonManager } from "../prosemirror/schema";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { CanonicalCommentRequest } from "../types/canonicalComments";
import type { Document, Paragraph, ParagraphContent } from "../types/document";
import { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import { createEmptyDocument } from "../utils/createDocument";
import { resolveCanonicalReviewRange } from "./canonicalReview";
import { createFolioEditor } from "./folioEditor";
import { createFolioEditorEmitter } from "./folioEditorEvents";
import { createHeaderFooterEditorManager } from "./headerFooterEditorManager";
import {
  createHiddenEditorClipboardHandlers,
  createHiddenEditorManager,
  createHiddenEditorState,
  type HiddenEditorManagerDeps,
  type HiddenProseMirrorRemoteSelection,
} from "./hiddenEditorManager";
import { createNoteEditorManager } from "./noteEditorManager";

// A real DOM-backed EditorView cannot be constructed in this headless test
// environment (repo convention; see hiddenEditorApi.test.ts). These tests cover
// the lifecycle guards that run before any EditorView exists, plus the
// slice-2a API composition that shares the manager's view owner.

type Spy = { calls: number };

type DepsOverrides = Partial<HiddenEditorManagerDeps>;

const makeDeps = (overrides: DepsOverrides = {}) => {
  const spies = {
    onTransaction: { calls: 0 },
    onCanonicalCompositionLayout: { calls: 0 },
    onSelectionChange: { calls: 0 },
    onKeyDown: { calls: 0 },
    onCopy: { calls: 0 },
    onCut: { calls: 0 },
    onPaste: { calls: 0 },
    onReadOnlyEditAttempt: { calls: 0 },
    onEditorViewReady: { calls: 0 },
    onEditorViewDestroy: { calls: 0 },
    onRemoteSelectionsChange: { calls: 0 },
  } satisfies Record<string, Spy>;

  const deps: HiddenEditorManagerDeps = {
    getHost: () => null,
    getDocument: () => null,
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: () => false,
    getDocumentIdentity: () => "0",
    getDocumentContext: () => null,
    onTransaction: () => {
      spies["onTransaction"].calls += 1;
    },
    onCanonicalCompositionLayout: () => {
      spies["onCanonicalCompositionLayout"].calls += 1;
    },
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: (_state: EditorState) => {
      spies["onSelectionChange"].calls += 1;
    },
    onKeyDown: (_view: EditorView, _event: KeyboardEvent) => {
      spies["onKeyDown"].calls += 1;
      return false;
    },
    onCopy: () => {
      spies["onCopy"].calls += 1;
    },
    onCut: () => {
      spies["onCut"].calls += 1;
    },
    onPaste: () => {
      spies["onPaste"].calls += 1;
    },
    onReadOnlyEditAttempt: () => {
      spies["onReadOnlyEditAttempt"].calls += 1;
    },
    onEditorViewReady: (_view: EditorView) => {
      spies["onEditorViewReady"].calls += 1;
    },
    onEditorViewDestroy: () => {
      spies["onEditorViewDestroy"].calls += 1;
    },
    onRemoteSelectionsChange: (
      _selections: HiddenProseMirrorRemoteSelection[],
    ) => {
      spies["onRemoteSelectionsChange"].calls += 1;
    },
    ...overrides,
  };

  return { deps, spies };
};

const commentRangeBoundaryIds = (doc: PMNode): number[] => {
  const ids: number[] = [];
  doc.descendants((node) => {
    if (node.type.name === "commentRangeBoundary") {
      ids.push(expectCommentRangeBoundaryAttrs(node).marker.id);
    }
    return true;
  });
  return ids;
};

describe("createHiddenEditorManager", () => {
  test("starts with no view and uninitialized", () => {
    const { deps } = makeDeps();
    const manager = createHiddenEditorManager(deps);
    expect(manager.getView()).toBeNull();
    expect(manager.isInitialized()).toBe(false);
  });

  test("ensureView marks requested but creates nothing without a host", () => {
    const { deps, spies } = makeDeps({ getHost: () => null });
    const manager = createHiddenEditorManager(deps);
    manager.ensureView();
    expect(manager.isViewRequested()).toBe(true);
    expect(manager.getView()).toBeNull();
    expect(manager.isInitialized()).toBe(false);
    expect(spies["onEditorViewReady"].calls).toBe(0);
  });

  test("retryViewCreation does nothing until creation is requested", () => {
    const { deps, spies } = makeDeps({ getHost: () => null });
    const manager = createHiddenEditorManager(deps);
    manager.retryViewCreation();
    expect(manager.isViewRequested()).toBe(false);
    expect(manager.getView()).toBeNull();
    expect(spies["onEditorViewReady"].calls).toBe(0);
  });

  test("destroyView is a no-op without a view", () => {
    const { deps, spies } = makeDeps();
    const manager = createHiddenEditorManager(deps);
    manager.destroyView();
    expect(spies["onEditorViewDestroy"].calls).toBe(0);
  });

  test("syncExternalDocument is a no-op without a view", () => {
    const { deps, spies } = makeDeps();
    const manager = createHiddenEditorManager(deps);
    expect(() => {
      manager.syncExternalDocument();
    }).not.toThrow();
    expect(spies["onSelectionChange"].calls).toBe(0);
  });

  test("syncEditable is a no-op without a view", () => {
    const { deps } = makeDeps();
    const manager = createHiddenEditorManager(deps);
    expect(() => {
      manager.syncEditable();
    }).not.toThrow();
  });

  test("composes an API that shares the manager's (null) view owner", () => {
    const { deps } = makeDeps();
    const manager = createHiddenEditorManager(deps);
    expect(manager.api.getView()).toBeNull();
    expect(manager.api.getState()).toBeNull();
    expect(manager.api.getDocument()).toBeNull();
  });
});

type NotePasteRefusalOptions = { noteType?: string; occurrenceId: string };
const assertNotePasteRefusal = ({
  noteType,
  occurrenceId,
}: NotePasteRefusalOptions) => {
  const cases = (["canonical"] as const).flatMap((session) =>
    (["sup", "span"] as const).flatMap((tag) =>
      (["footnote", "endnote"] as const).map((kind) => ({
        session,
        tag,
        kind,
      })),
    ),
  );
  for (const { session, tag, kind } of cases) {
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Before" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      panic("Missing paste fixture paragraph");
    paragraph.paraId = "74000000";
    const refusals: { reason: string; ground: CanonicalRefusalGround }[] = [];
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getExtensionManager: () => singletonManager,
      onSessionRefusal: (reason, ground) => refusals.push({ reason, ground }),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("Missing paste fixture view");
      expect(refusals).toEqual([]);
      if (session === "canonical")
        expect(manager.api.getCanonicalDocument()).not.toBeNull();
      const before = view.state;
      const reference = document.createElement(tag);
      reference.className = `docx-${kind}-ref`;
      reference.dataset["id"] = "123";
      reference.dataset["noteOccurrence"] = occurrenceId;
      reference.dataset["noteType"] = noteType ?? kind;
      reference.textContent = "123";
      expect(() => view.pasteHTML(reference.outerHTML)).not.toThrow();
      expect(view.state.doc).toBe(before.doc);
      expect(refusals).toHaveLength(1);
      expect(refusals.at(0)?.ground).toEqual({
        condition: CANONICAL_CONDITION.invalidRequest,
      });
      expect(refusals.at(0)?.reason).toContain("attributed text occurrences");
    } finally {
      manager.destroyView();
      host.remove();
    }
  }
};

test(
  "external note attribution reaches paste refusal in both session modes without mutation",
  async () => {
    GlobalRegistrator.register();
    try {
      await assertProperty(
        fc.property(
          fc
            .stringMatching(/^[a-z]{1,12}$/u)
            .filter((kind) => kind !== "footnote" && kind !== "endnote"),
          (noteType) => {
            assertNotePasteRefusal({
              noteType,
              occurrenceId: "8bf05044-8197-4ca1-8207-600164d5dd24",
            });
            assertNotePasteRefusal({ occurrenceId: "" });
          },
        ),
        {
          numRuns: 20,
          id: "external note attribution reaches paste refusal in both session modes without mutation",
        },
      );
    } finally {
      GlobalRegistrator.unregister();
    }
  },
  propertyTestTimeout(5_000),
);

test(
  "blank note occurrence identities reach paste refusal without mutation",
  async () => {
    GlobalRegistrator.register();
    try {
      await assertProperty(
        fc.property(
          fc.array(fc.constantFrom(" ", "\t", "\r", "\n", "\u00a0", "\u2028"), {
            maxLength: 16,
          }),
          (characters) =>
            assertNotePasteRefusal({ occurrenceId: characters.join("") }),
        ),
        {
          numRuns: 20,
          id: "blank note occurrence identities reach paste refusal without mutation",
        },
      );
    } finally {
      GlobalRegistrator.unregister();
    }
  },
  propertyTestTimeout(5_000),
);

describe("createHiddenEditorClipboardHandlers", () => {
  test("reports editable copy, cut, and paste without consuming the events", () => {
    const { deps, spies } = makeDeps();
    const handlers = createHiddenEditorClipboardHandlers(deps);
    const event = { preventDefault: () => undefined };

    expect(handlers.copy()).toBe(false);
    expect(handlers.cut(undefined, event)).toBe(false);
    expect(handlers.paste(undefined, event)).toBe(false);
    expect(spies["onCopy"].calls).toBe(1);
    expect(spies["onCut"].calls).toBe(1);
    expect(spies["onPaste"].calls).toBe(1);
    expect(spies["onReadOnlyEditAttempt"].calls).toBe(0);
  });

  test("allows copy but refuses mutating clipboard events in read-only mode", () => {
    const { deps, spies } = makeDeps({ getReadOnly: () => true });
    const handlers = createHiddenEditorClipboardHandlers(deps);
    let prevented = 0;
    const event = {
      preventDefault: () => {
        prevented += 1;
      },
    };

    expect(handlers.copy()).toBe(false);
    expect(handlers.cut(undefined, event)).toBe(true);
    expect(handlers.paste(undefined, event)).toBe(true);
    expect(spies["onCopy"].calls).toBe(1);
    expect(spies["onCut"].calls).toBe(0);
    expect(spies["onPaste"].calls).toBe(0);
    expect(spies["onReadOnlyEditAttempt"].calls).toBe(2);
    expect(prevented).toBe(2);
  });
});

test("a protected document keeps the mounted editor read-only even when editing is requested", async () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Read" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  protectDocument(source);
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    onSessionRefusal: (_reason, ground) =>
      expect(ground.condition).toBe("notEditable"),
    getReadOnly: () => false,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("Expected body editor");
    expect(view.editable).toBe(false);
    const editor = createFolioEditor({
      getEditorApi: () => manager.api,
      getLayout: () => null,
      runLayout: () => {},
      emitter: createFolioEditorEmitter(),
    });
    editor.setSelection(1, 5);
    expect(view.state.selection.empty).toBe(false);
    const story = { story: "main", view } as const;
    const intent = { from: 1, to: 5, text: "Changed" };
    const calls: Record<string, () => unknown> = {
      getDocx: async () => expect(await editor.getDocx()).toBeNull(),
      markCanonicalSaved: () => editor.markCanonicalSaved(0),
      captureCanonicalSave: () =>
        expect(editor.captureCanonicalSave()).toBeNull(),
      isCanonicalSaveCurrent: () =>
        expect(editor.isCanonicalSaveCurrent(0)).toBe(false),
      observeCanonicalSaves: () =>
        expect(
          editor.observeCanonicalSaves({
            onCommit: () => panic("Unexpected save"),
            onError: () => panic("Unexpected save error"),
          }),
        ).toBeNull(),
      setCanonicalMode: () =>
        expect(
          editor.setCanonicalMode({ type: "suggesting", author: "Reviewer" }),
        ).toBe(false),
      applyCanonicalStoryHistory: () =>
        editor.applyCanonicalStoryHistory({ ...story, direction: "undo" }),
      updateCanonicalInputLifecycle: () =>
        expect(editor.updateCanonicalInputLifecycle("beginComposition")).toBe(
          false,
        ),
      applyCanonicalComment: () =>
        expect(
          editor.applyCanonicalComment({ type: "delete", id: 1 })?.status,
        ).toBe("refused"),
      applyCanonicalSectionProperties: () =>
        expect(editor.applyCanonicalSectionProperties({})?.status).toBe(
          "refused",
        ),
      applyCanonicalOperations: () =>
        expect(
          editor.applyCanonicalOperations([
            {
              type: "insertText",
              at: { story: "main", blockId: "12345678", offset: 0 },
              text: "edit",
              runProps: {},
            },
          ]),
        ).toBe(false),
      replaceCanonicalStoryText: () =>
        expect(editor.replaceCanonicalStoryText({ ...story, intent })).toBe(
          false,
        ),
      applyCanonicalStoryStructure: () =>
        expect(
          editor.applyCanonicalStoryStructure({ ...story, type: "split" }),
        ).toBe(false),
      cutCanonicalStory: () =>
        editor.cutCanonicalStory({
          ...story,
          event: new ClipboardEvent("cut"),
        }),
      pasteCanonicalStory: () =>
        editor.pasteCanonicalStory({
          ...story,
          event: new ClipboardEvent("paste"),
          slice: view.state.selection.content(),
        }),
      applyCanonicalDocumentOperations: () =>
        expect(
          editor.applyCanonicalDocumentOperations({
            undefinedReferences: "refuse",
            snapshot: createFolioAIEditSnapshot(view.state.doc),
            batch: {
              version: 1,
              mode: "direct",
              operations: [
                {
                  id: "public",
                  type: "replaceInBlock",
                  blockId: "12345678",
                  find: "Read",
                  replace: "End",
                },
              ],
            },
          })?.applied ?? [],
        ).toEqual([]),
      undoCanonicalDocumentOperations: () =>
        expect(
          editor.undoCanonicalDocumentOperations({
            type: "documentOperationUndo",
            id: "missing",
          })?.status,
        ).not.toBe("undone"),
      resolveCanonicalRevisions: () =>
        expect(editor.resolveCanonicalRevisions([1], "accept")).toBe(false),
      resolveCanonicalSuggestion: () =>
        expect(
          editor.resolveCanonicalSuggestion("s", "reject", "Reviewer"),
        ).toBe(false),
      executeCommand: () =>
        expect(
          editor.executeCommand((state, dispatch) => {
            dispatch?.(state.tr.insertText("changed"));
            return true;
          }),
        ).toBe(false),
      undo: () => editor.undo(),
      redo: () => editor.redo(),
      insertField: () =>
        expect(
          editor.insertField({ instruction: "PAGE", displayText: "1" }),
        ).toBe(false),
      updateFields: async () => expect(await editor.updateFields()).toBe(false),
      autocomplete: () => expect(editor.autocomplete.accept()).toBe(false),
    };
    const required = Object.entries(editorAccess)
      .filter(([, kind]) => kind === "edit" || kind === "save")
      .map(([key]) => key);
    expect(Object.keys(calls).sort()).toEqual(required.sort());
    const version = editor.getCanonicalCommittedVersion();
    for (const call of Object.values(calls)) {
      await call();
      expect(editor.getCanonicalCommittedVersion()).toEqual(version);
      expect(view.state.doc.textContent).toBe("Read");
    }
    expect(view.state.doc.textContent).toBe("Read");
    expect(manager.api.captureCanonicalSave()).toBeNull();
    expect(manager.api.isCanonicalSaveCurrent(0)).toBe(false);
    expect(manager.api.hasCanonicalPendingChanges()).toBe(false);
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});

for (const session of ["canonical"] as const) {
  for (const readOnly of [false, true]) {
    test(`${session} ${readOnly ? "read-only" : "editable"} view tells the host of clipboard events as legacy does`, () => {
      const releaseDom = acquireHarnessDom();
      const host = document.createElement("div");
      document.body.append(host);
      const source = createEmptyDocument({ initialText: "Start" });
      const paragraph = source.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
      paragraph.paraId = "12345678";
      const { deps, spies } = makeDeps({
        getHost: () => host,
        getDocument: () => source,
        getDocumentContext: () => source,
        getReadOnly: () => readOnly,
      });
      const manager = createHiddenEditorManager(deps);
      try {
        manager.ensureView();
        const view = manager.getView() ?? panic("Expected a body view");
        manager.api.setSelection(1);
        for (const kind of ["copy", "cut", "paste"] as const) {
          const event = new Event(kind, { bubbles: true, cancelable: true });
          // The pasted text the clipboard holds.
          Object.defineProperty(event, "clipboardData", {
            value: {
              types: ["text/plain"],
              files: [],
              getData: (type: string) => (type === "text/plain" ? "x" : ""),
            },
          });
          view.dom.dispatchEvent(event);
        }
        expect(spies["onCopy"].calls).toBe(1);
        expect(spies["onCut"].calls).toBe(readOnly ? 0 : 1);
        expect(spies["onPaste"].calls).toBe(readOnly ? 0 : 1);
        expect(spies["onReadOnlyEditAttempt"].calls).toBe(readOnly ? 2 : 0);
        // An editable view takes the paste; a read-only one refuses it.
        expect(view.state.doc.textContent).toBe(readOnly ? "Start" : "xStart");
      } finally {
        manager.destroyView();
        host.remove();
        releaseDom();
      }
    });
  }
}

/** "Hello" under comment 1, then " world". */
const commentedDocument = () => {
  const source = createEmptyDocument({ initialText: "" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  const textRun = (text: string): ParagraphContent => ({
    type: "run",
    content: [{ type: "text", text }],
  });
  paragraph.content = [
    { type: "commentRangeStart", id: 1 },
    textRun("Hello"),
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
    textRun(" world"),
  ];
  source.package.document.comments = [
    {
      id: 1,
      author: "Reviewer",
      anchorKind: "range",
      content: [
        {
          type: "paragraph",
          paraId: "12345679",
          content: [textRun("Check this.")],
        },
      ],
    },
  ];
  return source;
};

/** The text each comment's mark covers, by comment id. */
const commentedText = (doc: PMNode): Map<unknown, string> => {
  const commented = new Map<unknown, string>();
  doc.descendants((node) => {
    for (const { type, attrs } of node.marks)
      if (type.name === "comment" && node.isText)
        commented.set(
          attrs["commentId"],
          (commented.get(attrs["commentId"]) ?? "") + (node.text ?? ""),
        );
  });
  return commented;
};

for (const session of ["canonical"] as const) {
  for (const mode of ["editing", "suggesting"] as const) {
    test(`${session} ${mode} plain text pasted inside a comment joins its range`, () => {
      const releaseDom = acquireHarnessDom();
      const host = document.createElement("div");
      document.body.append(host);
      const source = commentedDocument();
      const reasons: string[] = [];
      const { deps } = makeDeps({
        getHost: () => host,
        getDocument: () => source,
        getDocumentContext: () => source,
        getExternalPlugins: () =>
          session === "legacy"
            ? [createSuggestionModePlugin(mode === "suggesting", "Author")]
            : [],
        getEditingMode: () => mode,
        onSessionRefusal: (reason) => reasons.push(reason),
      });
      const manager = createHiddenEditorManager(deps);
      try {
        manager.ensureView();
        const view = manager.getView() ?? panic("Expected a body view");
        manager.api.setSelection(4);
        const event = new Event("paste", { bubbles: true, cancelable: true });
        Object.defineProperty(event, "clipboardData", {
          value: {
            types: ["text/plain"],
            files: [],
            getData: (type: string) => (type === "text/plain" ? "XX" : ""),
          },
        });
        view.dom.dispatchEvent(event);
        expect(reasons).toEqual([]);
        expect(view.state.doc.textContent).toBe("HelXXlo world");
        expect(commentedText(view.state.doc)).toEqual(
          new Map([[1, "HelXXlo"]]),
        );
      } finally {
        manager.destroyView();
        host.remove();
        releaseDom();
      }
    });
  }
}

test.each(["at mount", "added later"] as const)(
  "the live editor keeps what a host shows through folio's plugins, installed %s",
  (installed) => {
    const releaseDom = acquireHarnessDom();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Dear {{ client }}" });
    const plugins = [
      createAISuggestionDecorationsPlugin(),
      createAICitationDecorationsPlugin(),
      createTemplatePreviewValuesPlugin(),
    ];
    let enabled = installed === "at mount";
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getExternalPlugins: () => (enabled ? plugins : []),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      enabled = true;
      manager.syncExternalDocument();
      const view = manager.getView() ?? panic("Expected a body view");
      const range = { from: 1, to: 5 };
      const suggestions = setAISuggestionsMeta([
        {
          id: "suggestion",
          topic: "Greeting",
          status: "pending",
          severity: "style",
          range,
          originalText: "Dear",
          suggestedText: "Hello",
          contextBefore: "",
          contextAfter: "",
          rationale: "",
        },
      ]);
      const citations = setAICitationsMeta([{ id: "citation", ...range }]);
      view.dispatch(
        view.state.tr
          .setMeta(suggestions.key, suggestions.payload)
          .setMeta(citations.key, citations.payload),
      );
      setTemplatePreviewValues(view, {
        mode: "highlighted",
        values: { client: "ACME" },
      });
      const shown = () => ({
        suggestions: aiSuggestionDecorationsKey
          .getState(view.state)
          ?.suggestions.map(({ id }) => id),
        citations: aiCitationDecorationsKey
          .getState(view.state)
          ?.citations.map(({ id }) => id),
        values: templatePreviewValuesKey
          .getState(view.state)
          ?.entries.map(({ value }) => value),
      });
      const expected = {
        suggestions: ["suggestion"],
        citations: ["citation"],
        values: ["ACME"],
      };
      expect(shown()).toEqual(expected);
      manager.syncExternalDocument();
      expect(shown()).toEqual(expected);
    } finally {
      manager.destroyView();
      host.remove();
      releaseDom();
    }
  },
);

const VIEW_STATE_PLUGIN_FACTORIES = [
  {
    name: "AI citations",
    family: aiCitationDecorationsKey,
    create: createAICitationDecorationsPlugin,
  },
  {
    name: "AI suggestions",
    family: aiSuggestionDecorationsKey,
    create: createAISuggestionDecorationsPlugin,
  },
  {
    name: "template markers",
    family: templateDirectivesKey,
    create: createTemplateDirectivesPlugin,
  },
  {
    name: "the template preview",
    family: templatePreviewValuesKey,
    create: createTemplatePreviewValuesPlugin,
  },
  {
    name: "the template slash menu",
    family: templateSlashMenuKey,
    create: () =>
      templateSlashMenuPlugin({ onChange: () => {}, onKeyAction: () => false }),
  },
] as const;

test.each(VIEW_STATE_PLUGIN_FACTORIES)(
  "$name names itself as kept, under its family's key",
  ({ family, create }) => {
    const plugin: Plugin = create();
    expect(isViewStatePlugin(plugin)).toBe(true);
    expect(plugin.spec["viewState"]).toMatchObject({ key: family.key });
  },
);

test.each(VIEW_STATE_PLUGIN_FACTORIES)(
  "one plugin for $name stands, the host's before the editor's own, and a change reaches the pages",
  ({ family, create }) => {
    const releaseDom = acquireHarnessDom();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Dear {{ client }}" });
    const [first, second, own]: Plugin[] = [create(), create(), create()];
    if (!first || !second || !own) panic("Expected three plugins");
    let plugins = [first, own];
    const told: (Plugin | undefined)[] = [];
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getExternalPlugins: () => plugins,
      onTransaction: ({ newState, docChanged }) => {
        expect(docChanged).toBe(false);
        told.push(newState.plugins.find(family.owns));
      },
    });
    const prepared = createHiddenEditorState({
      document: source,
      externalPlugins: plugins,
    });
    expect(prepared.plugins.filter(family.owns)).toEqual([first]);
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("Expected a body view");
      const held = () => view.state.plugins.filter(family.owns);
      expect(held()).toEqual([first]);
      expect(() => family.get(view.state)).not.toThrow();

      manager.syncExternalDocument();
      expect(told).toEqual([]);
      for (const { next, standing } of [
        { next: [second, own], standing: second },
        { next: [own], standing: own },
        { next: [], standing: undefined },
      ]) {
        plugins = next;
        told.length = 0;
        manager.syncExternalDocument();
        expect(held()).toEqual(standing === undefined ? [] : [standing]);
        expect(told).toEqual([standing]);
      }
    } finally {
      manager.destroyView();
      host.remove();
      releaseDom();
    }
  },
);

test.each(["", "Dear "] as const)(
  "a canonical template command after %j replaces only the typed range",
  async (prefix) => {
    const releaseDom = acquireHarnessDom();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: prefix + "client" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
    paragraph.paraId = "12345678";
    const reasons: string[] = [];
    const changes: TemplateSlashMenuState[] = [];
    const actions: string[] = [];
    const menu = templateSlashMenuPlugin({
      onChange: (state) => changes.push(state),
      onKeyAction: (action) => {
        actions.push(action);
        if (action !== "commit") return false;
        const view = manager.getView() ?? panic("Missing view");
        const range = getTemplateSlashMenu(view.state);
        if (!range.active) return false;
        const result = manager.api.applyCanonicalDocumentOperations({
          undefinedReferences: "refuse",
          snapshot: createFolioAIEditSnapshot(view.state.doc),
          batch: {
            version: 1,
            mode: "direct",
            operations: [
              {
                id: "field",
                type: "replaceInBlock",
                blockId: "12345678",
                find: view.state.doc.textBetween(range.from, range.to),
                replace: "{{ name }}",
              },
            ],
          },
        });
        return result?.applied.length === 1;
      },
    });
    const templates = [createTemplateDirectivesPlugin(), menu];
    let enabled = prefix === "";
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getExternalPlugins: () => (enabled ? templates : []),
      onSessionRefusal: (reason) => reasons.push(reason),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("Expected a body view");
      const key = (name: string) =>
        view.dom.dispatchEvent(
          new KeyboardEvent("keydown", {
            key: name,
            cancelable: true,
            bubbles: true,
          }),
        );
      const type = (text: string) => {
        for (const data of text) {
          if (key(data)) {
            view.dom.dispatchEvent(
              new InputEvent("beforeinput", {
                inputType: "insertText",
                data,
                cancelable: true,
                bubbles: true,
              }),
            );
          }
        }
      };
      const from = prefix.length + 1;
      manager.api.setSelection(from);
      enabled = true;
      manager.syncExternalDocument();
      type("/na");
      expect(changes.at(-1)).toEqual({
        active: true,
        from,
        to: from + 3,
        query: "na",
      });
      expect(key("ArrowDown")).toBe(false);
      expect(key("Enter")).toBe(false);
      expect(actions).toEqual(["down", "commit"]);
      expect(changes.at(-1)?.active).toBe(false);
      expect(view.state.doc.textContent).toBe(prefix + "{{ name }}client");
      expect(view.state.doc.childCount).toBe(1);
      expect(getTemplateDirectives(view.state)).toHaveLength(1);
      const committed =
        manager.api.getCanonicalDocument() ??
        panic("Missing canonical document");
      const reopened = await parseDocx(await createDocx(committed), {
        detectVariables: false,
        preloadFonts: false,
      });
      expect(toProseDoc(reopened).textContent).toBe(
        prefix + "{{ name }}client",
      );
      manager.api.setSelection(1);
      type("/");
      expect(changes.at(-1)?.active).toBe(true);
      const { doc, selection } = view.state;
      enabled = false;
      manager.syncExternalDocument();
      expect(changes.at(-1)?.active).toBe(false);
      expect(view.state.doc).toBe(doc);
      expect(view.state.selection.eq(selection)).toBe(true);
      expect(getTemplateDirectives(view.state)).toHaveLength(0);
      type(" /");
      expect(changes.at(-1)?.active).toBe(false);
      key("Enter");
      expect(view.state.doc.childCount).toBe(2);
      expect(actions).toEqual(["down", "commit"]);
      expect(reasons).toEqual([]);
    } finally {
      manager.destroyView();
      host.remove();
      releaseDom();
    }
  },
);

test.each([undefined, "canonical"] as const)(
  "%s canonical manager refuses transaction bypasses and shares one input journal",
  (_session) => {
    GlobalRegistrator.register();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Start" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
    paragraph.paraId = "12345678";
    const reasons: string[] = [];
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      onSessionRefusal: (reason) => reasons.push(reason),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView();
      expect(view).not.toBeNull();
      if (!view) return;
      const initial = manager.api.getCanonicalDocument();
      manager.api.setSelection(6);
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "!",
          cancelable: true,
          bubbles: true,
        }),
      );
      const accepted = manager.api.getCanonicalDocument();
      expect(view.state.doc.textContent).toBe("Start!");
      expect(manager.api.canUndo()).toBe(true);
      const state = view.state;
      view.dispatch(view.state.tr.insertText("bypass", 1));
      expect(reasons).toHaveLength(1);
      expect(view.state).toBe(state);
      expect(manager.api.getCanonicalDocument()).toEqual(accepted);
      expect(manager.api.undo()).toBe(true);
      expect(manager.api.getDocument()).toEqual(initial);
      expect(view.state.doc.textContent).toBe("Start");
      expect(manager.api.canRedo()).toBe(true);
      expect(manager.api.redo()).toBe(true);
      expect(manager.api.getDocument()).toEqual(accepted);
    } finally {
      manager.destroyView();
      host.remove();
      GlobalRegistrator.unregister();
    }
  },
);

for (const owner of ["editor", "host"] as const) {
  test(`canonical undo keys belong to the ${owner} that owns history shortcuts`, () => {
    const releaseDom = acquireHarnessDom();
    const effects: string[] = [];
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Start" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
    paragraph.paraId = "12345678";
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getHistoryShortcuts: () => owner,
      onCanonicalHistory: (effect) => effects.push(effect),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("Expected a body view");
      manager.api.setSelection(6);
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "!",
          cancelable: true,
          bubbles: true,
        }),
      );
      expect(view.state.doc.textContent).toBe("Start!");
      const shortcuts = [
        new KeyboardEvent("keydown", {
          key: "z",
          ctrlKey: true,
          cancelable: true,
          bubbles: true,
        }),
        new InputEvent("beforeinput", {
          inputType: "historyUndo",
          cancelable: true,
          bubbles: true,
        }),
      ];
      for (const event of shortcuts) {
        view.dom.dispatchEvent(event);
        // The browser's own history never runs over the canonical projection.
        expect(event.defaultPrevented).toBe(true);
        if (owner === "editor") {
          expect(view.state.doc.textContent).toBe("Start");
          expect(manager.api.redo()).toBe(true);
        }
        expect(view.state.doc.textContent).toBe("Start!");
      }
      // A story view's undo keys come through the API marked as keys.
      expect(
        manager.api.applyCanonicalStoryHistory({
          view,
          story: OP_STORIES.MAIN,
          direction: "undo",
          shortcut: true,
        }),
      ).toBe(owner === "editor");
      if (owner === "editor") expect(manager.api.redo()).toBe(true);
      expect(view.state.doc.textContent).toBe("Start!");
      // The host undoes through the API either way.
      expect(manager.api.undo()).toBe(true);
      expect(view.state.doc.textContent).toBe("Start");
      // Every published commit tells the host what it did to the history.
      expect(effects).toEqual(
        owner === "editor"
          ? ["opened", "undo", "redo", "undo", "redo", "undo", "redo", "undo"]
          : ["opened", "undo"],
      );
    } finally {
      manager.destroyView();
      host.remove();
      releaseDom();
    }
  });
}

test("canonical public batches publish the saved document and share human undo", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Start" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph");
  paragraph.paraId = "12345678";
  const { deps, spies } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("Missing canonical view");
    const before = manager.api.getCanonicalDocument();
    const result = manager.api.applyCanonicalDocumentOperations({
      undefinedReferences: "refuse",
      snapshot: createFolioAIEditSnapshot(view.state.doc),
      batch: {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "public",
            type: "replaceInBlock",
            blockId: "12345678",
            find: "Start",
            replace: "End",
          },
        ],
      },
    });
    expect(result?.applied).toEqual([{ id: "public" }]);
    expect(view.state.doc.textContent).toBe("End");
    expect(spies["onTransaction"].calls).toBe(1);
    expect(manager.api.getDocument()).toEqual(
      manager.api.getCanonicalDocument(),
    );
    expect(
      manager.api.undoCanonicalDocumentOperations(
        result?.undoHandle ?? panic("Missing handle"),
      )?.status,
    ).toBe("undone");
    expect(manager.api.getDocument()).toEqual(before);
    expect(manager.api.canUndo()).toBe(false);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("canonical keyboard formatting and breaks publish journalled intents", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "ab" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  const reasons: string[] = [];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    onSessionRefusal: (reason) => reasons.push(reason),
  });
  const manager = createHiddenEditorManager(deps);

  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical editor view");

    const select = (from: number, to = from) => {
      manager.api.setSelection(from, to);
      expect(view.state.selection.from).toBe(from);
      expect(view.state.selection.to).toBe(to);
    };
    const expectProjection = () => {
      const projection = manager.api.getCanonicalStoryProjection(
        OP_STORIES.MAIN,
      );
      if (!projection) panic("Expected canonical body projection");
      expect(view.state.doc.eq(projection)).toBe(true);
    };
    const dispatchKey = (
      key: string,
      modifiers: { ctrlKey?: boolean; metaKey?: boolean },
    ) => {
      const event = new KeyboardEvent("keydown", {
        key,
        bubbles: true,
        cancelable: true,
        ...modifiers,
      });
      view.dom.dispatchEvent(event);
      expect(event.defaultPrevented).toBe(true);
    };
    const expectUndoRestores = (before: {
      document: ReturnType<typeof manager.api.getCanonicalDocument>;
      selection: ReturnType<typeof view.state.selection.toJSON>;
    }) => {
      expect(manager.api.undo()).toBe(true);
      expect(manager.api.getCanonicalDocument()).toEqual(before.document);
      expect(view.state.selection.toJSON()).toEqual(before.selection);
      expectProjection();
    };
    const modifiers = [
      { name: "Ctrl", ctrlKey: true },
      { name: "Meta", metaKey: true },
    ] as const;

    for (const modifier of modifiers) {
      for (const { key, property } of [
        { key: "b", property: "bold" },
        { key: "i", property: "italic" },
        { key: "u", property: "underline" },
      ] as const) {
        select(1, 3);
        const before = {
          document: manager.api.getCanonicalDocument(),
          selection: view.state.selection.toJSON(),
        };
        dispatchKey(key, modifier);

        const formatted = manager.api.getCanonicalDocument();
        const first = formatted?.package.document.content.at(0);
        expect(
          first?.type === "paragraph" &&
            first.content.some(
              (run) =>
                run.type === "run" &&
                (property === "underline"
                  ? run.formatting?.underline?.style === "single"
                  : run.formatting?.[property] === true),
            ),
        ).toBe(true);
        expect(reasons).toEqual([]);
        expectProjection();
        expectUndoRestores(before);
      }

      for (const { key, shiftKey, breakType } of [
        { key: "Enter", shiftKey: true, breakType: "textWrapping" },
        { key: "Enter", shiftKey: false, breakType: "page" },
      ] as const) {
        select(2);
        const before = {
          document: manager.api.getCanonicalDocument(),
          selection: view.state.selection.toJSON(),
        };
        const event = new KeyboardEvent("keydown", {
          key,
          bubbles: true,
          cancelable: true,
          ...(shiftKey ? {} : modifier),
          shiftKey,
        });
        view.dom.dispatchEvent(event);
        expect(event.defaultPrevented).toBe(true);

        const inserted = manager.api
          .getCanonicalDocument()
          ?.package.document.content.at(0);
        expect(
          inserted?.type === "paragraph" &&
            inserted.content.some(
              (run) =>
                run.type === "run" &&
                run.content.some(
                  (leaf) =>
                    leaf.type === "break" && leaf.breakType === breakType,
                ),
            ),
        ).toBe(true);
        expect(reasons).toEqual([]);
        expectProjection();
        expectUndoRestores(before);
      }
    }
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("canonical comment mutation results isolate committed snapshots and history", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Start" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const requests = [
      {
        type: "create",
        text: "Comment",
        author: "Reviewer",
        anchor: { kind: "selection", story: OP_STORIES.MAIN, from: 1, to: 1 },
      },
      { type: "update", id: 0, content: [paragraph] },
      { type: "resolve", id: 0, status: "resolved" },
      { type: "delete", id: 0 },
    ] satisfies CanonicalCommentRequest[];
    let id = 0;
    for (const request of requests) {
      let command = request;
      if (request.type === "update") {
        const content = manager.api.getCanonicalComments()?.at(0)?.content;
        if (!content) panic("Expected committed comment content");
        for (const block of content) block.content = [];
        command = { type: "update", id, content };
      } else if (request.type !== "create") command = { ...request, id };
      const result = manager.api.applyCanonicalComment(command);
      if (result?.status !== "applied")
        panic("Expected applied comment mutation");
      if (result.commentId !== undefined) id = result.commentId;
      const committed = manager.api.getCanonicalDocument();
      const snapshot = manager.api.captureCanonicalSave();
      for (const comment of result.comments) {
        comment.author = "Changed outside the journal";
        comment.content.length = 0;
      }
      result.comments.length = 0;
      assertExactModel(manager.api.getCanonicalDocument(), committed);
      assertExactModel(manager.api.captureCanonicalSave(), snapshot);
      expect(manager.api.undo()).toBe(true);
      expect(manager.api.redo()).toBe(true);
      assertExactModel(manager.api.getCanonicalDocument(), committed);
    }
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("canonical thread deletion removes explicit boundary points beside a field SDT", async () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument();
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  const textRun = (text: string): ParagraphContent => ({
    type: "run",
    content: [{ type: "text", text }],
  });
  paragraph.content = [
    { type: "commentRangeStart", id: 9 },
    textRun("before"),
    { type: "commentRangeEnd", id: 9 },
    {
      type: "simpleField",
      instruction: "PAGE",
      fieldType: "PAGE",
      content: [
        {
          type: "insertion",
          info: { id: 14, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
          content: [
            {
              type: "inlineSdt",
              properties: { sdtType: "richText", id: 42 },
              content: [textRun("inside")],
            },
          ],
        },
      ],
    },
    { type: "commentRangeStart", id: 10 },
    textRun("other"),
    { type: "commentRangeEnd", id: 10 },
  ];
  source.package.document.comments = [
    { id: 9, author: "Reviewer", content: [] },
    { id: 10, author: "Reviewer", content: [] },
  ];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical editor view");
    expect(commentRangeBoundaryIds(view.state.doc)).toEqual([9, 9, 10, 10]);

    expect(
      manager.api.applyCanonicalComment({ type: "delete", id: 9 }),
    ).toMatchObject({
      status: "applied",
    });
    expect(commentRangeBoundaryIds(view.state.doc)).toEqual([10, 10]);

    const committed = manager.api.getCanonicalDocument();
    if (!committed) panic("Expected committed canonical document");
    const reopened = await parseDocx(await createDocx(committed), {
      detectVariables: false,
      preloadFonts: false,
    });
    expect(reopened.package.document.comments?.map(({ id }) => id)).toEqual([
      10,
    ]);
    expect(commentRangeBoundaryIds(toProseDoc(reopened))).toEqual([10, 10]);
    const savedParagraph = reopened.package.document.content.at(0);
    if (savedParagraph?.type !== "paragraph") panic("Expected saved paragraph");
    expect(
      savedParagraph.content.find(({ type }) => type === "simpleField"),
    ).toMatchObject({
      instruction: "PAGE",
      content: [
        {
          type: "insertion",
          info: { id: 14 },
          content: [
            {
              type: "inlineSdt",
              properties: { id: 42 },
              content: [
                { type: "run", content: [{ type: "text", text: "inside" }] },
              ],
            },
          ],
        },
      ],
    });
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("a comment on a selection in a text box anchors there, saves, and undo is exact", async () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const boxed = (text: string): Paragraph => ({
    type: "paragraph",
    paraId: "34567890",
    content: [{ type: "run", content: [{ type: "text", text }] }],
  });
  const source: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "12345678",
            content: [
              { type: "run", content: [{ type: "text", text: "Host " }] },
              {
                type: "run",
                content: [
                  {
                    type: "shape",
                    shape: {
                      type: "shape",
                      shapeType: "textBox",
                      id: "box",
                      size: { width: 2_000_000, height: 800_000 },
                      textBody: { content: [boxed("Boxed note.")] },
                    },
                  },
                ],
              },
            ],
          },
          { type: "paragraph", paraId: "23456789", content: [] },
        ],
      },
    },
  };
  const refusals: unknown[] = [];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    onSessionRefusal: (_reason, ground) => refusals.push(ground),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical view");
    const initial = manager.api.getCanonicalDocument();
    let start = -1;
    view.state.doc.descendants((node, position) => {
      if (node.isText && node.text === "Boxed note.") start = position;
      return start < 0;
    });
    expect(start).toBeGreaterThan(0);
    const range = {
      kind: "selection",
      story: OP_STORIES.MAIN,
      from: start + "Boxed ".length,
      to: start + "Boxed note".length,
    } as const;
    // The box's edge is no position in its text.
    expect(
      manager.api.applyCanonicalComment({
        type: "create",
        text: "Nowhere",
        author: "Reviewer",
        anchor: { ...range, from: start - 1, to: start - 1 },
      }),
    ).toMatchObject({
      status: "refused",
      ground: { condition: "invalidRequest" },
    });
    expect(refusals).toEqual([{ condition: "invalidRequest" }]);
    expect(
      manager.api.applyCanonicalComment({
        type: "create",
        text: "Check the box.",
        author: "Reviewer",
        anchor: range,
      }),
    ).toMatchObject({ status: "applied" });
    const committed = manager.api.getCanonicalDocument();
    if (!committed) panic("Expected committed canonical document");
    const reopened = await parseDocx(await createDocx(committed), {
      detectVariables: false,
      preloadFonts: false,
    });
    expect(JSON.stringify(reopened.package.document.comments)).toContain(
      "Check the box.",
    );
    const reopenedHost = reopened.package.document.content.at(0);
    const box = JSON.stringify(
      reopenedHost?.type === "paragraph" ? reopenedHost.content : [],
    );
    // The range opens and closes inside the box's paragraph, around "note".
    expect(box).toMatch(
      /Boxed .*"commentRangeStart".*"note".*"commentRangeEnd"/u,
    );
    expect(manager.api.undo()).toBe(true);
    expect(manager.api.getCanonicalDocument()).toEqual(initial);
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});

test.each(["body", "story"] as const)(
  "%s composition defers every story synchronizer while public snapshots remain blocked",
  async (owner) => {
    GlobalRegistrator.register();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Start" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
    paragraph.paraId = "12345678";
    const { deps, spies } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
    });
    const manager = createHiddenEditorManager(deps);
    const storyDeps = {
      getHost: () => host,
      // Synchronization must defer before either snapshot source is read.
      getDocument: () => manager.api.getDocument(),
      getCanonicalApi: () => manager.api,
      readCanonicalDocument: () => manager.readCanonicalDocument(),
      getStyles: () => null,
      getTheme: () => null,
    };
    const synchronizers = [
      createHeaderFooterEditorManager(storyDeps),
      createNoteEditorManager(storyDeps),
    ];
    try {
      manager.ensureView();
      const view = manager.getView();
      if (!view) panic("Expected canonical view");
      const comment = manager.api.applyCanonicalComment({
        type: "create",
        text: "Committed comment",
        author: "Reviewer",
        anchor: { kind: "selection", story: OP_STORIES.MAIN, from: 1, to: 1 },
      });
      expect(comment?.status).toBe("applied");
      const initial = manager.api.getCanonicalDocument();
      const comments = manager.api.getCanonicalComments();
      expect(comments).toHaveLength(1);
      const exposed = comments?.at(0);
      if (!exposed) panic("Expected committed comment projection");
      exposed.content = [];
      expect(manager.api.getCanonicalComments()?.at(0)?.content).not.toEqual(
        [],
      );
      for (const synchronizer of synchronizers) synchronizer.sync();
      if (owner === "body") {
        view.dom.dispatchEvent(
          new CompositionEvent("compositionstart", { bubbles: true }),
        );
      } else {
        expect(manager.isCanonicalComposing()).toBe(false);
        expect(
          manager.api.updateCanonicalInputLifecycle("beginComposition"),
        ).toBe(true);
        expect(manager.isCanonicalComposing()).toBe(true);
      }
      for (const read of [
        manager.api.getDocument,
        manager.api.getCanonicalDocument,
      ])
        expect(read).toThrow(
          "Composition must finish before taking a snapshot.",
        );
      expect(
        manager.api.getCanonicalStoryProjection(OP_STORIES.MAIN),
      ).toBeNull();
      expect(manager.api.getCanonicalComments()).toEqual(
        initial?.package.document.comments,
      );
      for (const synchronizer of synchronizers)
        expect(() => synchronizer.sync()).not.toThrow();
      // Synchronization cannot clear the shared pending boundary.
      expect(manager.api.getCanonicalDocument).toThrow();
      if (owner === "body") {
        view.dom.dispatchEvent(
          new CompositionEvent("compositionend", { bubbles: true }),
        );
        await new Promise<void>((resolve) => setTimeout(resolve, 40));
      } else {
        manager.api.updateCanonicalInputLifecycle("endComposition");
        expect(manager.isCanonicalComposing()).toBe(false);
      }
      expect(spies["onCanonicalCompositionLayout"]?.calls).toBe(1);
      expect(manager.api.getCanonicalDocument()).toEqual(initial);
      expect(
        manager.api.getCanonicalStoryProjection(OP_STORIES.MAIN),
      ).not.toBeNull();
      for (const synchronizer of synchronizers) synchronizer.sync();
    } finally {
      for (const synchronizer of synchronizers) synchronizer.destroy();
      manager.destroyView();
      host.remove();
      GlobalRegistrator.unregister();
    }
  },
);

test("native font runs keep independent spans across repeated and changing font slots", () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument();
  const faces = ["Calibri", "Calibri", "Arial", "Calibri"];
  source.package.document.content = faces.map((ascii, index) => ({
    type: "paragraph",
    paraId: String(10000000 + index),
    content: [
      {
        type: "run",
        content: [{ type: "text", text: String(index) }],
        formatting: { fontFamily: { ascii } },
      },
    ],
  }));
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("Expected canonical view");
    const spans = view.dom.querySelectorAll<HTMLElement>(
      "span[style*='font-family']",
    );
    expect(spans).toHaveLength(faces.length);
    for (const [index, face] of faces.entries()) {
      const span = spans.item(index) ?? panic("Expected a font span");
      expect(span.textContent).toBe(String(index));
      expect(span.style.fontFamily).toContain(face);
    }
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});

test("canonical composition lays out its provisional text with the painter's fonts and reports no change until it commits", async () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Start" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  const run = paragraph.content.find((item) => item.type === "run");
  if (run?.type !== "run") panic("Expected a run fixture");
  run.formatting = { fontFamily: { ascii: "Calibri", eastAsia: "MS Gothic" } };
  let embedded: ReadonlyMap<string, string> | undefined;
  const { deps, spies } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    getEmbeddedFontFamilyMap: () => embedded,
  });
  const manager = createHiddenEditorManager(deps);
  // The view's font run, against the stack the painter's owners resolve.
  const expectFontRun = (view: EditorView, scoped: string | null) => {
    const mark = view.state.schema.marks["fontFamily"]?.isInSet(
      view.state.doc.firstChild?.firstChild?.marks ?? [],
    );
    if (!mark) panic("Expected a font run");
    const expected = editingFontFamily(
      mark,
      editingFontContextOf(source, embedded),
    );
    if (expected === null) panic("Expected a resolved font stack");
    const western = expected.indexOf("Calibri");
    const eastAsia = expected.indexOf(scoped ?? "MS Gothic");
    // The East Asian slot follows the Western one, the generic family last.
    expect(western).toBeGreaterThanOrEqual(0);
    expect(eastAsia).toBeGreaterThan(western);
    expect(expected.endsWith("sans-serif")).toBe(true);
    const probe = document.createElement("span");
    probe.style.fontFamily = expected;
    const span = view.dom.querySelector<HTMLElement>(
      "span[style*='font-family']",
    );
    expect(span?.style.fontFamily).toBe(probe.style.fontFamily);
  };
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("Expected canonical view");
    expectFontRun(view, null);
    embedded = new Map([["MS Gothic", "folio-embedded-gothic"]]);
    manager.refreshFonts();
    expectFontRun(view, "folio-embedded-gothic");

    manager.api.setSelection(1);
    const committed = manager.readCanonicalDocument();
    const transactionsBefore = spies["onTransaction"].calls;
    view.dom.dispatchEvent(
      new CompositionEvent("compositionstart", { bubbles: true }),
    );
    for (const text of ["\u3042", "\u3042\u3044"]) {
      view.dispatch(
        view.state.tr
          .insertText(text, 1, view.state.selection.from)
          .setMeta("composition", 1),
      );
      expect(view.state.doc.textContent).toBe(`${text}Start`);
    }
    // Each provisional step asks for layout and reports nothing else.
    expect(spies["onCanonicalCompositionLayout"].calls).toBe(2);
    expect(spies["onTransaction"].calls).toBe(transactionsBefore);
    // The session holds the composition back from every snapshot.
    expect(manager.isCanonicalComposing()).toBe(true);

    view.dom.dispatchEvent(
      new CompositionEvent("compositionend", { bubbles: true }),
    );
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(spies["onTransaction"].calls).toBeGreaterThan(transactionsBefore);
    expect(manager.readCanonicalDocument()).not.toBe(committed);
    expect(view.state.doc.textContent).toBe("\u3042\u3044Start");
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});

test("a refused canonical activation reports once per loaded document across retries", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  const reasons: string[] = [];
  let identity = "first";
  const { deps } = makeDeps({
    getHost: () => host,
    // A session refuses a story paragraph without an id.
    getDocument: () => ({
      package: {
        document: { content: [{ type: "paragraph", content: [] }] },
      },
    }),
    getDocumentIdentity: () => identity,
    onSessionRefusal: (reason) => reasons.push(reason),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    for (let attempt = 0; attempt < 10; attempt++) {
      manager.ensureView();
      manager.retryViewCreation();
      manager.syncExternalDocument();
    }
    expect(manager.getView()).toBeNull();
    expect(reasons).toHaveLength(1);
    identity = "second";
    manager.retryViewCreation();
    expect(reasons).toHaveLength(2);
  } finally {
    manager.destroyView();
    GlobalRegistrator.unregister();
  }
});

test("canonical suggesting uses the current author and preserves explicit mode across input", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Start" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
  paragraph.paraId = "12345678";
  let author = "First author";
  let mode = "suggesting";
  const reasons: string[] = [];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    getEditingMode: () => (mode === "suggesting" ? "suggesting" : "editing"),
    getSuggestionAuthor: () => author,
    onSessionRefusal: (reason) => reasons.push(reason),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical editor view");
    const type = (text: string) => {
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: text,
          cancelable: true,
          bubbles: true,
        }),
      );
    };
    manager.api.setSelection(6);
    type("!");
    author = "Second author";
    type("?");
    const inserted = view.state.doc.nodeAt(6);
    const second = view.state.doc.nodeAt(7);
    expect(
      inserted?.marks.some((mark) => mark.attrs["author"] === "First author"),
    ).toBe(true);
    expect(
      second?.marks.some((mark) => mark.attrs["author"] === "Second author"),
    ).toBe(true);
    expect(
      manager.api.setCanonicalMode({
        type: "suggesting",
        author: "Explicit author",
      }),
    ).toBe(true);
    mode = "editing";
    type("+");
    expect(
      view.state.doc
        .nodeAt(8)
        ?.marks.some((mark) => mark.attrs["author"] === "Explicit author"),
    ).toBe(true);
    expect(reasons).toEqual([]);
    expect(manager.api.undo()).toBe(true);
    expect(view.state.doc.textContent).toBe("Start!?");
    const suggested = manager.api.getCanonicalDocument();
    const revisionIds = new Set<number>();
    view.state.doc.descendants((node) => {
      for (const mark of node.marks) {
        const revisionId: unknown = mark.attrs["revisionId"];
        if (typeof revisionId === "number") revisionIds.add(revisionId);
      }
    });
    expect(revisionIds.size).toBe(2);
    expect(
      resolveCanonicalReviewRange({
        editor: manager.api,
        from: 6,
        to: 8,
        resolution: "reject",
      }),
    ).toBe(true);
    expect(view.state.doc.textContent).toBe("Start");
    expect(manager.api.undo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), suggested);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test.each([
  { kind: "header", rId: "rIdHeader1" },
  { kind: "footer", rId: "rIdFooter1", hdrFtrType: "default" },
  { kind: "footer", rId: "rIdFooterFirst", hdrFtrType: "first" },
  { kind: "footer", rId: "rIdFooterEven", hdrFtrType: "even" },
  { kind: "footnote", id: 12 },
  { kind: "endnote", id: 13 },
] as const)(
  "a host mode change tracks secondary commits and shared history in %s",
  (story) => {
    GlobalRegistrator.register();
    const host = document.createElement("div");
    const storyHost = document.createElement("div");
    document.body.append(host, storyHost);
    const source = createEmptyDocument({ initialText: "Body" });
    const bodyParagraph = source.package.document.content.at(0);
    if (bodyParagraph?.type !== "paragraph")
      panic("Expected body paragraph fixture");
    bodyParagraph.paraId = "12345678";
    const content = [
      {
        ...bodyParagraph,
        paraId: "34567890",
        content: [{ type: "run", content: [{ type: "text", text: "Story" }] }],
      },
    ] satisfies typeof source.package.document.content;
    if (story.kind === "header")
      source.package.headers = new Map([
        [story.rId, { type: "header", hdrFtrType: "default", content }],
      ]);
    else if (story.kind === "footer")
      source.package.footers = new Map([
        [story.rId, { type: "footer", hdrFtrType: story.hdrFtrType, content }],
      ]);
    else if (story.kind === "footnote")
      source.package.footnotes = [{ type: "footnote", id: story.id, content }];
    else source.package.endnotes = [{ type: "endnote", id: story.id, content }];
    let mode: "editing" | "suggesting" = "editing";
    const reasons: string[] = [];
    let readOnly = false;
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getReadOnly: () => readOnly,
      getSuggestionAuthor: () => "Story author",
      getEditingMode: () => mode,
      onSessionRefusal: (reason) => reasons.push(reason),
    });
    const manager = createHiddenEditorManager(deps);
    let storyView: EditorView | undefined;
    const compilation = spyOn(documentOps, "compileEditorIntent");
    try {
      manager.ensureView();
      const projection = manager.api.getCanonicalStoryProjection(story);
      if (!projection) panic("Expected secondary projection");
      storyView = new EditorView(storyHost, {
        state: EditorState.create({ doc: projection }),
      });
      const initialEnd = storyView.state.doc.content.size - 1;
      expect(
        manager.api.replaceCanonicalStoryText({
          view: storyView,
          story,
          intent: { from: initialEnd, to: initialEnd, text: "!" },
        }),
      ).toBe(true);
      const accepted = manager.api.getCanonicalDocument();
      const committedState = storyView.state;
      expect(committedState.doc.textContent).toBe("Story!");
      expect(manager.api.canUndo()).toBe(true);
      mode = "suggesting";
      compilation.mockClear();
      const committedEnd = storyView.state.doc.content.size - 1;
      expect(
        manager.api.replaceCanonicalStoryText({
          view: storyView,
          story,
          intent: { from: committedEnd, to: committedEnd, text: "😀 tracked" },
        }),
      ).toBe(true);
      expect(compilation.mock.calls.at(-1)?.[1].mode.type).toBe("suggesting");
      expect(storyView.state.doc.textContent).toBe("Story!😀 tracked");
      expect(storyView.state.doc.nodeAt(committedEnd)?.marks).toContainEqual(
        expect.objectContaining({
          attrs: expect.objectContaining({ author: "Story author" }),
        }),
      );
      const tracked = manager.api.getCanonicalDocument();
      expect(tracked?.package.document.content).toEqual(
        accepted?.package.document.content,
      );
      expect(
        manager.api.applyCanonicalStoryHistory({
          view: storyView,
          story,
          direction: "undo",
        }),
      ).toBe(true);
      expect(manager.api.getCanonicalDocument()).toEqual(accepted);
      expect(storyView.state.doc).toEqual(committedState.doc);
      expect(manager.api.canUndo()).toBe(true);
      expect(manager.api.canRedo()).toBe(true);
      expect(
        manager.api.applyCanonicalStoryHistory({
          view: storyView,
          story,
          direction: "redo",
        }),
      ).toBe(true);
      expect(manager.api.getCanonicalDocument()).toEqual(tracked);
      const trackedState = storyView.state;
      // Admission failures must not publish a partial story or journal entry.
      readOnly = true;
      expect(
        manager.api.replaceCanonicalStoryText({
          view: storyView,
          story,
          intent: { from: committedEnd, to: committedEnd, text: "blocked" },
        }),
      ).toBe(false);
      expect(
        manager.api.applyCanonicalStoryHistory({
          view: storyView,
          story,
          direction: "undo",
        }),
      ).toBe(false);
      readOnly = false;
      expect(
        manager.api.replaceCanonicalStoryText({
          view: storyView,
          story,
          intent: { from: committedEnd, to: committedEnd, text: "\n" },
        }),
      ).toBe(false);
      expect(manager.api.getCanonicalDocument()).toEqual(tracked);
      expect(storyView.state).toBe(trackedState);
      expect(manager.api.canUndo()).toBe(true);
      expect(manager.api.canRedo()).toBe(false);
      expect(reasons).toHaveLength(1);
    } finally {
      compilation.mockRestore();
      storyView?.destroy();
      manager.destroyView();
      host.remove();
      storyHost.remove();
      GlobalRegistrator.unregister();
    }
  },
);

test("canonical native paste and cut share one journal and clipboard failures cannot delete", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "abcd" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected clipboard fixture");
  paragraph.paraId = "12345678";
  const reasons: string[] = [];
  let copyTransforms = 0;
  const clipboardPlugin = new Plugin({
    props: {
      transformCopied: (_slice, view) => {
        copyTransforms += 1;
        return new Slice(
          Fragment.from(
            view.state.schema.node(
              "paragraph",
              null,
              view.state.schema.text("copiedX", [
                requireMarkType(view.state.schema, "bold").create(),
              ]),
            ),
          ),
          1,
          1,
        );
      },
    },
  });
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    getExternalPlugins: () => [clipboardPlugin],
    onSessionRefusal: (reason) => reasons.push(reason),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical clipboard view");
    manager.api.setSelection(2, 4);
    const initial = manager.api.getCanonicalDocument();
    const initialSelection = view.state.selection.toJSON();
    const pasted = new Slice(
      Fragment.from(
        view.state.schema.node(
          "paragraph",
          { paraId: "4AFE0001" },
          view.state.schema.text("X", [
            requireMarkType(view.state.schema, "bold").create(),
          ]),
        ),
      ),
      1,
      1,
    );
    expect(
      view.someProp("handlePaste", (handler) =>
        handler(view, new ClipboardEvent("paste"), pasted),
      ),
    ).toBe(true);
    expect(view.state.doc.textContent).toBe("aXd");
    const afterPaste = manager.api.getCanonicalDocument();
    expect(manager.api.undo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), initial);
    expect(view.state.selection.toJSON()).toEqual(initialSelection);
    expect(manager.api.canUndo()).toBe(false);
    expect(manager.api.redo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), afterPaste);

    manager.api.setSelection(2, 3);
    const beforeCut = manager.api.getCanonicalDocument();
    const stateBeforeCut = view.state;
    const clipboard = new Map<string, string>();
    const rejected = new ClipboardEvent("cut", {
      cancelable: true,
      bubbles: true,
    });
    Object.defineProperty(rejected, "clipboardData", {
      value: {
        setData: () => {
          throw new TypeError("Clipboard denied");
        },
      },
    });
    view.dom.dispatchEvent(rejected);
    expect(rejected.defaultPrevented).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), beforeCut);
    expect(view.state).toBe(stateBeforeCut);
    expect(reasons).toHaveLength(1);

    const accepted = new ClipboardEvent("cut", {
      cancelable: true,
      bubbles: true,
    });
    Object.defineProperty(accepted, "clipboardData", {
      value: {
        setData: (type: string, value: string) => clipboard.set(type, value),
      },
    });
    view.dom.dispatchEvent(accepted);
    expect(accepted.defaultPrevented).toBe(true);
    expect(clipboard.get("text/plain")).toBe("copiedX");
    expect(copyTransforms).toBe(2);
    expect(clipboard.get("text/html")).toContain("data-pm-slice");
    expect(clipboard.get("text/html")).toContain("<strong");
    expect(view.state.doc.textContent).toBe("ad");
    const afterCut = manager.api.getCanonicalDocument();
    expect(manager.api.undo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), beforeCut);
    expect(manager.api.redo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), afterCut);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test.each(["selection", "edit", "uncaptured"] as const)(
  "native drag captures its source across a later %s change",
  (change) => {
    GlobalRegistrator.register();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "abcd" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected drag source fixture.");
    paragraph.paraId = "12345678";
    const reasons: string[] = [];
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      onSessionRefusal: (reason) => reasons.push(reason),
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      const view = manager.getView();
      if (!view) panic("Expected canonical drag view.");
      manager.api.setSelection(2, 4);
      const slice = view.state.selection.content();
      if (change !== "uncaptured")
        view.dom.dispatchEvent(
          new DragEvent("dragstart", { bubbles: true, cancelable: true }),
        );
      manager.api.setSelection(5);
      if (change === "edit")
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            inputType: "insertText",
            data: "!",
            bubbles: true,
            cancelable: true,
          }),
        );
      const beforeDrop = manager.api.getCanonicalDocument();
      const selectionBeforeDrop = view.state.selection.toJSON();
      const stateBeforeDrop = view.state;
      const coordinates = spyOn(view, "posAtCoords").mockReturnValue({
        pos: change === "edit" ? 6 : 5,
        inside: 0,
        affinity: 0,
      });
      expect(
        view.someProp("handleDrop", (handler) =>
          handler(
            view,
            new DragEvent("drop", { clientX: 10, clientY: 10 }),
            slice,
            true,
          ),
        ),
      ).toBe(true);
      coordinates.mockRestore();
      if (change === "edit") {
        expect(view.state.doc.textContent).toBe("abcd!");
        assertExactModel(manager.api.getCanonicalDocument(), beforeDrop);
        expect(view.state).toBe(stateBeforeDrop);
        assertExactModel(view.state.selection.toJSON(), selectionBeforeDrop);
        expect(reasons).toHaveLength(1);
        expect(reasons.at(0)).toContain("changed");
        expect(manager.api.undo()).toBe(true);
        expect(view.state.doc.textContent).toBe("abcd");
        expect(manager.api.canUndo()).toBe(false);
      } else if (change === "uncaptured") {
        assertExactModel(manager.api.getCanonicalDocument(), beforeDrop);
        expect(view.state).toBe(stateBeforeDrop);
        assertExactModel(view.state.selection.toJSON(), selectionBeforeDrop);
        expect(reasons).toHaveLength(1);
        expect(reasons.at(0)).toContain("captured source");
        expect(manager.api.canUndo()).toBe(false);
      } else {
        expect(view.state.doc.textContent).toBe("adbc");
        expect(reasons).toEqual([]);
        const moved = manager.api.getCanonicalDocument();
        const movedSelection = view.state.selection.toJSON();
        expect(manager.api.undo()).toBe(true);
        assertExactModel(manager.api.getCanonicalDocument(), beforeDrop);
        assertExactModel(view.state.selection.toJSON(), selectionBeforeDrop);
        expect(manager.api.canUndo()).toBe(false);
        expect(manager.api.redo()).toBe(true);
        assertExactModel(manager.api.getCanonicalDocument(), moved);
        assertExactModel(view.state.selection.toJSON(), movedSelection);
      }
    } finally {
      manager.destroyView();
      host.remove();
      GlobalRegistrator.unregister();
    }
  },
);

test("canonical drop moves atomically and pending clipboard reads respect read-only changes", async () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "abcd" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected drop fixture");
  paragraph.paraId = "12345678";
  let readOnly = false;
  const { deps, spies } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    getReadOnly: () => readOnly,
  });
  const manager = createHiddenEditorManager(deps);
  const navigatorDescriptor = Object.getOwnPropertyDescriptor(
    globalThis,
    "navigator",
  );
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical drop view");
    manager.api.setSelection(2, 4);
    const initial = manager.api.getCanonicalDocument();
    const initialSelection = view.state.selection.toJSON();
    const slice = view.state.selection.content();
    view.dom.dispatchEvent(
      new DragEvent("dragstart", { bubbles: true, cancelable: true }),
    );
    const coordinates = spyOn(view, "posAtCoords").mockReturnValue({
      pos: 5,
      inside: 0,
      affinity: 0,
    });
    expect(
      view.someProp("handleDrop", (handler) =>
        handler(
          view,
          new DragEvent("drop", { clientX: 10, clientY: 10 }),
          slice,
          true,
        ),
      ),
    ).toBe(true);
    coordinates.mockRestore();
    expect(view.state.doc.textContent).toBe("adbc");
    const moved = manager.api.getCanonicalDocument();
    expect(manager.api.undo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), initial);
    expect(view.state.selection.toJSON()).toEqual(initialSelection);
    expect(manager.api.canUndo()).toBe(false);
    expect(manager.api.redo()).toBe(true);
    assertExactModel(manager.api.getCanonicalDocument(), moved);

    const pending = Promise.withResolvers<string>();
    Object.defineProperty(globalThis, "navigator", {
      configurable: true,
      value: { clipboard: { readText: () => pending.promise } },
    });
    expect(manager.api.executeCommand(pasteWithoutFormatting)).toBe(true);
    const beforeResolution = manager.api.getCanonicalDocument();
    const stateBeforeResolution = view.state;
    readOnly = true;
    pending.resolve("forbidden");
    await pending.promise;
    await Promise.resolve();
    assertExactModel(manager.api.getCanonicalDocument(), beforeResolution);
    expect(view.state).toBe(stateBeforeResolution);
    expect(spies["onReadOnlyEditAttempt"].calls).toBe(1);
  } finally {
    if (navigatorDescriptor)
      Object.defineProperty(globalThis, "navigator", navigatorDescriptor);
    else Reflect.deleteProperty(globalThis, "navigator");
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test.each(["editing", "suggesting"] as const)(
  "a loaded session clears its explicit mode override for host %s",
  (hostMode) => {
    GlobalRegistrator.register();
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Start" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected paragraph fixture");
    paragraph.paraId = "12345678";
    let identity = "first";
    const { deps } = makeDeps({
      getHost: () => host,
      getDocument: () => source,
      getDocumentContext: () => source,
      getDocumentIdentity: () => identity,
      getEditingMode: () => hostMode,
      getSuggestionAuthor: () => "Current host author",
    });
    const manager = createHiddenEditorManager(deps);
    try {
      manager.ensureView();
      expect(
        manager.api.setCanonicalMode({
          type: "suggesting",
          author: "Previous session author",
        }),
      ).toBe(true);
      identity = "second";
      manager.syncExternalDocument();
      const view = manager.getView();
      if (view === null) panic("Expected reseeded canonical editor view");
      manager.api.setSelection(6);
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "!",
          cancelable: true,
          bubbles: true,
        }),
      );
      const marks = view.state.doc.nodeAt(6)?.marks ?? [];
      expect(
        marks.some(
          (mark) => mark.attrs["author"] === "Previous session author",
        ),
      ).toBe(false);
      expect(
        marks.some((mark) => mark.attrs["author"] === "Current host author"),
      ).toBe(hostMode === "suggesting");
      expect(view.state.doc.textContent).toBe("Start!");
    } finally {
      manager.destroyView();
      host.remove();
      GlobalRegistrator.unregister();
    }
  },
);

test(
  "canonical undescribed commands preserve non-document effects and refuse raw mutations",
  async () => {
    GlobalRegistrator.register();
    type Counts = {
      selection: number;
      probe: number;
      mutation: number;
      pluginMutation: number;
    };
    try {
      const law = (counts: Counts) =>
        fc.property(
          fc.record({
            text: fc.string({ minLength: 1, maxLength: 16 }),
            position: fc.nat(),
            // A plugin's own meta key, as a host plugin sets it.
            metaKey: fc.stringMatching(/^host[A-Za-z]{0,8}\$?$/u),
          }),
          ({ text, position, metaKey }) => {
            const host = document.createElement("div");
            document.body.append(host);
            const source = createEmptyDocument({ initialText: text });
            const paragraph = source.package.document.content.at(0);
            if (paragraph?.type !== "paragraph")
              panic("Expected generated paragraph");
            paragraph.paraId = "12345678";
            const reasons: string[] = [];
            const grounds: CanonicalRefusalGround[] = [];
            const { deps } = makeDeps({
              getHost: () => host,
              getDocument: () => source,
              getDocumentContext: () => source,
              onSessionRefusal: (reason, ground) => {
                reasons.push(reason);
                grounds.push(ground);
              },
            });
            const manager = createHiddenEditorManager(deps);
            try {
              manager.ensureView();
              const view = manager.getView();
              if (!view) panic("Expected generated canonical view");
              const baseline = manager.api.getCanonicalDocument();
              const target = 1 + (position % (text.length + 1));
              for (const kind of [
                "selection",
                "probe",
                "mutation",
                "pluginMutation",
              ] as const) {
                let calls = 0;
                const command: Command = (state, dispatch) => {
                  calls++;
                  switch (kind) {
                    case "selection":
                      dispatch?.(
                        state.tr.setSelection(
                          TextSelection.create(state.doc, target),
                        ),
                      );
                      return true;
                    case "probe":
                      return false;
                    case "mutation":
                      dispatch?.(state.tr.insertText("unclassified", target));
                      return true;
                    case "pluginMutation":
                      dispatch?.(
                        state.tr
                          .insertText("unclassified", target)
                          .setMeta(metaKey, true),
                      );
                      return true;
                  }
                };
                // Each refused change is its own gesture, as a key starts one.
                view.dom.dispatchEvent(
                  new KeyboardEvent("keydown", { key: "Shift", bubbles: true }),
                );
                const beforeState = view.state;
                const beforeRefusals = reasons.length;
                expect(manager.api.executeCommand(command)).toBe(
                  kind !== "probe",
                );
                expect(calls).toBe(1);
                counts[kind]++;
                expect(manager.api.getCanonicalDocument()).toEqual(baseline);
                const projection =
                  manager.api.getCanonicalStoryProjection("main");
                if (!projection)
                  panic("Expected generated canonical projection");
                expect(view.state.doc.eq(projection)).toBe(true);
                expect(manager.api.canUndo()).toBe(false);
                expect(manager.api.canRedo()).toBe(false);
                if (kind === "mutation") {
                  expect(view.state).toBe(beforeState);
                  expect(reasons.slice(beforeRefusals)).toEqual([
                    "Unclassified native text is unavailable in this session.",
                  ]);
                  expect(grounds.slice(beforeRefusals)).toEqual([
                    { condition: CANONICAL_CONDITION.invalidRequest },
                  ]);
                } else if (kind === "pluginMutation") {
                  // The refusal names the plugin that made the change, a
                  // transaction made outside document operations.
                  expect(view.state).toBe(beforeState);
                  expect(reasons.slice(beforeRefusals)).toEqual([
                    `A transaction with meta ${metaKey} changed the document outside the session's operations; express the edit as document operations.`,
                  ]);
                  expect(grounds.slice(beforeRefusals)).toEqual([
                    { condition: CANONICAL_CONDITION.hostTransaction },
                  ]);
                } else {
                  expect(reasons).toHaveLength(beforeRefusals);
                  expect(view.state.selection.from).toBe(target);
                }
              }
            } finally {
              manager.destroyView();
              host.remove();
            }
          },
        );
      await assertProperty(
        law({ selection: 0, probe: 0, mutation: 0, pluginMutation: 0 }),
        {
          id: "canonical undescribed commands preserve non-document effects and refuse raw mutations",
        },
      );
      // Every case runs each kind of command; a few cases of a fixed sample
      // show it.
      const RUNS = 3;
      const counts: Counts = {
        selection: 0,
        probe: 0,
        mutation: 0,
        pluginMutation: 0,
      };
      await checkCoverageSample(law(counts), RUNS);
      for (const count of Object.values(counts))
        expect(count).toBeGreaterThan(0);
    } finally {
      GlobalRegistrator.unregister();
    }
  },
  propertyTestTimeout(31_000),
);

test("canonical command execution lets a descriptor failure through without mutation", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "result" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph")
    panic("Expected refusal fixture paragraph");
  paragraph.paraId = "12345678";
  const reasons: string[] = [];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    onSessionRefusal: (message) => reasons.push(message),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected canonical refusal view");
    const baseline = manager.api.getCanonicalDocument();
    const before = view.state;
    const unexpected = new TypeError("Unexpected descriptor failure");
    const failingCommand = withCanonicalCommand(
      () => panic("A failed descriptor must not execute its command"),
      () => {
        throw unexpected;
      },
    );
    expect(() => manager.api.executeCommand(failingCommand)).toThrow(
      unexpected,
    );
    expect(view.state).toBe(before);
    expect(manager.api.getCanonicalDocument()).toEqual(baseline);
    expect(manager.api.canUndo()).toBe(false);
    expect(reasons).toEqual([]);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

function withMergedTable(
  check: (
    manager: ReturnType<typeof createHiddenEditorManager>,
    view: EditorView,
  ) => void,
) {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Before" });
  const cell = (paraId: string, text: string) => ({
    type: "tableCell" as const,
    content: [
      {
        type: "paragraph" as const,
        paraId,
        content: [
          { type: "run" as const, content: [{ type: "text" as const, text }] },
        ],
      },
    ],
  });
  source.package.document.content.push(
    {
      type: "table",
      columnWidths: [2000, 2000, 2000],
      rows: [
        {
          type: "tableRow",
          cells: [
            { ...cell("20000001", "A1"), formatting: { gridSpan: 2 } },
            cell("20000002", "C1"),
          ],
        },
        {
          type: "tableRow",
          cells: [
            cell("20000003", "A2"),
            cell("20000004", "B2"),
            cell("20000005", "C2"),
          ],
        },
      ],
    },
    { type: "paragraph", paraId: "10000002", content: [] },
  );
  const { deps } = makeDeps({
    getExtensionManager: () => singletonManager,
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) panic("Expected a canonical view");
    check(manager, view);
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
}

test("document edges and authored table cells navigate across merged columns and append once", () => {
  withMergedTable((manager, view) => {
    const press = (key: string, modifiers: KeyboardEventInit = {}) => {
      const event = new KeyboardEvent("keydown", {
        key,
        bubbles: true,
        cancelable: true,
        ...modifiers,
      });
      view.dom.dispatchEvent(event);
      expect(event.defaultPrevented).toBe(true);
    };
    const position = (text: string) => {
      let found: number | undefined;
      view.state.doc.descendants((node, pos) => {
        if (node.isText && node.text === text) found = pos;
      });
      return found ?? panic("Missing text.");
    };
    const first = position("A1");
    const start = position("Before");
    const end = view.state.doc.content.size - 1;
    for (const [key, modifiers, target] of [
      ["Home", { ctrlKey: true }, start],
      ["End", { ctrlKey: true }, end],
      ["Home", { metaKey: true }, start],
      ["End", { metaKey: true }, end],
      ["ArrowUp", { metaKey: true }, start],
      ["ArrowDown", { metaKey: true }, end],
    ] as const) {
      manager.api.setSelection(first, first);
      press(key, { ...modifiers, shiftKey: true });
      expect(view.state.selection.anchor).toBe(first);
      expect(view.state.selection.head).toBe(target);
      press(key, modifiers);
      expect(view.state.selection.empty).toBe(true);
      expect(view.state.selection.head).toBe(target);
    }
    manager.api.setSelection(first, first);
    press("Tab", { shiftKey: true });
    expect(view.state.selection.head).toBe(first);
    press("Tab");
    expect(view.state.selection.head).toBe(position("C1"));
    press("Tab", { shiftKey: true });
    expect(view.state.selection.$head.parent.textContent).toBe("A1");
    for (const name of ["C1", "A2", "B2", "C2"]) {
      press("Tab");
      expect(view.state.selection.head).toBe(position(name));
    }
    const before = manager.api.getCanonicalDocument();
    expect(manager.api.canUndo()).toBe(false);
    press("Tab");
    expect(view.state.doc.child(1).childCount).toBe(3);
    expect(view.state.selection.$head.index(1)).toBe(2);
    expect(view.state.selection.$head.index(2)).toBe(0);
    expect(manager.api.undo()).toBe(true);
    expect(manager.api.getCanonicalDocument()).toEqual(before);
    expect(manager.api.canUndo()).toBe(false);
  });
});

test("selecting a table, a row or a column in a canonical session selects what the command selects alone", () => {
  withMergedTable((manager, view) => {
    const baseline = manager.api.getCanonicalDocument();
    let checked = 0;
    view.state.doc.descendants((node, position) => {
      if (node.type.name !== "paragraph") return true;
      if (view.state.doc.resolve(position).parent.type.name === "doc")
        return false;
      for (const name of [
        "selectTable",
        "selectRow",
        "selectColumn",
      ] as const) {
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, position + 1),
          ),
        );
        const command = singletonManager.getCommand(name)?.();
        if (command === undefined) return panic(`Missing ${name}`);
        let alone: EditorState | undefined;
        command(view.state, (transaction) => {
          alone = view.state.apply(transaction);
        });
        if (alone === undefined) return panic(`${name} selects nothing`);
        expect(manager.api.executeCommand(command)).toBe(true);
        expect(view.state.selection.toJSON()).toEqual(alone.selection.toJSON());
        expect(view.state.doc.eq(alone.doc)).toBe(true);
        expect(manager.api.getCanonicalDocument()).toEqual(baseline);
        expect(manager.api.canUndo()).toBe(false);
        checked += 1;
      }
      return false;
    });
    expect(checked).toBe(15);
  });
});

test("TOC view helper publishes through the controller in editing and suggesting", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Heading" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected TOC heading fixture");
  paragraph.paraId = "12345678";
  paragraph.formatting = { outlineLevel: { kind: "heading", level: 0 } };
  const gaps: unknown[] = [];
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    onSessionRefusal: (_reason, ground) => gaps.push(ground.gap),
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView();
    if (view === null) panic("Expected TOC controller view");
    const before = manager.api.getCanonicalDocument();
    manager.api.setSelection(8);
    expect(insertTableOfContentsInView(view, { title: "Contents" })).toEqual({
      type: "applied",
    });
    const accepted = manager.api.getCanonicalDocument();
    expect(accepted?.package.document.content).toHaveLength(3);
    expect(manager.api.undo()).toBe(true);
    expect(manager.api.getCanonicalDocument()).toEqual(before);
    expect(manager.api.redo()).toBe(true);
    expect(manager.api.getCanonicalDocument()).toEqual(accepted);
    expect(
      manager.api.setCanonicalMode({ type: "suggesting", author: "Reviewer" }),
    ).toBe(true);
    // A suggested contents list is recorded, and undo takes it back whole.
    expect(insertTableOfContentsInView(view, { title: "Contents" })).toEqual({
      type: "applied",
    });
    expect(manager.api.getCanonicalDocument()).not.toEqual(accepted);
    expect(gaps).toEqual([]);
    expect(manager.api.undo()).toBe(true);
    expect(manager.api.getCanonicalDocument()).toEqual(accepted);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("TOC view helper refuses a view no session owns and leaves it as it was", () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Heading" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected TOC heading fixture");
  paragraph.formatting = { outlineLevel: { kind: "heading", level: 0 } };
  const doc = toProseDoc(source);
  const view = new EditorView(host, { state: EditorState.create({ doc }) });
  try {
    expect(insertTableOfContentsInView(view, { title: "Contents" })).toEqual({
      type: "refused",
      edit: DOCUMENT_EDIT_KIND.tableOfContents,
      reason: { condition: CANONICAL_CONDITION.notReady },
    });
    expect(view.state.doc).toBe(doc);
  } finally {
    view.destroy();
    host.remove();
    releaseDom();
  }
});

const SECONDARY_PUBLIC_STORIES = {
  header: { kind: "header", rId: "rIdSecondary" },
  footer: { kind: "footer", rId: "rIdSecondary" },
  footnote: { kind: "footnote", id: 21 },
  endnote: { kind: "endnote", id: 22 },
} as const satisfies Record<
  Exclude<OpStory, "main">["kind"],
  Exclude<OpStory, "main">
>;
const secondaryParagraph = (paraId: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text: "Source" }] }],
});

test.each([
  { atomic: true, dryRun: false, status: "committed" },
  { atomic: false, dryRun: false, status: "committed" },
  { atomic: true, dryRun: true, status: "previewed" },
] as const)(
  "canonical public operations edit each secondary story and undo it (%j)",
  ({ atomic, dryRun, status }) => {
    GlobalRegistrator.register();
    const exercised = new Set<string>();
    try {
      for (const story of Object.values(SECONDARY_PUBLIC_STORIES)) {
        exercised.add(story.kind);
        const host = document.createElement("div");
        document.body.append(host);
        const source = createEmptyDocument({ initialText: "Main" });
        const main = source.package.document.content.at(0);
        if (main?.type !== "paragraph") panic("Missing body fixture");
        main.paraId = "74000000";
        const content = [
          secondaryParagraph("74000001"),
          secondaryParagraph("74000002"),
        ];
        let publicStory: FolioDocumentOperationStory;
        switch (story.kind) {
          case "header":
          case "footer": {
            publicStory = { type: story.kind, relationshipId: story.rId };
            if (story.kind === "header")
              source.package.headers = new Map([
                [story.rId, { type: "header", hdrFtrType: "default", content }],
              ]);
            else
              source.package.footers = new Map([
                [story.rId, { type: "footer", hdrFtrType: "default", content }],
              ]);
            break;
          }
          case "footnote":
            publicStory = { type: story.kind, noteId: story.id };
            source.package.footnotes = [
              { type: story.kind, id: story.id, content },
            ];
            main.content.push({
              type: "run",
              content: [{ type: "footnoteRef", id: story.id }],
            });
            break;
          case "endnote":
            publicStory = { type: story.kind, noteId: story.id };
            source.package.endnotes = [
              { type: story.kind, id: story.id, content },
            ];
            main.content.push({
              type: "run",
              content: [{ type: "endnoteRef", id: story.id }],
            });
            break;
        }
        const { deps } = makeDeps({
          getHost: () => host,
          getDocument: () => source,
          getDocumentContext: () => source,
        });
        const manager = createHiddenEditorManager(deps);
        try {
          manager.ensureView();
          const view =
            manager.getView() ?? panic("Missing canonical body view");
          const before =
            manager.api.getCanonicalDocument() ??
            panic("Missing canonical model");
          const bodyState = view.state;
          const projection =
            manager.api.getCanonicalStoryProjection(story) ??
            panic("Missing valid secondary projection");
          const result = manager.api.applyCanonicalDocumentOperations({
            undefinedReferences: "refuse",
            story: publicStory,
            snapshot: createFolioAIEditSnapshot(projection),
            batch: {
              version: 1,
              mode: "direct",
              atomic,
              dryRun,
              operations: content.map(({ paraId }, index) => ({
                id: `replace-${index}`,
                type: "replaceBlock",
                blockId: paraId ?? panic("Missing fixture identity"),
                text: "Changed",
              })),
            },
          });
          expect(result?.status).toBe(status);
          expect(result?.skipped).toEqual([]);
          const storyText = () =>
            manager.api.getCanonicalStoryProjection(story)?.textContent;
          if (dryRun) {
            expect(result?.undoHandle).toBeNull();
            expect(view.state).toBe(bodyState);
            expect(
              manager.api.getCanonicalStoryProjection(story)?.eq(projection),
            ).toBe(true);
            assertExactModel(manager.api.getCanonicalDocument(), before);
            continue;
          }
          // Both paragraphs of the story changed; the body is untouched.
          expect(result?.applied.map(({ id }) => id)).toEqual([
            "replace-0",
            "replace-1",
          ]);
          expect(storyText()).toBe("ChangedChanged");
          expect(view.state.doc.textContent).toBe(bodyState.doc.textContent);
          // Undo restores the story as it was read.
          const handle = result?.undoHandle ?? panic("Missing undo handle");
          expect(
            manager.api.undoCanonicalDocumentOperations(handle)?.status,
          ).toBe("undone");
          expect(storyText()).toBe(projection.textContent);
          assertExactModel(manager.api.getCanonicalDocument(), before);
        } finally {
          manager.destroyView();
          host.remove();
        }
      }
      expect([...exercised].sort()).toEqual(
        Object.keys(SECONDARY_PUBLIC_STORIES).sort(),
      );
    } finally {
      GlobalRegistrator.unregister();
    }
  },
);

test.each([
  { key: "Home", selectionType: "all" },
  { key: "End", selectionType: "all" },
  { key: "Home", selectionType: "node" },
  { key: "End", selectionType: "node" },
] as const)(
  "native navigation leaves a note selection before canonical typing (%j)",
  ({ key, selectionType }) => {
    GlobalRegistrator.register();
    const bodyHost = document.createElement("div");
    const noteHost = document.createElement("div");
    document.body.append(bodyHost, noteHost);
    const source = createEmptyDocument({ initialText: "Body" });
    const body = source.package.document.content.at(0);
    if (body?.type !== "paragraph") panic("Missing body fixture.");
    body.paraId = "74000004";
    source.package.footnotes = [
      { type: "footnote", id: 1, content: [secondaryParagraph("74000003")] },
    ];
    const { deps } = makeDeps({
      getHost: () => bodyHost,
      getDocument: () => source,
      getDocumentContext: () => source,
    });
    const manager = createHiddenEditorManager(deps);
    const notes = createNoteEditorManager({
      getHost: () => noteHost,
      getDocument: () => source,
      getCanonicalApi: () => manager.api,
      readCanonicalDocument: () => manager.readCanonicalDocument(),
      getStyles: () => null,
      getTheme: () => null,
    });
    try {
      manager.ensureView();
      const view =
        notes.activate({ kind: "footnote", noteId: 1 }) ??
        panic("Missing note view.");
      const initialSelection =
        selectionType === "all"
          ? new AllSelection(view.state.doc)
          : NodeSelection.create(view.state.doc, 0);
      view.dispatch(view.state.tr.setSelection(initialSelection));
      const position = key === "Home" ? 1 : view.state.doc.content.size - 1;
      const caret = view.domAtPos(position);
      const range = document.createRange();
      range.setStart(caret.node, caret.offset);
      range.collapse(true);
      const selection = document.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(range);
      view.dom.dispatchEvent(new KeyboardEvent("keyup", { key }));
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "x",
          cancelable: true,
        }),
      );
      expect(view.state.doc.textContent).toBe(
        key === "Home" ? "xSource" : "Sourcex",
      );
      const accepted = manager.api.getCanonicalDocument();
      expect(
        manager.api.applyCanonicalStoryHistory({
          view,
          story: { kind: "footnote", id: 1 },
          direction: "undo",
        }),
      ).toBe(true);
      expect(view.state.doc.textContent).toBe("Source");
      expect(
        manager.api.applyCanonicalStoryHistory({
          view,
          story: { kind: "footnote", id: 1 },
          direction: "redo",
        }),
      ).toBe(true);
      assertExactModel(manager.api.getCanonicalDocument(), accepted);
    } finally {
      notes.destroy();
      manager.destroyView();
      bodyHost.remove();
      noteHost.remove();
      GlobalRegistrator.unregister();
    }
  },
);

test("committed version keys survive composition and distinguish document loads", () => {
  GlobalRegistrator.register();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Versioned" });
  const paragraph = source.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Missing version fixture.");
  paragraph.paraId = "75100000";
  let identity = "first";
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
    getDocumentIdentity: () => identity,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const initial = manager.api.getCanonicalCommittedVersion();
    expect(initial).not.toBeNull();
    manager.api.setSelection(2);
    expect(manager.api.getCanonicalCommittedVersion()).toBe(initial);
    expect(manager.api.updateCanonicalInputLifecycle("beginComposition")).toBe(
      true,
    );
    expect(manager.api.getCanonicalCommittedVersion()).toBe(initial);
    expect(manager.api.getCanonicalDocument).toThrow(
      "Composition must finish before taking a snapshot.",
    );
    manager.api.updateCanonicalInputLifecycle("endComposition");
    expect(manager.api.getCanonicalCommittedVersion()).toBe(initial);
    const view = manager.getView() ?? panic("Missing versioned view.");
    view.dom.dispatchEvent(
      new InputEvent("beforeinput", {
        inputType: "insertText",
        data: "x",
        cancelable: true,
      }),
    );
    const committed = manager.api.getCanonicalCommittedVersion();
    expect(committed).not.toBe(initial);
    expect(manager.api.undo()).toBe(true);
    const undone = manager.api.getCanonicalCommittedVersion();
    expect(undone).not.toBe(initial);
    expect(undone).not.toBe(committed);
    expect(manager.api.redo()).toBe(true);
    expect(manager.api.getCanonicalCommittedVersion()).not.toBe(undone);
    identity = "second";
    manager.syncExternalDocument();
    expect(manager.api.getCanonicalCommittedVersion()).not.toBe(initial);
  } finally {
    manager.destroyView();
    host.remove();
    GlobalRegistrator.unregister();
  }
});

test("read-only switches synchronize DOM editability without changing the authored state", () => {
  GlobalRegistrator.register();
  let readOnly = false;
  const host = document.createElement("div");
  const source = createEmptyDocument({ initialText: "Read-only state" });
  const { deps } = makeDeps({
    getHost: () => host,
    getReadOnly: () => readOnly,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("Expected editor view");
    const state = view.state;
    for (const mode of [true, false, true, false]) {
      readOnly = mode;
      manager.syncEditable();
      expect(view.editable).toBe(!mode);
      expect(view.dom.getAttribute("contenteditable")).toBe(String(!mode));
      expect(view.dom.getAttribute("aria-readonly")).toBe(String(mode));
      const write = spyOn(view.dom, "setAttribute");
      try {
        manager.syncEditable();
        expect(write).not.toHaveBeenCalled();
      } finally {
        write.mockRestore();
      }
      expect(view.state).toBe(state);
    }
  } finally {
    manager.destroyView();
    GlobalRegistrator.unregister();
  }
});

test("typing after the browser moved the caret lands there in both session modes", () => {
  const releaseDom = acquireHarnessDom();
  try {
    for (const _session of ["canonical"] as const) {
      const host = document.createElement("div");
      document.body.append(host);
      const source = createEmptyDocument({ initialText: "RAISEDTEXT" });
      const refusals: string[] = [];
      const { deps } = makeDeps({
        getHost: () => host,
        getDocument: () => source,
        getDocumentContext: () => source,
        getExtensionManager: () => singletonManager,
        onSessionRefusal: (reason) => refusals.push(reason),
      });
      const manager = createHiddenEditorManager(deps);
      try {
        manager.ensureView();
        const view = manager.getView() ?? panic("Missing typing view");
        view.dispatch(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, 6)),
        );
        // End moves the DOM caret; ProseMirror has not observed it yet.
        const { node, offset } = view.domAtPos(11, 1);
        const native = document.getSelection();
        native?.removeAllRanges();
        native?.collapse(node, offset);
        view.dom.dispatchEvent(
          new KeyboardEvent("keydown", {
            bubbles: true,
            cancelable: true,
            key: "X",
          }),
        );
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: "X",
          }),
        );
        expect(refusals).toEqual([]);
        expect(view.state.doc.textContent).toBe("RAISEDTEXTX");
        expect(view.state.selection.from).toBe(12);
      } finally {
        manager.destroyView();
        host.remove();
      }
    }
  } finally {
    releaseDom();
  }
});

test("a canonical body view comes from the host's sync, never from a story read", () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument({ initialText: "Start" });
  const { deps } = makeDeps({
    getHost: () => host,
    getDocument: () => source,
    getDocumentContext: () => source,
  });
  const manager = createHiddenEditorManager(deps);
  try {
    // Reading a story answers from the session it finds and creates nothing.
    expect(manager.api.getCanonicalStoryProjection(OP_STORIES.MAIN)).toBeNull();
    expect(manager.getView()).toBeNull();
    // The host's sync is what brings the view the session lives in.
    manager.syncExternalDocument();
    expect(manager.getView()).not.toBeNull();
    expect(
      manager.api.getCanonicalStoryProjection(OP_STORIES.MAIN),
    ).not.toBeNull();
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});
