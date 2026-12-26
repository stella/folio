import { describe, expect, mock, test } from "bun:test";
import type { Command, EditorState } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { Layout } from "../layout-engine/types";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { Document } from "../types/document";
import { NO_ANONYMIZATION_HIGHLIGHTS } from "./anonymizationHighlights";
import { createFolioEditor, type FolioEditorDocumentIO } from "./folioEditor";
import { createFolioEditorEmitter } from "./folioEditorEvents";
import { type HiddenEditorApi, NO_AUTOCOMPLETE } from "./hiddenEditorApi";
import type { LayoutRunOptions } from "./layoutRunOptions";

// Sentinels: opaque stand-ins for the heavy PM/layout objects. The controller
// only forwards these through; it never inspects them, so a tagged object stands
// in for the real type without constructing a real EditorState/Layout.
/* oxlint-disable typescript/no-unsafe-type-assertion -- opaque test sentinels, forwarded only */
const sentinelState = { sentinel: "state" } as unknown as EditorState;
const sentinelView = { sentinel: "view" } as unknown as EditorView;
const sentinelDocument = { sentinel: "document" } as unknown as Document;
const sentinelLayout = { sentinel: "layout" } as unknown as Layout;
const sentinelCommand = { sentinel: "command" } as unknown as Command;
const sentinelDocx = new Uint8Array([1, 2, 3]);
const sentinelBuffer = sentinelDocx.buffer;
/* oxlint-enable typescript/no-unsafe-type-assertion */

type Call = { method: string; args: unknown[] };

const createFakeDocumentIO = (): {
  documentIO: FolioEditorDocumentIO;
  calls: Call[];
} => {
  const calls: Call[] = [];
  return {
    calls,
    documentIO: {
      getDocx: async (options) => {
        calls.push({ method: "getDocx", args: [options] });
        return sentinelBuffer;
      },
      loadDocument: (document) => {
        calls.push({ method: "loadDocument", args: [document] });
      },
      loadDocx: async (input) => {
        calls.push({ method: "loadDocx", args: [input] });
      },
    },
  };
};

const createFakeApi = (): { api: HiddenEditorApi; calls: Call[] } => {
  const calls: Call[] = [];
  const record =
    (method: string) =>
    (...args: unknown[]): void => {
      calls.push({ method, args });
    };
  const api: HiddenEditorApi = {
    ensureView: record("ensureView"),
    ensureViewIfLoaded: record("ensureViewIfLoaded"),
    isViewRequested: () => {
      calls.push({ method: "isViewRequested", args: [] });
      return true;
    },
    isCanonicalComposing: () => false,
    mountedBy: () => false,
    readCurrentState: () => {
      calls.push({ method: "readCurrentState", args: [] });
      return sentinelState;
    },
    getState: () => {
      calls.push({ method: "getState", args: [] });
      return sentinelState;
    },
    getView: () => {
      calls.push({ method: "getView", args: [] });
      return sentinelView;
    },
    getDocument: () => {
      calls.push({ method: "getDocument", args: [] });
      return sentinelDocument;
    },
    getCanonicalComments: () => null,
    getCanonicalCommittedVersion: () => null,
    getCanonicalDocument: () => null,
    observeCanonicalSaves: () => null,
    captureCanonicalSave: () => null,
    isCanonicalSaveCurrent: () => false,
    markCanonicalSaved: () => {},
    hasCanonicalPendingChanges: () => null,
    setCanonicalMode: () => false,
    resolveCanonicalRevisions: () => false,
    resolveCanonicalSuggestion: () => false,
    updateCanonicalInputLifecycle: (action) => {
      calls.push({ method: "updateCanonicalInputLifecycle", args: [action] });
      return action === "beginComposition";
    },
    applyCanonicalStoryHistory: () => false,
    applyCanonicalOperations: () => false,
    applyCanonicalDocumentOperations: () => null,
    undoCanonicalDocumentOperations: () => null,
    applyCanonicalComment: () => null,
    applyCanonicalSectionProperties: () => null,
    getCanonicalStorySelection: () => null,
    getCanonicalStoryProjection: () => null,
    replaceCanonicalStoryText: () => false,
    applyCanonicalStoryStructure: () => false,
    cutCanonicalStory: () => false,
    pasteCanonicalStory: () => false,
    decideCanonicalStoryCommand: () => undefined,
    decideCanonicalStoryPaste: () => undefined,
    noteCanonicalStoryView: () => {},

    focus: record("focus"),
    blur: record("blur"),
    isFocused: () => {
      calls.push({ method: "isFocused", args: [] });
      return true;
    },
    executeCommand: (command) => {
      calls.push({ method: "executeCommand", args: [command] });
      return true;
    },
    undo: () => {
      calls.push({ method: "undo", args: [] });
      return true;
    },
    redo: () => {
      calls.push({ method: "redo", args: [] });
      return true;
    },
    canUndo: () => {
      calls.push({ method: "canUndo", args: [] });
      return true;
    },
    canRedo: () => {
      calls.push({ method: "canRedo", args: [] });
      return true;
    },
    setSelection: record("setSelection"),
    setNodeSelection: record("setNodeSelection"),
    setCellSelection: record("setCellSelection"),
    scrollToSelection: record("scrollToSelection"),
    editorPositionAt: () => null,
    getAnonymizationHighlights: () => NO_ANONYMIZATION_HIGHLIGHTS,
    insertField: (field, target) => {
      calls.push({ method: "insertField", args: [field, target] });
      return true;
    },
    updateFields: () => {
      calls.push({ method: "updateFields", args: [] });
      return Promise.resolve(true);
    },
    autocomplete: NO_AUTOCOMPLETE,
  };
  return { api, calls };
};

describe("createFolioEditor", () => {
  test("delegating methods forward args and return the underlying value", () => {
    const { api, calls } = createFakeApi();
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => api,
      getLayout: () => sentinelLayout,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    expect(editor.isViewRequested()).toBe(true);
    expect(editor.getState()).toBe(sentinelState);
    expect(editor.getView()).toBe(sentinelView);
    expect(editor.getDocument()).toBe(sentinelDocument);
    expect(editor.isFocused()).toBe(true);
    expect(editor.executeCommand(sentinelCommand)).toBe(true);
    expect(editor.undo()).toBe(true);
    expect(editor.redo()).toBe(true);
    expect(editor.canUndo()).toBe(true);
    expect(editor.canRedo()).toBe(true);
    for (const action of [
      "beginComposition",
      "endComposition",
      "settleComposition",
      "breakUndoGroup",
    ] as const) {
      expect(editor.updateCanonicalInputLifecycle(action)).toBe(
        action === "beginComposition",
      );
      expect(calls).toContainEqual({
        method: "updateCanonicalInputLifecycle",
        args: [action],
      });
    }

    editor.ensureView();
    editor.focus();
    editor.blur();
    editor.setSelection(2, 5);
    editor.setNodeSelection(7);
    editor.setCellSelection(3, 9);
    editor.scrollToSelection();

    expect(calls).toContainEqual({ method: "ensureView", args: [] });
    expect(calls).toContainEqual({ method: "setSelection", args: [2, 5] });
    expect(calls).toContainEqual({ method: "setNodeSelection", args: [7] });
    expect(calls).toContainEqual({ method: "setCellSelection", args: [3, 9] });
    expect(calls).toContainEqual({
      method: "executeCommand",
      args: [sentinelCommand],
    });
  });

  test("reads the editor api fresh on every call", async () => {
    let current: HiddenEditorApi | null = null;
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => current,
      getLayout: () => null,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    const field = { instruction: "DATE", displayText: "cached" };
    expect(editor.insertField(field)).toBe(false);
    expect(await editor.updateFields()).toBe(false);
    expect(editor.getState()).toBeNull();
    expect(editor.updateCanonicalInputLifecycle("beginComposition")).toBe(
      false,
    );
    expect(editor.applyCanonicalSectionProperties({ marginLeft: 900 })).toEqual(
      {
        status: "refused",
        ground: { condition: CANONICAL_CONDITION.notReady },
        message: "The editor is not ready for section changes.",
      },
    );

    const { api, calls } = createFakeApi();
    current = api;
    expect(editor.insertField(field)).toBe(true);
    const target = {
      view: sentinelView,
      story: { kind: "footnote", id: 2 },
    } as const;
    expect(editor.insertField(field, target)).toBe(true);
    expect(await editor.updateFields()).toBe(true);
    expect(calls).toEqual([
      { method: "ensureViewIfLoaded", args: [] },
      { method: "insertField", args: [field, undefined] },
      { method: "ensureViewIfLoaded", args: [] },
      { method: "insertField", args: [field, target] },
      { method: "ensureViewIfLoaded", args: [] },
      { method: "updateFields", args: [] },
    ]);
    expect(editor.getState()).toBe(sentinelState);
    expect(
      editor.applyCanonicalSectionProperties({ marginLeft: 900 }),
    ).toBeNull();
    expect(editor.autocomplete).toBe(editor.autocomplete);
  });

  test("getters yield documented defaults when there is no view", () => {
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    expect(editor.getState()).toBeNull();
    expect(editor.getView()).toBeNull();
    expect(editor.getDocument()).toBeNull();
    expect(editor.isViewRequested()).toBe(false);
    expect(editor.isFocused()).toBe(false);
    expect(editor.executeCommand(sentinelCommand)).toBe(false);
    expect(editor.undo()).toBe(false);
    expect(editor.redo()).toBe(false);
    expect(editor.canUndo()).toBe(false);
    expect(editor.canRedo()).toBe(false);
  });

  test("void methods are no-ops when there is no view", () => {
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    expect(() => {
      editor.ensureView();
      editor.focus();
      editor.blur();
      editor.setSelection(0);
      editor.setNodeSelection(0);
      editor.setCellSelection(0, 1);
      editor.scrollToSelection();
    }).not.toThrow();
  });

  test("relayout runs layout for the current state with reason manual", () => {
    const { api } = createFakeApi();
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => api,
      getLayout: () => sentinelLayout,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    editor.relayout();

    expect(runLayout).toHaveBeenCalledTimes(1);
    expect(runLayout).toHaveBeenCalledWith(sentinelState, { reason: "manual" });
  });

  test("relayout is a no-op when there is no view", () => {
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    editor.relayout();

    expect(runLayout).not.toHaveBeenCalled();
  });

  test("getLayout returns the dep's value", () => {
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => sentinelLayout,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter: createFolioEditorEmitter(),
    });

    expect(editor.getLayout()).toBe(sentinelLayout);
  });

  test("on subscribes through the emitter and the unsubscribe works", () => {
    const emitter = createFolioEditorEmitter();
    const runLayout = mock<(s: EditorState, o: LayoutRunOptions) => void>();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout,
      getDocumentIO: () => createFakeDocumentIO().documentIO,
      emitter,
    });

    const seen: Document[] = [];
    const unsubscribe = editor.on("docChange", (doc) => {
      seen.push(doc);
    });

    emitter.emit("docChange", sentinelDocument);
    expect(seen).toEqual([sentinelDocument]);

    unsubscribe();
    emitter.emit("docChange", sentinelDocument);
    expect(seen).toEqual([sentinelDocument]);
  });

  test("document I/O delegates through the controller without requiring a mounted view", async () => {
    const { calls, documentIO } = createFakeDocumentIO();
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout: () => undefined,
      getDocumentIO: () => documentIO,
      emitter: createFolioEditorEmitter(),
    });

    editor.loadDocument(sentinelDocument);
    await editor.loadDocx(sentinelDocx);
    expect(await editor.getDocx({ mode: "full" })).toBe(sentinelBuffer);

    expect(calls).toEqual([
      { method: "loadDocument", args: [sentinelDocument] },
      { method: "loadDocx", args: [sentinelDocx] },
      { method: "getDocx", args: [{ mode: "full" }] },
    ]);
  });

  test("keeps existing controller construction valid when document I/O is unused", () => {
    const editor = createFolioEditor({
      getEditorApi: () => null,
      getLayout: () => null,
      runLayout: () => undefined,
      emitter: createFolioEditorEmitter(),
    });

    expect(editor.getState()).toBeNull();
    expect(() => editor.loadDocument(sentinelDocument)).toThrow(
      "FolioEditor document I/O requires a getDocumentIO dependency",
    );
  });

  test("getPositionPage reads the page whose fragments show the position", () => {
    // Two pages: the first shows editor positions [1, 10), the second [10, 20).
    /* oxlint-disable typescript/no-unsafe-type-assertion -- the lookup reads only fragment bounds */
    const layout = {
      pages: [
        { fragments: [{ pmStart: 1, pmEnd: 10 }] },
        { fragments: [{ pmStart: 10, pmEnd: 20 }] },
      ],
    } as unknown as Layout;
    /* oxlint-enable typescript/no-unsafe-type-assertion */
    const { api } = createFakeApi();
    let currentLayout: Layout | null = null;
    const editor = createFolioEditor({
      // The fake API resolves a position to its offset as the editor position.
      getEditorApi: () => ({
        ...api,
        editorPositionAt: (position) =>
          position.blockId === "known" ? position.offset : null,
      }),
      getLayout: () => currentLayout,
      runLayout: () => {},
      emitter: createFolioEditorEmitter(),
    });
    const at = (offset: number, blockId = "known") =>
      editor.getPositionPage({ story: "main", blockId, offset });

    expect(at(3)).toBeNull();
    currentLayout = layout;
    expect(at(3)).toBe(1);
    expect(at(10)).toBe(2);
    // The end bound of the last fragment still belongs to its page.
    expect(at(20)).toBe(2);
    expect(at(3, "unknown")).toBeNull();
    expect(at(40)).toBeNull();
  });
});

test("autocomplete delegates only public methods across editor API replacement", () => {
  let current: HiddenEditorApi | null = null;
  const editor = createFolioEditor({
    getEditorApi: () => current,
    getLayout: () => null,
    runLayout: () => {},
    emitter: createFolioEditorEmitter(),
  });
  const autocomplete = editor.autocomplete;
  expect(autocomplete.start()).toBeNull();
  expect("subscribe" in autocomplete).toBe(false);
  expect("editorAnchor" in autocomplete).toBe(false);
  for (const requestId of ["first", "replacement"]) {
    const { api } = createFakeApi();
    api.autocomplete = { ...NO_AUTOCOMPLETE, start: () => requestId };
    current = api;
    expect(autocomplete.start()).toBe(requestId);
  }
});
