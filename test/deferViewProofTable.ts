import { expect, setSystemTime } from "bun:test";

import { DEFERRED_VIEW_CAPTURE_EVENTS } from "@stll/folio-core/controller/hiddenEditorManager";
import { DOCX_EDITOR_REF_NO_VIEW_KEYS } from "@stll/folio-core/controller/refViewPolicy";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "@stll/folio-core/document-operations";
import { ensureParaIds } from "@stll/folio-core/docx/ensureParaIds";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx } from "@stll/folio-core/docx/rezip";
import type { Document } from "@stll/folio-core/types/document";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

export type DeferViewDocxEditorRef = {
  getReadOnlyReason: () => unknown;
  find: (searchText: string) => unknown;
  findNext: () => unknown;
  findPrevious: () => unknown;
  getFindResult: () => unknown;
  clearFind: () => void;
  getDocument: () => Document | null;
  hasPendingChanges: () => boolean;
  getEditorRef: () => unknown;
  getEditor: () => {
    isViewRequested: () => boolean;
    getLayout: () => { pages: readonly unknown[] } | null;
    getView: () => {
      dom: HTMLElement;
      state: {
        selection: { from: number; to: number };
        doc: {
          textContent: string;
          childCount: number;
          lastChild: { textContent: string } | null;
        };
      };
    } | null;
  } | null;
  observeCanonicalSaves: (
    mirror: {
      write: (payload: {
        version: number;
        buffer: ArrayBuffer;
      }) => Promise<void>;
      onError: (error: Error) => void;
    },
    onAcknowledged?: () => void,
  ) => { dispose: () => void } | null;
  save: (options?: { selective?: boolean }) => Promise<ArrayBuffer | null>;
  setZoom: (zoom: number) => void;
  getZoom: () => number;
  focus: () => void;
  getCurrentPage: () => number;
  getTotalPages: () => number;
  scrollToPage: (pageNumber: number) => void;
  scrollToParaId: (paraId: string) => boolean;
  openPrintPreview: () => void;
  print: () => void;
  preparePrint: (choice: {
    view: "no-markup";
    comments: boolean;
  }) => Promise<{ dispose: () => void } | null>;
  getReviewState: () => unknown;
  openFind: () => void;
  openReplace: () => void;
  loadDocument: (doc: Document) => void;
  loadDocumentBuffer: (buffer: ArrayBuffer) => Promise<void>;
  ensureEditorView: (options?: { focus?: boolean }) => void;
  createAIEditSnapshot: () => { blocks: ReadonlyArray<{ id: string }> } | null;
  applyDocumentOperations: (options: {
    undefinedReferences: "refuse";
    snapshot: never;
    batch: {
      version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
      operations: never[];
    };
  }) => unknown;
  undoDocumentOperations: (undoHandle: never) => unknown;
  applyAIEditOperations: (options: {
    undefinedReferences: "refuse";
    snapshot: never;
    operations: never[];
  }) => unknown;
  acceptAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  rejectAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  undo: () => boolean;
  redo: () => boolean;
  scrollToAIEditOperation: (revisionIds: number | readonly number[]) => boolean;
  scrollToBlock: (blockId: string) => boolean;
  highlightPassage: (options: { blockId: string; passage: string }) => unknown;
  clearPassageHighlight: () => void;
  showInDocument: (target: { kind: "block"; blockId: string }) => boolean;
  getSuggestions: () => readonly unknown[];
  exportPendingSuggestions: () => readonly unknown[];
  loadPendingSuggestions: (records: readonly unknown[]) => readonly unknown[];
  acceptSuggestion: (suggestionId: string) => unknown;
  rejectSuggestion: (suggestionId: string) => boolean;
  scrollToSuggestion: (suggestionId: string) => boolean;
  getTrackedChanges: () => readonly unknown[];
  getCommentAnchors: () => readonly unknown[];
  setCommentsPanelOpen: (open: boolean) => void;
  openCommentComposer: () => boolean;
  captureCommentSelection: () => unknown;
  replyToComment: (
    parentId: number,
    input: { author: string; text: string },
  ) => unknown;
  getSelectionText: () => string;
  getPageText: (page: number) => string | null;
  getTargetPage: (target: { kind: "block"; blockId: string }) => number | null;
  getPositionPage: (position: {
    story: { kind: "body" };
    paraId: string;
    offset: number;
  }) => number | null;
  autocomplete: {
    get: () => unknown;
    start: (options: { requestId: string }) => string | null;
    clear: () => void;
  };
  getAnonymizationMatches: () => readonly unknown[];
  openHeaderFooter: (
    position: "header" | "footer",
    pageNumber: number,
  ) => boolean;
  insertField: (field: { kind: "pageNumber" }) => boolean;
  updateFields: () => Promise<boolean>;
  getBlockRect: (blockId: string) => unknown;
  getBlockRects: (blockIds: readonly string[]) => ReadonlyMap<string, unknown>;
  getScrollRoot: () => HTMLElement | null;
  onLayoutChange: (listener: () => void) => () => void;
  getContentControls: () => readonly unknown[];
  scrollToContentControl: (id: string) => boolean;
  setContentControlContent: (id: string, text: string) => unknown;
  setContentControlValue: (id: string, value: unknown) => unknown;
  removeContentControl: (id: string) => unknown;
};

export type DeferViewRefKey = keyof DeferViewDocxEditorRef;

export type RefGapProbeContext = {
  ref: DeferViewDocxEditorRef;
  altDocument: Document;
  altBuffer: ArrayBuffer;
};

export type RefGapProbe = {
  /** Whether calling this member in the gap must synchronously mount the view. */
  expectMounted: boolean;
  /** Invoke the member and return a deterministic value to compare gap vs mounted. */
  run: (ctx: RefGapProbeContext) => Promise<unknown> | unknown;
  /** Whether `save()` bytes should be compared after running the probe. */
  compareBytes?: boolean;
};

export const createProofDocument = async (
  initialText = "Alpha paragraph for deferred view proof",
): Promise<{ document: Document; buffer: ArrayBuffer }> => {
  const base = createEmptyDocument({ initialText });
  const buffer = await createDocx(base);
  const document = await parseDocx(buffer);
  return { document, buffer };
};

export const createHeaderFooterProofDocument = async (
  headerText = "Proof Header Text",
): Promise<{
  document: Document;
  buffer: ArrayBuffer;
  headerRId: string;
}> => {
  const base = createEmptyDocument({ initialText: "Body with header" });
  const headerRId = "rIdHeader1";
  base.package.headers = new Map([
    [
      headerRId,
      {
        type: "header",
        hdrFtrType: "default",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "run", content: [{ type: "text", text: headerText }] },
            ],
          },
        ],
      },
    ],
  ]);
  base.package.document.finalSectionProperties = {
    ...base.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: headerRId }],
  };
  const bytes = (await ensureParaIds(await createDocx(base))).docx;
  const buffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer;
  const document = await parseDocx(buffer);
  const resolvedRId =
    document.package.document.finalSectionProperties?.headerReferences?.[0]
      ?.rId ??
    Array.from(document.package.headers?.keys() ?? [])[0] ??
    headerRId;
  return { document, buffer, headerRId: resolvedRId };
};

export const createTrackedChangeProofDocument = async (
  insertedText = "Tracked clause addition",
): Promise<{ document: Document; buffer: ArrayBuffer }> => {
  const base = createEmptyDocument({ initialText: "Base clause " });
  const withRevision: Document = {
    ...base,
    package: {
      ...base.package,
      document: {
        ...base.package.document,
        content: [
          {
            type: "paragraph",
            content: [
              {
                type: "run",
                content: [{ type: "text", text: "Base clause " }],
              },
              {
                type: "insertion",
                info: {
                  id: 7,
                  author: "Reviewer",
                  date: "2026-12-22T00:00:00Z",
                },
                content: [
                  {
                    type: "run",
                    content: [{ type: "text", text: insertedText }],
                  },
                ],
              },
            ],
          },
        ],
      },
    },
  };
  const buffer = await createDocx(withRevision);
  const document = await parseDocx(buffer);
  return { document, buffer };
};

export const DOCX_EDITOR_REF_GAP_PROBES = {
  getReadOnlyReason: {
    expectMounted: false,
    run: ({ ref }) => ref.getReadOnlyReason(),
  },
  find: {
    expectMounted: true,
    run: ({ ref }) => {
      const result = ref.find("Alpha") as { totalMatches?: number } | null;
      return result?.totalMatches ?? null;
    },
  },
  findNext: {
    expectMounted: true,
    run: ({ ref }) => ref.findNext(),
  },
  findPrevious: {
    expectMounted: true,
    run: ({ ref }) => ref.findPrevious(),
  },
  getFindResult: {
    expectMounted: true,
    run: ({ ref }) => ref.getFindResult(),
  },
  clearFind: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.clearFind();
      return "ok";
    },
  },
  getDocument: {
    expectMounted: true,
    run: ({ ref }) =>
      ref.getDocument()?.package.document.content.length ?? null,
  },
  hasPendingChanges: {
    expectMounted: false,
    run: ({ ref }) => ref.hasPendingChanges(),
  },
  getEditorRef: {
    expectMounted: false,
    run: ({ ref }) => ref.getEditorRef() !== null,
  },
  getEditor: {
    expectMounted: false,
    run: ({ ref }) => ref.getEditor() !== null,
  },
  observeCanonicalSaves: {
    expectMounted: true,
    run: ({ ref }) => {
      const observer = ref.observeCanonicalSaves({
        write: async () => {},
        onError: () => {},
      });
      const registered = observer !== null;
      observer?.dispose();
      return registered;
    },
  },
  save: {
    expectMounted: true,
    compareBytes: true,
    run: async ({ ref }) => {
      const buf = await ref.save();
      return buf ? buf.byteLength > 0 : false;
    },
  },
  setZoom: {
    expectMounted: false,
    run: ({ ref }) => {
      ref.setZoom(1.25);
      return ref.getZoom();
    },
  },
  getZoom: {
    expectMounted: false,
    run: ({ ref }) => ref.getZoom(),
  },
  focus: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.focus();
      return "ok";
    },
  },
  getCurrentPage: {
    expectMounted: false,
    run: ({ ref }) => ref.getCurrentPage(),
  },
  getTotalPages: {
    expectMounted: false,
    run: ({ ref }) => ref.getTotalPages(),
  },
  scrollToPage: {
    expectMounted: false,
    run: ({ ref }) => {
      ref.scrollToPage(1);
      return ref.getCurrentPage();
    },
  },
  scrollToParaId: {
    expectMounted: true,
    run: ({ ref }) => ref.scrollToParaId("missing-para-id"),
  },
  openPrintPreview: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.openPrintPreview();
      return "ok";
    },
  },
  print: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.print();
      return "ok";
    },
  },
  preparePrint: {
    expectMounted: false,
    run: async ({ ref }) => {
      const prepared = await ref.preparePrint({
        view: "no-markup",
        comments: false,
      });
      prepared?.dispose();
      return prepared !== null;
    },
  },
  getReviewState: {
    expectMounted: false,
    run: ({ ref }) => ref.getReviewState(),
  },
  openFind: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.openFind();
      return "ok";
    },
  },
  openReplace: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.openReplace();
      return "ok";
    },
  },
  loadDocument: {
    expectMounted: false,
    run: ({ ref, altDocument }) => {
      ref.loadDocument(altDocument);
      return "ok";
    },
  },
  loadDocumentBuffer: {
    expectMounted: false,
    run: async ({ ref, altBuffer }) => {
      await ref.loadDocumentBuffer(altBuffer);
      return "ok";
    },
  },
  ensureEditorView: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.ensureEditorView({ focus: false });
      return ref.getEditor()?.getView() !== null;
    },
  },
  createAIEditSnapshot: {
    expectMounted: true,
    run: ({ ref }) => ref.createAIEditSnapshot()?.blocks.length ?? null,
  },
  applyDocumentOperations: {
    expectMounted: true,
    compareBytes: true,
    run: ({ ref }) => {
      // Do not call createAIEditSnapshot() on `ref` first (that would mount
      // the view before applyDocumentOperations runs).
      const res = ref.applyDocumentOperations({
        undefinedReferences: "refuse",
        snapshot: { documentVersion: "0", blocks: [] } as never,
        batch: {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          operations: [],
        },
      }) as { status?: string };
      return res.status ?? null;
    },
  },
  undoDocumentOperations: {
    expectMounted: true,
    run: ({ ref }) => {
      const res = ref.undoDocumentOperations({
        kind: "missing",
      } as never) as { status?: string };
      return res.status ?? null;
    },
  },
  applyAIEditOperations: {
    expectMounted: true,
    compareBytes: true,
    run: ({ ref }) => {
      // Do not call createAIEditSnapshot() on `ref` first (that would mount
      // the view before applyAIEditOperations runs).
      const res = ref.applyAIEditOperations({
        undefinedReferences: "refuse",
        snapshot: { documentVersion: "0", blocks: [] } as never,
        operations: [],
      }) as { status?: string };
      return res.status ?? null;
    },
  },
  acceptAIEditOperation: {
    expectMounted: true,
    run: ({ ref }) => ref.acceptAIEditOperation(999999),
  },
  rejectAIEditOperation: {
    expectMounted: true,
    run: ({ ref }) => ref.rejectAIEditOperation(999999),
  },
  undo: {
    expectMounted: true,
    run: ({ ref }) => ref.undo(),
  },
  redo: {
    expectMounted: true,
    run: ({ ref }) => ref.redo(),
  },
  scrollToAIEditOperation: {
    expectMounted: true,
    run: ({ ref }) => ref.scrollToAIEditOperation(999999),
  },
  scrollToBlock: {
    expectMounted: true,
    run: ({ ref }) => ref.scrollToBlock("missing-block"),
  },
  highlightPassage: {
    expectMounted: true,
    run: ({ ref }) =>
      ref.highlightPassage({ blockId: "missing-block", passage: "Alpha" }),
  },
  clearPassageHighlight: {
    expectMounted: true,
    run: ({ ref }) => {
      ref.clearPassageHighlight();
      return "ok";
    },
  },
  showInDocument: {
    expectMounted: true,
    run: ({ ref }) =>
      ref.showInDocument({ kind: "block", blockId: "missing-block" }),
  },
  getSuggestions: {
    expectMounted: true,
    run: ({ ref }) => ref.getSuggestions().length,
  },
  exportPendingSuggestions: {
    expectMounted: true,
    run: ({ ref }) => ref.exportPendingSuggestions().length,
  },
  loadPendingSuggestions: {
    expectMounted: true,
    run: ({ ref }) => ref.loadPendingSuggestions([]).length,
  },
  acceptSuggestion: {
    expectMounted: true,
    run: ({ ref }) => ref.acceptSuggestion("missing"),
  },
  rejectSuggestion: {
    expectMounted: true,
    run: ({ ref }) => ref.rejectSuggestion("missing"),
  },
  scrollToSuggestion: {
    expectMounted: true,
    run: ({ ref }) => ref.scrollToSuggestion("missing"),
  },
  getTrackedChanges: {
    expectMounted: true,
    run: ({ ref }) => ref.getTrackedChanges().length,
  },
  getCommentAnchors: {
    expectMounted: true,
    run: ({ ref }) => ref.getCommentAnchors().length,
  },
  setCommentsPanelOpen: {
    expectMounted: false,
    run: ({ ref }) => {
      ref.setCommentsPanelOpen(false);
      return "ok";
    },
  },
  openCommentComposer: {
    expectMounted: true,
    run: ({ ref }) => ref.openCommentComposer(),
  },
  captureCommentSelection: {
    expectMounted: true,
    run: ({ ref }) => ref.captureCommentSelection() !== null,
  },
  replyToComment: {
    expectMounted: true,
    run: ({ ref }) =>
      (
        ref.replyToComment(999999, { author: "Tester", text: "Reply" }) as {
          status?: string;
        }
      ).status ?? null,
  },
  getSelectionText: {
    expectMounted: true,
    run: ({ ref }) => ref.getSelectionText(),
  },
  getPageText: {
    expectMounted: true,
    run: ({ ref }) => ref.getPageText(1),
  },
  getTargetPage: {
    expectMounted: true,
    run: ({ ref }) =>
      ref.getTargetPage({ kind: "block", blockId: "missing-block" }),
  },
  getPositionPage: {
    expectMounted: true,
    run: ({ ref }) =>
      ref.getPositionPage({
        story: { kind: "body" },
        paraId: "missing-para",
        offset: 0,
      }),
  },
  autocomplete: {
    expectMounted: true,
    run: ({ ref }) => {
      const id = ref.autocomplete.start({ requestId: "gap-probe" });
      ref.autocomplete.clear();
      return id;
    },
  },
  getAnonymizationMatches: {
    expectMounted: true,
    run: ({ ref }) => ref.getAnonymizationMatches().length,
  },
  openHeaderFooter: {
    expectMounted: true,
    run: ({ ref }) => ref.openHeaderFooter("header", 1),
  },
  insertField: {
    expectMounted: true,
    compareBytes: true,
    run: ({ ref }) => ref.insertField({ kind: "pageNumber" }),
  },
  updateFields: {
    expectMounted: true,
    compareBytes: true,
    run: ({ ref }) => ref.updateFields(),
  },
  getBlockRect: {
    expectMounted: true,
    run: ({ ref }) => ref.getBlockRect("missing-block"),
  },
  getBlockRects: {
    expectMounted: true,
    run: ({ ref }) => ref.getBlockRects(["missing-block"]).size,
  },
  getScrollRoot: {
    expectMounted: false,
    run: ({ ref }) => ref.getScrollRoot() !== null,
  },
  onLayoutChange: {
    expectMounted: false,
    run: ({ ref }) => {
      const stop = ref.onLayoutChange(() => {});
      stop();
      return true;
    },
  },
  getContentControls: {
    expectMounted: true,
    run: ({ ref }) => ref.getContentControls().length,
  },
  scrollToContentControl: {
    expectMounted: true,
    run: ({ ref }) => ref.scrollToContentControl("missing-cc"),
  },
  setContentControlContent: {
    expectMounted: true,
    run: ({ ref }) =>
      (
        ref.setContentControlContent("missing-cc", "hello") as {
          status?: string;
        }
      )?.status ?? null,
  },
  setContentControlValue: {
    expectMounted: true,
    run: ({ ref }) =>
      (
        ref.setContentControlValue("missing-cc", {
          kind: "checkbox",
          checked: true,
        }) as { status?: string }
      )?.status ?? null,
  },
  removeContentControl: {
    expectMounted: true,
    run: ({ ref }) =>
      (ref.removeContentControl("missing-cc") as { status?: string })?.status ??
      null,
  },
} as const satisfies Record<DeferViewRefKey, RefGapProbe>;

export const getRefGapProbeEntries = (): ReadonlyArray<
  readonly [DeferViewRefKey, RefGapProbe]
> =>
  Object.entries(DOCX_EDITOR_REF_GAP_PROBES) as unknown as ReadonlyArray<
    readonly [DeferViewRefKey, RefGapProbe]
  >;

export type MountedEditorHarness = {
  ref: DeferViewDocxEditorRef;
  container: HTMLElement;
  cleanup: () => Promise<void>;
};

export const assertRefProbeCoverage = (
  runtimeKeys: readonly string[],
): void => {
  const probeKeys = new Set(Object.keys(DOCX_EDITOR_REF_GAP_PROBES));
  const actualKeys = new Set(runtimeKeys);
  expect(actualKeys).toEqual(probeKeys);

  // Every probe with expectMounted === false must be in the explicit allowlist.
  for (const [key, probe] of Object.entries(DOCX_EDITOR_REF_GAP_PROBES)) {
    if (!probe.expectMounted) {
      expect(DOCX_EDITOR_REF_NO_VIEW_KEYS.has(key)).toBe(true);
    }
  }
};

export const readSelectionPair = (
  ref: DeferViewDocxEditorRef,
): { from: number; to: number } | null => {
  const view = ref.getEditor()?.getView() ?? null;
  if (!view) return null;
  return { from: view.state.selection.from, to: view.state.selection.to };
};

const FIXED_SAVE_CLOCK = new Date("2026-12-22T00:00:00.000Z");

export const saveBytes = async (
  ref: DeferViewDocxEditorRef,
): Promise<Uint8Array | null> => {
  setSystemTime(FIXED_SAVE_CLOCK);
  try {
    const buf = await ref.save();
    return buf ? new Uint8Array(buf) : null;
  } finally {
    setSystemTime();
  }
};

/**
 * Exercise every `DEFERRED_VIEW_CAPTURE_EVENTS` event type in the gap vs after
 * mount: asserts synchronous view creation, identical selection & saved bytes,
 * and that mounting never steals focus from another element inside the container.
 */
export const runCaptureEventsEquivalence = async (options: {
  mount: (mode: "gap" | "mounted") => Promise<MountedEditorHarness>;
}): Promise<void> => {
  const exercised: string[] = [];
  for (const eventType of DEFERRED_VIEW_CAPTURE_EVENTS) {
    exercised.push(eventType);
    const gapHarness = await options.mount("gap");
    const mountedHarness = await options.mount("mounted");
    try {
      expect(gapHarness.ref.getEditor()?.isViewRequested()).toBe(false);
      expect(mountedHarness.ref.getEditor()?.isViewRequested()).toBe(true);

      const gapInput = document.createElement("input");
      gapInput.type = "text";
      gapHarness.container.append(gapInput);

      const mountedInput = document.createElement("input");
      mountedInput.type = "text";
      mountedHarness.container.append(mountedInput);

      const dispatch = (target: HTMLElement): void => {
        const event = new Event(eventType, { bubbles: true, cancelable: true });
        target.dispatchEvent(event);
      };

      if (eventType === "focusin") {
        expect(gapHarness.ref.getEditor()?.isViewRequested()).toBe(false);
        gapInput.focus();
      } else {
        // Focus the input without triggering focusin so the event under test is
        // what mounts the view (asserted directly below).
        const stopFocus = (e: Event): void => {
          e.stopImmediatePropagation();
        };
        window.addEventListener("focusin", stopFocus, true);
        window.addEventListener("focus", stopFocus, true);
        try {
          gapInput.focus();
        } finally {
          window.removeEventListener("focusin", stopFocus, true);
          window.removeEventListener("focus", stopFocus, true);
        }
        expect(gapHarness.ref.getEditor()?.isViewRequested()).toBe(false);
        dispatch(gapInput);
      }
      expect(gapHarness.ref.getEditor()?.isViewRequested()).toBe(true);
      expect(gapHarness.ref.getEditor()?.getView()).not.toBeNull();
      // Mounting on capture must never steal focus from the target input.
      expect(document.activeElement).toBe(gapInput);

      mountedInput.focus();
      if (eventType !== "focusin") {
        dispatch(mountedInput);
      }
      expect(document.activeElement).toBe(mountedInput);

      expect(readSelectionPair(gapHarness.ref)).toEqual(
        readSelectionPair(mountedHarness.ref),
      );
      expect(await saveBytes(gapHarness.ref)).toEqual(
        await saveBytes(mountedHarness.ref),
      );
    } finally {
      await gapHarness.cleanup();
      await mountedHarness.cleanup();
    }
  }
  expect(new Set(exercised)).toEqual(new Set(DEFERRED_VIEW_CAPTURE_EVENTS));
};

type GapEventCase = {
  name: string;
  dispatch: (target: HTMLElement) => void;
  targetViewDomWhenMounted?: boolean;
  expectParagraphCount?: number;
  expectFocusOnView?: boolean;
  expectViewDomEvent?: string;
};

const GAP_EVENT_CASES: readonly GapEventCase[] = [
  {
    name: "keydown:character",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "Z",
          code: "KeyZ",
          bubbles: true,
          cancelable: true,
        }),
      );
    },
    expectFocusOnView: true,
  },
  {
    name: "keydown:Enter",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "Enter",
          code: "Enter",
          bubbles: true,
          cancelable: true,
        }),
      );
    },
    expectParagraphCount: 2,
  },
  {
    name: "keydown:Backspace",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "Backspace",
          code: "Backspace",
          bubbles: true,
          cancelable: true,
        }),
      );
    },
    expectFocusOnView: true,
  },
  {
    name: "keydown:ArrowRight",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "ArrowRight",
          code: "ArrowRight",
          bubbles: true,
          cancelable: true,
        }),
      );
    },
    expectFocusOnView: true,
  },
  {
    name: "keydown:shortcut-SelectAll",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "a",
          code: "KeyA",
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        }),
      );
    },
    expectFocusOnView: true,
  },
  {
    name: "beforeinput",
    dispatch: (target) => {
      target.dispatchEvent(
        new Event("beforeinput", { bubbles: true, cancelable: true }),
      );
    },
  },
  {
    name: "paste",
    targetViewDomWhenMounted: true,
    dispatch: (target) => {
      target.dispatchEvent(
        new ClipboardEvent("paste", { bubbles: true, cancelable: true }),
      );
    },
    expectViewDomEvent: "paste",
  },
  {
    name: "drop",
    dispatch: (target) => {
      target.dispatchEvent(
        new Event("drop", { bubbles: true, cancelable: true }),
      );
    },
  },
  {
    name: "compositionstart",
    dispatch: (target) => {
      target.dispatchEvent(
        new Event("compositionstart", { bubbles: true, cancelable: true }),
      );
    },
  },
  {
    name: "pointerdown",
    dispatch: (target) => {
      target.dispatchEvent(
        new Event("pointerdown", { bubbles: true, cancelable: true }),
      );
    },
  },
];

export const runGapKeyAndEventProof = async (
  mount: (
    mode: "gap" | "mounted",
    document: Document,
  ) => Promise<MountedEditorHarness>,
  findKeyTarget: (container: HTMLElement) => HTMLElement,
): Promise<void> => {
  const { document: doc } = await createProofDocument("Hello world");
  for (const eventCase of GAP_EVENT_CASES) {
    const gap = await mount("gap", doc);
    const mounted = await mount("mounted", doc);
    try {
      expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
      expect(mounted.ref.getEditor()?.isViewRequested()).toBe(true);

      const gapTarget = findKeyTarget(gap.container);
      const mountedViewDom = mounted.ref.getEditor()?.getView()?.dom;
      const mountedTarget =
        eventCase.targetViewDomWhenMounted &&
        mountedViewDom instanceof HTMLElement
          ? mountedViewDom
          : findKeyTarget(mounted.container);

      let viewDomSawEvent = false;
      const trackViewDomEvent = (e: Event): void => {
        const viewDom = gap.ref.getEditor()?.getView()?.dom;
        if (viewDom && e.target === viewDom) {
          viewDomSawEvent = true;
        }
      };
      if (eventCase.expectViewDomEvent) {
        gap.container.addEventListener(
          eventCase.expectViewDomEvent,
          trackViewDomEvent,
          true,
        );
      }
      try {
        eventCase.dispatch(gapTarget);
      } finally {
        if (eventCase.expectViewDomEvent) {
          gap.container.removeEventListener(
            eventCase.expectViewDomEvent,
            trackViewDomEvent,
            true,
          );
        }
      }
      const gapView = gap.ref.getEditor()?.getView();
      if (eventCase.expectFocusOnView) {
        expect(gapView?.dom === document.activeElement).toBe(true);
      }
      eventCase.dispatch(mountedTarget);

      expect(gap.ref.getEditor()?.isViewRequested()).toBe(true);
      const mountedView = mounted.ref.getEditor()?.getView();
      expect(gapView).not.toBeNull();
      const gapText = gapView?.state.doc.textContent ?? "";
      const mountedText = mountedView?.state.doc.textContent ?? "";
      expect(gapText).toBe(mountedText);
      if (eventCase.expectParagraphCount !== undefined) {
        expect(gapView?.state.doc.childCount).toBe(
          eventCase.expectParagraphCount,
        );
      }
      if (eventCase.expectViewDomEvent) {
        expect(viewDomSawEvent).toBe(true);
      }
      expect(readSelectionPair(gap.ref)).toEqual(
        readSelectionPair(mounted.ref),
      );
    } finally {
      await gap.cleanup();
      await mounted.cleanup();
    }
  }
};
