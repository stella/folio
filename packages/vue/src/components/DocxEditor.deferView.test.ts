import { panic } from "better-result";
import { afterAll, expect, spyOn, test } from "bun:test";

import * as afterFirstPaint from "@stll/folio-core/controller/afterFirstPaint";
import * as canonicalInputTimer from "@stll/folio-core/controller/canonicalInputTimer";
import * as deferredDisplayListPainter from "@stll/folio-core/controller/deferredDisplayListPainter";
import { DOCUMENT_CHANGE_NOTIFY_DELAY_MS } from "@stll/folio-core/controller/documentChangeNotification";
import { readInternalFolioEditor } from "@stll/folio-core/controller/folioEditor";
import * as layoutPipelineExecution from "@stll/folio-core/controller/layoutPipelineExecution";
import {
  PAGE_RENDERER,
  type PageRendererName,
} from "@stll/folio-core/display-list/editor/pageRenderer";
import * as documentFontFacts from "@stll/folio-core/fonts/documentFontFacts";
import type { Document } from "@stll/folio-core/types/document";

import { scopeEditorCss } from "../../../../scripts/lib/scoped-editor-css";
import {
  assertRefProbeCoverage,
  createHeaderFooterProofDocument,
  createProofDocument,
  createTrackedChangeProofDocument,
  type DeferViewDocxEditorRef,
  DOCX_EDITOR_REF_GAP_PROBES,
  getRefGapProbeEntries,
  type MountedEditorHarness,
  readSelectionPair,
  runCaptureEventsEquivalence,
  runGapKeyAndEventProof,
  saveBytes,
} from "../../../../test/deferViewProofTable";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import {
  VUE_LAYOUT_INPUT_KEYS,
  type VueLayoutInputKey,
} from "../composables/layoutInputsInternal";
import * as embeddedFontsMod from "../utils/embeddedFonts";
import * as hostFontsMod from "../utils/hostFonts";
import type { DocxEditorRef } from "./DocxEditor/types";

// Compile-time check: every key of Vue's DocxEditorRef is covered by the shared proof table.
type AssertAllVueRefKeysCovered = {
  [K in keyof DocxEditorRef]: (typeof DOCX_EDITOR_REF_GAP_PROBES)[K];
};
const _checkVueKeys: Record<keyof AssertAllVueRefKeysCovered, true> | null =
  null;
void _checkVueKeys;

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);
registerVueSfcLoader();

const { createApp, defineComponent, h, nextTick, shallowRef } =
  await import("vue");
const { default: DocxEditor } = await import("./DocxEditor.vue");

const waitFor = async (
  predicate: () => boolean,
  timeoutMs = 4000,
): Promise<void> => {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (predicate()) return;
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  expect(predicate()).toBe(true);
};

const mountVueEditor = async (options: {
  document?: Document;
  mode: "gap" | "mounted" | "auto";
  onEditorViewReady?: () => void;
  onError?: (error: Error) => void;
}): Promise<
  MountedEditorHarness & {
    setDocument: (nextDoc?: Document) => Promise<void>;
    releaseGap: () => void;
  }
> => {
  const container = document.createElement("div");
  document.body.append(container);
  let holdAfterPaint: ReturnType<typeof spyOn> | null = null;
  const heldCallbacks: Array<() => void> = [];
  if (options.mode === "gap") {
    holdAfterPaint = spyOn(
      afterFirstPaint,
      "scheduleAfterFirstPaint",
    ).mockImplementation((cb) => {
      heldCallbacks.push(cb);
      return () => {};
    });
  }

  const docRef = shallowRef<Document | undefined>(options.document);
  const editorRef = shallowRef<DocxEditorRef | null>(null);
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditor, {
            ref: editorRef,
            accessibleName: "Document editor",
            ...(docRef.value !== undefined ? { document: docRef.value } : {}),
            showToolbar: false,
            ...(options.onEditorViewReady
              ? { onEditorViewReady: options.onEditorViewReady }
              : {}),
            ...(options.onError ? { onError: options.onError } : {}),
          });
      },
    }),
  );
  app.mount(container);
  await nextTick();
  await new Promise((resolve) => setTimeout(resolve, 0));
  await nextTick();

  if (options.mode === "mounted") {
    await waitFor(() => editorRef.value?.getEditor()?.getView() !== null);
  } else if (options.mode === "gap" && options.document !== undefined) {
    await waitFor(() => editorRef.value?.getEditor()?.getLayout() !== null);
  }

  const ref = editorRef.value;
  if (!ref) throw new Error("Expected mounted Vue DocxEditorRef");

  return {
    ref: ref as unknown as DeferViewDocxEditorRef,
    container: (container.firstElementChild as HTMLElement | null) ?? container,
    setDocument: async (nextDoc?: Document) => {
      docRef.value = nextDoc;
      await nextTick();
    },
    releaseGap: () => {
      holdAfterPaint?.mockRestore();
      holdAfterPaint = null;
      while (heldCallbacks.length > 0) {
        const cb = heldCallbacks.shift();
        cb?.();
      }
    },
    cleanup: async () => {
      holdAfterPaint?.mockRestore();
      holdAfterPaint = null;
      app.unmount();
      container.remove();
    },
  };
};

test("Vue: every DocxEditorRef member produces equal results, selection, and bytes in the gap vs after mount", async () => {
  const { document: doc } = await createProofDocument();
  const { document: altDocument, buffer: altBuffer } =
    await createProofDocument("Replacement document");

  const inspect = await mountVueEditor({ document: doc, mode: "gap" });
  try {
    assertRefProbeCoverage(Object.keys(inspect.ref));
  } finally {
    await inspect.cleanup();
  }

  for (const [key, probe] of getRefGapProbeEntries()) {
    const gap = await mountVueEditor({ document: doc, mode: "gap" });
    const mounted = await mountVueEditor({ document: doc, mode: "mounted" });
    try {
      expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
      expect(mounted.ref.getEditor()?.isViewRequested()).toBe(true);

      const gapResult = await probe.run({
        ref: gap.ref,
        altDocument,
        altBuffer,
      });
      const mountedResult = await probe.run({
        ref: mounted.ref,
        altDocument,
        altBuffer,
      });

      expect(gapResult, `Vue ref member ${key} result mismatch`).toEqual(
        mountedResult,
      );
      expect(
        gap.ref.getEditor()?.isViewRequested(),
        `Vue ref member ${key} viewRequested mismatch`,
      ).toBe(probe.expectMounted);

      if (probe.expectMounted) {
        expect(
          readSelectionPair(gap.ref),
          `Vue ref member ${key} selection mismatch`,
        ).toEqual(readSelectionPair(mounted.ref));
      }
      if (probe.compareBytes) {
        expect(
          await saveBytes(gap.ref),
          `Vue ref member ${key} saved bytes mismatch`,
        ).toEqual(await saveBytes(mounted.ref));
      }
    } finally {
      await gap.cleanup();
      await mounted.cleanup();
    }
  }
}, 60_000);

test("Vue: no document loaded mounts nothing and reports no error", async () => {
  const errors: Error[] = [];
  const harness = await mountVueEditor({
    mode: "gap",
    onError: (err) => errors.push(err),
  });
  try {
    expect(harness.ref.getEditor()?.isViewRequested() ?? false).toBe(false);
    expect(harness.ref.getDocument()).toBeNull();
    expect(harness.ref.createAIEditSnapshot()).toBeNull();
    expect(harness.ref.find("anything")).toBeNull();
    expect(harness.ref.getEditor()?.isViewRequested() ?? false).toBe(false);
    expect(errors).toEqual([]);
  } finally {
    await harness.cleanup();
  }
});

test("Vue: all 11 capture events mount synchronously without stealing focus", async () => {
  const { document: doc } = await createProofDocument();
  await runCaptureEventsEquivalence({
    mount: (mode) => mountVueEditor({ document: doc, mode }),
  });
}, 30_000);

test("Vue: save() in the gap returns identical bytes to save() after mount", async () => {
  const { document: doc } = await createProofDocument("Save parity paragraph");
  const gap = await mountVueEditor({ document: doc, mode: "gap" });
  const mounted = await mountVueEditor({ document: doc, mode: "mounted" });
  try {
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
    const gapBytes = await saveBytes(gap.ref);
    const mountedBytes = await saveBytes(mounted.ref);
    expect(gapBytes).not.toBeNull();
    expect(gapBytes).toEqual(mountedBytes);
  } finally {
    await gap.cleanup();
    await mounted.cleanup();
  }
});

test("Vue lifecycle: open and wait fires onEditorViewReady exactly once (no manual ensure)", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1);
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(readyCount).toBe(1);
  } finally {
    await harness.cleanup();
  }
});

test("Vue lifecycle: zoom change in the gap still fires onEditorViewReady exactly once", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    harness.ref.setZoom(1.25);
    await waitFor(() => readyCount === 1);
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(readyCount).toBe(1);
    expect(harness.ref.getZoom()).toBe(1.25);
  } finally {
    await harness.cleanup();
  }
});

test("Vue lifecycle: frame that never fires still mounts via bounded fallback", async () => {
  const { document: doc } = await createProofDocument();
  const previousRaf = globalThis.requestAnimationFrame;
  const previousCancelRaf = globalThis.cancelAnimationFrame;
  globalThis.requestAnimationFrame = () => 1;
  globalThis.cancelAnimationFrame = () => {};
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1, 1500);
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(readyCount).toBe(1);
  } finally {
    globalThis.requestAnimationFrame = previousRaf;
    globalThis.cancelAnimationFrame = previousCancelRaf;
    await harness.cleanup();
  }
});

const holdFallbackTimers = () => {
  const orig = canonicalInputTimer.setCanonicalInputTimer;
  return spyOn(
    canonicalInputTimer,
    "setCanonicalInputTimer",
  ).mockImplementation((cb, delayMs) => {
    if (delayMs >= afterFirstPaint.DEFAULT_AFTER_FIRST_PAINT_FALLBACK_MS) {
      return setTimeout(() => {}, 60_000);
    }
    return orig(cb, delayMs);
  });
};

test("Vue lifecycle: throwing layout still mounts via notifyLayoutFailed", async () => {
  const { document: doc } = await createProofDocument();
  const holdFallback = holdFallbackTimers();
  let threwOnce = false;
  const origBuild = documentFontFacts.buildDocumentFontFacts;
  const spy = spyOn(
    documentFontFacts,
    "buildDocumentFontFacts",
  ).mockImplementation((...args) => {
    if (!threwOnce) {
      threwOnce = true;
      throw new Error("Simulated layout failure");
    }
    return origBuild(...args);
  });
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1, 1500);
    expect(threwOnce).toBe(true);
    expect(readyCount).toBe(1);
  } finally {
    spy.mockRestore();
    holdFallback.mockRestore();
    await harness.cleanup();
  }
});

test("Vue lifecycle: unmount in the gap fires onEditorViewReady zero times", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: doc,
    mode: "gap",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
  await harness.cleanup();
  await new Promise((resolve) => setTimeout(resolve, 200));
  expect(readyCount).toBe(0);
});

test("Vue lifecycle: second document loaded in the gap mounts once with the second document", async () => {
  const { document: docA } = await createProofDocument("First document body");
  const { document: docB } = await createProofDocument("Second document body");
  let readyCount = 0;
  const harness = await mountVueEditor({
    document: docA,
    mode: "gap",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    await harness.setDocument(docB);
    harness.releaseGap();
    await waitFor(() => readyCount === 1);
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(readyCount).toBe(1);
    expect(harness.ref.getEditor()?.getView()?.state.doc.textContent).toContain(
      "Second document body",
    );
  } finally {
    await harness.cleanup();
  }
});

test("Vue: tracked changes appear in the review panel during the gap without mounting EditorView", async () => {
  const { document: doc } = await createTrackedChangeProofDocument(
    "Tracked clause addition",
  );
  const harness = await mountVueEditor({ document: doc, mode: "gap" });
  try {
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    const origFocus = HTMLElement.prototype.focus;
    HTMLElement.prototype.focus = () => {};
    try {
      harness.ref.setCommentsPanelOpen(true);
      await waitFor(() => {
        const panel = harness.container.querySelector(
          '[data-testid="folio-comments"]',
        );
        return (
          panel?.textContent?.includes("Tracked clause addition") === true &&
          panel.textContent.includes("Reviewer")
        );
      }, 1500);
    } finally {
      HTMLElement.prototype.focus = origFocus;
    }
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
  } finally {
    await harness.cleanup();
  }
});

test("Vue: header/footer openHeaderFooter in the gap matches after mount", async () => {
  const { document: doc, headerRId } = await createHeaderFooterProofDocument();
  const gap = await mountVueEditor({ document: doc, mode: "gap" });
  const mounted = await mountVueEditor({ document: doc, mode: "mounted" });
  try {
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
    expect(mounted.ref.getEditor()?.isViewRequested()).toBe(true);

    const gapOpened = gap.ref.openHeaderFooter("header", 1);
    const mountedOpened = mounted.ref.openHeaderFooter("header", 1);
    expect(gapOpened).toBe(mountedOpened);
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(true);
    expect(
      (
        gap.ref.getEditorRef() as {
          getHfView?: (rId: string) => unknown;
        } | null
      )?.getHfView?.(headerRId) != null,
    ).toBe(
      (
        mounted.ref.getEditorRef() as {
          getHfView?: (rId: string) => unknown;
        } | null
      )?.getHfView?.(headerRId) != null,
    );
    expect(await saveBytes(gap.ref)).toEqual(await saveBytes(mounted.ref));
  } finally {
    await gap.cleanup();
    await mounted.cleanup();
  }
});

test("Vue: header/footer views stay unbuilt in the gap, getHfView mounts and returns current header, and second document drops old views", async () => {
  const first = await createHeaderFooterProofDocument("First Doc Header");
  const second = await createHeaderFooterProofDocument("Second Doc Header");
  expect(second.headerRId).toBe(first.headerRId);
  const gap = await mountVueEditor({ document: first.document, mode: "gap" });
  try {
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
    // No HF ProseMirror view is built during the gap before first paint.
    expect(gap.container.querySelector("[data-hf-r-id]")).toBeNull();

    const readHfText = (): string | null => {
      const hfView = (
        gap.ref.getEditorRef() as {
          getHfView?: (
            rId: string,
          ) => { state?: { doc?: { textContent?: string } } } | null;
        } | null
      )?.getHfView?.(first.headerRId);
      return hfView?.state?.doc?.textContent ?? null;
    };

    // Calling getHfView in the gap mounts the view and returns the HF editor.
    expect(readHfText()).toContain("First Doc Header");
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(true);

    // Swapping to a second document with the same rId shows the second header.
    await gap.setDocument(second.document);
    await new Promise((resolve) => setTimeout(resolve, 0));
    await nextTick();
    expect(readHfText()).toContain("Second Doc Header");
    expect(readHfText()).not.toContain("First Doc Header");
  } finally {
    await gap.cleanup();
  }
});

test("Vue: ready fires before mount, deferred mount skips duplicate layout and preserves focus on another input", async () => {
  const { document: doc } = await createProofDocument();
  const container = document.createElement("div");
  document.body.append(container);
  const externalInput = document.createElement("input");
  externalInput.type = "text";
  document.body.append(externalInput);
  externalInput.focus();

  const heldCallbacks: Array<() => void> = [];
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation((cb) => {
    heldCallbacks.push(cb);
    return () => {};
  });

  const docRef = shallowRef<Document | undefined>(doc);
  const editorRef = shallowRef<DocxEditorRef | null>(null);
  let readyCount = 0;
  let layoutEvents = 0;
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditor, {
            ref: editorRef,
            accessibleName: "Document editor",
            ...(docRef.value !== undefined ? { document: docRef.value } : {}),
            showToolbar: false,
            onReady: () => {
              readyCount += 1;
            },
          });
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await waitFor(() => readyCount === 1 && heldCallbacks.length > 0, 1500);
    const ref = editorRef.value;
    expect(ref).not.toBeNull();
    // Ready fired and view is still deferred.
    expect(ref?.getEditor()?.isViewRequested()).toBe(false);
    expect(container.querySelector(".docx-editor-vue__loading")).toBeNull();

    const unsubLayout = ref?.onLayoutChange(() => {
      layoutEvents += 1;
    });
    try {
      // Mount the deferred view while externalInput holds focus.
      for (const cb of heldCallbacks.splice(0)) cb();
      await nextTick();
      await new Promise((resolve) => setTimeout(resolve, 40));
      expect(ref?.getEditor()?.isViewRequested()).toBe(true);
      expect(ref?.getEditor()?.getView()).not.toBeNull();
      // No second initial layout when painted layout already matches.
      expect(layoutEvents).toBe(0);
      // Focus must remain on externalInput.
      expect(document.activeElement).toBe(externalInput);
    } finally {
      unsubLayout?.();
    }
  } finally {
    holdAfterPaint.mockRestore();
    app.unmount();
    container.remove();
    externalInput.remove();
  }
});

test("Vue: first key and capture events in the gap produce equal doc and selection to after mount", async () => {
  await runGapKeyAndEventProof(
    (mode, document) => mountVueEditor({ document, mode }),
    (container) =>
      (container.querySelector(
        ".docx-editor-vue__pages-viewport",
      ) as HTMLElement | null) ?? container,
  );
});

test("Vue: second document and refused-then-valid start deferred, refused does not become ready, and refused/unloaded drops old HF views", async () => {
  const { Result } = await import("better-result");
  const canonicalSessionMod =
    await import("@stll/folio-core/canonical/canonicalSession");
  const { CanonicalSessionError } = canonicalSessionMod;
  const { CANONICAL_CONDITION } =
    await import("@stll/folio-core/types/canonicalCapabilities");
  const refusedDoc = (await createProofDocument("Refused Vue body")).document;
  const first = await createHeaderFooterProofDocument("First Vue HF");
  const second = await createHeaderFooterProofDocument("Second Vue HF");

  const origCreate = canonicalSessionMod.createCanonicalSession;
  const sessionSpy = spyOn(
    canonicalSessionMod,
    "createCanonicalSession",
  ).mockImplementation((doc, styles, options) => {
    if (doc === refusedDoc) {
      return Result.err(
        new CanonicalSessionError({
          ground: { condition: CANONICAL_CONDITION.notReady },
          message: "Refused by test",
          reason: "refused",
        }),
      );
    }
    return origCreate(doc, styles, options);
  });

  // 1) Refused document must not emit ready.
  const container = document.createElement("div");
  document.body.append(container);
  let readyCount = 0;
  const docRef = shallowRef<Document | undefined>(refusedDoc);
  const editorRef = shallowRef<DocxEditorRef | null>(null);
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditor, {
            ref: editorRef,
            accessibleName: "Document editor",
            ...(docRef.value !== undefined ? { document: docRef.value } : {}),
            showToolbar: false,
            onError: () => {},
            onReady: () => {
              readyCount += 1;
            },
          });
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 60));
    await nextTick();
    expect(readyCount).toBe(0);
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(false);

    // 2) Refused -> valid starts deferred (unrequested) and builds no HF views early.
    docRef.value = first.document;
    await nextTick();
    await waitFor(() => readyCount === 1, 1500);
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(false);
    expect(container.querySelector("[data-hf-r-id]")).toBeNull();

    // 3) Mount first doc via getHfView, then swap to second doc -> starts deferred & drops old HF views.
    const hf1 = (
      editorRef.value?.getEditorRef() as {
        getHfView?: (rId: string) => unknown;
      } | null
    )?.getHfView?.(first.headerRId);
    expect(hf1).not.toBeNull();
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(true);
    expect(container.querySelector("[data-hf-r-id]")).not.toBeNull();

    docRef.value = second.document;
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 40));
    await nextTick();
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(false);
    expect(container.querySelector("[data-hf-r-id]")).toBeNull();

    // 4) Mount second doc, then swap to refused -> drops old HF views.
    (
      editorRef.value?.getEditorRef() as {
        getHfView?: (rId: string) => unknown;
      } | null
    )?.getHfView?.(second.headerRId);
    expect(container.querySelector("[data-hf-r-id]")).not.toBeNull();
    docRef.value = refusedDoc;
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 40));
    await nextTick();
    expect(container.querySelector("[data-hf-r-id]")).toBeNull();
  } finally {
    sessionSpy.mockRestore();
    holdAfterPaint.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: outline reads prepared state in the gap on initial load and document swap without mounting EditorView", async () => {
  const { createDocx } = await import("@stll/folio-core/docx/createDocx");
  const { ensureParaIds } = await import("@stll/folio-core/docx/ensureParaIds");
  const { parseDocx } = await import("@stll/folio-core/docx/parser");
  const { createEmptyDocument } =
    await import("@stll/folio-core/utils/createDocument");

  const buildHeadingDoc = async (headingText: string): Promise<Document> => {
    const base = createEmptyDocument({ initialText: headingText });
    const firstPara = base.package.document.content[0];
    if (firstPara && firstPara.type === "paragraph") {
      firstPara.formatting = {
        ...firstPara.formatting,
        styleId: "Heading1",
      };
    }
    base.package.styles = {
      ...base.package.styles,
      styles: [
        ...(base.package.styles?.styles ?? []),
        { styleId: "Heading1", name: "heading 1", type: "paragraph" },
      ],
    };
    const { docx } = await ensureParaIds(await createDocx(base));
    return parseDocx(docx.slice().buffer);
  };

  const doc1 = await buildHeadingDoc("Alpha Heading");
  const doc2 = await buildHeadingDoc("Beta Heading");

  const headingCollector =
    await import("@stll/folio-core/utils/headingCollector");
  const collectedTexts: string[][] = [];
  const origCollect = headingCollector.collectHeadings;
  const collectSpy = spyOn(
    headingCollector,
    "collectHeadings",
  ).mockImplementation((doc, styles) => {
    const result = origCollect(doc, styles);
    collectedTexts.push(result.map((heading) => heading.text));
    return result;
  });

  const container = document.createElement("div");
  document.body.append(container);
  const docRef = shallowRef<Document | undefined>(doc1);
  const editorRef = shallowRef<DocxEditorRef | null>(null);
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditor, {
            ref: editorRef,
            accessibleName: "Document editor",
            ...(docRef.value !== undefined ? { document: docRef.value } : {}),
            showToolbar: false,
            showOutline: true,
          });
      },
    }),
  );
  app.mount(container);
  try {
    await nextTick();
    await waitFor(
      () => collectedTexts.some((list) => list.includes("Alpha Heading")),
      1500,
    );
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(false);

    docRef.value = doc2;
    await nextTick();
    await waitFor(
      () => collectedTexts.some((list) => list.includes("Beta Heading")),
      1500,
    );
    expect(editorRef.value?.getEditor()?.isViewRequested()).toBe(false);

    // Mount the view, then perform 10 caret/selection moves: outline must NOT
    // re-collect headings on selection changes.
    const view = editorRef.value?.getEditor()?.getView();
    expect(view).not.toBeNull();
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 20));
    const countBeforeMoves = collectedTexts.length;
    if (view) {
      const { TextSelection } = await import("prosemirror-state");
      const maxPos = Math.max(1, view.state.doc.content.size - 1);
      for (let i = 0; i < 10; i += 1) {
        const pos = Math.min(1 + (i % maxPos), maxPos);
        view.dispatch(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)),
        );
      }
    }
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(collectedTexts.length).toBe(countBeforeMoves);

    // A burst of typing collects them once, with the change notice after it.
    for (let typed = 0; typed < 3; typed += 1) {
      view?.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: "x",
        }),
      );
      await nextTick();
    }
    await new Promise((resolve) =>
      setTimeout(resolve, DOCUMENT_CHANGE_NOTIFY_DELAY_MS + 100),
    );
    expect(collectedTexts.length).toBe(countBeforeMoves + 1);
    expect(collectedTexts.at(-1)?.at(0)).toContain("xxx");
  } finally {
    collectSpy.mockRestore();
    holdAfterPaint.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: every watched layout input change in the pre-mount gap repaints pages before mount", async () => {
  const { useDocxEditor } = await import("../composables/useDocxEditor");
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});

  const container = document.createElement("div");
  const pagesEl = document.createElement("div");
  const hiddenEl = document.createElement("div");
  container.append(pagesEl, hiddenEl);
  document.body.append(container);

  const showMarginGuides = shallowRef(false);
  const marginGuideColor = shallowRef<string | undefined>(undefined);
  const pageRenderer = shallowRef<PageRendererName>(PAGE_RENDERER.legacy);
  const markupView = shallowRef<"all-markup" | "no-markup" | "original">(
    "all-markup",
  );
  const showCommentHighlights = shallowRef(true);
  const altChunkMarkerText = shallowRef("initial-alt");

  const mutators = {
    showMarginGuides: () => {
      showMarginGuides.value = true;
    },
    marginGuideColor: () => {
      marginGuideColor.value = "rgb(10, 20, 30)";
    },
    pageRenderer: () => {
      pageRenderer.value = PAGE_RENDERER.displayList;
    },
    markupView: () => {
      markupView.value = "no-markup";
    },
    showCommentHighlights: () => {
      showCommentHighlights.value = false;
    },
    altChunkMarkerText: () => {
      altChunkMarkerText.value = "updated-alt";
    },
  } as const satisfies Record<VueLayoutInputKey, () => void>;

  let composable!: ReturnType<typeof useDocxEditor>;
  const Host = defineComponent({
    setup() {
      composable = useDocxEditor({
        hiddenContainer: shallowRef(hiddenEl),
        pagesContainer: shallowRef(pagesEl),
        interactionContainer: shallowRef(container),
        deferView: true,
        showMarginGuides,
        marginGuideColor,
        pageRenderer,
        markupView,
        showCommentHighlights,
        altChunkMarkerText,
      });
      return () => h("div");
    },
  });

  const app = createApp(Host);
  app.mount(container);

  try {
    composable.loadDocument((await createProofDocument()).document);
    await waitFor(() => composable.layout.value !== null, 2000);
    expect(composable.editorView.value).toBeNull();

    const layoutEvents = { count: 0 };
    const off = composable.editor.on("layoutComplete", () => {
      layoutEvents.count += 1;
    });

    try {
      for (const key of VUE_LAYOUT_INPUT_KEYS) {
        const before = layoutEvents.count;
        mutators[key]();
        await nextTick();
        await waitFor(() => layoutEvents.count > before, 1000);
        expect(layoutEvents.count).toBeGreaterThan(before);
        expect(composable.editorView.value).toBeNull();
      }
    } finally {
      off();
    }
  } finally {
    holdAfterPaint.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: notifyFirstPaint waits while display-list painter is loading and fires once it paints", async () => {
  const { useDocxEditor } = await import("../composables/useDocxEditor");
  const { createDisplayListPagePainter } =
    await import("@stll/folio-core/display-list/editor/displayListPagePainter");
  let painterReady = false;
  let triggerReady: (() => void) | undefined;
  const loaderSpy = spyOn(
    deferredDisplayListPainter,
    "createDisplayListPainterLoader",
  ).mockImplementation((opts) => {
    triggerReady = opts.onReady;
    return () => (painterReady ? createDisplayListPagePainter : undefined);
  });
  let afterPaintCalls = 0;
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => {
    afterPaintCalls += 1;
    return () => {};
  });

  const container = document.createElement("div");
  const pagesEl = document.createElement("div");
  const hiddenEl = document.createElement("div");
  container.append(pagesEl, hiddenEl);
  document.body.append(container);

  let composable!: ReturnType<typeof useDocxEditor>;
  const Host = defineComponent({
    setup() {
      composable = useDocxEditor({
        hiddenContainer: shallowRef(hiddenEl),
        pagesContainer: shallowRef(pagesEl),
        interactionContainer: shallowRef(container),
        deferView: true,
        pageRenderer: "display-list",
      });
      return () => h("div");
    },
  });

  const app = createApp(Host);
  app.mount(container);

  try {
    composable.loadDocument((await createProofDocument()).document);
    await nextTick();
    await new Promise((resolve) => setTimeout(resolve, 30));
    // Initial layout returned "waiting" because displayListPagePainter was still loading.
    expect(afterPaintCalls).toBe(0);
    expect(composable.isReady.value).toBe(false);

    painterReady = true;
    triggerReady?.();
    await nextTick();
    await waitFor(() => afterPaintCalls === 1, 1000);
    expect(afterPaintCalls).toBe(1);
    expect(composable.isReady.value).toBe(true);
  } finally {
    loaderSpy.mockRestore();
    holdAfterPaint.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: with fallback held, painter load failure and renderer switch while waiting both mount and set isReady", async () => {
  const { useDocxEditor } = await import("../composables/useDocxEditor");
  const holdFallback = holdFallbackTimers();

  try {
    // Case A: painter load failure triggers notifyLayoutFailed and sets isReady = true.
    {
      let triggerError: ((error: Error) => void) | undefined;
      const loaderSpy = spyOn(
        deferredDisplayListPainter,
        "createDisplayListPainterLoader",
      ).mockImplementation((opts) => {
        triggerError = opts.onError;
        return () => undefined;
      });
      const container = document.createElement("div");
      const pagesEl = document.createElement("div");
      const hiddenEl = document.createElement("div");
      container.append(pagesEl, hiddenEl);
      document.body.append(container);
      const errors: Error[] = [];
      let composable!: ReturnType<typeof useDocxEditor>;
      const app = createApp(
        defineComponent({
          setup() {
            composable = useDocxEditor({
              hiddenContainer: shallowRef(hiddenEl),
              pagesContainer: shallowRef(pagesEl),
              interactionContainer: shallowRef(container),
              deferView: true,
              pageRenderer: PAGE_RENDERER.displayList,
              onError: (err) => errors.push(err),
            });
            return () => h("div");
          },
        }),
      );
      app.mount(container);
      try {
        composable.loadDocument((await createProofDocument()).document);
        await nextTick();
        await new Promise((resolve) => setTimeout(resolve, 30));
        expect(composable.editorView.value).toBeNull();
        expect(composable.isReady.value).toBe(false);

        triggerError?.(new Error("painter chunk failed"));
        await waitFor(() => composable.editorView.value !== null, 1000);
        expect(composable.editorView.value).not.toBeNull();
        expect(composable.isReady.value).toBe(true);
        expect(errors.length).toBeGreaterThanOrEqual(1);
      } finally {
        loaderSpy.mockRestore();
        app.unmount();
        container.remove();
      }
    }

    // Case B: switching pageRenderer away from display-list while waiting paints and mounts.
    {
      const loaderSpy = spyOn(
        deferredDisplayListPainter,
        "createDisplayListPainterLoader",
      ).mockImplementation(() => () => undefined);
      const container = document.createElement("div");
      const pagesEl = document.createElement("div");
      const hiddenEl = document.createElement("div");
      container.append(pagesEl, hiddenEl);
      document.body.append(container);
      const renderer = shallowRef<PageRendererName>(PAGE_RENDERER.displayList);
      let composable!: ReturnType<typeof useDocxEditor>;
      const app = createApp(
        defineComponent({
          setup() {
            composable = useDocxEditor({
              hiddenContainer: shallowRef(hiddenEl),
              pagesContainer: shallowRef(pagesEl),
              interactionContainer: shallowRef(container),
              deferView: true,
              pageRenderer: renderer,
            });
            return () => h("div");
          },
        }),
      );
      app.mount(container);
      try {
        composable.loadDocument((await createProofDocument()).document);
        await nextTick();
        await new Promise((resolve) => setTimeout(resolve, 30));
        expect(composable.editorView.value).toBeNull();
        expect(composable.isReady.value).toBe(false);

        renderer.value = PAGE_RENDERER.legacy;
        await nextTick();
        await waitFor(() => composable.editorView.value !== null, 1000);
        expect(composable.editorView.value).not.toBeNull();
        expect(composable.isReady.value).toBe(true);
      } finally {
        loaderSpy.mockRestore();
        app.unmount();
        container.remove();
      }
    }
  } finally {
    holdFallback.mockRestore();
  }
});

test("Vue: a preview that throws reports nothing, and a throwing onError does not stop the mount", async () => {
  const openingPreview =
    await import("@stll/folio-core/controller/openingPreview");
  const { createDocx } = await import("@stll/folio-core/docx/createDocx");
  const { parseDocx } = await import("@stll/folio-core/docx/parser");
  const { createEmptyDocument } =
    await import("@stll/folio-core/utils/createDocument");
  const { useDocxEditor } = await import("../composables/useDocxEditor");
  const holdFallback = holdFallbackTimers();
  const scheduled = spyOn(afterFirstPaint, "scheduleAfterFirstPaint");
  let triggerError: ((error: Error) => void) | undefined;
  const loaderSpy = spyOn(
    deferredDisplayListPainter,
    "createDisplayListPainterLoader",
  ).mockImplementation((opts) => {
    triggerError = opts.onError;
    return () => undefined;
  });
  const container = document.createElement("div");
  const pagesEl = document.createElement("div");
  const hiddenEl = document.createElement("div");
  container.append(pagesEl, hiddenEl);
  document.body.append(container);
  const renderer = shallowRef<PageRendererName>(PAGE_RENDERER.legacy);
  let composable!: ReturnType<typeof useDocxEditor>;
  let afterPreview: { ready: boolean; scheduled: number } | undefined;
  const previewSpy = spyOn(openingPreview, "paintOpening").mockImplementation(
    (run) => {
      run(() => panic("preview failed"));
      // Holds the full layout at "waiting", so only the preview could report.
      renderer.value = PAGE_RENDERER.displayList;
      afterPreview = {
        ready: composable.isReady.value,
        scheduled: scheduled.mock.calls.length,
      };
      return null;
    },
  );
  const errors: string[] = [];
  const app = createApp(
    defineComponent({
      setup() {
        composable = useDocxEditor({
          hiddenContainer: shallowRef(hiddenEl),
          pagesContainer: shallowRef(pagesEl),
          interactionContainer: shallowRef(container),
          deferView: true,
          openingPreview: () => () => {},
          pageRenderer: renderer,
          onError: (error) => {
            errors.push(error.message);
            if (error.message === "painter chunk failed")
              panic("host handler failed");
          },
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    // A preview needs at least two paragraphs.
    const base = createEmptyDocument({ initialText: "Alpha" });
    const { content } = base.package.document;
    base.package.document.content = [...content, ...content];
    composable.loadDocument(await parseDocx(await createDocx(base)));
    await waitFor(() => afterPreview !== undefined, 1000);
    expect(afterPreview).toEqual({ ready: false, scheduled: 0 });

    expect(() => triggerError?.(new Error("painter chunk failed"))).toThrow(
      "host handler failed",
    );
    await waitFor(() => composable.editorView.value !== null, 1000);
    expect(composable.isReady.value).toBe(true);
    expect(errors).toContain("painter chunk failed");
  } finally {
    previewSpy.mockRestore();
    loaderSpy.mockRestore();
    scheduled.mockRestore();
    holdFallback.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: after a swap to a refused document reLayout lays out that document, never the previous one", async () => {
  const { Result } = await import("better-result");
  const canonicalSessionMod =
    await import("@stll/folio-core/canonical/canonicalSession");
  const { CanonicalSessionError } = canonicalSessionMod;
  const { CANONICAL_CONDITION } =
    await import("@stll/folio-core/types/canonicalCapabilities");
  const { useDocxEditor } = await import("../composables/useDocxEditor");
  const refusedDoc = (await createProofDocument("Beta refused")).document;
  const origCreate = canonicalSessionMod.createCanonicalSession;
  const sessionSpy = spyOn(
    canonicalSessionMod,
    "createCanonicalSession",
  ).mockImplementation((doc, styles, options) => {
    if (doc === refusedDoc) {
      return Result.err(
        new CanonicalSessionError({
          ground: { condition: CANONICAL_CONDITION.notReady },
          message: "Refused by test",
          reason: "refused",
        }),
      );
    }
    return origCreate(doc, styles, options);
  });

  const container = document.createElement("div");
  const pagesEl = document.createElement("div");
  const hiddenEl = document.createElement("div");
  container.append(pagesEl, hiddenEl);
  document.body.append(container);

  let composable!: ReturnType<typeof useDocxEditor>;
  const app = createApp(
    defineComponent({
      setup() {
        composable = useDocxEditor({
          hiddenContainer: shallowRef(hiddenEl),
          pagesContainer: shallowRef(pagesEl),
          interactionContainer: shallowRef(container),
          deferView: true,
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);

  try {
    // Load and mount Document A so editorState holds Document A.
    composable.loadDocument((await createProofDocument("Alpha doc")).document);
    await waitFor(() => composable.editorView.value !== null, 2000);
    expect(composable.editorState.value?.doc.textContent).toContain("Alpha");

    // Swap to a refused Document B, which never gets a prepared state.
    const layouts = spyOn(
      layoutPipelineExecution,
      "runLayoutPipelineWithPainter",
    );
    const laidOut = () =>
      layouts.mock.calls.map(([, state]) => state.doc.textContent);
    try {
      composable.loadDocument(refusedDoc);
      composable.reLayout();
      expect(laidOut()).toEqual([]);
      await waitFor(() => laidOut().length > 0, 2000);
      expect(composable.editorView.value).toBeNull();

      const before = laidOut().length;
      composable.reLayout();
      expect(laidOut()).toEqual(
        Array.from({ length: before + 1 }, () => "Beta refused"),
      );
    } finally {
      layouts.mockRestore();
    }
  } finally {
    sessionSpy.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("Vue: embedded and host fonts arriving in the pre-mount gap re-layout before mount", async () => {
  const { buffer } = await createProofDocument("Font gap body");
  const holdFallback = holdFallbackTimers();
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});

  let resolveEmbedded!: (res: {
    faces: FontFace[];
    familyMap: Map<string, string>;
  }) => void;
  const embeddedPromise = new Promise<{
    faces: FontFace[];
    familyMap: Map<string, string>;
  }>((resolve) => {
    resolveEmbedded = resolve;
  });
  let resolveHost!: (faces: FontFace[]) => void;
  const hostPromise = new Promise<FontFace[]>((resolve) => {
    resolveHost = resolve;
  });

  const embeddedSpy = spyOn(
    embeddedFontsMod,
    "loadEmbeddedFontFaces",
  ).mockImplementation(() => embeddedPromise);
  const hostSpy = spyOn(hostFontsMod, "loadHostFontFaces").mockImplementation(
    () => hostPromise,
  );

  const container = document.createElement("div");
  document.body.append(container);
  const editorRef = shallowRef<DocxEditorRef | null>(null);
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditor, {
            ref: editorRef,
            accessibleName: "Document editor",
            documentBuffer: buffer,
            fonts: [
              {
                family: "CustomHostFont",
                src: "https://example.test/custom.woff2",
              },
            ],
            showToolbar: false,
          });
      },
    }),
  );
  app.mount(container);

  try {
    await nextTick();
    await waitFor(
      () =>
        (editorRef.value?.getTotalPages() ?? 0) > 0 &&
        readInternalFolioEditor(editorRef.value?.getEditor())
          ?.readCurrentState()
          ?.doc.textContent.includes("Font gap body") === true,
      2000,
    );
    const ref = editorRef.value;
    expect(ref).not.toBeNull();
    expect(ref?.getEditor()?.isViewRequested()).toBe(false);
    expect(embeddedSpy).toHaveBeenCalledTimes(1);
    expect(hostSpy).toHaveBeenCalledTimes(1);

    let layoutEvents = 0;
    const unsub = ref?.onLayoutChange(() => {
      layoutEvents += 1;
    });
    try {
      // 1. Embedded font map arrives in the gap -> triggers re-layout before mount.
      const beforeEmbedded = layoutEvents;
      resolveEmbedded({
        faces: [],
        familyMap: new Map([["Calibri", "folio-embedded-calibri"]]),
      });
      await waitFor(() => layoutEvents > beforeEmbedded, 1000);
      expect(layoutEvents).toBeGreaterThan(beforeEmbedded);
      expect(ref?.getEditor()?.isViewRequested()).toBe(false);

      // 2. Host font face arrives in the gap -> triggers re-layout before mount.
      const beforeHost = layoutEvents;
      resolveHost([{ family: "CustomHostFont" } as FontFace]);
      await waitFor(() => layoutEvents > beforeHost, 1000);
      expect(layoutEvents).toBeGreaterThan(beforeHost);
      expect(ref?.getEditor()?.isViewRequested()).toBe(false);
    } finally {
      unsub?.();
    }
  } finally {
    embeddedSpy.mockRestore();
    hostSpy.mockRestore();
    holdAfterPaint.mockRestore();
    holdFallback.mockRestore();
    app.unmount();
    container.remove();
  }
});

test("the base rules of the editable reach the rendered editor and no other", async () => {
  const sheet = document.createElement("style");
  sheet.textContent = scopeEditorCss(
    await Bun.file(
      Bun.resolveSync(
        "prosemirror-view/style/prosemirror.css",
        import.meta.dir,
      ),
    ).text(),
  );
  document.head.append(sheet);
  const other = document.createElement("div");
  other.className = "ProseMirror";
  document.body.append(other);
  const { document: doc } = await createProofDocument();
  const editor = await mountVueEditor({
    document: doc,
    mode: "mounted",
  });
  try {
    const editable =
      editor.container.querySelector(".ProseMirror") ??
      panic("The editor has an editable.");
    expect(getComputedStyle(editable).whiteSpace).toBe("break-spaces");
    expect(getComputedStyle(other).whiteSpace).not.toBe("break-spaces");
  } finally {
    await editor.cleanup();
    other.remove();
    sheet.remove();
  }
});
