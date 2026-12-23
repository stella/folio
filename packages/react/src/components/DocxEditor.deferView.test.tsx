import { act, createRef, StrictMode } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";
import { IntlProvider } from "use-intl";

import * as afterFirstPaint from "@stll/folio-core/controller/afterFirstPaint";
import * as canonicalInputTimer from "@stll/folio-core/controller/canonicalInputTimer";
import * as deferredDisplayListPainter from "@stll/folio-core/controller/deferredDisplayListPainter";
import { readInternalFolioEditor } from "@stll/folio-core/controller/folioEditor";
import {
  PAGE_RENDERER,
  type PageRendererName,
} from "@stll/folio-core/display-list/editor/pageRenderer";
import * as documentFontFacts from "@stll/folio-core/fonts/documentFontFacts";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Document } from "@stll/folio-core/types/document";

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
import * as embeddedFontsMod from "../paged-editor/embeddedFonts";
import * as hostFontsMod from "../paged-editor/hostFonts";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

// Compile-time check: every key of React's DocxEditorRef is covered by the shared proof table.
type AssertAllReactRefKeysCovered = {
  [K in keyof DocxEditorRef]: (typeof DOCX_EDITOR_REF_GAP_PROBES)[K];
};
const _checkReactKeys: Record<keyof AssertAllReactRefKeysCovered, true> | null =
  null;
void _checkReactKeys;

let releaseDom: ReturnType<typeof acquireHarnessDom>;
const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);

beforeAll(() => {
  releaseDom = acquireHarnessDom();
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
});

afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  releaseDom();
});

const waitFor = async (
  predicate: () => boolean,
  timeoutMs = 4000,
): Promise<void> => {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (predicate()) return;
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10));
    });
  }
  expect(predicate()).toBe(true);
};

const mountReactEditor = async (options: {
  document?: Document;
  mode: "gap" | "mounted" | "auto";
  strictMode?: boolean;
  onEditorViewReady?: () => void;
  onError?: (error: Error) => void;
  swallowUncaughtError?: boolean;
}): Promise<
  MountedEditorHarness & {
    rerender: (nextDoc?: Document) => Promise<void>;
    releaseGap: () => void;
  }
> => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(
    container,
    options.swallowUncaughtError ? { onUncaughtError: () => {} } : undefined,
  );
  const editorRef = createRef<DocxEditorRef>();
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

  let currentDoc = options.document;
  const renderTree = (doc?: Document) => {
    const inner = (
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <DocxEditor
          ref={editorRef}
          accessibleName="Document editor"
          {...(doc !== undefined ? { document: doc } : {})}
          showToolbar={false}
          {...(options.onEditorViewReady
            ? { onEditorViewReady: options.onEditorViewReady }
            : {})}
          {...(options.onError ? { onError: options.onError } : {})}
        />
      </IntlProvider>
    );
    return options.strictMode ? <StrictMode>{inner}</StrictMode> : inner;
  };

  await act(async () => {
    root.render(renderTree(currentDoc));
  });

  if (options.mode === "mounted") {
    await waitFor(() => editorRef.current?.getEditor()?.getView() !== null);
  } else if (options.mode === "gap" && options.document !== undefined) {
    await waitFor(() => editorRef.current?.getEditor()?.getLayout() !== null);
  }

  const ref = editorRef.current;
  if (!ref) throw new Error("Expected mounted DocxEditorRef");

  if (options.mode === "mounted") {
    await act(async () => {
      ref.ensureEditorView({ focus: false });
    });
  }

  return {
    ref: ref as unknown as DeferViewDocxEditorRef,
    container: (container.firstElementChild as HTMLElement | null) ?? container,
    rerender: async (nextDoc?: Document) => {
      currentDoc = nextDoc;
      await act(async () => {
        root.render(renderTree(currentDoc));
      });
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
      await act(async () => root.unmount());
      container.remove();
    },
  };
};

test("React: every DocxEditorRef member produces equal results, selection, and bytes in the gap vs after mount", async () => {
  const { document: doc } = await createProofDocument();
  const { document: altDocument, buffer: altBuffer } =
    await createProofDocument("Replacement document");

  // Verify runtime ref keys match the exhaustive proof table.
  const inspect = await mountReactEditor({ document: doc, mode: "gap" });
  try {
    assertRefProbeCoverage(Object.keys(inspect.ref));
  } finally {
    await inspect.cleanup();
  }

  for (const [key, probe] of getRefGapProbeEntries()) {
    const gap = await mountReactEditor({ document: doc, mode: "gap" });
    const mounted = await mountReactEditor({ document: doc, mode: "mounted" });
    try {
      expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
      expect(mounted.ref.getEditor()?.isViewRequested()).toBe(true);

      const gapResult = await act(async () =>
        probe.run({ ref: gap.ref, altDocument, altBuffer }),
      );
      const mountedResult = await act(async () =>
        probe.run({ ref: mounted.ref, altDocument, altBuffer }),
      );

      expect(gapResult, `Ref member ${key} result mismatch`).toEqual(
        mountedResult,
      );
      expect(
        gap.ref.getEditor()?.isViewRequested(),
        `Ref member ${key} viewRequested mismatch`,
      ).toBe(probe.expectMounted);

      if (probe.expectMounted) {
        expect(
          readSelectionPair(gap.ref),
          `Ref member ${key} selection mismatch`,
        ).toEqual(readSelectionPair(mounted.ref));
      }
      if (probe.compareBytes) {
        expect(
          await saveBytes(gap.ref),
          `Ref member ${key} saved bytes mismatch`,
        ).toEqual(await saveBytes(mounted.ref));
      }
    } finally {
      await gap.cleanup();
      await mounted.cleanup();
    }
  }
}, 60_000);

test("React: no document loaded mounts nothing and reports no error", async () => {
  const errors: Error[] = [];
  const harness = await mountReactEditor({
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

test("React: all 11 capture events mount synchronously without stealing focus", async () => {
  const { document: doc } = await createProofDocument();
  await runCaptureEventsEquivalence({
    mount: (mode) => mountReactEditor({ document: doc, mode }),
  });
}, 30_000);

test("React: save() in the gap returns identical bytes to save() after mount", async () => {
  const { document: doc } = await createProofDocument("Save parity paragraph");
  const gap = await mountReactEditor({ document: doc, mode: "gap" });
  const mounted = await mountReactEditor({ document: doc, mode: "mounted" });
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

test("React lifecycle: open and wait fires onEditorViewReady exactly once (no manual ensure)", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
    expect(readyCount).toBe(1);
  } finally {
    await harness.cleanup();
  }
});

test("React lifecycle: StrictMode fires onEditorViewReady exactly once", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: doc,
    mode: "auto",
    strictMode: true,
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
    expect(readyCount).toBe(1);
  } finally {
    await harness.cleanup();
  }
});

test("React lifecycle: zoom change in the gap still fires onEditorViewReady exactly once", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await act(async () => {
      harness.ref.setZoom(1.25);
    });
    await waitFor(() => readyCount === 1);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
    expect(readyCount).toBe(1);
    expect(harness.ref.getZoom()).toBe(1.25);
  } finally {
    await harness.cleanup();
  }
});

test("React lifecycle: frame that never fires still mounts via bounded fallback", async () => {
  const { document: doc } = await createProofDocument();
  const previousRaf = globalThis.requestAnimationFrame;
  const previousCancelRaf = globalThis.cancelAnimationFrame;
  globalThis.requestAnimationFrame = () => 1;
  globalThis.cancelAnimationFrame = () => {};
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: doc,
    mode: "auto",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    await waitFor(() => readyCount === 1, 1500);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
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

test("React lifecycle: throwing layout still mounts via notifyLayoutFailed", async () => {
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
  const errors: Error[] = [];
  const harness = await mountReactEditor({
    document: doc,
    mode: "auto",
    onError: (err) => errors.push(err),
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

test("React lifecycle: unmount in the gap fires onEditorViewReady zero times", async () => {
  const { document: doc } = await createProofDocument();
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: doc,
    mode: "gap",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
  await harness.cleanup();
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 200));
  });
  expect(readyCount).toBe(0);
});

test("React lifecycle: second document loaded in the gap mounts once with the second document", async () => {
  const { document: docA } = await createProofDocument("First document body");
  const { document: docB } = await createProofDocument("Second document body");
  let readyCount = 0;
  const harness = await mountReactEditor({
    document: docA,
    mode: "gap",
    onEditorViewReady: () => {
      readyCount += 1;
    },
  });
  try {
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    await harness.rerender(docB);
    harness.releaseGap();
    await waitFor(() => readyCount === 1);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
    expect(readyCount).toBe(1);
    expect(harness.ref.getEditor()?.getView()?.state.doc.textContent).toContain(
      "Second document body",
    );
  } finally {
    await harness.cleanup();
  }
});

test("React: tracked changes are extracted from prepared state during the gap without mounting EditorView", async () => {
  const { document: doc } = await createTrackedChangeProofDocument(
    "Tracked clause addition",
  );
  const harness = await mountReactEditor({ document: doc, mode: "gap" });
  try {
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    // Internal accessor exposes the prepared state with the insertion mark
    // immediately in the gap, without requesting an EditorView mount.
    const internal = readInternalFolioEditor(
      harness.ref.getEditor() as Parameters<typeof readInternalFolioEditor>[0],
    );
    const preparedState = internal?.readCurrentState() ?? null;
    expect(preparedState).not.toBeNull();
    expect(preparedState?.doc.textContent).toContain("Tracked clause addition");
    // Wait past the 200ms extractTrackedChanges debounce: it must run from the
    // prepared state without triggering an eager EditorView mount.
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 260));
    });
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    // Host call still sees the exact tracked change when requested.
    expect(harness.ref.getTrackedChanges().length).toBe(1);
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(true);
  } finally {
    await harness.cleanup();
  }
});

test("React: header/footer openHeaderFooter in the gap matches after mount", async () => {
  const { document: doc, headerRId } = await createHeaderFooterProofDocument();
  const gap = await mountReactEditor({ document: doc, mode: "gap" });
  const mounted = await mountReactEditor({ document: doc, mode: "mounted" });
  try {
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
    expect(mounted.ref.getEditor()?.isViewRequested()).toBe(true);

    const gapOpened = await act(async () =>
      gap.ref.openHeaderFooter("header", 1),
    );
    const mountedOpened = await act(async () =>
      mounted.ref.openHeaderFooter("header", 1),
    );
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

test("React: header/footer views stay unbuilt in the gap, getHfView mounts and returns current header, and second document drops old views", async () => {
  const first = await createHeaderFooterProofDocument("First Doc Header");
  const second = await createHeaderFooterProofDocument("Second Doc Header");
  expect(second.headerRId).toBe(first.headerRId);
  const gap = await mountReactEditor({ document: first.document, mode: "gap" });
  try {
    expect(gap.ref.getEditor()?.isViewRequested()).toBe(false);
    // No HF ProseMirror view is built during the gap before first paint.
    expect(
      gap.container.querySelector(".paged-editor__hidden-hf-pm .ProseMirror"),
    ).toBeNull();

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

    // A second document with the same rId never shows the first document's header.
    await gap.rerender(second.document);
    expect(readHfText()).toContain("Second Doc Header");
    expect(readHfText()).not.toContain("First Doc Header");
  } finally {
    await gap.cleanup();
  }
});

test("React: refused document reports once and attempts open once across ten renders", async () => {
  const canonicalSessionMod =
    await import("@stll/folio-core/canonical/canonicalSession");
  const { createEmptyDocument } =
    await import("@stll/folio-core/utils/createDocument");
  const base = createEmptyDocument({ initialText: "Dup paraId" });
  const firstBlock = base.package.document.content[0];
  if (!firstBlock) throw new Error("Expected initial paragraph.");
  const refusedDoc: Document = {
    ...base,
    package: {
      ...base.package,
      document: {
        ...base.package.document,
        content: [firstBlock, firstBlock],
      },
    },
  };
  const errors: Error[] = [];
  const openSpy = spyOn(canonicalSessionMod, "createCanonicalSession");
  const gap = await mountReactEditor({
    document: refusedDoc,
    mode: "gap",
    onError: (err) => errors.push(err),
  });
  try {
    for (let i = 0; i < 10; i += 1) {
      await gap.rerender(refusedDoc);
    }
    expect(errors).toHaveLength(1);
    const refusedAttempts = openSpy.mock.calls.filter(
      ([doc]) => doc === refusedDoc,
    );
    expect(refusedAttempts).toHaveLength(1);
  } finally {
    openSpy.mockRestore();
    await gap.cleanup();
  }
});

const TEST_ANONYMIZATION_TERMS = [
  {
    label: "TERM",
    canonical: "Clause",
    matches: ["Clause"],
  },
];

test("React: anonymizationTerms in the gap do not force EditorView mount", async () => {
  const { document: doc } = await createProofDocument();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editorRef = createRef<DocxEditorRef>();
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});
  try {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editorRef}
            accessibleName="Document editor"
            document={doc}
            showToolbar={false}
            anonymizationTerms={TEST_ANONYMIZATION_TERMS}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    expect(editorRef.current?.getEditor()?.isViewRequested()).toBe(false);
  } finally {
    holdAfterPaint.mockRestore();
    await act(async () => {
      root.unmount();
    });
    container.remove();
  }
});

test("React: first key and capture events in the gap produce equal doc and selection to after mount", async () => {
  await runGapKeyAndEventProof(
    (mode, document) => mountReactEditor({ document, mode }),
    (container) =>
      (container.querySelector(".paged-editor") as HTMLElement | null) ??
      container,
  );
});

test("React: refused then valid document starts deferred, and refused or unloaded document drops old HF views", async () => {
  const { Result } = await import("better-result");
  const canonicalSessionMod =
    await import("@stll/folio-core/canonical/canonicalSession");
  const { CanonicalSessionError } = canonicalSessionMod;
  const { CANONICAL_CONDITION } =
    await import("@stll/folio-core/types/canonicalCapabilities");
  const refusedDoc = (await createProofDocument("Refused body")).document;
  const first = await createHeaderFooterProofDocument("First HF");
  const second = await createHeaderFooterProofDocument("Second HF");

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

  // Mounted doc with HF -> swap to refused doc drops HF views and resets requested.
  const mounted = await mountReactEditor({
    document: first.document,
    mode: "mounted",
    onError: () => {},
  });
  try {
    expect(
      mounted.container.querySelector(
        ".paged-editor__hidden-hf-pm .ProseMirror",
      ),
    ).not.toBeNull();
    await mounted.rerender(refusedDoc);
    expect(
      mounted.container.querySelector(
        ".paged-editor__hidden-hf-pm .ProseMirror",
      ),
    ).toBeNull();
    expect(mounted.ref.getEditor()?.isViewRequested()).toBe(false);

    // Refused -> valid starts unrequested (deferred) with no HF views built early.
    const holdAfterPaint = spyOn(
      afterFirstPaint,
      "scheduleAfterFirstPaint",
    ).mockImplementation(() => () => {});
    try {
      await mounted.rerender(second.document);
      expect(mounted.ref.getEditor()?.isViewRequested()).toBe(false);
      expect(
        mounted.container.querySelector(
          ".paged-editor__hidden-hf-pm .ProseMirror",
        ),
      ).toBeNull();
    } finally {
      holdAfterPaint.mockRestore();
    }
  } finally {
    sessionSpy.mockRestore();
    await mounted.cleanup();
  }
});

test("React: with fallback held, painted, waiting->ready, painter load failure, and renderer switch all mount via outcome reporter", async () => {
  const { createDisplayListPagePainter } =
    await import("@stll/folio-core/display-list/editor/displayListPagePainter");
  const { document: doc } = await createProofDocument();
  const holdFallback = holdFallbackTimers();

  const renderWithRenderer = async (options: {
    renderer: PageRendererName;
    onError?: (err: Error) => void;
    onEditorViewReady?: () => void;
  }) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editorRef = createRef<DocxEditorRef>();
    let currentRenderer = options.renderer;
    const render = () => (
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <DocxEditor
          ref={editorRef}
          accessibleName="Document editor"
          document={doc}
          showToolbar={false}
          pageRenderer={currentRenderer}
          {...(options.onError ? { onError: options.onError } : {})}
          {...(options.onEditorViewReady
            ? { onEditorViewReady: options.onEditorViewReady }
            : {})}
        />
      </IntlProvider>
    );
    await act(async () => {
      root.render(render());
    });
    return {
      ref: () => editorRef.current,
      setRenderer: async (next: PageRendererName) => {
        currentRenderer = next;
        await act(async () => {
          root.render(render());
        });
      },
      cleanup: async () => {
        await act(async () => root.unmount());
        container.remove();
      },
    };
  };

  try {
    // 1. painted: legacy renderer paints and mounts without fallback timer.
    {
      let ready = 0;
      const h = await renderWithRenderer({
        renderer: PAGE_RENDERER.legacy,
        onEditorViewReady: () => {
          ready += 1;
        },
      });
      try {
        await waitFor(() => ready === 1, 1000);
        expect(ready).toBe(1);
      } finally {
        await h.cleanup();
      }
    }

    // 2. waiting -> ready: display-list painter starts pending, then resolves.
    {
      let painterReady = false;
      let triggerReady: (() => void) | undefined;
      const loaderSpy = spyOn(
        deferredDisplayListPainter,
        "createDisplayListPainterLoader",
      ).mockImplementation((opts) => {
        triggerReady = opts.onReady;
        return () => (painterReady ? createDisplayListPagePainter : undefined);
      });
      let ready = 0;
      const h = await renderWithRenderer({
        renderer: PAGE_RENDERER.displayList,
        onEditorViewReady: () => {
          ready += 1;
        },
      });
      try {
        await new Promise((resolve) => setTimeout(resolve, 40));
        expect(ready).toBe(0);
        painterReady = true;
        triggerReady?.();
        await waitFor(() => ready === 1, 1000);
        expect(ready).toBe(1);
      } finally {
        loaderSpy.mockRestore();
        await h.cleanup();
      }
    }

    // 3. painter load failure: onError triggers notifyLayoutFailed and mounts.
    {
      let triggerError: ((error: Error) => void) | undefined;
      const loaderSpy = spyOn(
        deferredDisplayListPainter,
        "createDisplayListPainterLoader",
      ).mockImplementation((opts) => {
        triggerError = opts.onError;
        return () => undefined;
      });
      let ready = 0;
      const errors: Error[] = [];
      const h = await renderWithRenderer({
        renderer: PAGE_RENDERER.displayList,
        onError: (err) => errors.push(err),
        onEditorViewReady: () => {
          ready += 1;
        },
      });
      try {
        await new Promise((resolve) => setTimeout(resolve, 40));
        expect(ready).toBe(0);
        triggerError?.(new Error("painter chunk failed"));
        await waitFor(() => ready === 1, 1000);
        expect(ready).toBe(1);
        expect(errors.length).toBeGreaterThanOrEqual(1);
      } finally {
        loaderSpy.mockRestore();
        await h.cleanup();
      }
    }

    // 4. renderer switched while waiting: switching to legacy paints and mounts.
    {
      const loaderSpy = spyOn(
        deferredDisplayListPainter,
        "createDisplayListPainterLoader",
      ).mockImplementation(() => () => undefined);
      let ready = 0;
      const h = await renderWithRenderer({
        renderer: PAGE_RENDERER.displayList,
        onEditorViewReady: () => {
          ready += 1;
        },
      });
      try {
        await new Promise((resolve) => setTimeout(resolve, 40));
        expect(ready).toBe(0);
        await h.setRenderer(PAGE_RENDERER.legacy);
        await waitFor(() => ready === 1, 1000);
        expect(ready).toBe(1);
      } finally {
        loaderSpy.mockRestore();
        await h.cleanup();
      }
    }
  } finally {
    holdFallback.mockRestore();
  }
});

const TEST_HOST_FONTS = [
  { family: "CustomHostFont", src: "https://example.test/custom.woff2" },
];

test("React: embedded and host fonts arriving in the pre-mount gap re-layout before mount", async () => {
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
  const root = createRoot(container);
  const editorRef = createRef<DocxEditorRef>();

  await act(async () => {
    root.render(
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <DocxEditor
          ref={editorRef}
          accessibleName="Document editor"
          documentBuffer={buffer}
          fonts={TEST_HOST_FONTS}
          showToolbar={false}
        />
      </IntlProvider>,
    );
  });

  try {
    await waitFor(
      () =>
        readInternalFolioEditor(editorRef.current?.getEditor())
          ?.readCurrentState()
          ?.doc.textContent.includes("Font gap body") === true &&
        (editorRef.current?.getTotalPages() ?? 0) > 0,
      2000,
    );
    const ref = editorRef.current;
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
    await act(async () => root.unmount());
    container.remove();
  }
});
