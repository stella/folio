import { act, Activity, createRef, Fragment, StrictMode } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";
import type { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import * as afterFirstPaint from "@stll/folio-core/controller/afterFirstPaint";
import * as canonicalInputTimer from "@stll/folio-core/controller/canonicalInputTimer";
import type { CanonicalRoomCollaboration } from "@stll/folio-core/controller/canonicalRoomEditor";
import {
  type CanonicalMemoryRoom,
  createCanonicalMemoryRoom,
} from "@stll/folio-core/controller/canonicalRoomTransport";
import * as deferredDisplayListPainter from "@stll/folio-core/controller/deferredDisplayListPainter";
import { readInternalFolioEditor } from "@stll/folio-core/controller/folioEditor";
import * as fontReadiness from "@stll/folio-core/controller/fontReadiness";
import {
  PAGE_RENDERER,
  type PageRendererName,
} from "@stll/folio-core/display-list/editor/pageRenderer";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx } from "@stll/folio-core/docx/rezip";
import * as documentFontFacts from "@stll/folio-core/fonts/documentFontFacts";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Document } from "@stll/folio-core/types/document";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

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
import type { DocxEditorProps, DocxEditorRef } from "./DocxEditor.props";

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

const typeInto = (view: Pick<EditorView, "dom">, text: string): void => {
  view.dom.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data: text,
      cancelable: true,
      bubbles: true,
    }),
  );
};

const mountReactEditor = async (options: {
  document?: Document;
  /** Open and edit this document first; `document` then replaces it. */
  previous?: Document;
  /** Leave the focus in the replaced document's view. */
  focusPrevious?: boolean;
  /** `document` opens read-only, in the commit that brings it. */
  readOnly?: boolean;
  mode: "gap" | "mounted" | "auto";
  strictMode?: boolean;
  onEditorViewReady?: (view: EditorView | null) => void;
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
  const holdGap = (): void => {
    holdAfterPaint = spyOn(
      afterFirstPaint,
      "scheduleAfterFirstPaint",
    ).mockImplementation((cb) => {
      heldCallbacks.push(cb);
      return () => {};
    });
  };
  if (options.mode === "gap" && options.previous === undefined) holdGap();

  let currentDoc = options.previous ?? options.document;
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
          readOnly={options.readOnly === true && doc === options.document}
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

  if (options.previous !== undefined) {
    await waitFor(() => editorRef.current?.getEditor()?.getView() !== null);
    const previousView = editorRef.current?.getEditor()?.getView();
    if (!previousView) throw new Error("Expected the replaced document's view");
    await act(async () => {
      if (options.focusPrevious) previousView.focus();
      typeInto(previousView, "edited ");
    });
    expect(previousView.state.doc.textContent).toContain("edited ");
    if (options.mode === "gap") holdGap();
    currentDoc = options.document;
    await act(async () => {
      root.render(renderTree(currentDoc));
    });
    expect(previousView.isDestroyed).toBe(true);
    if (options.mode === "gap") await waitFor(() => heldCallbacks.length > 0);
  }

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

const findInput = async (): Promise<HTMLInputElement> => {
  const read = () =>
    document.querySelector<HTMLInputElement>("[role='dialog'] input");
  await waitFor(() => read() !== null);
  const input = read();
  if (!input) throw new Error("Expected the find field");
  return input;
};

const REPLACED_TEXT = "Replaced document body";

const proveEveryRefMember = async (
  mountGap: (document: Document) => ReturnType<typeof mountReactEditor>,
): Promise<void> => {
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
    const gap = await mountGap(doc);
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
};

test("React: every DocxEditorRef member produces equal results, selection, and bytes in the gap vs after mount", async () => {
  await proveEveryRefMember((document) =>
    mountReactEditor({ document, mode: "gap" }),
  );
}, 60_000);

test("React reopen: every DocxEditorRef member answers for the new document in the gap", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  await proveEveryRefMember((document) =>
    mountReactEditor({ document, previous, mode: "gap" }),
  );
}, 60_000);

test("React reopen: capture events, keys and paste in the gap reach the new document", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: doc } = await createProofDocument();
  const mount = async (mode: "gap" | "mounted", document: Document) =>
    mountReactEditor({
      document,
      mode,
      ...(mode === "gap" ? { previous } : {}),
    });
  await runCaptureEventsEquivalence({ mount: (mode) => mount(mode, doc) });
  await runGapKeyAndEventProof(
    mount,
    (container) =>
      container.querySelector<HTMLElement>(".paged-editor") ?? container,
  );
}, 60_000);

test("React reopen: focus in the replaced view carries a key press into the new document", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: doc } = await createProofDocument("Second document body");
  const harness = await mountReactEditor({
    document: doc,
    previous,
    focusPrevious: true,
    mode: "gap",
  });
  try {
    // The focus stays in the editor without mounting the view for it.
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    const focused = document.activeElement;
    expect(focused?.closest(".paged-editor")).not.toBeNull();
    await act(async () => {
      focused?.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "Z",
          code: "KeyZ",
          bubbles: true,
          cancelable: true,
        }),
      );
    });
    const view = harness.ref.getEditor()?.getView();
    if (!view) throw new Error("Expected the key press to mount the view");
    expect(document.activeElement).toBe(view.dom);
    await act(async () => typeInto(view, "Z"));
    expect(view.state.doc.textContent).toBe("ZSecond document body");
    await act(async () => {
      harness.ref.undo();
    });
    expect(harness.ref.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Second document body",
    );
    // The replaced document's edit is not part of this history.
    await act(async () => {
      harness.ref.undo();
    });
    expect(harness.ref.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Second document body",
    );
  } finally {
    await harness.cleanup();
  }
});

test("React reopen: a view mounted after the paint keeps the focus where it was", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: doc } = await createProofDocument("Second document body");
  for (const { focusPrevious, readOnly } of [
    { focusPrevious: true, readOnly: false },
    { focusPrevious: true, readOnly: true },
    { focusPrevious: false, readOnly: false },
  ]) {
    const harness = await mountReactEditor({
      document: doc,
      previous,
      focusPrevious,
      readOnly,
      mode: "gap",
    });
    const outside = document.createElement("input");
    document.body.append(outside);
    try {
      if (!focusPrevious) outside.focus();
      await act(async () => harness.releaseGap());
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 60));
      });
      const view = harness.ref.getEditor()?.getView();
      expect(view?.state.doc.textContent).toBe("Second document body");
      // A read-only editor takes its keys on the page container.
      const inEditor = readOnly
        ? view?.dom.closest(".paged-editor")
        : view?.dom;
      expect(document.activeElement).toBe(
        focusPrevious ? (inEditor ?? null) : outside,
      );
    } finally {
      outside.remove();
      await harness.cleanup();
    }
  }
});

test("React reopen: another document during the wait leaves only the last one", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: second } = await createProofDocument("Second document");
  const { document: third } = await createProofDocument("Third document");
  const reported: (string | null)[] = [];
  const harness = await mountReactEditor({
    document: second,
    previous,
    mode: "gap",
    onEditorViewReady: (view) => {
      reported.push(view?.state.doc.textContent ?? null);
    },
  });
  try {
    await harness.rerender(third);
    await act(async () => harness.releaseGap());
    await waitFor(() => reported.length === 3);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 150));
    });
    expect(reported).toEqual([REPLACED_TEXT, null, "Third document"]);
    expect(await saveBytes(harness.ref)).not.toBeNull();
    expect(harness.ref.getEditor()?.getView()?.state.doc.textContent).toBe(
      "Third document",
    );
  } finally {
    await harness.cleanup();
  }
});

/** Two paragraphs, the second a PAGE field showing `shown`. */
const pageFieldDocument = async (
  shown: string,
  pageBreakBefore: boolean,
): Promise<Document> => {
  const base = createEmptyDocument({ initialText: "First paragraph" });
  base.package.document.content.push({
    type: "paragraph",
    formatting: { pageBreakBefore },
    content: [
      {
        type: "simpleField",
        instruction: " PAGE ",
        fieldType: "PAGE",
        content: [{ type: "run", content: [{ type: "text", text: shown }] }],
      },
    ],
  });
  return parseDocx(await createDocx(base));
};

test("React reopen: an update during the font wait numbers pages of the new document", async () => {
  const previous = await pageFieldDocument("2", true);
  const doc = await pageFieldDocument("9", false);
  const harness = await mountReactEditor({
    document: previous,
    mode: "mounted",
  });
  await waitFor(() => harness.ref.getEditor()?.getLayout()?.pages.length === 2);
  const fontWait = spyOn(
    fontReadiness,
    "waitForInitialLayoutFonts",
  ).mockImplementation(() => new Promise<boolean>(() => {}));
  try {
    await harness.rerender(doc);
    harness.ref.ensureEditorView({ focus: false });
    // The pages still show the replaced document.
    expect(harness.ref.getEditor()?.getLayout()?.pages.length).toBe(2);
    let updated = false;
    await act(async () => {
      updated = await harness.ref.updateFields();
    });
    expect(updated).toBe(true);
    const view = harness.ref.getEditor()?.getView();
    expect(view?.state.doc.lastChild?.textContent).toBe("1");
  } finally {
    fontWait.mockRestore();
    await harness.cleanup();
  }
});

test("React reopen: unmount during the wait mounts and reports nothing more", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: doc } = await createProofDocument("Second document body");
  const reported: (string | null)[] = [];
  const errors: Error[] = [];
  const harness = await mountReactEditor({
    document: doc,
    previous,
    focusPrevious: true,
    mode: "gap",
    onEditorViewReady: (view) => {
      reported.push(view?.state.doc.textContent ?? null);
    },
    onError: (error) => errors.push(error),
  });
  await harness.cleanup();
  harness.releaseGap();
  await new Promise((resolve) => setTimeout(resolve, 150));
  expect(reported).toEqual([REPLACED_TEXT, null]);
  expect(errors).toEqual([]);
});

test("React reopen: find in the gap searches the new document", async () => {
  const { document: previous } = await createProofDocument(REPLACED_TEXT);
  const { document: doc } = await createProofDocument("Second document body");
  const harness = await mountReactEditor({
    document: doc,
    previous,
    mode: "gap",
  });
  try {
    expect(harness.ref.getEditor()?.isViewRequested()).toBe(false);
    await act(async () => harness.ref.openFind());
    const input = await findInput();
    const setValue = Object.getOwnPropertyDescriptor(
      HTMLInputElement.prototype,
      "value",
    )?.set;
    const search = async (text: string): Promise<string> => {
      await act(async () => {
        input.blur();
        input.focus();
      });
      // React loaded without a DOM here, so it reads a changed value on `keyup`.
      await act(async () => {
        setValue?.call(input, text);
        input.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));
      });
      await act(async () => {
        input.dispatchEvent(
          new KeyboardEvent("keydown", {
            key: "Enter",
            bubbles: true,
            cancelable: true,
          }),
        );
      });
      return document.querySelector("[role='dialog']")?.textContent ?? "";
    };
    expect(await search("Second")).toContain("1 / 1");
    expect(await search("Replaced")).toContain("No results");
  } finally {
    await harness.cleanup();
  }
});

const composeInto = (view: EditorView, text: string): void => {
  view.dom.dispatchEvent(
    new CompositionEvent("compositionstart", { bubbles: true }),
  );
  view.dispatch(
    view.state.tr
      .insertText(text, view.state.selection.from)
      .setMeta("composition", 1),
  );
};

const textOf = (document: Document): string =>
  document.package.document.content
    .flatMap((block) => (block.type === "paragraph" ? block.content : []))
    .flatMap((inline) => (inline.type === "run" ? inline.content : []))
    .map((content) => (content.type === "text" ? content.text : ""))
    .join("");

/**
 * An editor whose host gives each document its own handlers, as one that
 * saves under the document's name does, and records what they are told.
 */
const mountRecordingHost = async (
  first: Document,
  {
    strictMode = false,
    keyed = false,
    firstProps = {},
  }: {
    strictMode?: boolean;
    keyed?: boolean;
    firstProps?: Partial<DocxEditorProps>;
  } = {},
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editorRef = createRef<DocxEditorRef>();
  const heard: string[] = [];
  const received: Document[] = [];
  const recording = (name: string) =>
    ({
      onChange: (changed) => {
        received.push(changed);
        heard.push(`${name} changed: ${textOf(changed)}`);
      },
      onCanonicalHistory: (effect) => heard.push(`${name} history: ${effect}`),
      onCompatibilityChange: () => heard.push(`${name} opened`),
      onError: (error) => heard.push(`${name} error: ${error.message}`),
    }) satisfies Partial<DocxEditorProps>;
  /** Render the host with `props`; `name` is the document it has in mind. */
  const render = (
    name: string,
    props: Partial<DocxEditorProps>,
    mode: "visible" | "hidden" = "visible",
  ): void => {
    const Mode = strictMode ? StrictMode : Fragment;
    root.render(
      <Mode>
        <Activity mode={mode}>
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              key={keyed ? name : "editor"}
              ref={editorRef}
              accessibleName="Document editor"
              showToolbar={false}
              {...recording(name)}
              {...props}
            />
          </IntlProvider>
        </Activity>
      </Mode>,
    );
  };
  const show = async (name: string, shown: Document) =>
    act(async () => render(name, { document: shown }));
  await act(async () =>
    render(
      "first",
      firstProps.documentBuffer
        ? firstProps
        : { document: first, ...firstProps },
    ),
  );
  await waitFor(() => editorRef.current?.getEditor()?.getView() !== null);
  const view = editorRef.current?.getEditor()?.getView();
  if (!view) throw new Error("Expected the first document's view");
  // Whatever opening it schedules has settled.
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 350));
  });
  heard.length = 0;
  let closed = false;
  const close = async () => {
    if (closed) return;
    closed = true;
    await act(async () => root.unmount());
  };
  return {
    container,
    heard,
    received,
    render,
    show,
    close,
    view,
    ref: () => {
      if (!editorRef.current) throw new Error("Expected the editor's ref");
      return editorRef.current;
    },
    /** Longer than every pending notification waits. */
    settle: async () => {
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 450));
      });
    },
    cleanup: async () => {
      await close();
      container.remove();
    },
  };
};

test("React reopen: a composition open during the swap reaches neither document nor the host", async () => {
  const { document: first } = await createProofDocument(REPLACED_TEXT);
  const { document: second } = await createProofDocument("Second document");
  for (const typed of [false, true]) {
    const host = await mountRecordingHost(first);
    try {
      await act(async () => {
        host.view.focus();
        if (typed) typeInto(host.view, "X");
        composeInto(host.view, "\u3042");
      });
      expect(host.view.state.doc.textContent).toContain("\u3042");
      // The typed edit is due by now and waits for the composition to end.
      if (typed) await host.settle();
      host.heard.length = 0;
      await host.show("second", second);
      await host.settle();
      expect(host.heard).toEqual(["second opened"]);
      expect(host.ref().getEditor()?.getView()?.state.doc.textContent).toBe(
        "Second document",
      );
    } finally {
      await host.cleanup();
    }
  }
});

/** Hides the first editor for longer than a notification waits, then shows it. */
const hideAndShow = async (
  host: Awaited<ReturnType<typeof mountRecordingHost>>,
  props: Partial<DocxEditorProps>,
) => {
  await act(async () => host.render("first", props, "hidden"));
  await host.settle();
  expect(host.received).toEqual([]);
  await act(async () => host.render("first", props));
  await waitFor(() => Boolean(host.ref().getEditor()?.getView()));
  await host.settle();
  const view = host.ref().getEditor()?.getView();
  if (!view) throw new Error("Expected the shown editor's view");
  return view;
};

test("React: an editor hidden and shown again keeps an edit made just before and reports it once", async () => {
  const { document: first, buffer } = await createProofDocument(REPLACED_TEXT);
  const sources: Partial<DocxEditorProps>[] = [
    { document: first },
    { documentBuffer: buffer },
  ];
  for (const props of sources) {
    for (const strictMode of [false, true]) {
      for (const edit of ["typed", "composed"] as const) {
        const host = await mountRecordingHost(first, {
          strictMode,
          firstProps: props,
        });
        try {
          const label = `${Object.keys(props).join()} ${edit}, strict: ${strictMode}`;
          const text = edit === "typed" ? "X" : "\u3042";
          await act(async () => {
            host.view.focus();
            if (edit === "typed") typeInto(host.view, text);
            else composeInto(host.view, text);
          });
          const view = await hideAndShow(host, props);
          const expected = `${text}${REPLACED_TEXT}`;
          expect(view.state.doc.textContent, label).toBe(expected);
          expect(host.received.map(textOf), label).toEqual([expected]);
          await act(async () => typeInto(view, "Y"));
          await host.settle();
          expect(view.state.doc.textContent).toContain(text);
          expect(host.received.map(textOf), label).toEqual([
            expected,
            view.state.doc.textContent,
          ]);
        } finally {
          await host.cleanup();
        }
      }
    }
  }
}, 60_000);

test("React: an editor hidden and shown again with nothing unreported reports nothing", async () => {
  const { document: first } = await createProofDocument(REPLACED_TEXT);
  const host = await mountRecordingHost(first);
  try {
    await act(async () => typeInto(host.view, "X"));
    await host.settle();
    expect(host.received).toHaveLength(1);
    host.received.length = 0;
    const view = await hideAndShow(host, { document: first });
    expect(view.state.doc.textContent).toBe(`X${REPLACED_TEXT}`);
    expect(host.received).toEqual([]);
  } finally {
    await host.cleanup();
  }
});

test("React: a hidden editor shown with another document reports nothing of the first", async () => {
  const { document: first } = await createProofDocument(REPLACED_TEXT);
  const { document: second } = await createProofDocument("Second document");
  const host = await mountRecordingHost(first);
  try {
    await act(async () => typeInto(host.view, "X"));
    await act(async () => host.render("first", { document: first }, "hidden"));
    await host.show("second", second);
    await host.settle();
    expect(host.received).toEqual([]);
    expect(host.ref().getEditor()?.getView()?.state.doc.textContent).toBe(
      "Second document",
    );
  } finally {
    await host.cleanup();
  }
});

test("React: after a failed load, an editor hidden and shown again opens the host's document", async () => {
  const { document: first } = await createProofDocument(REPLACED_TEXT);
  const broken = new Uint8Array([1, 2, 3]).buffer;
  const host = await mountRecordingHost(first);
  try {
    await act(async () => host.ref().loadDocumentBuffer(broken));
    await waitFor(() => host.heard.some((entry) => entry.includes(" error: ")));
    host.heard.length = 0;
    await act(async () => host.render("first", { document: first }, "hidden"));
    await act(async () => host.render("first", { document: first }));
    await waitFor(() => Boolean(host.ref().getEditor()?.getView()));
    expect(host.heard).toContain("first opened");
    expect(host.ref().getEditor()?.getView()?.state.doc.textContent).toBe(
      REPLACED_TEXT,
    );
  } finally {
    await host.cleanup();
  }
});

/** Peers of one room in memory; `hold` keeps what they send from arriving. */
const createSharedRoom = () => {
  let room: CanonicalMemoryRoom | undefined;
  let held: (() => void)[] | null = null;
  return {
    join: (
      actor: string,
      closing: "at once" | "delivers" = "at once",
    ): CanonicalRoomCollaboration => ({
      snapshot: "shared",
      actor,
      connect: (base) => {
        room ??= createCanonicalMemoryRoom({
          ...base,
          schedule: (hop) => {
            if (held === null) queueMicrotask(hop);
            else held.push(hop);
          },
        });
        const connection = room.connect();
        return Object.assign(connection, {
          close: () => {
            if (closing === "at once") connection.disconnect();
            else queueMicrotask(connection.disconnect);
          },
        });
      },
    }),
    hold: () => {
      held = [];
    },
    release: () => {
      const hops = held ?? [];
      held = null;
      for (const hop of hops) hop();
    },
    text: () => (room ? textOf(room.document) : null),
  };
};

const ROOM_TIMINGS = [
  "sent, then hidden",
  "hidden at once",
  "hidden while the room is silent",
] as const;

test("React room: an editor hidden and shown again holds each peer's edits once", async () => {
  const { document: first, buffer } = await createProofDocument("Shared text");
  const sources: Partial<DocxEditorProps>[] = [
    { document: first },
    { documentBuffer: buffer },
  ];
  for (const source of sources) {
    for (const timing of ROOM_TIMINGS) {
      const room = createSharedRoom();
      const props = { ...source, collaboration: room.join("one") };
      const host = await mountRecordingHost(first, { firstProps: props });
      const peer = await mountRecordingHost(first, {
        firstProps: { ...source, collaboration: room.join("two") },
      });
      const viewOf = (mounted: typeof host) => {
        const view = mounted.ref().getEditor()?.getView();
        if (!view) throw new Error("Expected the editor's view");
        return view;
      };
      const label = `${Object.keys(source).join()} ${timing}`;
      try {
        if (timing === "hidden while the room is silent") room.hold();
        await act(async () => typeInto(host.view, "X"));
        if (timing === "sent, then hidden") await host.settle();
        await act(async () => host.render("first", props, "hidden"));
        room.release();
        await host.settle();
        await act(async () => typeInto(viewOf(peer), "P"));
        await host.settle();
        await act(async () => host.render("first", props));
        await waitFor(() => Boolean(host.ref().getEditor()?.getView()));
        await host.settle();
        await act(async () => typeInto(viewOf(host), "Y"));
        await host.settle();
        // What never reached the room is not in the document it reopens from.
        const expected =
          timing === "hidden while the room is silent"
            ? "YPShared text"
            : "YPXShared text";
        expect(room.text(), label).toBe(expected);
        expect(viewOf(host).state.doc.textContent, label).toBe(expected);
        expect(viewOf(peer).state.doc.textContent, label).toBe(expected);
      } finally {
        await host.cleanup();
        await peer.cleanup();
      }
    }
  }
}, 60_000);

// A connection may lose what it was handed in the moment it closes; the editor
// cannot wait for it. One that delivers that first loses nothing.
test("React room: a peer receives what was typed or composed as the editor closed, over a connection that delivers before it closes", async () => {
  const { document: first } = await createProofDocument("Shared text");
  for (const edit of ["typed", "composed"] as const) {
    const room = createSharedRoom();
    const host = await mountRecordingHost(first, {
      firstProps: { collaboration: room.join("one", "delivers") },
    });
    const peer = await mountRecordingHost(first, {
      firstProps: { collaboration: room.join("two") },
    });
    try {
      const text = edit === "typed" ? "X" : "\u3042";
      await act(async () => {
        host.view.focus();
        if (edit === "typed") typeInto(host.view, text);
        else composeInto(host.view, text);
      });
      await host.close();
      await peer.settle();
      expect(room.text(), edit).toBe(`${text}Shared text`);
      expect(
        peer.ref().getEditor()?.getView()?.state.doc.textContent,
        edit,
      ).toBe(`${text}Shared text`);
    } finally {
      await host.cleanup();
      await peer.cleanup();
    }
  }
}, 30_000);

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
