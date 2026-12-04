import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  getMeasureProvider,
  type MeasureProvider,
  setMeasureProvider,
} from "@stll/folio-core/layout-engine/measure/measureProvider";
import type {
  FlowBlock,
  Layout,
  Measure,
} from "@stll/folio-core/layout-engine/types";
import type { FolioAutocompleteState } from "@stll/folio-core/types/autocomplete";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { PagedEditor, type PagedEditorRef } from "./PagedEditor";
import { useSelectionOverlay } from "./SelectionOverlay";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const createTransactionCallbacks = (
  calls: string[],
  callbackLabel: string,
) => ({
  onTransaction: () => {
    calls.push(callbackLabel);
  },
  onReadOnlyEditAttempt: () => {
    calls.push(`blocked-${callbackLabel}`);
  },
});

const createDocumentIO = (buffer: ArrayBuffer) => ({
  getDocx: async () => buffer,
  loadDocument: () => undefined,
  loadDocx: async () => undefined,
});

const createSelectionMeasureProvider = (installed: MeasureProvider) =>
  ({
    ...installed,
    measureTextWidth: (text) => text.length * 7,
    measureRun: (text) => ({
      width: text.length * 7,
      charWidths: Array.from(text, () => 7),
      metrics: {
        fontSize: 11,
        ascent: 12,
        descent: 4,
        fontBoxAscent: 12,
        fontBoxDescent: 4,
        lineHeight: 16,
        fontFamily: "Calibri",
        singleLineRatio: 1,
      },
    }),
  }) satisfies MeasureProvider;

const createSelectionFixture = () => {
  const blocks = [
    {
      kind: "paragraph",
      id: "p1",
      pmStart: 0,
      pmEnd: 5,
      runs: [
        {
          kind: "text",
          text: "abc",
          fontFamily: "Calibri",
          fontSize: 11,
          pmStart: 1,
          pmEnd: 4,
        },
      ],
    },
  ] satisfies FlowBlock[];
  const measures = [
    {
      kind: "paragraph",
      width: 21,
      height: 16,
      lines: [
        {
          fromRun: 0,
          toRun: 0,
          fromChar: 0,
          toChar: 3,
          width: 21,
          lineHeight: 16,
          ascent: 12,
          descent: 4,
        },
      ],
    },
  ] satisfies Measure[];
  const fixture = {
    pageSize: { w: 600, h: 800 },
    pageGap: 0,
    pages: [
      {
        number: 1,
        size: { w: 600, h: 800 },
        margins: { top: 0, right: 0, bottom: 0, left: 0 },
        fragments: [
          {
            kind: "paragraph",
            blockId: "p1",
            x: 10,
            y: 20,
            width: 500,
            height: 16,
            fromLine: 0,
            toLine: 1,
          },
        ],
      },
    ],
  } satisfies Layout;
  return {
    blocks,
    measures,
    fixture,
    collapsedSelection: { from: 1, to: 1 },
    rangeSelection: { from: 1, to: 4 },
  };
};

test("selection geometry follows collapsed, range, and cleared inputs without stale effects", async () => {
  const container = document.createElement("div");
  const root = createRoot(container);
  const installedProvider = getMeasureProvider();
  setMeasureProvider(createSelectionMeasureProvider(installedProvider));
  const { blocks, measures, fixture, collapsedSelection, rangeSelection } =
    createSelectionFixture();
  const Probe = ({
    selection,
    layout,
  }: {
    selection: { from: number; to: number } | null;
    layout: Layout | null;
  }) => {
    const geometry = useSelectionOverlay(selection, layout, blocks, measures);
    return (
      <output
        data-caret={geometry.caretPosition === null ? "absent" : "present"}
        data-rects={geometry.selectionRects.length}
        data-selection={JSON.stringify(geometry.selectionRects)}
      />
    );
  };
  try {
    await act(async () =>
      root.render(<Probe selection={collapsedSelection} layout={fixture} />),
    );
    expect(container.querySelector("output")?.getAttribute("data-caret")).toBe(
      "present",
    );
    expect(container.querySelector("output")?.getAttribute("data-rects")).toBe(
      "0",
    );
    await act(async () =>
      root.render(<Probe selection={rangeSelection} layout={fixture} />),
    );
    expect(container.querySelector("output")?.getAttribute("data-caret")).toBe(
      "absent",
    );
    expect(container.querySelector("output")?.getAttribute("data-rects")).toBe(
      "1",
    );
    expect(
      JSON.parse(
        container.querySelector("output")?.getAttribute("data-selection") ??
          "null",
      ),
    ).toEqual([{ x: 10, y: 20, width: 21, height: 16, pageIndex: 0 }]);
    for (const input of [
      { selection: null, layout: fixture },
      { selection: { from: 1, to: 1 }, layout: null },
    ]) {
      await act(async () => root.render(<Probe {...input} />));
      expect(
        container.querySelector("output")?.getAttribute("data-caret"),
      ).toBe("absent");
      expect(
        container.querySelector("output")?.getAttribute("data-rects"),
      ).toBe("0");
    }
  } finally {
    await act(async () => root.unmount());
    setMeasureProvider(installedProvider);
  }
});

test("persistent paged controller reads document I/O from the latest commit", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<PagedEditorRef>();
  const messages = getFolioMessages("en");
  const render = async (buffer: ArrayBuffer) => {
    const documentIO = createDocumentIO(buffer);
    await act(async () =>
      root.render(
        <IntlProvider locale="en" timeZone="UTC" messages={messages}>
          <PagedEditor
            accessibleName="Document editor"
            ref={editor}
            document={null}
            documentIdentity="committed-document-io"
            markupView="all-markup"
            documentIO={documentIO}
          />
        </IntlProvider>,
      ),
    );
  };
  try {
    const first = new ArrayBuffer(1);
    await render(first);
    const controller =
      editor.current?.getEditor() ?? panic("Expected an editor controller");
    expect(await controller.getDocx()).toBe(first);
    const replacement = new ArrayBuffer(2);
    await render(replacement);
    expect(editor.current?.getEditor()).toBe(controller);
    expect(await controller.getDocx()).toBe(replacement);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

test("read-only pages route selection keys but preserve native scrolling and refuse edits", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<PagedEditorRef>();
  const messages = getFolioMessages("en");
  const calls: string[] = [];
  const { onReadOnlyEditAttempt } = createTransactionCallbacks(
    calls,
    "readonly-keyboard",
  );
  await act(async () =>
    root.render(
      <IntlProvider locale="en" timeZone="UTC" messages={messages}>
        <PagedEditor
          accessibleName="Document editor"
          ref={editor}
          document={createEmptyDocument({ initialText: "Read only text" })}
          documentIdentity="readonly-keyboard-selection"
          markupView="all-markup"
          documentIO={createDocumentIO(new ArrayBuffer(0))}
          readOnly
          onReadOnlyEditAttempt={onReadOnlyEditAttempt}
        />
      </IntlProvider>,
    ),
  );
  try {
    await act(async () => editor.current?.ensureView({ focus: false }));
    const view =
      editor.current?.getEditor()?.getView() ?? panic("Expected a hidden view");
    const pageSurface = container.querySelector<HTMLElement>(".paged-editor");
    if (!pageSurface) panic("Expected the page surface");
    const dispatchKey = (key: string, init: KeyboardEventInit = {}) => {
      const event = new KeyboardEvent("keydown", {
        key,
        bubbles: true,
        cancelable: true,
        ...init,
      });
      pageSurface.dispatchEvent(event);
      return event;
    };

    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
      );
      dispatchKey("a", { ctrlKey: true });
    });
    expect(view.state.selection.from).toBe(1);
    expect(view.state.selection.to).toBe(view.state.doc.content.size - 1);

    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
      );
      const event = dispatchKey("ArrowRight", { shiftKey: true });
      expect(event.defaultPrevented).toBe(true);
    });
    expect([view.state.selection.from, view.state.selection.to]).toEqual([
      1, 2,
    ]);

    const before = view.state.doc;
    await act(async () => {
      const event = dispatchKey("b");
      expect(event.defaultPrevented).toBe(true);
    });
    expect(calls).toEqual(["blocked-readonly-keyboard"]);
    // A held key auto-repeats: its repeats are refused without reporting.
    await act(async () => {
      for (const key of ["b", "b", "Backspace"]) {
        const event = dispatchKey(key, { repeat: true });
        expect(event.defaultPrevented).toBe(true);
      }
    });
    expect(calls).toEqual(["blocked-readonly-keyboard"]);
    expect(view.state.doc).toBe(before);

    await act(async () => {
      const event = dispatchKey("ArrowLeft");
      expect(event.defaultPrevented).toBe(false);
    });
    expect(view.state.doc).toBe(before);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

const createAutocompleteCallback =
  (calls: string[], identity: string) => (state: FolioAutocompleteState) =>
    calls.push(`${identity}:${state.status === "idle" ? "idle" : state.text}`);

test("autocomplete subscriptions and host callbacks survive deferred view readiness and document replacement", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<PagedEditorRef>();
  const calls: string[] = [];
  const render = async (text: string | null, identity: string) => {
    const onAutocompleteChange = createAutocompleteCallback(calls, identity);
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <PagedEditor
            ref={editor}
            accessibleName="Document editor"
            document={
              text === null ? null : createEmptyDocument({ initialText: text })
            }
            documentIdentity={identity}
            documentIO={createDocumentIO(new ArrayBuffer(0))}
            markupView="all-markup"
            onAutocompleteChange={onAutocompleteChange}
          />
        </IntlProvider>,
      ),
    );
  };
  try {
    await render(null, "empty");
    const controller =
      editor.current?.getEditor() ??
      panic("Expected controller before a document");
    expect(controller.getView()).toBeNull();
    for (const identity of ["first", "replacement"]) {
      await render(identity, identity);
      expect(editor.current?.getEditor()).toBe(controller);
      await act(async () => editor.current?.ensureView({ focus: false }));
      await act(async () => {
        const request = controller.autocomplete.start({ requestId: identity });
        expect(request).toBe(identity);
        controller.autocomplete.append(identity, " next");
      });
      expect(calls.at(-1)).toBe(`${identity}: next`);
    }
    await act(async () => controller.autocomplete.clear());
    expect(calls.at(-1)).toBe("replacement:idle");
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

const createReadyAutocompleteProbe = (start: "shown" | "idle") => {
  let editor: PagedEditorRef | null = null;
  const states: FolioAutocompleteState[] = [];
  return {
    states,
    current: () => editor,
    ref: (current: PagedEditorRef | null) => {
      editor = current;
      current?.ensureView({ focus: false });
    },
    ready: (view: unknown) => {
      if (view === null || start === "idle") return;
      const api =
        editor?.getEditor()?.autocomplete ??
        panic("Expected editor in ready callback");
      api.start({ requestId: "ready" });
      api.append("ready", " next");
      api.finish("ready");
    },
    changed: (state: FolioAutocompleteState) => states.push(state),
  };
};

for (const initial of ["shown", "idle"] as const)
  test(`React replays ${initial} ready state without duplicate idle notifications`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const probe = createReadyAutocompleteProbe(initial);
    const model = createEmptyDocument({ initialText: "Body" });
    const render = async (zoom: number) => {
      await act(async () =>
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <PagedEditor
              ref={probe.ref}
              accessibleName="Document editor"
              document={model}
              documentIdentity="ready-autocomplete"
              documentIO={createDocumentIO(new ArrayBuffer(0))}
              markupView="all-markup"
              onEditorViewReady={probe.ready}
              onAutocompleteChange={probe.changed}
              zoom={zoom}
            />
          </IntlProvider>,
        ),
      );
    };
    try {
      await render(1);
      expect(probe.states.map((state) => state.status)).toEqual(
        initial === "shown" ? ["shown"] : [],
      );
      if (initial === "shown")
        expect(probe.states.at(0)).toMatchObject({ text: " next" });
      await render(1.1);
      expect(probe.states.map((state) => state.status)).toEqual(
        initial === "shown" ? ["shown"] : [],
      );
      await act(async () => probe.current()?.getEditor()?.autocomplete.clear());
      expect(probe.states.map((state) => state.status)).toEqual(
        initial === "shown" ? ["shown", "idle"] : [],
      );
      await render(1);
      expect(probe.states.map((state) => state.status)).toEqual(
        initial === "shown" ? ["shown", "idle"] : [],
      );
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  });
