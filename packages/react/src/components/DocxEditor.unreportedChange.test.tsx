import { act, Activity, createRef, Fragment, StrictMode } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fc from "fast-check";
import { IntlProvider } from "use-intl";

import {
  DOCUMENT_OP_TYPES,
  withCanonicalParagraphIds,
} from "@stll/folio-core/canonical/canonicalOperations";
import { createCanonicalMemoryRoom } from "@stll/folio-core/controller/canonicalRoomTransport";
import { DOCUMENT_CHANGE_NOTIFY_DELAY_MS } from "@stll/folio-core/controller/documentChangeNotification";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  composeText,
  createChangeRecorder,
  expectEachEditReportedOnce,
  type HostDriver,
  hostStepsArb,
  textOf,
  typeText,
} from "../../../../test/unreportedChanges";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorProps, DocxEditorRef } from "./DocxEditor.props";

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

const pause = async (ms: number) =>
  act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });

const mountHost = async (
  first: Partial<DocxEditorProps>,
  { strict = false }: { strict?: boolean } = {},
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const ref = createRef<DocxEditorRef>();
  let props = first;
  let mode: "visible" | "hidden" = "visible";
  let isClosed = false;
  const Mode = strict ? StrictMode : Fragment;
  const renderNow = () =>
    root.render(
      <Mode>
        <Activity mode={mode}>
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              ref={ref}
              accessibleName="Document editor"
              showToolbar={false}
              {...props}
            />
          </IntlProvider>
        </Activity>
      </Mode>,
    );
  const render = async () => act(async () => renderNow());
  const view = () =>
    ref.current?.getEditor()?.getView() ?? panic("Expected the body view");
  const opened = async (text: string) => {
    for (let tries = 0; tries < 400; tries += 1) {
      const shown = ref.current?.getEditor()?.getView()?.state.doc.textContent;
      if (shown?.includes(text)) return;
      await pause(10);
    }
    panic(`The editor did not open "${text}"`);
  };
  await render();
  return {
    container,
    ref,
    view,
    opened,
    type: async (text: string, input: "typed" | "composed" = "typed") =>
      act(async () => {
        view().focus();
        if (input === "typed") typeText(view().dom, text);
        else composeText(view(), text);
      }),
    settle: async () => pause(DOCUMENT_CHANGE_NOTIFY_DELAY_MS + 100),
    setProps: (next: Partial<DocxEditorProps>) => {
      props = { ...props, ...next };
      renderNow();
    },
    unmount: () => {
      isClosed = true;
      root.unmount();
      container.remove();
    },
    update: async (next: Partial<DocxEditorProps>) => {
      props = { ...props, ...next };
      await render();
    },
    turn: async (next: "visible" | "hidden") => {
      mode = next;
      await render();
    },
    close: async () => {
      if (isClosed) return;
      isClosed = true;
      await act(async () => root.unmount());
      container.remove();
    },
  };
};

test(
  "React: every edit reaches the host once, whatever happens to the editor",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        hostStepsArb,
        fc.boolean(),
        fc.boolean(),
        async (steps, strict, listens) => {
          await expectEachEditReportedOnce(
            // Without the callback only a hidden editor keeps its report.
            listens
              ? steps
              : [
                  ...steps.filter(({ type }) => type !== "switch"),
                  { type: "hide" },
                  { type: "show" },
                  { type: "wait" },
                ],
            async (first, recorder): Promise<HostDriver> => {
              const host = await mountHost(
                {
                  document: first,
                  onChange: recorder.onChange,
                  ...(listens
                    ? { onUnreportedChange: recorder.onUnreportedChange }
                    : {}),
                },
                { strict },
              );
              return {
                type: host.type,
                settle: host.settle,
                hide: async () => host.turn("hidden"),
                show: async () => {
                  await host.turn("visible");
                  await host.opened("document ");
                },
                open: async (way, { document, bytes }) => {
                  if (way === "props") await host.update({ document });
                  else
                    act(() => {
                      if (way === "loadDocument")
                        host.ref.current?.loadDocument(document);
                      else void host.ref.current?.loadDocumentBuffer(bytes);
                    });
                },
                opened: host.opened,
                close: host.close,
              };
            },
          );
        },
      ),
      { id: "react-each-edit-reported-once", numRuns: 12 },
    );
  },
  propertyTestTimeout(120_000),
);

const first = () => createEmptyDocument({ initialText: "first" });

test("React: the last report has the composed text and leaves the document open to the host", async () => {
  const recorder = createChangeRecorder();
  const document = first();
  const host = await mountHost({ document, ...recorder });
  await host.opened("first");
  await host.type("X", "composed");
  await host.close();
  expect(recorder.reports).toEqual([
    { text: "Xfirst", source: document, isLast: true },
  ]);
});

test("React: a load that fails reports the edit once, for the document it replaces with its error", async () => {
  const recorder = createChangeRecorder();
  const document = first();
  const errors: string[] = [];
  const host = await mountHost({
    document,
    ...recorder,
    onError: ({ name }) => errors.push(name),
  });
  await host.opened("first");
  await host.type("X");
  await act(async () => {
    await host.ref.current?.loadDocumentBuffer(new Uint8Array([1, 2]).buffer);
  });
  await host.settle();
  await host.close();
  expect(errors).toHaveLength(1);
  expect(recorder.reports).toEqual([
    { text: "Xfirst", source: document, isLast: true },
  ]);
});

test("React: what the callback throws reaches onError and the editor still closes", async () => {
  for (const onErrorThrows of [false, true]) {
    const errors: string[] = [];
    const uncaught: unknown[] = [];
    const reportError = globalThis.reportError;
    globalThis.reportError = (error) => uncaught.push(error);
    try {
      const host = await mountHost({
        document: first(),
        onUnreportedChange: () => {
          throw new TypeError("The host failed.");
        },
        onError: ({ message }) => {
          errors.push(message);
          if (onErrorThrows) throw new TypeError("onError failed too.");
        },
      });
      await host.opened("first");
      const view = host.view();
      await host.type("X");
      await host.close();
      expect(errors).toEqual(["The host failed."]);
      expect(uncaught).toHaveLength(onErrorThrows ? 1 : 0);
      expect(view.isDestroyed).toBe(true);
    } finally {
      globalThis.reportError = reportError;
    }
  }
});

test("React: a document opened from the callback is the one that stays", async () => {
  const recorder = createChangeRecorder();
  const chosen = createEmptyDocument({ initialText: "chosen" });
  const host = await mountHost({
    document: first(),
    onChange: recorder.onChange,
    onUnreportedChange: (change) => {
      recorder.onUnreportedChange(change);
      host.ref.current?.loadDocument(chosen);
    },
  });
  await host.opened("first");
  await host.type("X");
  await host.update({ document: createEmptyDocument({ initialText: "next" }) });
  await host.opened("chosen");
  await host.settle();
  expect(host.view().state.doc.textContent).toBe("chosen");
  expect(recorder.reports.map(({ text }) => text)).toEqual(["Xfirst"]);
  await host.close();
});

test("React: a callback that closes the editor or changes the host hears once", async () => {
  for (const reaction of ["close", "update"] as const) {
    const recorder = createChangeRecorder();
    const host = await mountHost({
      document: first(),
      onChange: recorder.onChange,
      onUnreportedChange: (change) => {
        recorder.onUnreportedChange(change);
        // Outside the test's own `act`, as a host would.
        if (reaction === "update") host.setProps({ author: "Another" });
        else queueMicrotask(host.unmount);
      },
    });
    await host.opened("first");
    await host.type("X");
    await host.update({
      document: createEmptyDocument({ initialText: "next" }),
    });
    await host.settle();
    if (reaction === "update") await host.opened("next");
    await host.close();
    expect(recorder.reports.map(({ text }) => text)).toEqual(["Xfirst"]);
  }
});

test("React room: closing reports the edits the room may not have received", async () => {
  const recorder = createChangeRecorder();
  const document = first();
  const host = await mountHost({
    document,
    ...recorder,
    collaboration: {
      snapshot: "unreported",
      actor: "one",
      connect: (base) => {
        const connection = createCanonicalMemoryRoom({
          ...base,
          schedule: queueMicrotask,
        }).connect();
        return Object.assign(connection, { close: connection.disconnect });
      },
    },
  });
  await host.opened("first");
  await host.settle();
  recorder.reports.length = 0;
  await host.type("X", "composed");
  await host.close();
  expect(recorder.reports).toEqual([
    { text: "Xfirst", source: document, isLast: true },
  ]);
});

test("React: the host may keep and change the document it is handed", async () => {
  const handed: ReturnType<typeof first>[] = [];
  const document = first();
  const host = await mountHost({
    document,
    onUnreportedChange: (change) => handed.push(change.document),
  });
  await host.opened("first");
  await host.type("X");
  await host.turn("hidden");
  const copy = handed[0] ?? panic("Expected the hidden editor's report");
  copy.package.document.content.length = 0;
  await host.turn("visible");
  await host.opened("Xfirst");
  await host.close();
  expect(textOf(document)).toBe("first");
  expect(handed).toHaveLength(1);
});

test("React: a note edit still settling is in the last report", async () => {
  const changes: string[] = [];
  const last: string[] = [];
  const host = await mountHost({
    document: first(),
    onChange: (changed) => changes.push(JSON.stringify(changed.package)),
    onUnreportedChange: ({ document: changed }) =>
      last.push(JSON.stringify(changed.package)),
  });
  await host.opened("first");
  const editor = host.ref.current?.getEditor() ?? panic("Expected the editor");
  const before = editor.getCanonicalDocument() ?? panic("Expected a document");
  const paragraph = before.package.document.content.at(0);
  if (paragraph?.type !== "paragraph" || !paragraph.paraId)
    panic("Expected an addressed paragraph");
  const blockId = paragraph.paraId;
  await act(async () => {
    editor.applyCanonicalOperations([
      {
        type: DOCUMENT_OP_TYPES.ADD_NOTE,
        at: { story: "main", blockId, offset: 4 },
        note: {
          type: "footnote",
          id: 1,
          content: withCanonicalParagraphIds(
            [{ type: "paragraph", content: [] }],
            before,
          ),
        },
      },
    ]);
  });
  await host.settle();
  // Pages are not painted here, so a stand-in names the painted note.
  const painted = document.createElement("span");
  painted.dataset["noteKind"] = "footnote";
  painted.dataset["noteId"] = "1";
  host.container.querySelector(".paged-editor__pages")?.append(painted);
  await act(async () => {
    painted.dispatchEvent(
      new MouseEvent("click", { bubbles: true, cancelable: true, detail: 2 }),
    );
  });
  const note = document.activeElement;
  if (
    !(note instanceof HTMLElement) ||
    !note.classList.contains("ProseMirror") ||
    note === host.view().dom
  )
    panic("Expected the note's own editor");
  changes.length = 0;
  await act(async () => typeText(note, "NOTED"));
  await host.close();
  await host.settle();
  expect(changes).toEqual([]);
  expect(last).toHaveLength(1);
  expect(last[0]).toContain("NOTED");
});
