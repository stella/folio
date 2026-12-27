import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import * as fc from "fast-check";

import { DOCUMENT_CHANGE_NOTIFY_DELAY_MS } from "@stll/folio-core/controller/documentChangeNotification";
import type { Document } from "@stll/folio-core/types/document";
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
  hostStepsArb,
  typeText,
} from "../../../../test/unreportedChanges";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { DocxEditorProps, DocxEditorRef } from "./DocxEditor/types";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);
registerVueSfcLoader();

const { createApp, defineComponent, h, KeepAlive, nextTick, shallowRef } =
  await import("vue");
const { default: DocxEditor } = await import("./DocxEditor.vue");

const pause = async (ms: number) =>
  new Promise<void>((resolve) => {
    setTimeout(resolve, ms);
  });

type HostProps = Partial<DocxEditorProps> & Record<string, unknown>;

const mountHost = async (first: HostProps) => {
  const container = document.createElement("div");
  document.body.append(container);
  const ref = shallowRef<DocxEditorRef | null>(null);
  const props = shallowRef(first);
  const isShown = shallowRef(true);
  const caught: unknown[] = [];
  let isClosed = false;
  const app = createApp(
    defineComponent({
      setup: () => () =>
        h(KeepAlive, null, {
          default: () =>
            isShown.value
              ? h(DocxEditor, {
                  ref,
                  accessibleName: "Document editor",
                  showToolbar: false,
                  ...props.value,
                })
              : null,
        }),
    }),
  );
  app.config.errorHandler = (error) => {
    caught.push(error);
  };
  app.mount(container);
  await nextTick();
  const view = () =>
    ref.value?.getEditor()?.getView() ?? panic("Expected the body view");
  return {
    ref,
    view,
    caught,
    opened: async (text: string) => {
      for (let tries = 0; tries < 400; tries += 1) {
        const shown = ref.value?.getEditor()?.getView()?.state.doc.textContent;
        if (shown?.includes(text)) return;
        await pause(10);
      }
      panic(`The editor did not open "${text}"`);
    },
    type: async (text: string, input: "typed" | "composed" = "typed") => {
      view().focus();
      if (input === "typed") typeText(view().dom, text);
      else composeText(view(), text);
    },
    settle: async () => pause(DOCUMENT_CHANGE_NOTIFY_DELAY_MS + 100),
    update: async (next: HostProps) => {
      props.value = { ...props.value, ...next };
      await nextTick();
    },
    turn: async (next: "visible" | "hidden") => {
      isShown.value = next === "visible";
      await nextTick();
    },
    close: async () => {
      if (isClosed) return;
      isClosed = true;
      app.unmount();
      container.remove();
    },
  };
};

test(
  "Vue: every edit reaches the host once, whatever happens to the editor",
  async () => {
    await assertProperty(
      fc.asyncProperty(hostStepsArb, async (steps) => {
        await expectEachEditReportedOnce(steps, async (first, recorder) => {
          const host = await mountHost({ document: first, ...recorder });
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
              else if (way === "loadDocument")
                host.ref.value?.loadDocument(document);
              else void host.ref.value?.loadDocumentBuffer(bytes);
            },
            opened: host.opened,
            close: host.close,
          };
        });
      }),
      { id: "vue-each-edit-reported-once", numRuns: 12 },
    );
  },
  propertyTestTimeout(120_000),
);

const first = () => createEmptyDocument({ initialText: "first" });

test("Vue: the event is the callback, however the host spells it, and the model is not updated", async () => {
  for (const spelling of ["onUnreportedChange", "on-unreported-change"]) {
    const recorder = createChangeRecorder();
    const document = first();
    const updates: (Document | null)[] = [];
    const host = await mountHost({
      document,
      onChange: recorder.onChange,
      "onUpdate:document": (next: Document | null) => updates.push(next),
      [spelling]: recorder.onUnreportedChange,
    });
    await host.opened("first");
    await host.type("X", "composed");
    await host.close();
    expect(recorder.reports, spelling).toEqual([
      { text: "Xfirst", source: document, isLast: true },
    ]);
    expect(updates).toEqual([]);
  }
});

test("Vue: without the callback a closing or replaced editor reports nothing", async () => {
  for (const ending of ["close", "switch"] as const) {
    const recorder = createChangeRecorder();
    const history: string[] = [];
    const host = await mountHost({
      document: first(),
      onChange: recorder.onChange,
      onCanonicalHistory: (effect) => history.push(effect),
    });
    await host.opened("first");
    await host.type("X", "composed");
    if (ending === "switch") {
      await host.update({
        document: createEmptyDocument({ initialText: "next" }),
      });
      await host.opened("next");
    }
    await host.close();
    await host.settle();
    expect(recorder.reports).toEqual([]);
    expect(history).toEqual([]);
  }
});

test("Vue: a load that fails leaves the edit to onChange", async () => {
  const recorder = createChangeRecorder();
  const host = await mountHost({ document: first(), ...recorder });
  await host.opened("first");
  await host.type("X");
  await host.ref.value?.loadDocumentBuffer(new Uint8Array([1, 2]).buffer);
  await host.settle();
  await host.close();
  expect(recorder.reports).toEqual([
    { text: "Xfirst", source: null, isLast: false },
  ]);
});

test("Vue: what the callback throws reaches the app's error handler and the editor still closes", async () => {
  const host = await mountHost({
    document: first(),
    onUnreportedChange: () => {
      throw new TypeError("The host failed.");
    },
  });
  await host.opened("first");
  const view = host.view();
  await host.type("X");
  await host.close();
  expect(host.caught.map(String)).toEqual(["TypeError: The host failed."]);
  expect(view.isDestroyed).toBe(true);
});

test("Vue: a callback that opens a document or closes the editor has the last word", async () => {
  for (const reaction of ["open", "close"] as const) {
    const recorder = createChangeRecorder();
    const host = await mountHost({
      document: first(),
      onChange: recorder.onChange,
      onUnreportedChange: (change) => {
        recorder.onUnreportedChange(change);
        if (reaction === "close") void host.close();
        else
          host.ref.value?.loadDocument(
            createEmptyDocument({ initialText: "chosen" }),
          );
      },
    });
    await host.opened("first");
    const view = host.view();
    await host.type("X");
    await host.update({
      document: createEmptyDocument({ initialText: "next" }),
    });
    if (reaction === "open") await host.opened("chosen");
    await host.settle();
    expect(recorder.reports.map(({ text }) => text)).toEqual(["Xfirst"]);
    if (reaction === "close") expect(view.isDestroyed).toBe(true);
    else expect(host.view().state.doc.textContent).toBe("chosen");
    await host.close();
  }
});
