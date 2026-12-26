import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";

import {
  BODY,
  gestureDocx,
  type GestureEditor,
  type GestureSource,
  HEADER,
  installGestureDom,
  POINTER_GESTURE_CHECKS,
  sizeScrollRoot,
} from "@stll/folio-core/__tests__/pointerGestureChecks";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { DocxEditorRef } from "./DocxEditor/types";

const releaseDom = acquireHarnessDom();
registerVueSfcLoader();
const uninstallGestureDom = installGestureDom();

const { createApp, defineComponent, h, nextTick, shallowRef } =
  await import("vue");
const { default: DocxEditor } = await import("./DocxEditor.vue");

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});
afterAll(() => {
  uninstallGestureDom();
  releaseDom();
});

const DEADLINE_MS = 4000;

const until = async (done: () => boolean): Promise<void> => {
  const deadline = performance.now() + DEADLINE_MS;
  while (!done() && performance.now() < deadline)
    // oxlint-disable-next-line no-await-in-loop -- each turn has to settle before the next look.
    await new Promise((resolve) => setTimeout(resolve, 5));
};

const mount = async (source: GestureSource): Promise<GestureEditor> => {
  const container = document.createElement("div");
  document.body.append(container);
  const editor = shallowRef<DocxEditorRef | null>(null);
  const documentBuffer = await gestureDocx(source);
  const app = createApp(
    defineComponent({
      setup: () => () =>
        h(DocxEditor, {
          ref: editor,
          accessibleName: "Document editor",
          documentBuffer,
          showToolbar: false,
        }),
    }),
  );
  app.mount(container);
  cleanups.push(() => {
    app.unmount();
    container.remove();
  });
  await until(() => container.querySelector(BODY) !== null);
  const held = editor.value ?? panic("Expected the mounted editor");
  held.ensureEditorView({ focus: false });
  const pages = held.getEditorRef() ?? panic("Expected the pages");
  const query = (selector: string) =>
    container.querySelector<HTMLElement>(selector) ??
    panic(`No ${selector} is painted.`);
  if (source.header) expect(held.openHeaderFooter("header", 1)).toBe(true);
  await nextTick();
  return {
    query,
    view: () => pages.getView() ?? panic("Expected a body view"),
    headerView: () =>
      pages.getHfView(query(HEADER).dataset["rid"] ?? "") ??
      panic("Expected a header view"),
    scrollRoot: sizeScrollRoot(held.getScrollRoot()),
    step: async (run) => {
      // Vue drops an event at a listener attached in the same millisecond.
      await new Promise((resolve) => setTimeout(resolve, 2));
      run();
      await nextTick();
    },
  };
};

for (const [name, { source, run }] of Object.entries(POINTER_GESTURE_CHECKS))
  test(name, async () => run(await mount(source)));
