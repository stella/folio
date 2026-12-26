import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import {
  BODY,
  gestureDocx,
  type GestureEditor,
  type GestureSource,
  HEADER,
  installGestureDom,
  POINTER_GESTURE_CHECKS,
  REACT_GESTURE_CHECKS,
  sizeScrollRoot,
} from "@stll/folio-core/__tests__/pointerGestureChecks";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";

import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
const uninstallGestureDom = installGestureDom();

const cleanups: (() => Promise<void>)[] = [];
afterEach(async () => {
  for (const cleanup of cleanups.splice(0).reverse()) await cleanup();
});
afterAll(() => {
  uninstallGestureDom();
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const mount = async (source: GestureSource): Promise<GestureEditor> => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const documentBuffer = await gestureDocx(source);
  await act(async () =>
    root.render(
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <DocxEditor
          accessibleName="Document editor"
          ref={editor}
          documentBuffer={documentBuffer}
          showToolbar={false}
        />
      </IntlProvider>,
    ),
  );
  cleanups.push(async () => {
    await act(async () => root.unmount());
    container.remove();
  });
  await act(async () => editor.current?.ensureEditorView({ focus: false }));
  // The pages are painted before the view that takes a drag exists.
  await actUntil(
    () =>
      Boolean(editor.current?.getEditorRef()?.getView()) &&
      container.querySelector(BODY) !== null,
  );
  const held = editor.current ?? panic("Expected the mounted editor");
  const pages = held.getEditorRef() ?? panic("Expected the pages");
  if (source.header)
    await act(async () => {
      expect(held.openHeaderFooter("header", 1)).toBe(true);
    });
  const query = (selector: string) =>
    container.querySelector<HTMLElement>(selector) ??
    panic(`No ${selector} is painted.`);
  return {
    query,
    view: () => pages.getView() ?? panic("Expected a body view"),
    headerView: () =>
      pages.getHfView(query(HEADER).dataset["rid"] ?? "") ??
      panic("Expected a header view"),
    scrollRoot: sizeScrollRoot(held.getScrollRoot()),
    step: (run) => act(async () => run()),
  };
};

for (const [name, { source, run }] of Object.entries({
  ...POINTER_GESTURE_CHECKS,
  ...REACT_GESTURE_CHECKS,
}))
  test(name, async () => run(await mount(source)));
