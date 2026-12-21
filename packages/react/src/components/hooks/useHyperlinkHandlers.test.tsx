import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, useEffect } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, expect, mock, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  schema,
  singletonManager,
} from "@stll/folio-core/prosemirror/schema";

import {
  useHyperlinkHandlers,
  type UseHyperlinkHandlersReturn,
} from "./useHyperlinkHandlers";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const messages = getFolioMessages("en");
const HREF = "https://example.com";
const cleanups: (() => void | Promise<void>)[] = [];
afterEach(async () => {
  for (const cleanup of cleanups.splice(0).reverse()) await cleanup();
});

/** "Read the link." with the caret at `caret`; "the link" is linked. */
const viewWithLink = (caret: number): EditorView => {
  const link =
    schema.marks["hyperlink"]?.create({ href: HREF }) ??
    panic("Expected the hyperlink mark");
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.text("Read "),
      schema.text("the link", [link]),
      schema.text("."),
    ]),
  ]);
  const host = document.createElement("div");
  document.body.append(host);
  const state = EditorState.create({ doc });
  const view = new EditorView(host, {
    state: state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, caret)),
    ),
  });
  cleanups.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
};

type ProbeProps = { view: EditorView; focus: () => void };

/** The hook's latest result for each mounted view, after each commit. */
const latestHandlers = new Map<EditorView, UseHyperlinkHandlersReturn>();

const Probe = ({ view, focus }: ProbeProps) => {
  const handlers = useHyperlinkHandlers({
    getActiveEditorView: () => view,
    focusActiveEditor: focus,
    getCommands: () => singletonManager.getCommands(),
  });
  useEffect(() => {
    latestHandlers.set(view, handlers);
  });
  return null;
};

type Mounted = {
  handlers: () => UseHyperlinkHandlersReturn;
  focus: ReturnType<typeof mock>;
};

const mountHandlers = async (view: EditorView): Promise<Mounted> => {
  const focus = mock(() => {});
  const latest = () =>
    latestHandlers.get(view) ?? panic("Expected the hook to run");
  const container = document.createElement("div");
  const root = createRoot(container);
  await act(async () =>
    root.render(
      <IntlProvider locale="en" timeZone="UTC" messages={messages}>
        <Probe view={view} focus={focus} />
      </IntlProvider>,
    ),
  );
  cleanups.push(() => {
    latestHandlers.delete(view);
    return act(async () => root.unmount());
  });
  const anchorEl = document.createElement("a");
  await act(async () =>
    latest().handleHyperlinkClick({
      href: HREF,
      displayText: "the link",
      anchorEl,
    }),
  );
  return {
    handlers: latest,
    focus,
  };
};

const toastText = () =>
  document.querySelector("[data-folio-toast]")?.textContent ?? null;

test("removing the link at the caret closes the popup and says so", async () => {
  const view = viewWithLink(8);
  const { handlers, focus } = await mountHandlers(view);
  await act(async () => handlers().handleHyperlinkPopupRemove());
  expect(handlers().hyperlinkPopupData).toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
  expect(toastText()).toBe("Link removed.");
  document.querySelector("[data-folio-toast]")?.remove();
});

test("a refused link removal keeps the popup open and tells nothing more", async () => {
  // The caret left the link while the popup stayed open.
  const view = viewWithLink(2);
  const before = view.state.doc;
  const { handlers, focus } = await mountHandlers(view);
  await act(async () => handlers().handleHyperlinkPopupRemove());
  expect(view.state.doc).toBe(before);
  expect(handlers().hyperlinkPopupData?.href).toBe(HREF);
  expect(focus).not.toHaveBeenCalled();
  expect(toastText()).toBeNull();
});

test("an edit that leaves the link as it reads closes the popup", async () => {
  const view = viewWithLink(8);
  const before = view.state.doc;
  const { handlers, focus } = await mountHandlers(view);
  await act(async () =>
    handlers().handleHyperlinkPopupEdit("the link", HREF),
  );
  expect(view.state.doc).toBe(before);
  expect(handlers().hyperlinkPopupData).toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
});

test("a refused link edit keeps the popup open", async () => {
  const view = viewWithLink(2);
  const { handlers, focus } = await mountHandlers(view);
  await act(async () =>
    handlers().handleHyperlinkPopupEdit("edited", "https://example.org"),
  );
  expect(handlers().hyperlinkPopupData?.href).toBe(HREF);
  expect(focus).not.toHaveBeenCalled();
});
