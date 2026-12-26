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
import { schema, singletonManager } from "@stll/folio-core/prosemirror/schema";

import { catalogText } from "../catalogText.test-support";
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
const viewWithLink = (caret: number, href = HREF): EditorView => {
  const link =
    schema.marks["hyperlink"]?.create({ href }) ??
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
  await act(async () => handlers().handleHyperlinkPopupEdit("the link", HREF));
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

/** The picture-only link of a paragraph, with the caret beside the picture. */
const viewWithLinkedPicture = (): EditorView => {
  const link =
    schema.marks["hyperlink"]?.create({ href: HREF }) ??
    panic("Expected the hyperlink mark");
  const image =
    schema.nodes["image"] ?? panic("Expected the picture's node type");
  const host = document.createElement("div");
  document.body.append(host);
  const state = EditorState.create({
    doc: schema.node("doc", null, [
      schema.node("paragraph", null, [
        image.create({ src: "data:image/png;base64,AA==" }, null, [link]),
      ]),
    ]),
  });
  const view = new EditorView(host, {
    state: state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 1)),
    ),
  });
  cleanups.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
};

const openDialog = async ({ handlers }: Mounted) => {
  await act(async () => handlers().openLinkDialog());
  return handlers().linkDialog ?? panic("Expected the link dialog");
};

test("the dialog edits the link it was opened on, wherever the caret went", async () => {
  const view = viewWithLink(8);
  const dialog = await openDialog(await mountHandlers(view));
  await act(async () =>
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 5)),
    ),
  );
  const next = "https://example.org/";
  let answer: unknown;
  await act(async () => {
    answer = dialog.onSubmit({ displayText: "the link", href: next });
  });
  expect(answer).toBeUndefined();
  const { doc } = view.state;
  expect(doc.textContent).toBe("Read the link.");
  expect(doc.nodeAt(1)?.marks).toEqual([]);
  expect(doc.nodeAt(8)?.marks.at(0)?.attrs["href"]).toBe(next);
});

test("the dialog refuses a document that changed under it", async () => {
  const view = viewWithLink(8);
  const mounted = await mountHandlers(view);
  const dialog = await openDialog(mounted);
  await act(async () => view.dispatch(view.state.tr.insertText("Now ", 1)));
  const changed = view.state.doc;
  for (const run of [
    () => dialog.onSubmit({ displayText: "x", href: "https://example.org" }),
    () => dialog.onRemove?.(),
  ]) {
    expect(run()).toEqual({
      refused: catalogText("dialogs.hyperlink.documentChanged"),
    });
    expect(view.state.doc).toBe(changed);
  }
  expect(mounted.handlers().linkDialog).not.toBeNull();
  expect(mounted.focus).not.toHaveBeenCalled();
});

test("a new address for a linked picture keeps the picture", async () => {
  const view = viewWithLinkedPicture();
  const dialog = await openDialog(await mountHandlers(view));
  expect(dialog.currentData?.displayText).toBe("");
  await act(async () => {
    dialog.onSubmit({ displayText: "", href: "https://example.org/" });
  });
  const picture = view.state.doc.nodeAt(1);
  expect(picture?.type.name).toBe("image");
  expect(picture?.marks.at(0)?.attrs["href"]).toBe("https://example.org/");
});

test("a new tip leaves the link's address as the document has it", async () => {
  for (const href of [
    "ftp://example.com/file",
    "HTTPS://Example.COM",
    "../terms.docx",
    "#part",
  ]) {
    const view = viewWithLink(8, href);
    const dialog = await openDialog(await mountHandlers(view));
    const { displayText = "" } = dialog.currentData ?? {};
    await act(async () => {
      dialog.onSubmit({ displayText, href, tooltip: "Tip" });
    });
    expect(view.state.doc.nodeAt(8)?.marks.at(0)?.attrs).toMatchObject({
      href,
      tooltip: "Tip",
    });
  }
});

test("a host that moves the selection as it is restored stops the insert", async () => {
  const view = viewWithLink(2);
  const mounted = await mountHandlers(view);
  const dialog = await openDialog(mounted);
  const moveTo = (position: number) =>
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, position),
      ),
    );
  await act(async () => moveTo(4));
  view.setProps({
    dispatchTransaction: (transaction) => {
      view.updateState(view.state.apply(transaction));
      if (view.state.selection.from === 2) moveTo(4);
    },
  });
  const { doc } = view.state;
  let answer: unknown;
  await act(async () => {
    answer = dialog.onSubmit({ displayText: "Terms", href: HREF });
  });
  expect(answer).toEqual({
    refused: catalogText("dialogs.hyperlink.documentChanged"),
  });
  expect(view.state.doc).toBe(doc);
});
