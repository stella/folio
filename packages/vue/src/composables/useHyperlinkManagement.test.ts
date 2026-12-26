/**
 * The link popup acts on what became of its edit: a removal the editor made
 * closes it and says so, and a refused one leaves it open.
 */
import { panic } from "better-result";
import { afterAll, afterEach, expect, mock, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { shallowRef } from "vue";

import { schema, singletonManager } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { useHyperlinkManagement } from "./useHyperlinkManagement";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

const HREF = "https://example.com";
const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

/** "Read the link." with the caret at `caret`; "the link" is linked. */
const viewWithLink = (caret: number, head = caret): EditorView => {
  const link =
    schema.marks["hyperlink"]?.create({ href: HREF, tooltip: "Own" }) ??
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
      state.tr.setSelection(TextSelection.create(state.doc, caret, head)),
    ),
  });
  cleanups.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
};

const popupOver = (view: EditorView) => {
  const onLinkRemoved = mock(() => {});
  const links = useHyperlinkManagement({
    editorView: shallowRef(view),
    getCommands: () => singletonManager.getCommands(),
    onLinkRemoved,
  });
  links.hyperlinkPopupData.value = {
    href: HREF,
    displayText: "the link",
    position: { top: 0, left: 0 },
  };
  return { links, onLinkRemoved };
};

test("removing the link at the caret closes the popup and says so", () => {
  const { links, onLinkRemoved } = popupOver(viewWithLink(8));
  links.handleHyperlinkPopupRemove();
  expect(links.hyperlinkPopupData.value).toBeNull();
  expect(onLinkRemoved).toHaveBeenCalledTimes(1);
});

test("a refused link removal keeps the popup open and says nothing more", () => {
  // The caret left the link while the popup stayed open.
  const view = viewWithLink(2);
  const before = view.state.doc;
  const { links, onLinkRemoved } = popupOver(view);
  links.handleHyperlinkPopupRemove();
  expect(view.state.doc).toBe(before);
  expect(links.hyperlinkPopupData.value?.href).toBe(HREF);
  expect(onLinkRemoved).not.toHaveBeenCalled();
});

test("a refused link edit keeps the popup open", () => {
  const { links } = popupOver(viewWithLink(2));
  links.handleHyperlinkPopupEdit("edited", "https://example.org");
  expect(links.hyperlinkPopupData.value?.href).toBe(HREF);
});

test("a submitted tooltip is kept, cleared or changed as the dialog says", () => {
  for (const [submitted, written] of [
    [{}, "Own"],
    [{ tooltip: "" }, null],
    [{ tooltip: "Tip" }, "Tip"],
  ] as const) {
    const view = viewWithLink(6, 14);
    const { links } = popupOver(view);
    links.handleHyperlinkSubmit({
      url: "https://example.org",
      displayText: "the link",
      ...submitted,
    });
    const [link] = view.state.doc.nodeAt(6)?.marks ?? [];
    expect(link?.attrs["href"]).toContain("https://example.org");
    expect(link?.attrs["tooltip"]).toBe(written);
  }
});
