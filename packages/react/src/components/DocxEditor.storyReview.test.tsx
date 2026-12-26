import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import { IntlProvider } from "use-intl";

import { ensureParaIds } from "@stll/folio-core/docx/ensureParaIds";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { fromMarkdown } from "@stll/folio-core/markdown";
import type { Paragraph } from "@stll/folio-core/types/document";

import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const insertedParagraph = (id: number, text: string): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "insertion",
      info: { id, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
});

const docxWithChangesInBodyAndHeader = async () => {
  const doc = fromMarkdown("Body");
  doc.package.document.content = [insertedParagraph(1, "In the body")];
  doc.package.headers = new Map([
    [
      "rIdHeader",
      {
        type: "header",
        hdrFtrType: "default",
        content: [insertedParagraph(2, "In the header")],
      },
    ],
  ]);
  doc.package.document.finalSectionProperties = {
    ...doc.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: "rIdHeader" }],
  };
  return (await ensureParaIds(await createDocx(doc))).docx;
};

test("in a header the change tools leave the changes of the body alone", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const bytes = await docxWithChangesInBodyAndHeader();
  const find = (name: string) =>
    document.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
  /** The button, in the bar or in its "…" popup. */
  const button = async (name: string) => {
    // The bar loads after the document shows, and the popup after its click.
    await actUntil(
      () => find(name) !== null || find("More formatting") !== null,
    );
    if (find(name) === null) {
      await actUntil(() => (find(name) ?? find("More formatting")) !== null);
    }
    if (find(name) === null) {
      await act(async () => find("More formatting")?.click());
      await actUntil(() => find(name) !== null);
    }
    return find(name) ?? panic(`Expected the "${name}" button`);
  };
  try {
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            accessibleName="Document editor"
            documentBuffer={bytes}
            ref={editor}
          />
        </IntlProvider>,
      ),
    );
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    await actUntil(
      () => editor.current?.getEditor()?.getLayout()?.pages.length === 1,
    );
    const held = editor.current ?? panic("Expected the mounted editor");
    const view =
      held.getEditor()?.getView() ?? panic("Expected the body's view");
    await act(async () =>
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 4)),
      ),
    );
    const accept = await button("Accept Change");
    await actUntil(() => !accept.disabled);
    const body = view.state.doc;
    const { selection } = view.state;

    await act(async () => {
      expect(held.openHeaderFooter("header", 1)).toBe(true);
    });
    for (const name of [
      "Previous Change",
      "Next Change",
      "Accept Change",
      "Reject Change",
    ]) {
      const tool = await button(name);
      expect(tool.getAttribute("aria-disabled"), name).toBe("true");
      await act(async () => tool.click());
      expect(view.state.doc.eq(body), name).toBe(true);
      expect(view.state.selection.eq(selection), name).toBe(true);
    }
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});
