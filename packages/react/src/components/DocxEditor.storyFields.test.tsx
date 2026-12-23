import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { ensureParaIds } from "@stll/folio-core/docx/ensureParaIds";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { fromMarkdown } from "@stll/folio-core/markdown";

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

const twoPageDocxOf = async (firstPage: string, secondPage: string) => {
  const doc = fromMarkdown(`${firstPage}\n\n${secondPage}`);
  const second = doc.package.document.content.at(1);
  if (second?.type !== "paragraph") {
    return panic("Expected a second paragraph");
  }
  second.formatting = { ...second.formatting, pageBreakBefore: true };
  doc.package.headers = new Map([
    [
      "rIdShared",
      {
        type: "header",
        hdrFtrType: "default",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "run", content: [{ type: "text", text: "Shared" }] },
            ],
          },
        ],
      },
    ],
  ]);
  doc.package.document.finalSectionProperties = {
    ...doc.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: "rIdShared" }],
  };
  return (await ensureParaIds(await createDocx(doc))).docx;
};

test("a host opens the repeated header on page two and inserts there only on request", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const bytes = await twoPageDocxOf("Page one", "Page two");
  const render = (readOnly: boolean) => (
    <IntlProvider locale="en" timeZone="UTC" messages={getFolioMessages("en")}>
      <DocxEditor
        accessibleName="Document editor"
        ref={editor}
        documentBuffer={bytes}
        readOnly={readOnly}
        showToolbar={false}
      />
    </IntlProvider>
  );
  try {
    await act(async () => root.render(render(false)));
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    await actUntil(
      () => editor.current?.getEditor()?.getLayout()?.pages.length === 2,
    );
    const held = editor.current ?? panic("Expected the mounted editor");
    expect(held.getEditor()?.getLayout()?.pages.length).toBe(2);
    expect(held.openHeaderFooter("header", 0)).toBe(false);
    expect(held.openHeaderFooter("header", 3)).toBe(false);
    expect(held.openHeaderFooter("footer", 2)).toBe(false);
    const api = held.getEditor() ?? panic("Expected the editor controller");
    const body = api.getView()?.state.doc ?? panic("Expected the body view");
    await act(async () => {
      expect(held.openHeaderFooter("header", 2)).toBe(true);
    });
    const field = { instruction: "PAGE", displayText: "1" };
    await act(async () => {
      expect(held.insertField(field)).toBe(false);
      expect(held.insertField(field, { target: "active" })).toBe(true);
    });
    expect(api.getView()?.state.doc.eq(body)).toBe(true);
    expect(
      api.getCanonicalStoryProjection({ kind: "header", rId: "rIdShared" })
        ?.textContent,
    ).toContain("1");
    await act(async () => root.render(render(true)));
    expect(held.openHeaderFooter("header", 2)).toBe(false);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});
