import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, mock, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { ensureParaIds } from "@stll/folio-core/docx/ensureParaIds";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { fromMarkdown } from "@stll/folio-core/markdown";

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
  return (await ensureParaIds(await createDocx(doc))).docx;
};

test("onPagesChange waits for layout, emits once per load, and tracks scroll without duplicates", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const pagesEvents: { current: number; total: number }[] = [];
  const first = await twoPageDocxOf("First page one", "First page two");
  const second = await twoPageDocxOf("Second page one", "Second page two");

  const onPagesChange = mock((pages: { current: number; total: number }) => {
    pagesEvents.push(pages);
  });
  // Reading the file takes as many turns as the machine needs.
  const pagesReported = async (count: number) => {
    const deadline = performance.now() + 4000;
    while (pagesEvents.length < count && performance.now() < deadline)
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 5));
      });
  };
  const renderEditor = (documentBuffer: Uint8Array | null) => (
    <IntlProvider locale="en" timeZone="UTC" messages={getFolioMessages("en")}>
      <DocxEditor
        accessibleName="Document editor"
        ref={editor}
        documentBuffer={documentBuffer}
        showToolbar={false}
        onPagesChange={onPagesChange}
      />
    </IntlProvider>
  );

  try {
    await act(async () => {
      root.render(renderEditor(null));
    });
    expect(pagesEvents).toEqual([]);

    await act(async () => {
      root.render(renderEditor(first));
    });
    await pagesReported(1);
    expect(pagesEvents).toEqual([{ current: 1, total: 2 }]);

    const held = editor.current ?? panic("Expected an editor handle");
    await act(async () => held.loadDocumentBuffer(second));
    await pagesReported(2);
    expect(pagesEvents).toEqual([
      { current: 1, total: 2 },
      { current: 1, total: 2 },
    ]);

    const scrollRoot = held.getScrollRoot() ?? panic("Expected a scroll root");
    const firstPageHeight =
      held.getEditor()?.getLayout()?.pages.at(0)?.size.h ??
      panic("Expected a laid-out first page");
    const pageTwoScrollTop = firstPageHeight + 200;

    act(() => {
      scrollRoot.scrollTop = pageTwoScrollTop;
      scrollRoot.dispatchEvent(new Event("scroll"));
    });
    expect(pagesEvents).toEqual([
      { current: 1, total: 2 },
      { current: 1, total: 2 },
      { current: 2, total: 2 },
    ]);

    act(() => {
      scrollRoot.scrollTop = pageTwoScrollTop + 20;
      scrollRoot.dispatchEvent(new Event("scroll"));
    });
    expect(pagesEvents).toEqual([
      { current: 1, total: 2 },
      { current: 1, total: 2 },
      { current: 2, total: 2 },
    ]);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});
