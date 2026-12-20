import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, beforeAll, test } from "bun:test";
import { IntlProvider } from "use-intl";

import {
  checkLineKeysAfterTyping,
  installEqualLetters,
} from "@stll/folio-core/__tests__/typedLineKeys";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
let restoreLetters = () => {};
beforeAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
  restoreLetters = installEqualLetters();
});
afterAll(async () => {
  restoreLetters();
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  await GlobalRegistrator.unregister();
});

test("a key right after a typed letter lands where it does after the redraw", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  try {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            document={createEmptyDocument()}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    const view =
      editor.current?.getEditor()?.getView() ?? panic("Expected a body view");
    const pages =
      container.querySelector<HTMLElement>(".paged-editor") ??
      panic("Expected the page surface");
    await checkLineKeysAfterTyping({
      view,
      pages,
      step: async (step) => await act(async () => step()),
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});
