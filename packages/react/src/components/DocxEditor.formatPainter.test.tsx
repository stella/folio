import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Document } from "@stll/folio-core/types/document";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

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

/** One paragraph: "Bold" in a bold run, then "plain" in a plain one. */
const seedDocument = (): Document => {
  const document = createEmptyDocument({ initialText: "Bold" });
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") return panic("Expected a paragraph");
  paragraph.content = [
    {
      type: "run",
      formatting: { bold: true },
      content: [{ type: "text", text: "Bold" }],
    },
    { type: "run", formatting: {}, content: [{ type: "text", text: "plain" }] },
  ];
  return document;
};

/** The errors the editor reported to the host. */
const errors: Error[] = [];
const recordError = (error: Error) => {
  errors.push(error);
};

const formatPainterChord = (view: EditorView, key: "c" | "v") =>
  view.dom.dispatchEvent(
    new KeyboardEvent("keydown", {
      key,
      ctrlKey: true,
      shiftKey: true,
      bubbles: true,
      cancelable: true,
    }),
  );

test("the format painter paints through the canonical session", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  errors.length = 0;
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
            document={seedDocument()}
            showToolbar={false}
            onError={recordError}
          />
        </IntlProvider>,
      );
    });
    const view =
      editor.current?.getEditor()?.getView() ?? panic("Expected a body view");
    const select = async (from: number, to: number) => {
      await act(async () => {
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, from, to),
          ),
        );
      });
    };
    // "Bold" is [1, 5), "plain" is [5, 10).
    await select(1, 5);
    await act(async () => {
      formatPainterChord(view, "c");
    });
    await select(5, 10);
    await act(async () => {
      formatPainterChord(view, "v");
    });
    // A paint at a caret has nothing to paint and reports nothing.
    await select(10, 10);
    await act(async () => {
      formatPainterChord(view, "v");
    });

    const paragraph = editor.current
      ?.getEditor()
      ?.getDocument()
      ?.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") return panic("Expected a paragraph");
    // Whether each character of the model's paragraph is bold.
    const bold = paragraph.content.flatMap((item) =>
      item.type === "run"
        ? item.content.flatMap((content) =>
            content.type === "text"
              ? [...content.text].map(() => item.formatting?.bold === true)
              : [],
          )
        : [],
    );
    expect(errors).toEqual([]);
    expect(bold).toEqual([
      true,
      true,
      true,
      true,
      true,
      true,
      true,
      true,
      true,
    ]);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});
