import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, beforeAll, expect, spyOn, test } from "bun:test";
import { IntlProvider } from "use-intl";

import * as afterFirstPaint from "@stll/folio-core/controller/afterFirstPaint";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Document } from "@stll/folio-core/types/document";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);

beforeAll(() => {
  releaseDom = acquireHarnessDom();
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
});

afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  releaseDom();
});

const documentWithComment = async (): Promise<Document> => {
  const doc = createEmptyDocument({ initialText: "Commented paragraph" });
  const withComment: Document = {
    ...doc,
    package: {
      ...doc.package,
      document: {
        ...doc.package.document,
        content: [
          {
            type: "paragraph",
            content: [
              { type: "commentRangeStart", id: 1 },
              {
                type: "run",
                content: [{ type: "text", text: "Commented paragraph" }],
              },
              { type: "commentRangeEnd", id: 1 },
            ],
          },
        ],
        comments: [
          {
            id: 1,
            author: "Reviewer",
            date: "2026-12-22T00:00:00Z",
            content: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "run",
                    content: [{ type: "text", text: "Check clause" }],
                  },
                ],
              },
            ],
            done: false,
          },
        ],
      },
    },
  };
  return parseDocx(await createDocx(withComment));
};

test("hasPendingChanges is false with a prepared deferred session and true after a comment-only change in the gap", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  // Hold the post-paint mount callback so the test stays inside the gap
  // between prepared-session layout and deferred EditorView mount.
  const holdAfterPaint = spyOn(
    afterFirstPaint,
    "scheduleAfterFirstPaint",
  ).mockImplementation(() => () => {});
  const doc = await documentWithComment();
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
            document={doc}
            showToolbar={false}
          />
        </IntlProvider>,
      );
    });
    const ref = editor.current;
    expect(ref).not.toBeNull();
    if (ref === null) throw new Error("Expected mounted editor ref.");

    // Right after mount before any view request: session is prepared, view is
    // still deferred, and hasPendingChanges stays false without forcing mount.
    expect(ref.getEditor()?.isViewRequested()).toBe(false);
    expect(ref.hasPendingChanges()).toBe(false);
    expect(ref.getEditor()?.isViewRequested()).toBe(false);

    // A comment-only change while the view is still unrequested must report
    // pending changes immediately.
    await act(async () => {
      ref.setCommentsPanelOpen(true);
    });
    let commentCard: HTMLElement | undefined;
    for (let attempt = 0; attempt < 20 && !commentCard; attempt += 1) {
      commentCard = Array.from(
        container.querySelectorAll<HTMLElement>("*"),
      ).find((el) => el.textContent === "Check clause");
      if (!commentCard) {
        await act(async () => {
          await new Promise((resolve) => setTimeout(resolve, 10));
        });
      }
    }
    expect(commentCard).toBeDefined();
    if (commentCard) {
      await act(async () => {
        commentCard.click();
      });
    }
    const resolveButton = Array.from(container.querySelectorAll("button")).find(
      (btn) =>
        /resolve/i.test(
          btn.getAttribute("aria-label") ?? btn.title ?? btn.textContent ?? "",
        ),
    );
    expect(resolveButton).toBeDefined();
    if (!resolveButton) throw new Error("Expected resolve comment button.");
    await act(async () => {
      resolveButton.click();
    });
    expect(ref.getEditor()?.isViewRequested()).toBe(true);
    expect(ref.getEditor()?.hasCanonicalPendingChanges()).toBe(true);
    expect(ref.hasPendingChanges()).toBe(true);
  } finally {
    holdAfterPaint.mockRestore();
    await act(async () => root.unmount());
    container.remove();
  }
});
