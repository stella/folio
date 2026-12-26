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
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { itemAt } from "../../../../test/itemAt";
import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorProps, DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const selectionAction = {
  id: "inspect",
  label: "Inspect",
  requiresSelection: true,
  allowInReadOnly: true,
};

const menuItems = () => [
  ...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]'),
];

const customContextMenuItems = [
  selectionAction,
  { id: "edit", label: "Edit", requiresSelection: true },
  { id: "insert", label: "Insert", allowInReadOnly: true },
  { id: "replace", label: "Replace" },
];

const createProbe = () => {
  const views: EditorView[] = [];
  const calls: unknown[] = [];
  return {
    views,
    calls,
    onEditorViewReady: (view: EditorView | null) => {
      if (view) views.push(view);
    },
    onCustomContextAction: (
      id: string,
      range: { from: number; to: number },
    ) => {
      calls.push({ id, range });
    },
  };
};

for (const mode of ["viewing", "readOnly"] as const) {
  test(`${mode} allows only opt-in selection actions and retains the opening range`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const { views, calls, onEditorViewReady, onCustomContextAction } =
      createProbe();
    try {
      await act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              accessibleName="Document editor"
              ref={editor}
              document={createEmptyDocument({ initialText: "Hello" })}
              mode={mode === "viewing" ? "viewing" : "editing"}
              readOnly={mode === "readOnly"}
              onEditorViewReady={onEditorViewReady}
              showToolbar={false}
              customContextMenuItems={customContextMenuItems}
              onCustomContextAction={onCustomContextAction}
            />
          </IntlProvider>,
        );
      });
      await act(async () => {
        editor.current?.ensureEditorView({ focus: false });
      });
      const view = itemAt(views, -1);
      const select = async (to: number) => {
        await act(async () => {
          view.dispatch(
            view.state.tr.setSelection(
              TextSelection.create(view.state.doc, 1, to),
            ),
          );
        });
      };
      const open = async () => {
        // The menu is a lazy chunk. Resolve it before flushing the event.
        await import("./TextContextMenu");
        await act(async () => {
          view.dom.dispatchEvent(
            new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
          );
        });
      };
      await select(4);
      expect(editor.current?.captureCommentSelection()).toBeNull();
      expect(editor.current?.openCommentComposer()).toBe(false);
      await open();
      const items = menuItems();
      expect(items.map((item) => item.textContent)).toEqual([
        "Inspect",
        expect.stringContaining("Copy"),
        expect.stringMatching(/Select All/i),
      ]);
      await select(1);
      await act(async () => {
        itemAt(items, 0).click();
      });
      expect(calls).toEqual([{ id: "inspect", range: { from: 1, to: 4 } }]);
      await open();
      expect(menuItems().map((item) => item.textContent)).toEqual([
        expect.stringContaining("Copy"),
        expect.stringMatching(/Select All/i),
      ]);
      await select(4);
      await open();
      const stale = itemAt(menuItems(), 0);
      await act(async () => {
        view.updateState(
          view.state.apply(view.state.tr.insertText("other", 1)),
        );
        stale.click();
      });
      expect(calls).toHaveLength(1);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  });
}

function createMenuProbe() {
  const menus: Parameters<
    NonNullable<DocxEditorProps["onContextMenuRequest"]>
  >[0][] = [];
  const links: string[] = [];
  const anchors: HTMLAnchorElement[] = [];
  const policy = { handled: true };
  const onContextMenuRequest: DocxEditorProps["onContextMenuRequest"] = (
    data,
  ) => {
    menus.push(data);
    return policy.handled ? "handled" : "default";
  };
  const onExternalLink: DocxEditorProps["onExternalLink"] = (data) => {
    links.push(data.href);
    anchors.push(data.anchorEl);
    return policy.handled ? "handled" : "default";
  };
  return {
    menus,
    links,
    anchors,
    policy,
    onContextMenuRequest,
    onExternalLink,
  };
}

test("a host can replace or decline the text menu and external link popup", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const { views, onEditorViewReady } = createProbe();
  const {
    menus,
    links,
    anchors,
    policy,
    onContextMenuRequest,
    onExternalLink,
  } = createMenuProbe();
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
            document={createEmptyDocument({ initialText: "Hello" })}
            showToolbar={false}
            onEditorViewReady={onEditorViewReady}
            onContextMenuRequest={onContextMenuRequest}
            onExternalLink={onExternalLink}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      editor.current?.ensureEditorView({ focus: false });
    });
    const view = itemAt(views, -1);
    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 4)),
      );
    });
    await import("./TextContextMenu");
    const open = () =>
      act(async () => {
        view.dom.dispatchEvent(
          new MouseEvent("contextmenu", {
            clientX: 12,
            clientY: 9,
            bubbles: true,
            cancelable: true,
          }),
        );
      });
    await open();
    expect(menus).toEqual([
      {
        x: 12,
        y: 9,
        position: null,
        story: "body",
        readOnly: false,
        selection: { from: 1, to: 4 },
      },
    ]);
    expect(menuItems()).toHaveLength(0);
    policy.handled = false;
    await open();
    expect(menuItems().length).toBeGreaterThan(0);
    await act(async () => {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
      );
    });
    const pages = container.querySelector(".paged-editor__pages");
    expect(pages).not.toBeNull();
    const anchor = document.createElement("a");
    anchor.textContent = "Link";
    anchor.href = "https://example.org/doc";
    pages?.append(anchor);
    policy.handled = true;
    await act(async () => anchor.click());
    expect(links).toEqual(["https://example.org/doc"]);
    expect(anchors.at(0)).toBe(anchor);
    const popupLink = () =>
      document.querySelector(
        '[role="presentation"] a[href="https://example.org/doc"]',
      );
    expect(popupLink()).toBeNull();
    policy.handled = false;
    await import("./ui/HyperlinkPopup");
    await act(async () => anchor.click());
    expect(popupLink()).not.toBeNull();
    anchor.href = "#section";
    await act(async () => anchor.click());
    expect(links).toHaveLength(2);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

function panelProbe() {
  const panels: boolean[] = [];
  return { panels, onPanel: (open: boolean) => panels.push(open) };
}

const testComposer = {
  CommentComposerInput: ({
    inputRef,
    onChange,
    onKeyDown,
    placeholder,
    value,
  }) => (
    <textarea
      ref={inputRef}
      value={value}
      placeholder={placeholder}
      onInput={(event) => onChange(event.currentTarget.value)}
      onKeyDown={onKeyDown}
    />
  ),
} satisfies NonNullable<DocxEditorProps["components"]>;

const submissionProbe = () => {
  const submissions: { commentId: number; text: string }[] = [];
  const onSubmission: NonNullable<DocxEditorProps["onCommentSubmitted"]> = (
    submission,
  ) => {
    submissions.push(submission);
    throw observerError;
  };
  const observerError = new TypeError("Observer unavailable");
  const errors: Error[] = [];
  const onError = (error: Error) => errors.push(error);
  return { submissions, onSubmission, observerError, errors, onError };
};

test("comments panel follows host state and captured actions use the opening range and stable IDs", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const { panels, onPanel } = panelProbe();
  const { submissions, onSubmission, observerError, errors, onError } =
    submissionProbe();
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
            document={createEmptyDocument({ initialText: "Hello" })}
            showToolbar={false}
            components={testComposer}
            onCommentsPanelOpenChange={onPanel}
            onError={onError}
            onCommentSubmitted={onSubmission}
          />
        </IntlProvider>,
      );
    });
    await act(async () => {
      editor.current?.ensureEditorView({ focus: false });
    });
    const held = editor.current;
    const api = held?.getEditor();
    if (!api || !held) throw new TypeError("Missing canonical editor.");
    expect(held.openCommentComposer()).toBe(false);
    expect(held.captureCommentSelection()).toBeNull();
    await act(async () => {
      api.setSelection(1, 4);
    });
    const action = held.captureCommentSelection();
    const stale = held.captureCommentSelection();
    await act(async () => {
      api.setSelection(5);
    });
    await act(async () => {
      const result = action?.create("Review");
      expect(result?.status).toBe("applied");
      if (result?.status !== "applied" || result.commentId === undefined)
        throw new TypeError("Missing comment.");
      expect(
        held
          .getCommentAnchors()
          .find((anchor) => anchor.commentId === result.commentId)?.quote,
      ).toBe("Hel");
      expect(stale?.create("Late")).toEqual({ status: "stale" });
      // The ref's reply draws its id from the session, as the editor's own does.
      const reply = held.replyToComment(result.commentId, {
        author: "Editor",
        text: "Reply",
      });
      expect(reply.status).toBe("applied");
      if (reply.status !== "applied" || reply.commentId === undefined)
        throw new TypeError("Missing reply.");
      expect(reply.commentId).not.toBe(result.commentId);
      expect(
        reply.comments.find((comment) => comment.id === reply.commentId)
          ?.parentId,
      ).toBe(result.commentId);
      const original = reply.comments
        .find((comment) => comment.id === reply.commentId)
        ?.content.at(0);
      if (!original) throw new TypeError("Missing reply paragraph.");
      expect(
        api.applyCanonicalComment({
          type: "update",
          id: reply.commentId,
          content: [
            {
              ...original,
              content: [
                { type: "run", content: [{ type: "text", text: "Updated" }] },
              ],
            },
          ],
        })?.status,
      ).toBe("applied");
    });
    await import("./CommentsSidebar");
    await act(async () => held.setCommentsPanelOpen(true));
    await act(async () => held.setCommentsPanelOpen(true));
    await act(async () => held.setCommentsPanelOpen(false));
    expect(panels).toEqual([false, true, false]);
    expect(api.getCanonicalComments()?.length).toBe(2);
    await act(async () => api.setSelection(1, 4));
    await act(async () => {
      expect(held.openCommentComposer()).toBe(true);
    });
    expect(held.openCommentComposer()).toBe(false);
    const draft = document.querySelector<HTMLTextAreaElement>(
      '[data-folio-comments-surface] textarea[placeholder="Add a comment..."]',
    );
    if (!draft) throw new TypeError("Expected the hosted comment composer.");
    expect(api.getCanonicalComments()?.length).toBe(2);
    await act(async () => {
      draft.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
    });
    expect(draft.isConnected).toBe(false);
    expect(api.getCanonicalComments()?.length).toBe(2);
    expect(panels).toEqual([false, true, false, true]);
    expect(submissions).toEqual([]);
    await act(async () => {
      api.setSelection(1, 4);
      expect(held.openCommentComposer()).toBe(true);
    });
    const field = document.querySelector<HTMLTextAreaElement>(
      '[data-folio-comments-surface] textarea[placeholder="Add a comment..."]',
    );
    if (!field) throw new TypeError("Missing new comment input.");
    await act(async () => {
      field.value = "A local comment";
      field.dispatchEvent(new Event("input", { bubbles: true }));
    });
    await act(async () => {
      field.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Enter", bubbles: true }),
      );
    });
    expect(errors).toContain(observerError);
    expect(field.isConnected).toBe(false);
    expect(submissions).toEqual([
      { commentId: expect.any(Number), text: "A local comment" },
    ]);
    expect(
      api
        .getCanonicalComments()
        ?.some(({ id }) => id === submissions.at(0)?.commentId),
    ).toBe(true);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

test("controlled ruler waits for the host while the initial-only mode still toggles locally", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const source = createEmptyDocument({ initialText: "Hello" });
  const { panels: requests, onPanel: request } = panelProbe();
  const render = (showRuler: boolean, controlled: boolean) =>
    act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            accessibleName="Document editor"
            document={source}
            showRuler={showRuler}
            {...(controlled ? { onShowRulerChange: request } : {})}
          />
        </IntlProvider>,
      );
    });
  const ruler = () =>
    container.querySelector('[aria-label="Horizontal ruler"]');
  // The toolbar and ruler are independent lazy chunks.
  const waitForControl = async (label: string) => {
    const control = () =>
      container.querySelector<HTMLElement>(`[aria-label="${label}"]`);
    await actUntil(() => control() !== null);
    return control() ?? panic(`Missing ${label}.`);
  };
  const toggle = async () => {
    // The ruler's switch stands in the toolbar's "…" popup.
    const more = await waitForControl("More formatting");
    await act(async () => more.click());
    const button =
      document.querySelector<HTMLElement>(
        '[data-testid="toolbar-toggle-ruler"]',
      ) ?? panic("Missing the ruler's switch.");
    await act(async () => button.click());
    await act(async () => more.click());
  };
  try {
    await Promise.all([
      import("./DocxEditorToolbar"),
      import("./ui/HorizontalRuler"),
      import("./ui/VerticalRuler"),
    ]);
    await render(false, true);
    expect(ruler()).toBeNull();
    await toggle();
    expect(requests).toEqual([true]);
    expect(ruler()).toBeNull();
    await render(true, true);
    await waitForControl("Horizontal ruler");
    await render(false, false);
    expect(ruler()).toBeNull();
    await toggle();
    await waitForControl("Horizontal ruler");
    expect(requests).toEqual([true]);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
});

for (const [action, label] of [
  ["paste", /^Paste(?! without)/i],
  ["pasteAsPlainText", /^Paste without formatting/i],
] as const)
  test(`a ${action} from the menu says so when the clipboard cannot be read`, async () => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const editor = createRef<DocxEditorRef>();
    const { views, onEditorViewReady } = createProbe();
    const clipboard = navigator.clipboard;
    const denied = () => Promise.reject(new DOMException("Denied"));
    const read = clipboard.read;
    const readText = clipboard.readText;
    clipboard.read = denied;
    clipboard.readText = denied;
    try {
      await act(async () => {
        root.render(
          <IntlProvider
            locale="en"
            timeZone="UTC"
            messages={getFolioMessages("en")}
          >
            <DocxEditor
              accessibleName="Document editor"
              ref={editor}
              document={createEmptyDocument({ initialText: "Hello" })}
              onEditorViewReady={onEditorViewReady}
              showToolbar={false}
            />
          </IntlProvider>,
        );
      });
      await act(async () => {
        editor.current?.ensureEditorView({ focus: false });
      });
      const view = itemAt(views, -1);
      const before = view.state.doc;
      await import("./TextContextMenu");
      await act(async () => {
        view.dom.dispatchEvent(
          new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
        );
      });
      const item =
        menuItems().find((button) => label.test(button.textContent ?? "")) ??
        panic(`Expected the ${action} menu item`);
      await act(async () => {
        item.click();
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
      expect(
        document.querySelector("[data-folio-toast]")?.textContent ?? null,
      ).toBe(
        "Couldn't read the clipboard. Check clipboard permissions and try again.",
      );
      expect(view.state.doc).toBe(before);
    } finally {
      clipboard.read = read;
      clipboard.readText = readText;
      document.querySelector("[data-folio-toast]")?.remove();
      await act(async () => root.unmount());
      container.remove();
    }
  });
