import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Comment } from "@stll/folio-core/types/content";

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

const thread = (id: number, text: string): Comment => ({
  id,
  author: "Owner",
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
});

const commentedDocument = (comments: Comment[]) =>
  createDocx({
    package: {
      document: {
        content: comments.map(({ id }) => ({
          type: "paragraph" as const,
          paraId: `1000000${id}`,
          content: [
            { type: "commentRangeStart" as const, id },
            {
              type: "run" as const,
              content: [{ type: "text" as const, text: "Anchor" }],
            },
            { type: "commentRangeEnd" as const, id },
            { type: "commentReference" as const, id },
          ],
        })),
        comments,
      },
    },
  });

const FIRST = await commentedDocument([
  thread(4, "Check."),
  thread(5, "Keep."),
]);
const SECOND = await commentedDocument([thread(6, "Other document.")]);

const idsOf = (comments: readonly Comment[] | null | undefined) =>
  (comments ?? []).map(({ id }) => id);

/** A host that shows the comments it is told about, or one that ignores them. */
const HOSTS = ["accepts reports", "ignores reports"] as const;

const mountHost = async (host: (typeof HOSTS)[number]) => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const errors: Error[] = [];
  const reports: number[][] = [];
  const state: {
    bytes: ArrayBuffer;
    comments: Comment[] | undefined;
    readOnly: boolean;
  } = { bytes: FIRST, comments: [], readOnly: true };
  const messages = getFolioMessages("en");
  const callbacks = {
    onCommentsChange: (next: Comment[]) => {
      reports.push(idsOf(next));
      if (host === "accepts reports") {
        state.comments = next;
        root.render(element());
      }
    },
    onError: (error: Error) => {
      errors.push(error);
    },
  };
  const element = () => (
    <IntlProvider locale="en" timeZone="UTC" messages={messages}>
      <DocxEditor
        accessibleName="Document editor"
        ref={editor}
        documentBuffer={state.bytes}
        {...(state.comments === undefined ? {} : { comments: state.comments })}
        mode={state.readOnly ? "viewing" : "editing"}
        {...callbacks}
        showToolbar={false}
      />
    </IntlProvider>
  );
  const show = async (next: Partial<typeof state>) => {
    Object.assign(state, next);
    await act(async () => root.render(element()));
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
  };
  const api = () =>
    editor.current?.getEditor() ?? panic("Expected the mounted editor");
  const settle = async () =>
    await act(
      async () => await new Promise((resolve) => setTimeout(resolve, 300)),
    );
  return {
    api,
    errors,
    reports,
    settle,
    show,
    state,
    held: () => idsOf(api().getCanonicalComments()),
    saved: async () => {
      const bytes = await act(async () => await editor.current?.save());
      const document = await parseDocx(bytes ?? panic("Expected a saved file"));
      return idsOf(document.package.document.comments);
    },
    unmount: async () => {
      await act(async () => root.unmount());
      container.remove();
    },
  };
};

test.each(HOSTS)(
  "a host that %s cannot remove the comments of a document it has not read",
  async (host) => {
    const editor = await mountHost(host);
    try {
      await editor.show({});
      await editor.settle();
      expect(editor.reports).toEqual([[4, 5]]);

      await editor.show({ readOnly: false });
      await act(async () => {
        const replied = editor.api().applyCanonicalComment({
          type: "create",
          author: "Reviewer",
          text: "Agreed.",
          anchor: { kind: "reply", parentId: 4 },
        });
        expect(replied?.status).toBe("applied");
      });
      await editor.settle();

      expect(editor.held()).toHaveLength(3);
      const saved = await editor.saved();
      expect(saved).toEqual(expect.arrayContaining([4, 5]));
      expect(saved).toHaveLength(3);
      expect(editor.errors).toEqual([]);
    } finally {
      await editor.unmount();
    }
  },
);

test("a host that has read the comments can remove them", async () => {
  const editor = await mountHost("accepts reports");
  try {
    await editor.show({ readOnly: false });
    await editor.settle();
    expect(idsOf(editor.state.comments)).toEqual([4, 5]);

    await editor.show({
      comments: editor.state.comments?.filter(({ id }) => id !== 4),
    });
    await editor.settle();
    expect(await editor.saved()).toEqual([5]);

    await editor.show({ comments: [] });
    await editor.settle();
    expect(await editor.saved()).toEqual([]);
  } finally {
    await editor.unmount();
  }
});

test("a host that paused its list can still remove the comments it has read", async () => {
  const editor = await mountHost("accepts reports");
  try {
    await editor.show({ readOnly: false });
    await editor.settle();
    await editor.show({ comments: undefined });
    await editor.show({ comments: [] });
    await editor.settle();
    expect(await editor.saved()).toEqual([]);
  } finally {
    await editor.unmount();
  }
});

test("the first list after a document loaded does not change its comments", async () => {
  const editor = await mountHost("ignores reports");
  try {
    await editor.show({ comments: undefined, readOnly: false });
    await editor.settle();
    await editor.show({ comments: [] });
    await editor.settle();
    expect(editor.reports.at(-1)).toEqual([4, 5]);
    expect(await editor.saved()).toEqual([4, 5]);

    // The same while the host passes no list and the document changes.
    await editor.show({ comments: undefined });
    await editor.show({ bytes: SECOND });
    await editor.settle();
    await editor.show({ comments: [] });
    await editor.settle();
    expect(editor.reports.at(-1)).toEqual([6]);
    expect(await editor.saved()).toEqual([6]);
  } finally {
    await editor.unmount();
  }
});

test("a second document keeps its comments when the host still holds the first list", async () => {
  const editor = await mountHost("accepts reports");
  try {
    await editor.show({ readOnly: false });
    await editor.settle();
    await editor.show({ bytes: SECOND });
    await editor.settle();

    expect(editor.held()).toEqual([6]);
    expect(editor.reports).toEqual([[4, 5], [6]]);
    expect(await editor.saved()).toEqual([6]);
  } finally {
    await editor.unmount();
  }
});
