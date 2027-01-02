import { acquireHarnessDom } from "../../../../test/harnessDom";

// PM keymaps capture the host platform at import time. Keep the DOM fixture on
// that same platform when another test has already imported the editor schema.
const hostPlatform = typeof navigator === "undefined" ? "" : navigator.platform;
const releaseDom = acquireHarnessDom();
Object.defineProperty(navigator, "platform", {
  configurable: true,
  value: hostPlatform,
});

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";

const { createApp, defineComponent, h, ref, shallowRef } = await import("vue");

import { OP_STORIES } from "@stll/folio-core/controller/folioEditor";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import type { DocxEditorRef } from "../components/DocxEditor/types";

const { useDocxEditor } = await import("./useDocxEditor");
const { useDocxEditorRefApi } = await import("./useDocxEditorRefApi");
const { useFindReplace } = await import("./useFindReplace");

afterAll(releaseDom);

const unused = (): never => panic("A reply reads no other ref option.");

test("a reply through the ref takes a fresh id from the session under its parent", async () => {
  const container = document.createElement("div");
  const hidden = document.createElement("div");
  const pages = document.createElement("div");
  document.body.append(container, hidden, pages);
  const holder: {
    editor: ReturnType<typeof useDocxEditor> | null;
    ref: DocxEditorRef | null;
  } = { editor: null, ref: null };
  const app = createApp(
    defineComponent({
      setup() {
        const editor = useDocxEditor({
          hiddenContainer: shallowRef(hidden),
          pagesContainer: shallowRef(pages),
        });
        const pagesRef = shallowRef(pages);
        holder.editor = editor;
        holder.ref = useDocxEditorRefApi({
          setCommentsPanelOpen: unused,
          openCommentComposer: unused,
          editor: editor.editor,
          editorView: editor.editorView,
          isDirty: editor.isDirty,
          commentsDirty: ref(false),
          clearCommentsDirty: unused,
          layout: editor.layout,
          finishOpening: unused,
          pagesRef,
          scrollRootRef: pagesRef,
          zoom: ref(1),
          scrollVisiblePositionIntoView: unused,
          setPassageHighlight: unused,
          author: () => "Reviewer",
          getComments: unused,
          setComments: unused,
          focus: unused,
          getDocument: editor.getDocument,
          readDocumentModel: editor.readDocumentModel,
          modelDocument: editor.modelDocument,
          preparePrint: editor.preparePrint,
          getActiveView: () => editor.editorView.value,
          openHeaderFooter: unused,
          closeNoteStory: unused,
          getHeaderFooterView: unused,
          insertHeaderFooterPageField: unused,
          setZoom: unused,
          saveDocument: unused,
          openFindReplace: unused,
          search: useFindReplace({
            editorView: editor.editorView,
            pagesRef,
            getDocument: editor.getDocument,
            layout: editor.layout,
            displayMode: ref("all-markup"),
            readOnly: ref(false),
            onResultChange: () => {},
          }),
          print: unused,
        }).exposed;
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  try {
    const editor = holder.editor ?? panic("Expected mounted Vue editor");
    const exposed = holder.ref ?? panic("Expected the Vue editor ref");
    await editor.loadBuffer(
      await createDocx(createEmptyDocument({ initialText: "Clause" })),
    );
    const parent = editor.editor.applyCanonicalComment({
      type: "create",
      text: "Review this",
      author: "Reviewer",
      anchor: { kind: "selection", from: 1, to: 7, story: OP_STORIES.MAIN },
    });
    if (parent?.status !== "applied" || parent.commentId === undefined)
      panic("Expected the parent comment.");

    const reply = exposed.replyToComment(parent.commentId, {
      author: "Editor",
      text: "Agreed",
    });

    if (reply.status !== "applied" || reply.commentId === undefined)
      panic("Expected the reply.");
    expect(reply.commentId).not.toBe(parent.commentId);
    const stored = reply.comments.find(({ id }) => id === reply.commentId);
    expect(stored?.parentId).toBe(parent.commentId);
    expect(stored?.author).toBe("Editor");
    // The session holds both, so the next reply takes neither id.
    const next = exposed.replyToComment(parent.commentId, {
      author: "Editor",
      text: "Again",
    });
    if (next.status !== "applied" || next.commentId === undefined)
      panic("Expected the second reply.");
    expect([parent.commentId, reply.commentId]).not.toContain(next.commentId);
  } finally {
    app.unmount();
    container.remove();
    hidden.remove();
    pages.remove();
  }
});
