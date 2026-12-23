import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";

import type { Comment } from "@stll/folio-core/types/content";

import { registerVueSfcLoader } from "../../test/vueSfcLoader";

// Vue reads the DOM globals at import time, so it loads after registration.
const { createApp, defineComponent, h, ref } = await import("vue");
const { useCommentManagement } = await import("./useCommentManagement");

afterAll(() => {
  GlobalRegistrator.unregister();
});

const THREAD: Comment = {
  id: 4,
  author: "Owner",
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "Check." }] }],
    },
  ],
};

type Harness = {
  management: ReturnType<typeof useCommentManagement>;
  changes: Comment[][];
  refusals: number;
  unmount: () => void;
};

const mountManagement = (readOnly: boolean): Harness => {
  const holder: { management: ReturnType<typeof useCommentManagement> | null } =
    { management: null };
  const state = { changes: [] as Comment[][], refusals: 0 };
  const container = document.createElement("div");
  const app = createApp(
    defineComponent({
      setup() {
        holder.management = useCommentManagement({
          editorView: ref(null),
          getDocument: () => null,
          author: () => "Viewer",
          commentsProp: () => [THREAD],
          onCommentsChange: (next) => {
            state.changes.push(next);
          },
          reLayout: () => undefined,
          readOnly: () => readOnly,
          onReadOnlyEditAttempt: () => {
            state.refusals += 1;
          },
        });
        return () => h("div");
      },
    }),
  );
  app.mount(container);
  return {
    management: holder.management ?? panic("Expected comment management"),
    get changes() {
      return state.changes;
    },
    get refusals() {
      return state.refusals;
    },
    unmount: () => app.unmount(),
  };
};

test("a read-only editor publishes no comment thread change", () => {
  const harness = mountManagement(true);
  try {
    const { management } = harness;
    management.handleResolve(THREAD.id);
    management.handleUnresolve(THREAD.id);
    management.handleReply(THREAD.id, "Reply");
    management.handleTrackedChangeReply(11, "Reply");
    management.handleDelete(THREAD.id);
    expect(harness.changes).toEqual([]);
    expect(management.commentsDirty.value).toBe(false);
    expect(harness.refusals).toBe(5);
  } finally {
    harness.unmount();
  }
});

test("without a canonical session a comment thread change reports the document read-only", () => {
  const harness = mountManagement(false);
  try {
    const { management } = harness;
    management.handleResolve(THREAD.id);
    management.handleDelete(THREAD.id);
    expect(harness.changes).toEqual([]);
    expect(management.commentsDirty.value).toBe(false);
    expect(harness.refusals).toBe(2);
  } finally {
    harness.unmount();
  }
});

registerVueSfcLoader();
const { renderAsync } = await import("../renderAsync");
const { createDocx } = await import("@stll/folio-core/docx/rezip");
const { parseDocx } = await import("@stll/folio-core/docx/parser");

const commentedDocument = () =>
  createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000001",
            content: [
              { type: "commentRangeStart", id: THREAD.id },
              { type: "run", content: [{ type: "text", text: "Anchor" }] },
              { type: "commentRangeEnd", id: THREAD.id },
              { type: "commentReference", id: THREAD.id },
            ],
          },
        ],
        comments: [THREAD],
      },
    },
  });

for (const readOnly of [true, false]) {
  test.each(["empty", "embedded", "controlled", "unread"] as const)(
    `opening %s comments with readOnly=${readOnly} creates no edit`,
    async (source) => {
      const bytes =
        source === "empty"
          ? await createDocx({
              package: {
                document: { content: [{ type: "paragraph", content: [] }] },
              },
            })
          : await commentedDocument();
      const expected = source === "empty" ? [] : [THREAD.id];
      const container = document.createElement("div");
      document.body.append(container);
      const errors: Error[] = [];
      const edits: string[] = [];
      const changes: number[][] = [];
      let host: Awaited<ReturnType<typeof renderAsync>> | undefined;
      try {
        host = await renderAsync(bytes, container, {
          readOnly,
          showToolbar: false,
          showRuler: false,
          ...(source === "controlled"
            ? {
                comments:
                  (await parseDocx(bytes)).package.document.comments ?? [],
              }
            : {}),
          // The host's list from before it read the document.
          ...(source === "unread" ? { comments: [] } : {}),
          onError: (error) => errors.push(error),
          onCanonicalHistory: (effect) => edits.push(effect),
          onCommentsChange: (comments) =>
            changes.push(comments.map(({ id }) => id)),
        });
        const opened =
          host.getDocument() ?? panic("Expected the mounted document");
        expect(
          (opened.package.document.comments ?? []).map(({ id }) => id),
        ).toEqual(expected);
        const saved =
          (await host.save()) ?? panic("Expected the mounted document to save");
        const again = await parseDocx(saved);
        expect(
          (again.package.document.comments ?? []).map(({ id }) => id),
        ).toEqual(expected);
        if (source === "controlled") expect(changes).toEqual([]);
        // The component calls the callback and emits the event: both reach it.
        if (source === "unread")
          expect(changes).toEqual([[THREAD.id], [THREAD.id]]);
        expect(errors).toEqual([]);
        expect(edits).toEqual([]);
      } finally {
        host?.destroy();
        container.remove();
      }
    },
  );
}
