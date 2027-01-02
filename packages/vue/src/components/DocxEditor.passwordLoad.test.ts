import { panic } from "better-result";
import { expect, test } from "bun:test";

import { getParagraphText } from "@stll/folio-core/docx/paragraphParser";
import type { Document } from "@stll/folio-core/types/document";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { delayedPasswordFixture } from "../../../../test/passwordRetries";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";

acquireHarnessDom();
registerVueSfcLoader();

const { createApp, h, nextTick, ref, shallowRef } = await import("vue");
const { default: DocxEditor } = await import("./DocxEditor.vue");

const settle = async () => {
  for (let i = 0; i < 15; i += 1) {
    await nextTick();
    await new Promise((r) => setTimeout(r, 15));
  }
};

type Fixture = Awaited<ReturnType<typeof delayedPasswordFixture>>;

/** Holds the opening of `input` until `release`. */
const holdOpening = (fixture: Fixture, input: ArrayBuffer) => {
  const open =
    fixture.open.getMockImplementation() ?? panic("Expected a mocked opening");
  const gate = Promise.withResolvers<void>();
  fixture.open.mockImplementation(async (opened, options) => {
    if (opened === input) await gate.promise;
    return open(opened, options);
  });
  return { release: gate.resolve };
};

test("cancelling the first protected document shows the placeholder instead of loading", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const errors: Error[] = [];
  const app = createApp({
    render: () =>
      h(DocxEditor, {
        documentBuffer: fixture.locked,
        requestPassword: () => null,
        onError: (err: Error) => errors.push(err),
        accessibleName: "Document editor",
      }),
  });
  app.mount(container);
  try {
    await settle();
    expect(errors).toEqual([]);
    expect(container.querySelector(".docx-editor-vue__loading")).toBeNull();
    expect(
      container.querySelector(".docx-editor-vue__placeholder"),
    ).not.toBeNull();
  } finally {
    app.unmount();
    container.remove();
    fixture.dispose();
  }
}, 20000);

test("clearing documentBuffer to null aborts a waiting prompt and ignores a late answer", async () => {
  const fixture = await delayedPasswordFixture();
  const container = document.createElement("div");
  document.body.append(container);
  const buffer = shallowRef<ArrayBuffer | null>(fixture.locked);
  const editorRef = ref<{ getDocument?: () => unknown } | null>(null);
  const answer = Promise.withResolvers<string | null>();
  let signal: AbortSignal | undefined;
  const app = createApp({
    render: () =>
      h(DocxEditor, {
        ref: editorRef,
        documentBuffer: buffer.value,
        requestPassword: ({ signal: s }: { signal: AbortSignal }) => {
          signal = s;
          return answer.promise;
        },
        accessibleName: "Document editor",
      }),
  });
  app.mount(container);
  try {
    await settle();
    expect(signal?.aborted).toBe(false);
    buffer.value = null;
    await settle();
    expect(signal?.aborted).toBe(true);
    answer.resolve(fixture.secret);
    await settle();
    expect(editorRef.value?.getDocument?.()).toBeNull();
  } finally {
    app.unmount();
    container.remove();
    fixture.dispose();
  }
}, 20000);

type LoaderRef = {
  loadDocumentBuffer: (buffer: ArrayBuffer) => Promise<void>;
  getDocument: () => Document | null;
};

const shownText = (model: Document | null) =>
  model?.package.document.content
    .map((block) => (block.type === "paragraph" ? getParagraphText(block) : ""))
    .join("\n");

const mountEditor = (
  initial: ArrayBuffer | null,
  requestPassword?: (request: {
    signal: AbortSignal;
  }) => Promise<string | null>,
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const buffer = shallowRef(initial);
  const editor = ref<LoaderRef | null>(null);
  const errors: Error[] = [];
  const app = createApp({
    render: () =>
      h(DocxEditor, {
        ref: editor,
        documentBuffer: buffer.value,
        requestPassword,
        onError: (error: Error) => errors.push(error),
        accessibleName: "Document editor",
      }),
  });
  app.mount(container);
  return {
    container,
    buffer,
    editor,
    errors,
    text: () => shownText(editor.value?.getDocument() ?? null),
    isShownAsOpen: () =>
      container.querySelector(".docx-editor-vue__placeholder") === null &&
      container.querySelector(".docx-editor-vue__loading") === null &&
      container.querySelector(".docx-editor-vue__error") === null,
    close: () => {
      app.unmount();
      container.remove();
    },
  };
};

test.each(["plain", "protected", "protected without a callback"] as const)(
  "clearing a %s source while it opens keeps the open document ready",
  async (kind) => {
    const fixture = await delayedPasswordFixture();
    const held = holdOpening(fixture, fixture.next);
    const answer = Promise.withResolvers<string | null>();
    const signals: AbortSignal[] = [];
    const host = mountEditor(
      fixture.previous,
      kind === "protected"
        ? ({ signal }) => {
            signals.push(signal);
            return answer.promise;
          }
        : undefined,
    );
    try {
      await settle();
      expect(host.isShownAsOpen()).toBe(true);
      host.buffer.value = kind === "plain" ? fixture.next : fixture.locked;
      await settle();
      host.buffer.value = null;
      await settle();
      expect(host.isShownAsOpen()).toBe(true);
      held.release();
      answer.resolve(fixture.secret);
      await settle();
      expect(signals.every((signal) => signal.aborted)).toBe(true);
      expect(host.isShownAsOpen()).toBe(true);
      expect(host.text()).toContain("Earlier work");
    } finally {
      fixture.dispose();
      host.close();
    }
  },
  20000,
);

test.each(["as", "before"] as const)(
  "a load started %s the source is cleared opens",
  async (moment) => {
    const fixture = await delayedPasswordFixture();
    const held = holdOpening(fixture, fixture.next);
    const host = mountEditor(fixture.previous);
    try {
      await settle();
      const load = host.editor.value?.loadDocumentBuffer(fixture.next);
      if (moment === "before") await settle();
      host.buffer.value = null;
      await settle();
      held.release();
      await load;
      await settle();
      expect(host.text()).toContain("New document");
      expect(host.isShownAsOpen()).toBe(true);
    } finally {
      fixture.dispose();
      host.close();
    }
  },
  20000,
);
