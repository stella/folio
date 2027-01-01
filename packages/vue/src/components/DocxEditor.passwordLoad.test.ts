import { expect, test } from "bun:test";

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
