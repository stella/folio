import { afterAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);
registerVueSfcLoader();

const { createApp, h, nextTick, ref } = await import("vue");
const { default: OutlineRail } = await import("./ui/OutlineRail.vue");

test("filtering out the active heading leaves a keyboard stop on the surviving heading", async () => {
  const items = ref([
    { id: "a", label: "First", level: 1 },
    { id: "b", label: "Second", level: 3 },
  ]);
  const container = document.createElement("div");
  const app = createApp({
    render: () =>
      h(OutlineRail, {
        items: items.value,
        activeId: "b",
        getScrollContainer: () => null,
        onJump: () => {},
      }),
  });
  document.body.append(container);
  try {
    app.mount(container);
    await nextTick();
    const stops = () =>
      Array.from(container.querySelectorAll('button[tabindex="0"]'), (node) =>
        node.textContent.trim(),
      );
    expect(stops()).toEqual(["Second"]);
    items.value = items.value.slice(0, 1);
    await nextTick();
    expect(stops()).toEqual(["First"]);
  } finally {
    app.unmount();
    container.remove();
  }
});
