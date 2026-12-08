/**
 * A component whose root is a toolbar control keeps a single root whether or
 * not it is gated, so its parent's scoped styles (`data-v-*`) still reach the
 * control: a second root (a hint beside the button) would drop them from
 * every such button, gated or not.
 */
import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { ReadOnlyGate } from "./toolbarReadOnly";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const { createApp, defineComponent, h, nextTick } = await import("vue");
const { default: ToolbarEditButton } = await import("./ToolbarEditButton.vue");
const { default: ReadOnlyPicker } = await import("./ReadOnlyPicker.vue");

const PARENT_SCOPE = "data-v-parent-scope";
const GATE: ReadOnlyGate = {
  description: "Start editing to use this",
  onEditAttempt: () => {},
};

const CASES = [
  {
    name: "ToolbarEditButton, editable",
    render: () => h(ToolbarEditButton, { gate: null, title: "Bold" }),
  },
  {
    name: "ToolbarEditButton, gated",
    render: () => h(ToolbarEditButton, { gate: GATE, title: "Bold" }),
  },
  {
    name: "ReadOnlyPicker",
    render: () =>
      h(ReadOnlyPicker, { gate: GATE, label: "Select font", value: "Arial" }),
  },
] as const;

test.each(CASES)(
  "$name keeps its parent's scope on its button",
  async ({ render }) => {
    const container = document.createElement("div");
    document.body.append(container);
    const Parent = defineComponent({ __scopeId: PARENT_SCOPE, render });
    const app = createApp(Parent);
    app.mount(container);
    await nextTick();
    try {
      const button =
        container.querySelector("button") ?? panic("Expected the control");
      expect({
        scoped: button.hasAttribute(PARENT_SCOPE),
        root: container.firstElementChild === button,
      }).toEqual({ scoped: true, root: true });
    } finally {
      app.unmount();
      container.remove();
    }
  },
);
