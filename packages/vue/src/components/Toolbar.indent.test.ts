import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { schema, singletonManager } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const { createApp, h, nextTick } = await import("vue");
const { default: Toolbar } = await import("./Toolbar.vue");

const unmounts: (() => void)[] = [];
afterEach(() => {
  for (const unmount of unmounts.splice(0)) unmount();
});

/** Press one toolbar button over a paragraph; return its attributes after. */
const attrsAfter = async (label: string, attrs: Record<string, unknown>) => {
  const host = document.createElement("div");
  const container = document.createElement("div");
  document.body.append(host, container);
  const view = new EditorView(host, {
    state: EditorState.create({
      doc: schema.node("doc", null, [
        schema.node("paragraph", attrs, [schema.text("Alpha")]),
      ]),
    }),
  });
  const app = createApp({
    render: () =>
      h(Toolbar, {
        view,
        getCommands: () => singletonManager.getCommands(),
        stateTick: 0,
      }),
  });
  app.mount(container);
  unmounts.push(() => {
    app.unmount();
    view.destroy();
    host.remove();
    container.remove();
  });
  await nextTick();
  const button =
    container.querySelector<HTMLElement>(`[aria-label="${label}"]`) ??
    panic(`No ${label} button`);
  button.click();
  await nextTick();
  return view.state.doc.child(0).attrs;
};

test("the indent buttons step a plain paragraph's left indent", async () => {
  expect((await attrsAfter("Increase Indent", {}))["indentLeft"]).toBe(720);
  expect(
    (await attrsAfter("Decrease Indent", { indentLeft: 1440 }))["indentLeft"],
  ).toBe(720);
});

test("the indent buttons change a list item's level", async () => {
  const item = { numPr: { kind: "reference", numId: 1, ilvl: 1 } };
  expect((await attrsAfter("Increase Indent", item))["numPr"]).toMatchObject({
    ilvl: 2,
  });
  expect((await attrsAfter("Decrease Indent", item))["numPr"]).toMatchObject({
    ilvl: 0,
  });
});
