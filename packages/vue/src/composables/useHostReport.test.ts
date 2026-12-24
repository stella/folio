import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import type { PropType } from "vue";

// Vue reads the DOM globals at import time, so it loads after registration.
const { createApp, defineComponent, h } = await import("vue");
const { useHostReport } = await import("./useHostReport");

afterAll(() => {
  GlobalRegistrator.unregister();
});

type Listener = (message: string) => void;

/** Mounts a component that reports to `listeners`, and how it reports. */
const mountReporter = (listeners: Record<string, Listener>) => {
  const holder: { report: Listener | null } = { report: null };
  const Reporter = defineComponent({
    props: { onSaveFailed: Function as PropType<Listener> },
    emits: { "save-failed": (_message: string) => true },
    setup(props, { emit }) {
      const reportToHost = useHostReport(props);
      holder.report = (message) =>
        reportToHost("onSaveFailed", {
          emit: () => emit("save-failed", message),
          call: (listener) => listener(message),
        });
      return () => h("div");
    },
  });
  const app = createApp({ setup: () => () => h(Reporter, listeners) });
  app.mount(document.createElement("div"));
  return {
    report: holder.report ?? panic("Expected the mounted reporter"),
    unmount: () => app.unmount(),
  };
};

test.each([
  // What `@save-failed` and `:onSaveFailed` compile to.
  ["onSaveFailed"],
  // What `v-on="{ 'save-failed': listener }"` compiles to.
  ["onSave-failed"],
  // What `:on-save-failed` compiles to.
  ["on-save-failed"],
])("a listener given as %s hears each report once", (name) => {
  const heard: string[] = [];
  const reporter = mountReporter({
    [name]: (message) => heard.push(message),
  });
  reporter.report("first");
  reporter.report("second");
  expect(heard).toEqual(["first", "second"]);

  // A save that fails after the host closed the editor still reaches it.
  reporter.unmount();
  reporter.report("late");
  expect(heard).toEqual(["first", "second", "late"]);
});

test("a listener for the first report only is not called again", () => {
  const always: string[] = [];
  const once: string[] = [];
  const reporter = mountReporter({
    onSaveFailed: (message) => always.push(message),
    onSaveFailedOnce: (message) => once.push(message),
  });
  reporter.report("first");
  reporter.report("second");
  expect(always).toEqual(["first", "second"]);
  expect(once).toEqual(["first"]);
  reporter.unmount();
});

test.each([["onSaveFailed"], ["on-save-failed"]])(
  "a listener given as %s that closes the editor hears the report once",
  (name) => {
    const heard: string[] = [];
    const reporter = mountReporter({
      [name]: (message) => {
        heard.push(message);
        reporter.unmount();
      },
    });
    reporter.report("first");
    expect(heard).toEqual(["first"]);
  },
);
