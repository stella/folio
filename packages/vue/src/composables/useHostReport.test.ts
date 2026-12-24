import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import type { PropType } from "vue";

// Vue reads the DOM globals at import time, so it loads after registration.
const { createApp, createVNode, defineComponent, h, nextTick, shallowRef } =
  await import("vue");
const { useHostReport } = await import("./useHostReport");

afterAll(() => {
  GlobalRegistrator.unregister();
});

type Listener = (message: string) => void;
type Listeners = Record<string, Listener | Listener[] | undefined>;

/** `PatchFlags.PROPS`: a compiled template names the props that can change. */
const CHANGING_PROPS = 8;

/** Mounts a component that reports to `listeners`, and how it reports. */
const mountReporter = (listeners: Listeners) => {
  const holder: { report: Listener | null } = { report: null };
  const Reporter = defineComponent({
    props: { onSaveFailed: Function as PropType<Listener> },
    emits: { "save-failed": (_message: string) => true },
    setup(_props, { emit }) {
      const reportToHost = useHostReport();
      holder.report = (message) =>
        reportToHost("save-failed", [message], () =>
          emit("save-failed", message),
        );
      return () => h("div");
    },
  });
  const given = shallowRef(listeners);
  const caught: unknown[] = [];
  const app = createApp({
    setup: () => () =>
      createVNode(
        Reporter,
        given.value,
        null,
        CHANGING_PROPS,
        Object.keys(given.value),
      ),
  });
  // A second listener for one event makes the prop a list; Vue says so.
  app.config.warnHandler = () => undefined;
  app.config.errorHandler = (error) => {
    caught.push(error);
  };
  app.mount(document.createElement("div"));
  return {
    caught,
    listenWith: async (next: Listeners) => {
      given.value = next;
      await nextTick();
    },
    report: holder.report ?? panic("Expected the mounted reporter"),
    unmount: () => app.unmount(),
  };
};

const SPELLINGS = [
  // What `@save-failed` and `:onSaveFailed` compile to.
  ["onSaveFailed"],
  // What `v-on="{ 'save-failed': listener }"` compiles to.
  ["onSave-failed"],
  // What `:on-save-failed` compiles to.
  ["on-save-failed"],
] as const;

test.each(SPELLINGS)(
  "a listener given as %s hears each report once",
  (name) => {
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
  },
);

test.each(SPELLINGS)(
  "only the listener given last as %s hears a report",
  async (name) => {
    const before: string[] = [];
    const after: string[] = [];
    const reporter = mountReporter({
      [name]: (message) => before.push(message),
    });
    reporter.report("first");
    await reporter.listenWith({ [name]: (message) => after.push(message) });
    reporter.report("second");
    expect({ after, before }).toEqual({ after: ["second"], before: ["first"] });

    await reporter.listenWith({ [name]: undefined });
    reporter.report("unheard");
    await reporter.listenWith({ [name]: (message) => after.push(message) });
    reporter.unmount();
    reporter.report("late");
    expect({ after, before }).toEqual({
      after: ["second", "late"],
      before: ["first"],
    });
  },
);

test.each(SPELLINGS)("two listeners given as %s each hear a report", (name) => {
  const heard: string[] = [];
  const reporter = mountReporter({
    [name]: [
      (message) => heard.push(`one ${message}`),
      (message) => heard.push(`two ${message}`),
    ],
  });
  reporter.report("first");
  reporter.unmount();
  reporter.report("late");
  expect(heard).toEqual(["one first", "two first", "one late", "two late"]);
});

test.each([
  { reports: ["first", "second"], unmountsBefore: 2 },
  { reports: ["first", "late"], unmountsBefore: 1 },
  { reports: ["late", "later"], unmountsBefore: 0 },
])(
  "a listener for the first report only hears one of $reports",
  ({ reports, unmountsBefore }) => {
    const always: string[] = [];
    const once: string[] = [];
    const reporter = mountReporter({
      onSaveFailed: (message) => always.push(message),
      onSaveFailedOnce: (message) => once.push(message),
    });
    for (const [index, message] of reports.entries()) {
      if (index === unmountsBefore) {
        reporter.unmount();
      }
      reporter.report(message);
    }
    expect(always).toEqual([...reports]);
    expect(once).toEqual(reports.slice(0, 1));
  },
);

test.each(SPELLINGS)(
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

test.each(SPELLINGS)(
  "an error of a listener given as %s goes to the app and stops no report",
  (name) => {
    const failure = new RangeError("Host failed");
    const reporter = mountReporter({
      [name]: () => {
        throw failure;
      },
    });
    reporter.report("first");
    reporter.unmount();
    reporter.report("late");
    expect(reporter.caught).toEqual([failure, failure]);
  },
);
