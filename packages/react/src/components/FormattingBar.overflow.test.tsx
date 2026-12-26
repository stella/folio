import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, beforeAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";

import { itemAt } from "../../../../test/itemAt";
import { loadDefaultPrimitives } from "../ui/lazy-defaults";
import { FormattingBar } from "./FormattingBar";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);

const TOOL = "data-folio-tool";
const TRACKING_MODE = {
  isSuggesting: true,
  onSuggestingChange: () => undefined,
};
const noop = () => undefined;

/** The layout a browser would give: a bar's width, and one width per tool. */
const layout = { bar: 0, tool: 80, text: 1 };
const observers = new Set<() => void>();
class LayoutObserver implements ResizeObserver {
  private readonly notify: () => void;
  constructor(callback: ResizeObserverCallback) {
    this.notify = () => callback([], this);
  }
  observe() {
    observers.add(this.notify);
  }
  unobserve() {
    observers.delete(this.notify);
  }
  disconnect() {
    observers.delete(this.notify);
  }
}
const relayout = async (next: Partial<typeof layout>) => {
  Object.assign(layout, next);
  await act(async () => {
    for (const notify of [...observers]) notify();
  });
};

const previousObserver = globalThis.ResizeObserver;
const properties = ["clientWidth", "offsetWidth"] as const;
const previous = properties.map((name) =>
  Object.getOwnPropertyDescriptor(HTMLElement.prototype, name),
);
beforeAll(async () => {
  // The bar mounts here without the editor, which loads its default selects
  // and popovers alongside the toolbar.
  await loadDefaultPrimitives();
  globalThis.ResizeObserver = LayoutObserver;
  Object.defineProperty(HTMLElement.prototype, "clientWidth", {
    configurable: true,
    get(this: HTMLElement) {
      return this.getAttribute("role") === "toolbar" ? layout.bar : 0;
    },
  });
  Object.defineProperty(HTMLElement.prototype, "offsetWidth", {
    configurable: true,
    get(this: HTMLElement) {
      if (this.hasAttribute(TOOL)) return layout.tool * layout.text;
      if (this.classList.contains("w-8")) return 32 * layout.text;
      if (this.classList.contains("inline-grid")) return 70 * layout.text;
      if (this.classList.contains("inline-block")) return 500 * layout.text;
      if (this.dataset["labelled"] === undefined) return 0;
      return (this.dataset["labelled"] === "true" ? 110 : 40) * layout.text;
    },
  });
});
afterAll(() => {
  globalThis.ResizeObserver = previousObserver;
  for (const [index, name] of properties.entries()) {
    const descriptor = previous[index];
    if (descriptor === undefined) {
      Reflect.deleteProperty(HTMLElement.prototype, name);
    } else {
      Object.defineProperty(HTMLElement.prototype, name, descriptor);
    }
  }
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const mounted: (() => Promise<void>)[] = [];
afterEach(async () => {
  for (const unmount of mounted.splice(0)) await unmount();
  Object.assign(layout, { bar: 0, tool: 80, text: 1 });
});

const mountBar = async (width: number, isTracked = true) => {
  layout.bar = width;
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  mounted.push(async () => {
    await act(async () => root.unmount());
    container.remove();
  });
  const render = (hasMode: boolean) =>
    root.render(
      <IntlProvider
        locale="en"
        messages={getFolioMessages("en")}
        timeZone="UTC"
      >
        <FormattingBar
          canUndo
          enableShortcuts={false}
          onAddComment={noop}
          onInsertLink={noop}
          onToggleRuler={noop}
          trackingMode={hasMode ? TRACKING_MODE : undefined}
        />
      </IntlProvider>,
    );
  await act(async () => render(isTracked));
  const bar =
    container.querySelector<HTMLElement>('[role="toolbar"]') ??
    panic("Expected the toolbar to mount");
  return {
    bar,
    setTracked: (hasMode: boolean) => act(async () => render(hasMode)),
    tools: () =>
      [...bar.querySelectorAll(`[${TOOL}]`)].map((tool) =>
        tool.getAttribute(TOOL),
      ),
    more: () =>
      bar.querySelector<HTMLElement>('[aria-label="More formatting"]'),
    mode: () =>
      bar.querySelector<HTMLElement>('[aria-label="Editing mode: Suggesting"]'),
  };
};

const WIDTHS = Array.from({ length: 140 }, (_, index) => 200 + index * 10);

test("a wider bar never loses a tool, and the same width always shows the same tools", async () => {
  const { tools, more, mode } = await mountBar(200);
  const seen = new Map<number, readonly (string | null)[]>();
  let last: readonly (string | null)[] = [];
  for (const bar of WIDTHS) {
    await relayout({ bar });
    const now = tools();
    seen.set(bar, now);
    expect(last.filter((tool) => !now.includes(tool))).toEqual([]);
    expect(mode()).not.toBe(null);
    last = now;
  }
  // With all the room there is, the bar holds these and no more; the rest
  // keeps its place in the "…" popup.
  expect(last).toEqual([
    "history",
    "style",
    "font",
    "fontSize",
    "emphasis",
    "color",
    "highlight",
    "lists",
    "alignment",
    "comment",
    "link",
  ]);
  expect(more()).not.toBe(null);
  // On the way back, with other tools in the bar, the answer is the same.
  for (const bar of WIDTHS.toReversed()) {
    await relayout({ bar });
    expect({ bar, tools: tools() }).toEqual({
      bar,
      tools: seen.get(bar) ?? panic("Expected the width to be seen"),
    });
  }
  expect(more()).not.toBe(null);
});

test("larger text moves tools out at once, and one pass settles it", async () => {
  const { tools, mode } = await mountBar(900);
  const normal = tools();
  await relayout({ text: 1.5 });
  const larger = tools();
  expect(larger.length).toBeLessThan(normal.length);
  expect(mode()).not.toBe(null);
  await relayout({});
  expect(tools()).toEqual(larger);
  await relayout({ text: 1 });
  expect(tools()).toEqual(normal);
});

test("a tool that leaves the bar hands the focus to the button that holds it", async () => {
  const { bar, more } = await mountBar(1600);
  const link =
    bar.querySelector<HTMLElement>('[data-testid="toolbar-insert-link"]') ??
    panic("Expected the link button");
  await act(async () => link.focus());
  await relayout({ bar: 420 });
  expect(link.isConnected).toBe(false);
  expect(document.activeElement).toBe(more());
});

test("the tracking mode that joins or leaves keeps every other tool's element and the focus", async () => {
  const { bar, setTracked } = await mountBar(1600, false);
  const elements = () => [...bar.querySelectorAll(`[${TOOL}] button`)];
  const before = elements();
  const last = itemAt(
    [...bar.querySelectorAll<HTMLElement>(`[${TOOL}] button`)],
    -1,
  );
  await act(async () => last.focus());
  for (const hasMode of [true, false]) {
    await setTracked(hasMode);
    expect(
      elements().map((element, index) => element === before[index]),
    ).toEqual(before.map(() => true));
    expect(document.activeElement).toBe(last);
  }
});
