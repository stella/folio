import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act } from "react";
import { createPortal } from "react-dom";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, beforeAll, expect, mock, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";

import { itemAt } from "../../../../test/itemAt";
import { type FolioUIComponents, FolioUIProvider } from "../ui/folio-ui";
import { loadDefaultPrimitives } from "../ui/lazy-defaults";
import { EditorBar, type ExtraToolbarTools } from "./EditorBar";
import type { FormattingBarProps } from "./FormattingBar";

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
const CHANGE_TOOLS = {
  changes: {
    label: "Changes",
    icon: null,
    content: {
      type: "actions",
      actions: ["Previous", "Next", "Accept", "Reject"].map((label) => ({
        label,
        icon: null,
        onSelect: noop,
        after: "stay" as const,
      })),
    },
  },
} satisfies ExtraToolbarTools;

/** A host's popover: always open, and drawn outside the editor's root. */
const HOST_COMPONENTS = {
  Popover: {
    Root: ({ children }) => children,
    Trigger: ({ render, children }) => render ?? <button>{children}</button>,
    Popup: ({ className, children }) =>
      createPortal(
        <div className={className} data-host-popup="">
          {children}
        </div>,
        document.body,
      ),
    Close: ({ render, children }) => render ?? <button>{children}</button>,
  },
} satisfies Partial<FolioUIComponents>;

/** The layout a browser would give: a bar's width, and one width per tool. */
const layout = { bar: 0, tool: 80, text: 1 };
const rowStyles = document.createElement("style");
rowStyles.textContent = ".flex { display: flex }";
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
  document.head.append(rowStyles);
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
      // Without the row's styles the tools are stacked, each as wide as the bar.
      if (this.hasAttribute(TOOL))
        return rowStyles.isConnected ? layout.tool * layout.text : layout.bar;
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
  document.head.append(rowStyles);
});

type MountBarOptions = Pick<
  FormattingBarProps,
  "children" | "onRefocusEditor" | "onToggleRuler" | "trackingMode"
> & { components?: Partial<FolioUIComponents> };

const mountBar = async (
  width: number,
  isTracked = true,
  options: MountBarOptions = {},
) => {
  layout.bar = width;
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  mounted.push(async () => {
    await act(async () => root.unmount());
    container.remove();
  });
  const render = (
    hasMode: boolean,
    hasTrackedChanges = false,
    canUndo = true,
  ) =>
    root.render(
      <IntlProvider
        locale="en"
        messages={getFolioMessages("en")}
        timeZone="UTC"
      >
        <FolioUIProvider components={options.components}>
          <EditorBar
            canRedo={!canUndo}
            canUndo={canUndo}
            enableShortcuts={false}
            extraTools={CHANGE_TOOLS}
            hasTrackedChanges={hasTrackedChanges}
            onAddComment={noop}
            onInsertLink={noop}
            onRefocusEditor={options.onRefocusEditor}
            onToggleRuler={options.onToggleRuler ?? noop}
            trackingMode={
              hasMode ? (options.trackingMode ?? TRACKING_MODE) : undefined
            }
          >
            {options.children}
          </EditorBar>
        </FolioUIProvider>
      </IntlProvider>,
    );
  await act(async () => render(isTracked));
  const bar =
    container.querySelector<HTMLElement>('[role="toolbar"]') ??
    panic("Expected the toolbar to mount");
  return {
    bar,
    setTracked: (hasMode: boolean) => act(async () => render(hasMode)),
    setHasChanges: (hasTrackedChanges: boolean) =>
      act(async () => render(isTracked, hasTrackedChanges)),
    undoLast: () => act(async () => render(isTracked, false, false)),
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
  const seen = new Map<number, (string | null)[]>();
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

test("a page without the row's styles shows the tools, and they fit once it has them", async () => {
  const { tools } = await mountBar(420);
  const fitting = tools();
  rowStyles.remove();
  const unstyled = await mountBar(420);
  const standing = unstyled.tools();
  expect(standing.length).toBeGreaterThan(fitting.length);
  document.head.append(rowStyles);
  await relayout({});
  expect(unstyled.tools()).toEqual(fitting);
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

const inPopup = (selector: string): HTMLElement =>
  document.querySelector<HTMLElement>(
    `[role="dialog"] ${selector}, [data-folio-toolbar="true"]:not([role]) ${selector}`,
  ) ?? panic(`Expected ${selector} in the popup`);

test("a tool that moves from the popup into the bar takes the focus along", async () => {
  const { bar, more } = await mountBar(420);
  await act(async () => more()?.click());
  const link = inPopup('[data-testid="toolbar-insert-link"]');
  await act(async () => link.focus());
  await relayout({ bar: 1600 });
  expect(link.isConnected).toBe(false);
  expect(document.activeElement).toBe(
    bar.querySelector('[data-testid="toolbar-insert-link"]'),
  );
});

test("a tool in the popup keeps the focus while the bar measures its tools again", async () => {
  const { bar, tools, more, setHasChanges } = await mountBar(420);
  await act(async () => more()?.click());
  const next = () => inPopup('button[aria-label="Next"]');
  const pressed = next();
  await act(async () => pressed.focus());
  // The first tracked change gives the tool a place in the bar's order, so its
  // width is read there; this bar has no room for it.
  await setHasChanges(true);
  expect(tools()).not.toContain("changes");
  expect(pressed.isConnected).toBe(false);
  expect(document.activeElement).toBe(next());

  const link = () => inPopup('[data-testid="toolbar-insert-link"]');
  const measured = link();
  await act(async () => measured.focus());
  await relayout({ text: 1.1 });
  expect(bar.querySelector('[data-testid="toolbar-insert-link"]')).toBe(null);
  expect(measured.isConnected).toBe(false);
  expect(document.activeElement).toBe(link());
});

test("a tool pressed in the popup keeps the focus its command took to the text", async () => {
  const text = document.createElement("textarea");
  document.body.append(text);
  mounted.push(async () => text.remove());
  const onToggleRuler = mock(() => text.focus());
  const { more } = await mountBar(420, true, { onToggleRuler });
  await act(async () => more()?.click());
  const ruler = inPopup('[data-testid="toolbar-toggle-ruler"]');
  await act(async () => {
    ruler.focus();
    ruler.click();
  });
  expect(onToggleRuler).toHaveBeenCalledTimes(1);
  expect(document.activeElement).toBe(ruler);
});

test("a press that uses its own tool up hands the focus to the next one", async () => {
  const { bar, undoLast } = await mountBar(1600);
  const undo =
    bar.querySelector<HTMLButtonElement>('button[aria-label^="Undo"]') ??
    panic("Expected the undo button");
  await act(async () => undo.focus());
  await undoLast();
  expect(undo.disabled).toBe(true);
  expect(document.activeElement).toBe(
    bar.querySelector('button[aria-label^="Redo"]'),
  );
});

const HOST_LABELS = ["First", "Second"] as const;
const HOST_BUTTONS = HOST_LABELS.map((label) => (
  <button key={label} type="button">
    {label}
  </button>
));

test("the second of two host buttons keeps the focus as it moves", async () => {
  const { bar, more } = await mountBar(420, true, {
    children: HOST_BUTTONS,
  });
  const second = (scope: ParentNode) =>
    [...scope.querySelectorAll("button")].find(
      ({ textContent }) => textContent === HOST_LABELS[1],
    ) ?? panic("Expected the second host button");
  await act(async () => more()?.click());
  const inMenu = second(document);
  expect(bar.contains(inMenu)).toBe(false);
  await act(async () => inMenu.focus());
  await relayout({ bar: 1600 });
  expect(inMenu.isConnected).toBe(false);
  expect(document.activeElement).toBe(second(bar));
});

const HOST_ACTION = "Host action";
const HOST_FIELDS = (
  <>
    <input aria-label="Search" type="search" />
    <textarea aria-label="Note" />
    <button type="button">{HOST_ACTION}</button>
  </>
);

/** Press `control` with the mouse; whether the bar kept the browser from
 *  moving the focus there. */
const press = async (control: Element | null) => {
  const down = new MouseEvent("mousedown", { bubbles: true, cancelable: true });
  await act(async () => {
    control?.dispatchEvent(down);
    control?.dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));
    await new Promise((resolve) => requestAnimationFrame(resolve));
  });
  return down.defaultPrevented;
};

test("a list opened in the bar keeps the focus, which would close it", async () => {
  const onRefocusEditor = mock(() => {});
  const { bar } = await mountBar(1600, true, { onRefocusEditor });
  const openers = [...bar.querySelectorAll('[role="combobox"]')];
  expect(openers.length).toBeGreaterThan(1);
  for (const opener of openers) await press(opener);
  expect(onRefocusEditor).not.toHaveBeenCalled();
  await press(bar.querySelector('button[aria-label^="Undo"]'));
  expect(onRefocusEditor).toHaveBeenCalledTimes(1);
});

test("a host's fields in the bar keep the press and the focus", async () => {
  const onRefocusEditor = mock(() => {});
  const { bar } = await mountBar(1600, true, {
    children: HOST_FIELDS,
    onRefocusEditor,
  });
  for (const field of ["input", "textarea"]) {
    expect(await press(bar.querySelector(field)), field).toBe(false);
    expect(onRefocusEditor, field).not.toHaveBeenCalled();
  }
  const button = [...bar.querySelectorAll("button")].find(
    ({ textContent }) => textContent === HOST_ACTION,
  );
  expect(await press(button ?? null)).toBe(true);
  expect(onRefocusEditor).toHaveBeenCalledTimes(1);
});

const FIXED_MODE = { isSuggesting: true, onSuggestingChange: null };

test("a mode the host holds fast is named, with nothing to press", async () => {
  const { mode } = await mountBar(1600, true, { trackingMode: FIXED_MODE });
  const shown = mode() ?? panic("Expected the mode's name");
  expect(shown.textContent).toContain("Suggesting");
  expect(shown.matches("button, [role=combobox], [tabindex]")).toBe(false);
  expect(shown.querySelector("button, [role=combobox]")).toBeNull();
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

test("the tools that settle changes stand last while there are changes, and move nothing", async () => {
  const { bar, tools, more, setHasChanges } = await mountBar(1600);
  const elements = () =>
    tools().map((id) => bar.querySelector(`[${TOOL}="${id}"]`));
  const without = tools();
  const before = elements();
  expect(without).not.toContain("changes");
  const last = itemAt(
    [...bar.querySelectorAll<HTMLElement>(`[${TOOL}] button`)],
    -1,
  );
  await act(async () => last.focus());
  await setHasChanges(true);
  expect(tools()).toEqual([...without, "changes"]);
  expect(before.map((element, index) => element === elements()[index])).toEqual(
    before.map(() => true),
  );
  expect(document.activeElement).toBe(last);
  // Short of room they leave before any other tool does.
  const narrower = WIDTHS.toReversed().filter((width) => width < 1600);
  for (const width of narrower) {
    await relayout({ bar: width });
    if (!tools().includes("changes")) break;
  }
  expect(tools()).toEqual(without);
  expect(more()).not.toBe(null);
  await relayout({ bar: 1600 });
  await setHasChanges(false);
  expect(tools()).toEqual(without);
  expect(document.activeElement).toBe(last);
});

test("a host's popups give the editor's colours a value", async () => {
  await mountBar(420, true, { components: HOST_COMPONENTS });
  const popups = [...document.querySelectorAll("[data-host-popup]")];
  // The "…" menu and, opened from it, the alignment choices.
  expect(popups).toHaveLength(2);
  for (const popup of popups) {
    const coloured = [popup, ...popup.querySelectorAll("*")].filter((element) =>
      element.getAttribute("class")?.includes("var(--doc-"),
    );
    expect(coloured.length).toBeGreaterThan(0);
    expect(
      coloured.filter((element) => element.closest(".folio-root") === null)
        .length,
    ).toBe(0);
  }
});
