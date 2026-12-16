import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act } from "react";
import type { ReactNode } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, beforeAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";

import { loadDefaultPrimitives } from "../ui/lazy-defaults";
import { FormattingBar } from "./FormattingBar";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
// The bar mounts here without the editor, which loads its default selects
// and popovers alongside the toolbar.
beforeAll(() => loadDefaultPrimitives());
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const observers: ObservedResize[] = [];
class ObservedResize implements ResizeObserver {
  readonly targets = new Set<Element>();
  private readonly callback: ResizeObserverCallback;
  constructor(callback: ResizeObserverCallback) {
    this.callback = callback;
    observers.push(this);
  }
  observe(target: Element) {
    this.targets.add(target);
  }
  unobserve(target: Element) {
    this.targets.delete(target);
  }
  disconnect() {
    this.targets.clear();
  }
  notify(target: Element) {
    if (this.targets.has(target)) this.callback([], this);
  }
}

type ToolbarGeometry = {
  clientWidth: (element: HTMLElement) => number;
  offsetWidth: (element: HTMLElement) => number;
};

type MountedToolbar = {
  container: HTMLElement;
  scroll: Element;
  notify: (target: Element) => Promise<void>;
};

// happy-dom has no layout: the bar's widths come from `geometry`.
const withToolbar = async (
  geometry: ToolbarGeometry,
  toolbar: ReactNode,
  run: (mounted: MountedToolbar) => Promise<void>,
) => {
  const previousObserver = globalThis.ResizeObserver;
  const previousClientWidth = Object.getOwnPropertyDescriptor(
    HTMLElement.prototype,
    "clientWidth",
  );
  const previousOffsetWidth = Object.getOwnPropertyDescriptor(
    HTMLElement.prototype,
    "offsetWidth",
  );
  globalThis.ResizeObserver = ObservedResize;
  Object.defineProperty(HTMLElement.prototype, "clientWidth", {
    configurable: true,
    get(this: HTMLElement) {
      return geometry.clientWidth(this);
    },
  });
  Object.defineProperty(HTMLElement.prototype, "offsetWidth", {
    configurable: true,
    get(this: HTMLElement) {
      return geometry.offsetWidth(this);
    },
  });
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  try {
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          {toolbar}
        </IntlProvider>,
      ),
    );
    const scroll = container.querySelector(".overflow-x-auto");
    if (!scroll) throw new Error("Toolbar scroll region did not mount");
    await run({
      container,
      scroll,
      notify: async (target) => {
        await act(async () => {
          for (const observer of observers) observer.notify(target);
        });
      },
    });
  } finally {
    await act(async () => root.unmount());
    container.remove();
    observers.length = 0;
    globalThis.ResizeObserver = previousObserver;
    if (previousClientWidth)
      Object.defineProperty(
        HTMLElement.prototype,
        "clientWidth",
        previousClientWidth,
      );
    else Reflect.deleteProperty(HTMLElement.prototype, "clientWidth");
    if (previousOffsetWidth)
      Object.defineProperty(
        HTMLElement.prototype,
        "offsetWidth",
        previousOffsetWidth,
      );
    else Reflect.deleteProperty(HTMLElement.prototype, "offsetWidth");
  }
};

const isScrollRegion = (element: Element | null | undefined) =>
  element?.classList.contains("overflow-x-auto") === true;

const minimalToolbarProps = {
  enableShortcuts: false,
  showStylePicker: false,
  showFontPicker: false,
  showFontSizePicker: false,
  showTextColorPicker: false,
  showAlignmentButtons: false,
  showListButtons: false,
  inlineExtra: <span data-secondary-probe="true" />,
};

const priorityToolbarProps = {
  priorityExtra: <span data-priority-probe="true" />,
};

// Resize events must come from observed elements: the former fixture never
// detached/remounted the secondary group before changing its natural width.
test("secondary controls remain observed after collapsing and remounting", async () => {
  let available = 800;
  let secondaryWidth = 300;
  const geometry: ToolbarGeometry = {
    clientWidth: (element) => (isScrollRegion(element) ? available : 0),
    offsetWidth: (element) => {
      if (!isScrollRegion(element.parentElement)) return 0;
      return element.querySelector("[data-secondary-probe]")
        ? secondaryWidth
        : 200;
    },
  };
  await withToolbar(
    geometry,
    <FormattingBar {...minimalToolbarProps} />,
    async ({ scroll, notify }) => {
      const secondary = () =>
        scroll.querySelector("[data-secondary-probe]")?.parentElement
          ?.parentElement;
      const initial = secondary();
      expect(initial).toBeDefined();
      available = 350;
      await notify(scroll);
      expect(secondary()).toBeUndefined();
      expect(
        observers.some((observer) => initial && observer.targets.has(initial)),
      ).toBe(false);
      available = 800;
      await notify(scroll);
      const remounted = secondary();
      if (!remounted) throw new Error("Secondary group did not remount");
      expect(remounted).not.toBe(initial);
      expect(
        observers.some((observer) => observer.targets.has(remounted)),
      ).toBe(true);
      secondaryWidth = 700;
      await notify(remounted);
      expect(secondary()).toBeUndefined();
    },
  );
});

// A wide `priorityExtra` must not push B/I/U out of a bar whose secondary
// group is already collapsed: it follows that group into the popover.
test("priorityExtra collapses after the secondary group and returns without flapping", async () => {
  const coreWidth = 200;
  const secondaryWidth = 300;
  let priorityWidth = 290;
  // Rounding makes the whole row measure wider than its parts.
  let roundingPx = 0;
  let available = 1000;
  const geometry: ToolbarGeometry = {
    clientWidth: (element) => (isScrollRegion(element) ? available : 0),
    offsetWidth: (element) => {
      if (element.firstElementChild?.hasAttribute("data-priority-probe"))
        return priorityWidth;
      if (!isScrollRegion(element.parentElement)) return 0;
      if (element.querySelector("[data-secondary-probe]"))
        return secondaryWidth;
      return element.querySelector("[data-priority-probe]")
        ? coreWidth + priorityWidth + roundingPx
        : coreWidth;
    },
  };
  await withToolbar(
    geometry,
    <FormattingBar {...minimalToolbarProps} {...priorityToolbarProps} />,
    async ({ container, scroll, notify }) => {
      const inBar = (probe: string) =>
        scroll.querySelector(`[data-${probe}-probe]`) !== null;
      expect(inBar("priority")).toBe(true);
      expect(inBar("secondary")).toBe(true);

      available = 600;
      await notify(scroll);
      expect(inBar("secondary")).toBe(false);
      expect(inBar("priority")).toBe(true);

      available = 400;
      await notify(scroll);
      expect(inBar("priority")).toBe(false);
      const trigger = container.querySelector<HTMLButtonElement>(
        "button[aria-label='More formatting']",
      );
      if (!trigger) throw new Error("More trigger did not mount");
      await act(async () => trigger.click());
      expect(document.querySelector("[data-priority-probe]")).not.toBeNull();
      await act(async () => trigger.click());

      // The cached width keeps it collapsed on the next measurement.
      await notify(scroll);
      expect(inBar("priority")).toBe(false);

      // A label that grew while collapsed is measured on its way back and
      // collapses again within the same update.
      priorityWidth = 350;
      available = 500;
      await notify(scroll);
      expect(inBar("priority")).toBe(false);

      available = 560;
      await notify(scroll);
      expect(inBar("priority")).toBe(true);
      expect(inBar("secondary")).toBe(false);

      available = 1000;
      await notify(scroll);
      expect(inBar("priority")).toBe(true);
      expect(inBar("secondary")).toBe(true);

      // One pixel short of the rounded row, exactly the width of its parts:
      // it collapses, and the parts do not bring it straight back.
      roundingPx = 1;
      available = 600;
      await notify(scroll);
      available = 549;
      await notify(scroll);
      expect(inBar("priority")).toBe(false);
    },
  );
});
