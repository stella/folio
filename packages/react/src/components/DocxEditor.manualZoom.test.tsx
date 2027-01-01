import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createContext, createRef, useContext } from "react";
import type { ReactNode } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import type { FolioUIComponents } from "../ui/folio-ui";
import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";
import { stubCanvas } from "./stubCanvas.test-support";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

/** A host's own list: each level is one plain button. */
const Choose = createContext<((value: string | null) => void) | undefined>(
  undefined,
);
const HostItem = ({
  children,
  value,
}: {
  children?: ReactNode;
  value: string;
}) => {
  const choose = useContext(Choose);
  return (
    <button data-level={value} onClick={() => choose?.(value)} type="button">
      {children}
    </button>
  );
};
/** A host's popup that always stands open: the zoom list is among its tools. */
const HostPart = ({ children }: { children?: ReactNode }) => <>{children}</>;
const HOST_COMPONENTS = {
  Select: {
    Root: ({ children, onValueChange }) => (
      <Choose value={onValueChange}>{children}</Choose>
    ),
    Trigger: HostPart,
    Value: HostPart,
    Popup: HostPart,
    Item: HostItem,
  },
  Popover: {
    Root: HostPart,
    Trigger: () => null,
    Popup: HostPart,
    Close: () => null,
  },
} satisfies Partial<FolioUIComponents>;

const SCROLLER = "[data-folio-scroll]";

/** The editor at "fit-width" in a container whose width the test sets. */
const mountFitted = async () => {
  const callbacks = new Set<() => void>();
  const PreviousResizeObserver = globalThis.ResizeObserver;
  globalThis.ResizeObserver = class {
    readonly #notify: () => void;
    constructor(callback: ResizeObserverCallback) {
      this.#notify = () => callback([], this);
    }
    observe() {
      callbacks.add(this.#notify);
    }
    unobserve() {}
    disconnect() {
      callbacks.delete(this.#notify);
    }
  };
  let width = 416;
  const sizes = (["offsetWidth", "clientWidth"] as const).map((name) => ({
    name,
    previous: Object.getOwnPropertyDescriptor(HTMLElement.prototype, name),
  }));
  const scrollerWidth = {
    configurable: true,
    get(this: HTMLElement) {
      return this.matches(SCROLLER) ? width : 0;
    },
  };
  for (const { name } of sizes) {
    Object.defineProperty(HTMLElement.prototype, name, scrollerWidth);
  }
  const restoreCanvas = stubCanvas();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const model = createEmptyDocument({ initialText: "Hello" });
  const render = async (initialZoom: number | "fit-width") =>
    act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            ref={editor}
            accessibleName="Document editor"
            components={HOST_COMPONENTS}
            document={model}
            initialZoom={initialZoom}
          />
        </IntlProvider>,
      ),
    );
  const zoom = () => editor.current?.getZoom() ?? panic("No editor.");
  const resize = async (next: number) => {
    width = next;
    await act(async () => {
      for (const notify of callbacks) notify();
      await new Promise(requestAnimationFrame);
    });
  };
  await render("fit-width");
  await actUntil(
    () => zoom() < 1 && container.querySelector('[data-level="1.5"]') !== null,
  );
  return {
    container,
    editor,
    render,
    resize,
    zoom,
    unmount: async () => {
      await act(async () => root.unmount());
      container.remove();
      restoreCanvas();
      globalThis.ResizeObserver = PreviousResizeObserver;
      for (const { name, previous } of sizes) {
        if (previous) {
          Object.defineProperty(HTMLElement.prototype, name, previous);
        } else {
          Reflect.deleteProperty(HTMLElement.prototype, name);
        }
      }
    },
  };
};
type FittedEditor = Awaited<ReturnType<typeof mountFitted>>;

const wheel = ({ container }: FittedEditor, deltaY: number) => {
  const scroller =
    container.querySelector(SCROLLER) ?? panic("No scroll container.");
  // A trackpad pinch arrives as the same event with small deltas.
  const event = new WheelEvent("wheel", {
    bubbles: true,
    cancelable: true,
    deltaY,
  });
  // The test DOM's wheel event leaves the modifier keys out.
  Object.defineProperty(event, "ctrlKey", { value: true });
  scroller.dispatchEvent(event);
};

const WAYS: Record<string, (view: FittedEditor) => void> = {
  "the zoom list": ({ container }) => {
    const level = container.querySelector<HTMLElement>('[data-level="1.5"]');
    (level ?? panic("No level in the list.")).click();
  },
  "the wheel": (view) => wheel(view, -100),
  "a pinch": (view) => {
    for (let step = 0; step < 5; step += 1) wheel(view, -4);
  },
  "setZoom from the host": ({ editor }) => editor.current?.setZoom(1.5),
};

test.each(Object.keys(WAYS))(
  "%s ends the fit until the host asks for it anew",
  async (name) => {
    const view = await mountFitted();
    try {
      const fitted = view.zoom();
      await view.resize(516);
      expect(view.zoom()).toBeGreaterThan(fitted);

      const before = view.zoom();
      const zoomByHand = WAYS[name] ?? panic(`No way ${name}.`);
      await act(async () => zoomByHand(view));
      const byHand = view.zoom();
      expect(byHand).toBeGreaterThan(before);

      await view.resize(416);
      await view.render("fit-width");
      expect(view.zoom()).toBe(byHand);

      await view.render(1.5);
      await view.render("fit-width");
      expect(view.zoom()).toBe(fitted);
      await view.resize(516);
      expect(view.zoom()).toBe(before);
    } finally {
      await view.unmount();
    }
  },
);
