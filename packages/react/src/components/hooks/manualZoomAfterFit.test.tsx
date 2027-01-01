import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, useLayoutEffect, useRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";

import { createFolioEditorEmitter } from "@stll/folio-core/controller/folioEditorEvents";
import type { Layout } from "@stll/folio-core/layout-engine/types";

import { useZoomAndPageInfo } from "./useZoomAndPageInfo";
import type { UseZoomAndPageInfoReturn } from "./useZoomAndPageInfo";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
const PreviousResizeObserver = globalThis.ResizeObserver;
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  globalThis.ResizeObserver = PreviousResizeObserver;
  GlobalRegistrator.unregister();
});

const PAGE_WIDTH = 800;
/** The fit keeps 16px beside the page. */
const fitted = (width: number) =>
  Math.round(((width - 16) / PAGE_WIDTH) * 100) / 100;

type InitialZoom = number | "fit-width";

type MountOptions = { isLaidOut: boolean };
const mountZoom = async (
  initialZoom: InitialZoom,
  { isLaidOut }: MountOptions = { isLaidOut: true },
) => {
  const callbacks = new Set<() => void>();
  let currentLayout: Layout | null = null;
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
  const createContainer = () => {
    const element = document.createElement("div");
    const size = { configurable: true, get: () => width };
    Object.defineProperties(element, { offsetWidth: size, clientWidth: size });
    return { current: element };
  };
  const pageSize = { w: PAGE_WIDTH, h: 1000 };
  const layout = {
    pageSize,
    pages: [
      {
        number: 1,
        logicalNumber: 1,
        size: pageSize,
        margins: { top: 0, right: 0, bottom: 0, left: 0 },
        fragments: [],
      },
    ],
  } satisfies Layout;
  if (isLaidOut) currentLayout = layout;
  const emitter = createFolioEditorEmitter();
  const controller = { getLayout: () => currentLayout, on: emitter.on };
  const latest: { current?: UseZoomAndPageInfoReturn } = {};
  const onRender = (result: UseZoomAndPageInfoReturn) => {
    latest.current = result;
  };
  const Probe = ({
    zoom,
    container,
  }: {
    zoom: InitialZoom;
    container: { current: HTMLDivElement };
  }) => {
    const pagedEditorRef = useRef(null);
    const result = useZoomAndPageInfo({
      scrollContainerRef: container,
      scrollContainer: container.current,
      pagedEditorRef,
      editorController: controller,
      initialZoom: zoom,
    });
    useLayoutEffect(() => onRender(result));
    return null;
  };
  const root = createRoot(document.createElement("div"));
  let zoom = initialZoom;
  let container = createContainer();
  const render = async () =>
    act(async () => root.render(<Probe container={container} zoom={zoom} />));
  await render();
  const read = () => latest.current ?? panic("The zoom hook did not render");
  return {
    read,
    byHand: async (next: number) =>
      act(async () => read().setZoomWithViewportAnchor(next)),
    fromHost: async (next: InitialZoom) => {
      zoom = next;
      await render();
    },
    layOut: async () =>
      act(async () => {
        currentLayout = layout;
        emitter.emit("layoutComplete", layout);
      }),
    replaceContainer: async () => {
      container = createContainer();
      await render();
    },
    resize: async (next: number) => {
      width = next;
      await act(async () => {
        for (const notify of callbacks) notify();
        await new Promise(requestAnimationFrame);
      });
    },
    unmount: async () => act(async () => root.unmount()),
  };
};

test("a zoom by hand ends the fit until the host asks for it anew", async () => {
  const view = await mountZoom("fit-width");
  try {
    expect(view.read().zoom).toBe(fitted(416));
    await view.resize(516);
    expect(view.read().zoom).toBe(fitted(516));

    await view.byHand(1.5);
    await view.resize(416);
    expect(view.read().zoom).toBe(1.5);
    await view.fromHost("fit-width");
    await view.replaceContainer();
    await view.resize(466);
    expect(view.read().zoom).toBe(1.5);

    await view.fromHost(1.5);
    await view.fromHost("fit-width");
    expect(view.read().zoom).toBe(fitted(466));
    await view.resize(566);
    expect(view.read().zoom).toBe(fitted(566));
  } finally {
    await view.unmount();
  }
});

test("a zoom by hand equal to the fit ends it too", async () => {
  const view = await mountZoom("fit-width");
  try {
    await view.byHand(view.read().zoom);
    await view.resize(616);
    expect(view.read().zoom).toBe(fitted(416));
  } finally {
    await view.unmount();
  }
});

test("a zoom by hand before the first layout ends the wait for the fit", async () => {
  const view = await mountZoom("fit-width", { isLaidOut: false });
  try {
    expect(view.read().isInitialFitPending).toBe(true);
    // 100% is also the value the editor holds while it waits.
    await view.byHand(1);
    expect(view.read().isInitialFitPending).toBe(false);
    await view.layOut();
    expect(view.read().zoom).toBe(1);
  } finally {
    await view.unmount();
  }
});
