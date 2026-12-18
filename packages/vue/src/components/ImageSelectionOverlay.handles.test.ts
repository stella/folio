/**
 * The selection overlay offers a move, resize or rotate handle only on an
 * image the core commits take: a drawing whose raw XML says more than the
 * model (a preserved drawing, a group shown through its preview) shows its
 * selection and nothing to drag.
 */
import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { EditorState, NodeSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import type { Component, Ref, ShallowRef } from "vue";

import { LAYOUT_IMAGE_CLASSES } from "@stll/folio-core/layout-painter/imageLayout";
import type { DisplayMode } from "@stll/folio-core/managers/EditorModeManager";
import { LayoutSelectionGate } from "@stll/folio-core/paged-layout/LayoutSelectionGate";
import { schema } from "@stll/folio-core/prosemirror/schema";
import type { ImageAttrs } from "@stll/folio-core/prosemirror/schema/nodes";
import type { DrawingRawXmlMode } from "@stll/folio-core/types/document";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import {
  type ImageSelectionInfo,
  imageSelectionInfo,
} from "./imageSelectionTypes";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

// The overlay measures against its `offsetParent` before it shows; happy-dom
// lays nothing out and has none, so give each element its parent.
const elementPrototype = HTMLElement.prototype;
if (!("offsetParent" in elementPrototype)) {
  Object.defineProperty(elementPrototype, "offsetParent", {
    configurable: true,
    get(this: HTMLElement) {
      return this.parentElement;
    },
  });
  afterAll(() => Reflect.deleteProperty(elementPrototype, "offsetParent"));
}

registerVueSfcLoader();

const { createApp, h, nextTick, ref, shallowRef } = await import("vue");
const { default: ImageSelectionOverlay } =
  await import("./ImageSelectionOverlay.vue");
const { useSelectionSync } = await import("../composables/useSelectionSync");

const IMAGE_POS = 1;
const HANDLES =
  ".image-overlay__body, .image-overlay__handle, .image-overlay__rotate-line, .image-overlay__rotate-handle";

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

const viewOf = (attrs: ImageAttrs): EditorView => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.node("image", attrs)]),
  ]);
  const host = document.createElement("div");
  document.body.append(host);
  const view = new EditorView(host, { state: EditorState.create({ doc }) });
  cleanups.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
};

const mount = async (component: Component) => {
  const container = document.createElement("div");
  document.body.append(container);
  const app = createApp(component);
  app.mount(container);
  cleanups.push(() => {
    app.unmount();
    container.remove();
  });
  await nextTick();
  return container;
};

const nextFrame = () =>
  new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));

const rootOf = (container: ParentNode): HTMLElement =>
  container.querySelector<HTMLElement>(".image-overlay") ??
  panic("Expected the overlay");

/** Wait for the overlay to measure its image and show. */
const shown = async (container: ParentNode) => {
  await nextFrame();
  await nextTick();
  expect(rootOf(container).style.visibility).not.toBe("hidden");
};

/** The overlay for the image selected in `view`. */
const overlayFor = async (view: EditorView): Promise<HTMLElement> => {
  const element = document.createElement("img");
  document.body.append(element);
  cleanups.push(() => element.remove());
  const imageInfo = imageSelectionInfo(view, { element, pmPos: IMAGE_POS });
  const container = await mount({
    render: () => h(ImageSelectionOverlay, { imageInfo, zoom: 1, view }),
  });
  await shown(container);
  return rootOf(container);
};

const handleCount = (root: ParentNode) => root.querySelectorAll(HANDLES).length;

const picture: ImageAttrs = {
  src: "data:image/png;base64,AA==",
  width: 40,
  height: 40,
};

// Vue reaches the model through folio-core, which exports the mode type but
// not its values; the mapped type keeps this list to exactly every mode.
const CLASSIFIED_MODE_BY_NAME = {
  preserveOnly: "preserveOnly",
  previewOnly: "previewOnly",
} as const satisfies { [Mode in DrawingRawXmlMode]: Mode };

const CLASSIFIED_MODES: readonly DrawingRawXmlMode[] = Object.values(
  CLASSIFIED_MODE_BY_NAME,
);

const classified = (mode: DrawingRawXmlMode): ImageAttrs => ({
  ...picture,
  _docxRawXml: "<w:drawing><wp:inline/></w:drawing>",
  _docxRawXmlMode: mode,
  _docxRawImageFingerprint: "{}",
});

test("an ordinary image offers its handles", async () => {
  const root = await overlayFor(viewOf(picture));
  expect(handleCount(root)).toBeGreaterThan(0);
  expect(root.style.pointerEvents).toBe("auto");
});

for (const mode of CLASSIFIED_MODES)
  test(`a ${mode} drawing shows its selection and no handle`, async () => {
    const root = await overlayFor(viewOf(classified(mode)));
    expect(root.querySelector(".image-overlay__border")).not.toBeNull();
    expect(handleCount(root)).toBe(0);
    // With nothing to drag, a click passes through to the image, so a
    // right-click there opens the image menu rather than the text menu.
    expect(root.style.pointerEvents).toBe("none");
  });

for (const mode of CLASSIFIED_MODES)
  test(`the handles go when an edit makes the selected image ${mode}`, async () => {
    const view = viewOf(picture);
    view.dispatch(
      view.state.tr.setSelection(
        NodeSelection.create(view.state.doc, IMAGE_POS),
      ),
    );
    const pages = document.createElement("div");
    const content = document.createElement("div");
    content.className = "layout-page-content";
    const painted = document.createElement("img");
    painted.className = LAYOUT_IMAGE_CLASSES.runImage;
    painted.dataset["pmStart"] = String(IMAGE_POS);
    content.append(painted);
    pages.append(content);
    document.body.append(pages);
    cleanups.push(() => pages.remove());

    const selectedImage: ShallowRef<ImageSelectionInfo | null> =
      shallowRef(null);
    const markupView: Ref<DisplayMode> = ref("all-markup");
    let update: (() => void) | undefined;
    const container = await mount({
      setup() {
        update = useSelectionSync({
          editorView: shallowRef(view),
          hiddenContainer: ref(null),
          pagesRef: ref(pages),
          zoom: ref(1),
          markupView,
          selectedImage,
          syncCoordinator: new LayoutSelectionGate(),
        }).updateSelectionOverlay;
        return () =>
          selectedImage.value
            ? h(ImageSelectionOverlay, {
                imageInfo: selectedImage.value,
                zoom: 1,
                view,
              })
            : null;
      },
    });
    const sync = async () => {
      (update ?? panic("Expected the selection sync"))();
      await nextFrame();
      await nextTick();
    };

    await sync();
    await shown(container);
    expect(handleCount(container)).toBeGreaterThan(0);
    expect(rootOf(container).style.pointerEvents).toBe("auto");

    const { tr } = view.state;
    for (const [name, value] of Object.entries(classified(mode)))
      tr.setNodeAttribute(IMAGE_POS, name, value);
    view.dispatch(tr);
    expect(view.state.selection).toBeInstanceOf(NodeSelection);
    expect(view.state.selection.from).toBe(IMAGE_POS);

    await sync();
    await shown(container);
    expect(container.querySelector(".image-overlay__border")).not.toBeNull();
    expect(handleCount(container)).toBe(0);
    expect(rootOf(container).style.pointerEvents).toBe("none");
  });
