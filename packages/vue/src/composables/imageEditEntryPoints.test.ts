/**
 * Every way the Vue adapter edits a selected image goes through the core
 * owner: a drawing whose raw XML says more than the model (a preserved
 * drawing, a group shown through its preview) refuses the edit, and an
 * ordinary image takes it, with the raw XML it was read with let go.
 */
import { panic } from "better-result";
import { afterAll, afterEach, expect, spyOn, test } from "bun:test";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { expectImageAttrs } from "@stll/folio-core/prosemirror/attrs";
import { readAuthoredTransform } from "@stll/folio-core/prosemirror/authoredTransformAttrs";
import { documentEditOf } from "@stll/folio-core/prosemirror/documentEdit";
import { schema } from "@stll/folio-core/prosemirror/schema";
import type { ImageAttrs } from "@stll/folio-core/prosemirror/schema/nodes";
import { CANONICAL_CONDITION } from "@stll/folio-core/types/canonicalCapabilities";
import type { DrawingRawXmlMode } from "@stll/folio-core/types/document";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import { imageSelectionInfo } from "../components/imageSelectionTypes";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const { createApp, h, nextTick, ref, render, shallowRef, withDirectives } =
  await import("vue");
const { useImageActions } = await import("./useImageActions");
const { useContextMenus } = await import("./useContextMenus");
const { triggerReplaceImage } = await import("../utils/imageClipboard");
const { default: ImagePropertiesDialog } =
  await import("../components/dialogs/ImagePropertiesDialog.vue");
const { default: ImageSelectionOverlay } =
  await import("../components/ImageSelectionOverlay.vue");

const IMAGE_POS = 1;

// Vue creates nodes in the document it captured when it loaded, so a
// `<Teleport to="body">` lands in that document's body. A node is adopted
// when inserted, so read its document before insertion.
const vueDocument = await new Promise<Document>((resolve) => {
  const probe = document.createElement("div");
  const created = (node: HTMLElement) => resolve(node.ownerDocument);
  render(h({ render: () => withDirectives(h("div"), [[{ created }]]) }), probe);
  render(null, probe);
});

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

const mountApp = async (
  options: Parameters<typeof createApp>[0],
): Promise<HTMLElement> => {
  const container = document.createElement("div");
  document.body.append(container);
  const app = createApp(options);
  app.mount(container);
  cleanups.push(() => {
    app.unmount();
    container.remove();
  });
  await nextTick();
  // Vue drops an event at a listener attached in the same millisecond the
  // event's target first saw it; let the clock move past the mount.
  await new Promise((resolve) => setTimeout(resolve, 2));
  return container;
};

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

const selection = (view: EditorView) => {
  const element = document.createElement("img");
  view.dom.append(element);
  // This DOM lays nothing out, so give the selection the image's size.
  return {
    ...imageSelectionInfo(view, { element, pmPos: IMAGE_POS }),
    width: 40,
    height: 40,
  };
};

/** Run a composable inside a component, so it has the app context it injects from. */
const withSetup = async <Api>(setup: () => Api): Promise<Api> => {
  let api: Api | undefined;
  await mountApp({
    setup() {
      api = setup();
      return () => null;
    },
  });
  return api ?? panic("Expected the composable to run");
};

const imageActions = (view: EditorView) =>
  withSetup(() => {
    const actions = useImageActions({
      editorView: shallowRef(view),
      stateTick: ref(0),
    });
    actions.selectedImage.value = selection(view);
    return actions;
  });

const contextMenus = (view: EditorView) =>
  withSetup(() =>
    useContextMenus({
      onClipboardReadFailed: () => {},
      readOnly: ref(false),
      editorView: shallowRef(view),
      selectedImage: shallowRef(selection(view)),
      showImageProperties: ref(false),
      showNumberingValue: ref(false),
      getCommands: () => ({}),
      clearOverlay: () => {},
      reportError: (error) => panic(error.message),
      setPmSelection: () => {},
      resolvePos: () => null,
    }),
  );

const pointer = (type: string, clientX: number, clientY: number) =>
  new MouseEvent(type, { bubbles: true, cancelable: true, clientX, clientY });

const rotationOf = (attrs: ImageAttrs) =>
  readAuthoredTransform(attrs)?.rotation;

type EntryPoint = {
  /** Make the edit on the image at {@link IMAGE_POS}. */
  edit: (view: EditorView) => Promise<void>;
  /** Whether the image's attrs show the edit. */
  shows: (attrs: ImageAttrs) => boolean;
};

const ENTRY_POINTS = {
  toolbarWrap: {
    edit: async (view) =>
      (await imageActions(view)).handleToolbarImageWrap("wrapRight"),
    shows: ({ wrapType, cssFloat }) =>
      wrapType === "square" && cssFloat === "left",
  },
  toolbarTransform: {
    edit: async (view) =>
      (await imageActions(view)).handleImageTransform("rotateCW"),
    shows: (attrs) => rotationOf(attrs) === 180,
  },
  contextMenuWrap: {
    edit: async (view) => {
      const menus = await contextMenus(view);
      menus.imageContextMenu.value = {
        open: true,
        position: { x: 0, y: 0 },
        pmPos: IMAGE_POS,
        currentWrapType: "inline",
      };
      menus.handleImageWrapSelect("squareRight");
    },
    shows: ({ wrapType, cssFloat }) =>
      wrapType === "square" && cssFloat === "right",
  },
  propertiesDialog: {
    edit: async (view) => {
      await mountApp({
        render: () =>
          h(ImagePropertiesDialog, { isOpen: true, view, pmPos: IMAGE_POS }),
      });
      const scope = vueDocument.body;
      const alt =
        scope.querySelector("textarea") ?? panic("Expected the alt text field");
      alt.value = "edited";
      alt.dispatchEvent(new Event("input", { bubbles: true }));
      await nextTick();
      (
        scope.querySelector<HTMLElement>(".dialog__btn--primary") ??
        panic("Expected the apply button")
      ).click();
    },
    shows: ({ alt }) => alt === "edited",
  },
  rotateHandle: {
    edit: async (view) => {
      const root = await mountApp({
        render: () =>
          h(ImageSelectionOverlay, {
            // Offer the handle even on a drawing that refuses edits, so the
            // commit's own refusal is what keeps it unchanged.
            imageInfo: { ...selection(view), allowsDirectEdit: true },
            zoom: 1,
            view,
          }),
      });
      // The handle's box is empty in this DOM, so the pointer turns about
      // the origin: from straight up to the right is a quarter turn.
      (
        root.querySelector(".image-overlay__rotate-handle") ??
        panic("Expected the rotate handle")
      ).dispatchEvent(pointer("mousedown", 0, -10));
      document.dispatchEvent(pointer("mousemove", 10, 0));
      document.dispatchEvent(pointer("mouseup", 10, 0));
      await nextTick();
    },
    shows: (attrs) => rotationOf(attrs) === 180,
  },
} satisfies Record<string, EntryPoint>;

// Vue reaches the model through folio-core, which exports the mode type but
// not its values; the mapped type keeps this list to exactly every mode.
const CLASSIFIED_MODE_BY_NAME = {
  preserveOnly: "preserveOnly",
  previewOnly: "previewOnly",
} as const satisfies { [Mode in DrawingRawXmlMode]: Mode };

const CLASSIFIED_MODES: readonly DrawingRawXmlMode[] = Object.values(
  CLASSIFIED_MODE_BY_NAME,
);

/** An inline picture turned a quarter, read with the XML it came from. */
const editableImage = (): ImageAttrs => ({
  src: "data:image/png;base64,AA==",
  width: 40,
  height: 40,
  wrapType: "inline",
  displayMode: "inline",
  _docxRawXml: "<w:drawing/>",
  docxRotation: 90,
  transform: "rotate(90deg)",
});

const classifiedImage = (mode: DrawingRawXmlMode): ImageAttrs => ({
  ...editableImage(),
  _docxRawXml: "<w:drawing><wp:inline/></w:drawing>",
  _docxRawXmlMode: mode,
  _docxRawImageFingerprint: "{}",
});

const imageAttrs = (view: EditorView): ImageAttrs =>
  expectImageAttrs(
    view.state.doc.nodeAt(IMAGE_POS) ?? panic("Expected the image to remain"),
  );

for (const [name, { edit, shows }] of Object.entries(ENTRY_POINTS)) {
  test(`${name} edits an ordinary image and lets its read XML go`, async () => {
    const view = viewOf(editableImage());
    await edit(view);
    const attrs = imageAttrs(view);
    expect(shows(attrs)).toBe(true);
    expect(attrs._docxRawXml).toBeUndefined();
  });

  for (const mode of CLASSIFIED_MODES)
    test(`${name} leaves a ${mode} drawing as it was`, async () => {
      const view = viewOf(classifiedImage(mode));
      const before = view.state.doc;
      await edit(view);
      expect(view.state.doc.eq(before)).toBe(true);
    });
}

for (const mode of CLASSIFIED_MODES)
  test(`replacing a ${mode} drawing's picture offers no file to pick, and is refused`, () => {
    const view = viewOf(classifiedImage(mode));
    const opened = spyOn(HTMLInputElement.prototype, "click");
    const dispatched = spyOn(view, "dispatch");
    cleanups.push(() => {
      opened.mockRestore();
      dispatched.mockRestore();
    });
    triggerReplaceImage(view, IMAGE_POS, (error) => panic(error.message));
    expect(opened).not.toHaveBeenCalled();
    // The editor's gate is handed the refusal, to decide and report it.
    expect(
      dispatched.mock.calls.map(([transaction]) => {
        const request = documentEditOf(transaction);
        return { edit: request?.edit, refusal: request?.refusal };
      }),
    ).toEqual([
      {
        edit: DOCUMENT_EDIT_KIND.replacePicture,
        refusal: { condition: CANONICAL_CONDITION.stale },
      },
    ]);
  });

const openPropertiesDialog = async (view: EditorView) => {
  let closed = 0;
  await mountApp({
    render: () =>
      h(ImagePropertiesDialog, {
        isOpen: true,
        view,
        pmPos: IMAGE_POS,
        onClose: () => (closed += 1),
      }),
  });
  (
    vueDocument.body.querySelector<HTMLElement>(".dialog__btn--primary") ??
    panic("Expected the apply button")
  ).click();
  await nextTick();
  return closed;
};

test("the properties dialog closes once its edit applied", async () => {
  expect(await openPropertiesDialog(viewOf(editableImage()))).toBe(1);
});

for (const mode of CLASSIFIED_MODES)
  test(`the properties dialog stays open when a ${mode} drawing refuses its edit`, async () => {
    expect(await openPropertiesDialog(viewOf(classifiedImage(mode)))).toBe(0);
  });

for (const action of ["paste", "pasteAsPlainText"])
  test(`a ${action} from the menu says so when the clipboard cannot be read`, async () => {
    const view = viewOf(editableImage());
    const before = view.state.doc;
    const denied = () => Promise.reject(new DOMException("Denied"));
    const read = spyOn(navigator.clipboard, "read").mockImplementation(denied);
    const readText = spyOn(navigator.clipboard, "readText").mockImplementation(
      denied,
    );
    cleanups.push(() => {
      read.mockRestore();
      readText.mockRestore();
    });
    let failures = 0;
    const menus = await withSetup(() =>
      useContextMenus({
        onClipboardReadFailed: () => {
          failures += 1;
        },
        readOnly: ref(false),
        editorView: shallowRef(view),
        selectedImage: shallowRef(null),
        showImageProperties: ref(false),
        showNumberingValue: ref(false),
        getCommands: () => ({}),
        clearOverlay: () => {},
        reportError: (error) => panic(error.message),
        setPmSelection: () => {},
        resolvePos: () => null,
      }),
    );
    menus.handleContextMenuAction(action);
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(failures).toBe(1);
    expect(view.state.doc).toBe(before);
  });
