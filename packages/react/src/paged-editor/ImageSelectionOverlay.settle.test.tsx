/**
 * A resize the editor does not apply leaves the document as it was, so the
 * overlay measures the picture again: no resize preview outlives the gesture.
 */
import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, type ComponentProps } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, mock, test } from "bun:test";

import type { PictureCommitOutcome } from "@stll/folio-core/prosemirror/imageCommit";
import { CANONICAL_CONDITION } from "@stll/folio-core/types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";

import { ImageSelectionOverlay } from "./ImageSelectionOverlay";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);

// The overlay measures against its `offsetParent`; happy-dom lays nothing out
// and has none, so give each element its parent.
const elementPrototype = HTMLElement.prototype;
const hadOffsetParent = "offsetParent" in elementPrototype;
if (!hadOffsetParent)
  Object.defineProperty(elementPrototype, "offsetParent", {
    configurable: true,
    get(this: HTMLElement) {
      return this.parentElement;
    },
  });

afterAll(() => {
  if (!hadOffsetParent)
    Reflect.deleteProperty(elementPrototype, "offsetParent");
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const PICTURE_SIZE = 40;
const PAGE_HEIGHT = 1000;

const NOT_APPLIED = {
  unchanged: { type: "unchanged" },
  refused: {
    type: "refused",
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    reason: { condition: CANONICAL_CONDITION.stale },
  },
} as const satisfies Record<string, PictureCommitOutcome>;

const pointer = (type: string, clientX: number, clientY: number) =>
  new MouseEvent(type, { bubbles: true, cancelable: true, clientX, clientY });

for (const [type, outcome] of Object.entries(NOT_APPLIED))
  test(`a resize the editor leaves ${type} measures the picture where the document has it`, async () => {
    const element = document.createElement("img");
    element.getBoundingClientRect = () =>
      DOMRect.fromRect({ width: PICTURE_SIZE, height: PICTURE_SIZE });
    document.body.append(element);
    // The overlay measures against the page it sits on, painted at scale 1.
    const container = document.createElement("div");
    container.className = "layout-page";
    container.style.height = `${PAGE_HEIGHT}px`;
    container.getBoundingClientRect = () =>
      DOMRect.fromRect({ width: PAGE_HEIGHT, height: PAGE_HEIGHT });
    document.body.append(container);
    const onResize = mock(() => outcome);
    const root = createRoot(container);
    const overlayProps: ComponentProps<typeof ImageSelectionOverlay> = {
      imageInfo: {
        element,
        pmPos: 1,
        width: PICTURE_SIZE,
        height: PICTURE_SIZE,
        allowsDirectEdit: true,
      },
      isFocused: true,
      onResize,
      onDragMove: () => outcome,
    };
    await act(async () =>
      root.render(<ImageSelectionOverlay {...overlayProps} />),
    );
    const handle =
      container.querySelector<HTMLElement>('[data-handle="e"]') ??
      panic("Expected the east resize handle");
    const bodyWidth = () =>
      container.querySelector<HTMLElement>('[role="presentation"]')?.style
        .width;
    expect(bodyWidth()).toBe(`${PICTURE_SIZE}px`);

    await act(async () => {
      handle.dispatchEvent(pointer("mousedown", 0, 0));
      window.dispatchEvent(pointer("mousemove", 20, 0));
    });
    expect(bodyWidth()).toBe(`${PICTURE_SIZE + 20}px`);

    await act(async () => window.dispatchEvent(pointer("mouseup", 20, 0)));
    expect(onResize).toHaveBeenCalledWith(1, PICTURE_SIZE + 20, PICTURE_SIZE);
    expect(bodyWidth()).toBe(`${PICTURE_SIZE}px`);

    await act(async () => root.unmount());
    container.remove();
    element.remove();
  });
