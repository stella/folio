/**
 * Both adapters find a clicked image through `findImageElement`, so every
 * image container the painters emit must resolve: a picture floating in a
 * table cell or on the page, a block image, a standalone image fragment, an
 * inline image, and nothing for a target that is not an image.
 */

import { afterAll, beforeAll, describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  IMAGE_CLASS_NAMES,
  LAYOUT_IMAGE_CLASSES,
} from "../render-dom/imageClassNames";
import { writePaintedRange } from "../utils/paintedPositions";
import { findImageElement } from "./imageLayout";
import { PARAGRAPH_CLASS_NAMES } from "./renderParagraph";
import { TABLE_CLASS_NAMES } from "./renderTable";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const element = (className: string, children: HTMLElement[] = []) => {
  const created = document.createElement("div");
  created.className = className;
  created.append(...children);
  return created;
};

const picture = (): HTMLImageElement => document.createElement("img");

/** A painted image container: the element holding the image's position. */
const container = (className: string, start: number) => {
  const img = picture();
  const created = element(className);
  created.append(img);
  writePaintedRange(created, start, start + 1);
  return { container: created, img };
};

describe("findImageElement", () => {
  test("a picture floating in a table cell resolves to its container", () => {
    const floating = container(LAYOUT_IMAGE_CLASSES.cellFloatingImage, 7);
    element(TABLE_CLASS_NAMES.cell, [
      element("layout-cell-floating-images-layer", [floating.container]),
    ]);
    expect(findImageElement(floating.img)).toBe(floating.container);
    expect(findImageElement(floating.container)).toBe(floating.container);
  });

  test("a picture floating on the page resolves to its container", () => {
    const floating = container(LAYOUT_IMAGE_CLASSES.pageFloatingImage, 9);
    expect(findImageElement(floating.img)).toBe(floating.container);
    expect(findImageElement(floating.container)).toBe(floating.container);
  });

  test("a block image resolves to its container", () => {
    const block = container(LAYOUT_IMAGE_CLASSES.blockImage, 11);
    element(PARAGRAPH_CLASS_NAMES.fragment, [block.container]);
    expect(findImageElement(block.img)).toBe(block.container);
    expect(findImageElement(block.container)).toBe(block.container);
  });

  test("a standalone image fragment resolves to its container", () => {
    const fragment = container(IMAGE_CLASS_NAMES.image, 3);
    expect(findImageElement(fragment.img)).toBe(fragment.container);
    expect(findImageElement(fragment.container)).toBe(fragment.container);
  });

  test("an inline image resolves to itself", () => {
    const img = picture();
    img.classList.add(PARAGRAPH_CLASS_NAMES.run, LAYOUT_IMAGE_CLASSES.runImage);
    writePaintedRange(img, 5, 6);
    element(PARAGRAPH_CLASS_NAMES.line, [img]);
    expect(findImageElement(img)).toBe(img);
  });

  test("a target that is not an image resolves to nothing", () => {
    const text = document.createElement("span");
    writePaintedRange(text, 1, 4);
    element(PARAGRAPH_CLASS_NAMES.fragment, [text]);
    expect(findImageElement(text)).toBeNull();
    expect(findImageElement(null)).toBeNull();
  });

  test("an image container without a painted position resolves to nothing", () => {
    const img = picture();
    element(LAYOUT_IMAGE_CLASSES.blockImage, [img]);
    expect(findImageElement(img)).toBeNull();
  });
});
