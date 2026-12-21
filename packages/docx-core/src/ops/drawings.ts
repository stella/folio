/**
 * A drawing addressed by its unit in a paragraph: an inline and an anchored
 * drawing each take one unit of their paragraph, at any depth of inline
 * containers, so one offset finds either.
 */

import type {
  DrawingContent,
  Image,
  ParagraphContent,
} from "../model/document";
import { cloneModel } from "./modelClone";
import {
  childrenOf,
  inlineWidth,
  isInlineContainer,
  runContentWidth,
  withChildren,
} from "./offsets";

/** What stands at one unit of a paragraph, as a drawing's image edit reads it. */
export type DrawingAtUnit =
  | { type: "absent" }
  /**
   * A drawing whose raw XML is written back whatever its image says: one kept
   * only as raw XML, or a capture carrying no fingerprint of the image.
   */
  | { type: "rawXmlOnly" }
  | { type: "editable"; image: Image };

/** Whether the image of `drawing` is what its save writes. */
const isEditable = (drawing: DrawingContent): boolean =>
  drawing.rawXmlMode === undefined &&
  (drawing.rawXml === undefined || drawing.rawImageFingerprint !== undefined);

type Visit = {
  readonly offset: number;
  readonly replacement: Image | undefined;
  seen: number;
  found: DrawingAtUnit | undefined;
};

/** `items` with the editable drawing at the visited unit holding the replacement. */
const visit = (
  items: readonly ParagraphContent[],
  state: Visit,
): readonly ParagraphContent[] => {
  const done = () => state.found !== undefined || state.seen > state.offset;
  const next = items.map((item): ParagraphContent => {
    if (done()) return item;
    if (item.type === "run") {
      const content = item.content.map((child) => {
        if (done()) return child;
        const width = runContentWidth(child);
        if (state.seen !== state.offset || width === 0) {
          state.seen += width;
          return child;
        }
        if (child.type !== "drawing") {
          state.found = { type: "absent" };
          return child;
        }
        if (!isEditable(child)) {
          state.found = { type: "rawXmlOnly" };
          return child;
        }
        state.found = { type: "editable", image: child.image };
        return state.replacement === undefined
          ? child
          : { ...child, image: cloneModel(state.replacement) };
      });
      return content.every((child, index) => child === item.content[index])
        ? item
        : { ...item, content };
    }
    if (isInlineContainer(item)) {
      const children = childrenOf(item);
      const rewritten = visit(children, state);
      return rewritten === children ? item : withChildren(item, rewritten);
    }
    state.seen += inlineWidth(item);
    return item;
  });
  return next.every((item, index) => item === items[index]) ? items : next;
};

/** The drawing at unit `offset` of a paragraph's content. */
export const drawingAtUnit = (
  content: readonly ParagraphContent[],
  offset: number,
): DrawingAtUnit => {
  const state: Visit = {
    offset,
    replacement: undefined,
    seen: 0,
    found: undefined,
  };
  visit(content, state);
  return state.found ?? { type: "absent" };
};

/**
 * Every editable drawing of a paragraph's content with its unit, in one pass:
 * each is the one {@link drawingAtUnit} finds at that unit.
 */
export const editableDrawings = (
  content: readonly ParagraphContent[],
): { offset: number; image: Image }[] => {
  const found: { offset: number; image: Image }[] = [];
  let seen = 0;
  const walk = (items: readonly ParagraphContent[]) => {
    for (const item of items) {
      if (item.type === "run") {
        for (const child of item.content) {
          const width = runContentWidth(child);
          if (width > 0 && child.type === "drawing" && isEditable(child))
            found.push({ offset: seen, image: child.image });
          seen += width;
        }
      } else if (isInlineContainer(item)) walk(childrenOf(item));
      else seen += inlineWidth(item);
    }
  };
  walk(content);
  return found;
};

type WithDrawingImageResult = {
  found: DrawingAtUnit;
  content: readonly ParagraphContent[];
};

/**
 * A paragraph's content with the editable drawing at unit `offset` holding
 * `image`, and what stood there; the content is unchanged unless that is an
 * editable drawing.
 */
export const withDrawingImage = (
  content: readonly ParagraphContent[],
  offset: number,
  image: Image,
): WithDrawingImageResult => {
  const state: Visit = {
    offset,
    replacement: image,
    seen: 0,
    found: undefined,
  };
  const next = visit(content, state);
  return { found: state.found ?? { type: "absent" }, content: next };
};
