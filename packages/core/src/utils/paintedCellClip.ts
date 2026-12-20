/**
 * What a painted table cell shows of its content, for whoever draws over it.
 *
 * The page painter clips a cell's content to the cell's width and to a band of
 * its height, and marks the content element with that band when content may
 * pass it. An unmarked cell cuts nothing, so reading text in it measures
 * nothing more.
 */

import type { VisibleBand } from "../layout-engine/measure/tableVisibleBand";
import { paintedPageScale } from "./paintedScale";

const CUT_CONTENT_SELECTOR = "[data-shown-top][data-shown-bottom]";

const TURNED_CONTENT_SELECTOR = '[data-shown-content="turned"]';

type PaintedCellClip = {
  /** The band of the cell's border box that shows. */
  readonly band: VisibleBand;
  readonly content: "upright" | "turned";
};

/** Mark a cell's content element with what the cell shows of it. */
export const writePaintedCellClip = (
  element: HTMLElement,
  { band, content }: PaintedCellClip,
): void => {
  element.dataset["shownTop"] = String(band.top);
  element.dataset["shownBottom"] = String(band.bottom);
  element.dataset["shownContent"] = content;
};

/** A box in viewport coordinates. */
export type ViewportBox = {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
};

const intersect = (first: ViewportBox, second: ViewportBox): ViewportBox => ({
  left: Math.max(first.left, second.left),
  top: Math.max(first.top, second.top),
  right: Math.min(first.right, second.right),
  bottom: Math.min(first.bottom, second.bottom),
});

const shownBox = (content: HTMLElement): ViewportBox | undefined => {
  const cell = content.parentElement;
  // A cell turned with its holder measures a band across the page, not down
  // it; the holder's own clip still bounds it.
  if (cell?.closest(TURNED_CONTENT_SELECTOR)) {
    return undefined;
  }
  const top = Number(content.dataset["shownTop"]);
  const bottom = Number(content.dataset["shownBottom"]);
  if (!cell || !Number.isFinite(top) || !Number.isFinite(bottom)) {
    return undefined;
  }
  const box = cell.getBoundingClientRect();
  // A page without a box shows nothing, and neither does its cell's own box.
  const scale = paintedPageScale(cell);
  if (scale === undefined) {
    return box;
  }
  return {
    left: box.left,
    right: box.right,
    top: box.top + top * scale,
    bottom: box.top + bottom * scale,
  };
};

/** What the cells holding an element show, or nothing when none cuts any. */
export type PaintedClipReader = (element: Element) => ViewportBox | undefined;

/** Reads each cell that cuts content once, for one pass over painted text. */
export const createPaintedClipReader = (): PaintedClipReader => {
  const read = new Map<Element, ViewportBox | undefined>();
  const clipOf: PaintedClipReader = (element) => {
    const content = element.closest(CUT_CONTENT_SELECTOR);
    if (!(content instanceof HTMLElement)) {
      return undefined;
    }
    if (read.has(content)) {
      return read.get(content);
    }
    const own = shownBox(content);
    const holder =
      content.parentElement === null
        ? undefined
        : clipOf(content.parentElement);
    const clip = own ? nearestShownBox(own, holder) : holder;
    read.set(content, clip);
    return clip;
  };
  return clipOf;
};

/** Rounding between the browser's boxes and the painter's lengths. */
const CLIP_TOLERANCE_PX = 0.01;

/** The part of `box` that `clip` shows, or nothing when that has no area. */
export const shownPart = (
  box: ViewportBox,
  clip: ViewportBox | undefined,
): ViewportBox | undefined => {
  if (!clip) {
    return box;
  }
  const part = intersect(box, clip);
  return part.right - part.left > CLIP_TOLERANCE_PX &&
    part.bottom - part.top > CLIP_TOLERANCE_PX
    ? part
    : undefined;
};

/** `box` where `clip` shows it, or the nearest visible edge where it is cut off. */
export const nearestShownBox = (
  box: ViewportBox,
  clip: ViewportBox | undefined,
): ViewportBox => {
  if (!clip) {
    return box;
  }
  const right = Math.max(clip.left, clip.right);
  const bottom = Math.max(clip.top, clip.bottom);
  const clampX = (x: number) => Math.min(Math.max(x, clip.left), right);
  const clampY = (y: number) => Math.min(Math.max(y, clip.top), bottom);
  return {
    left: clampX(box.left),
    top: clampY(box.top),
    right: clampX(box.right),
    bottom: clampY(box.bottom),
  };
};

type CaretLine = {
  readonly left: number;
  readonly top: number;
  readonly height: number;
};

/** A caret `clip` hides keeps the nearest visible edge, and no height. */
export type ClippedCaret =
  | ({ readonly type: "shown" } & CaretLine)
  | { readonly type: "hidden"; readonly left: number; readonly top: number };

/** What `clip` leaves of a caret. */
export const clipCaret = (
  { left, top, height }: CaretLine,
  clip: ViewportBox | undefined,
): ClippedCaret => {
  if (!clip) {
    return { type: "shown", left, top, height };
  }
  const line = nearestShownBox(
    { left, top, right: left, bottom: top + height },
    clip,
  );
  const place = { left: line.left, top: line.top };
  const shownHeight = line.bottom - line.top;
  const isShown =
    shownHeight > CLIP_TOLERANCE_PX &&
    clip.right - clip.left > CLIP_TOLERANCE_PX &&
    Math.abs(left - line.left) <= CLIP_TOLERANCE_PX;
  return isShown
    ? { type: "shown", ...place, height: shownHeight }
    : { type: "hidden", ...place };
};
