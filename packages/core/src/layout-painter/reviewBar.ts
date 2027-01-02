/**
 * The line in the left margin of the page beside every changed paragraph.
 *
 * The line is an element of the page, so it prints with the page. It stands at
 * one place on the sheet whatever the column, the indent, the table or the
 * text direction of the paragraph beside it. It is out of the flow and holds
 * no text: it moves nothing and is neither pressed, selected nor read aloud.
 */

import {
  intersectBands,
  type VisibleBand,
} from "../layout-engine/measure/tableVisibleBand";
import type { RenderContext } from "./renderUtils";

export const REVIEW_BAR_CLASS = "layout-review-bar";

/** How far the line stands from the text area, and from a text box's text. */
export const REVIEW_BAR_OFFSET_PX = 24;
const REVIEW_BAR_WIDTH_PX = 2;
/** What a margin narrower than the offset leaves between sheet edge and line. */
const REVIEW_BAR_SHEET_INSET_PX = 1;

/** Where the line stands on a page whose text area begins at `marginLeft`. */
export const reviewBarPageX = (marginLeft: number): number =>
  Math.max(REVIEW_BAR_SHEET_INSET_PX, marginLeft - REVIEW_BAR_OFFSET_PX);

/** The place of the line as a story that begins at `left` measures it. */
export const reviewBarXFrom = (
  { reviewBarX }: RenderContext,
  left: number,
): number | undefined =>
  reviewBarX === undefined ? undefined : reviewBarX - left;

type AppendReviewBarOptions = {
  doc: Document;
  /** Left edge of the line, from `parent`. */
  x: number;
  band: VisibleBand | "whole";
};

export const appendReviewBar = (
  parent: HTMLElement,
  { doc, x, band }: AppendReviewBarOptions,
): void => {
  const bar = doc.createElement("div");
  bar.className = REVIEW_BAR_CLASS;
  bar.setAttribute("aria-hidden", "true");
  bar.style.position = "absolute";
  bar.style.left = `${x}px`;
  bar.style.top = band === "whole" ? "0" : `${band.top}px`;
  bar.style.height = band === "whole" ? "100%" : `${band.bottom - band.top}px`;
  bar.style.width = `${REVIEW_BAR_WIDTH_PX}px`;
  bar.style.backgroundColor = "var(--doc-canvas-text, #000)";
  bar.style.pointerEvents = "none";
  bar.style.userSelect = "none";
  parent.append(bar);
};

/**
 * The context of a part of a table that starts at `origin` in the part holding
 * it: a changed band it reports arrives there in the holder's coordinates, cut
 * to what `clip` shows of it.
 */
export const reviewContextFrom = (
  context: RenderContext,
  origin: number,
  clip?: VisibleBand,
): RenderContext => {
  const { onReviewBand } = context;
  if (!onReviewBand) {
    return context;
  }
  return {
    ...context,
    onReviewBand: ({ top, bottom }) => {
      const moved = { top: top + origin, bottom: bottom + origin };
      const shown = clip ? intersectBands(moved, clip) : moved;
      if (shown.bottom > shown.top) {
        onReviewBand(shown);
      }
    },
  };
};

/** Bands that meet or overlap, as of cells beside each other, joined to one. */
const joinBands = (bands: readonly VisibleBand[]): VisibleBand[] => {
  const joined: VisibleBand[] = [];
  for (const band of bands.toSorted((a, b) => a.top - b.top)) {
    const last = joined.at(-1);
    if (last && band.top <= last.bottom) {
      joined[joined.length - 1] = {
        top: last.top,
        bottom: Math.max(last.bottom, band.bottom),
      };
    } else {
      joined.push(band);
    }
  }
  return joined;
};

type AppendTableReviewBarsOptions = {
  doc: Document;
  /** Top of the table, in the coordinates of its story's fragments. */
  y: number;
  bands: readonly VisibleBand[];
  height: number;
};

/**
 * The lines beside a table's changed cells. They stand next to the table, not
 * in it: the table cuts its content to its box, and lifting that cut would
 * reorder its pictures and handles with the rest of the page. A table without
 * changes has the element too: a repaint keeps what it can of a page only while
 * the page's number of children stays.
 */
export const appendTableReviewBars = (
  { reviewBarX, reviewBarHolder }: RenderContext,
  { doc, y, bands, height }: AppendTableReviewBarsOptions,
): void => {
  if (reviewBarX === undefined || !reviewBarHolder) {
    return;
  }
  const { element, left, top } = reviewBarHolder;
  const barsEl = doc.createElement("div");
  barsEl.style.position = "absolute";
  barsEl.style.left = `${reviewBarX - left}px`;
  barsEl.style.top = `${y - top}px`;
  const box = { top: 0, bottom: height };
  for (const band of joinBands(
    bands.map((shown) => intersectBands(shown, box)),
  )) {
    if (band.bottom > band.top) {
      appendReviewBar(barsEl, { doc, x: 0, band });
    }
  }
  element.append(barsEl);
};
