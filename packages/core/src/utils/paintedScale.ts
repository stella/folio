import { closestHtmlElement } from "./domGuards";

const PAGE_SELECTOR = ".layout-page";

/**
 * A browser keeps a painted box in fractions of a pixel and the page's inline
 * height to six significant digits; a smaller difference is that rounding,
 * and no zoom is that close to 1.
 */
const ROUNDING_PX = 1;

/**
 * How large a page is painted against its layout height, at this moment. The
 * layout height is the painter's inline value, which keeps the fraction
 * `offsetHeight` rounds away (a 16838-twip page is 1122.53 px), and reading it
 * computes no style. `undefined` when the page has no box: nothing on it is
 * painted, so there is no place to work out.
 */
const pageScale = (page: HTMLElement): number | undefined => {
  const laidOut = Number.parseFloat(page.style.height);
  const painted = page.getBoundingClientRect().height;
  if (!(laidOut > 0) || painted <= 0) {
    return undefined;
  }
  return Math.abs(painted - laidOut) < ROUNDING_PX ? 1 : painted / laidOut;
};

/**
 * The scale the pages in `element` (or `element`, when it is a page) are
 * painted at, at this moment. The pages and everything placed over them share
 * one transform, so this is what turns measured boxes into page coordinates.
 * While a zoom animates, it is the scale on screen and not the zoom it is
 * heading for. `undefined` when no page in it is painted.
 */
export const paintedScale = (element: HTMLElement): number | undefined => {
  const page = element.matches(PAGE_SELECTOR)
    ? element
    : element.querySelector(PAGE_SELECTOR);
  return page instanceof HTMLElement ? pageScale(page) : undefined;
};

/**
 * The scale of the page an element stands on. Outside a page nothing is
 * zoomed.
 */
export const paintedPageScale = (element: Element): number | undefined => {
  const page = closestHtmlElement(element, PAGE_SELECTOR);
  return page ? pageScale(page) : 1;
};

/** On a line painted magnified: how many of its own pixels make one page pixel. */
export const TEXT_SCALE_ATTRIBUTE = "data-text-scale";

/**
 * How many pixels of `element`'s own layout make one page pixel: 1 unless its
 * line is painted magnified to stay above the browser's minimum font size.
 * `offsetWidth`, `offsetHeight` and computed font sizes are in those pixels.
 */
export const paintedTextScale = (element: Element): number =>
  Number(
    element
      .closest(`[${TEXT_SCALE_ATTRIBUTE}]`)
      ?.getAttribute(TEXT_SCALE_ATTRIBUTE) ?? 1,
  );
