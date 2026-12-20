import { closestHtmlElement } from "./domGuards";

/**
 * The zoom an element's page is painted at. Layout sizes are whole pixels, so
 * the page gives it far more exactly than a line or a cell of it would.
 */
export const paintedPageScale = (element: Element): number => {
  const page = closestHtmlElement(element, ".layout-page");
  return page && page.offsetHeight > 0
    ? page.getBoundingClientRect().height / page.offsetHeight
    : 1;
};
