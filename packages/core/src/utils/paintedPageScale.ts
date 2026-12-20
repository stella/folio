import { closestHtmlElement } from "./domGuards";

/**
 * The zoom an element's page is painted at: the page's painted height over
 * its layout height. The layout height is the painter's own inline value,
 * which keeps its fraction (a 16838-twip page is 1122.53 px) where
 * `offsetHeight` rounds it, and reading it computes no style.
 */
export const paintedPageScale = (element: Element): number => {
  const page = closestHtmlElement(element, ".layout-page");
  if (!page) return 1;
  const laidOut = Number.parseFloat(page.style.height);
  const painted = page.getBoundingClientRect().height;
  return laidOut > 0 && painted > 0 ? painted / laidOut : 1;
};
