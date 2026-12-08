/**
 * Drop the highlighting a template puts on a run as a "fill me" marker:
 * `w:highlight`, and run shading that only paints a highlighter color
 * behind the text. Other run formatting stays as it is.
 */

import {
  childElements,
  isW,
  wAttribute,
  type XmlElement,
} from "./ooxml-package";

/**
 * Fills of the light highlighter colors (`ST_HighlightColor` yellow,
 * green, cyan, magenta and lightGray). Darker fills often sit behind light
 * text, so dropping them could hide the text; they stay.
 */
const HIGHLIGHT_FILLS: ReadonlySet<string> = new Set([
  "FFFF00",
  "00FF00",
  "00FFFF",
  "FF00FF",
  "C0C0C0",
]);

/** Whether a run's `w:shd` is a plain highlighter-colored background. */
const isHighlightShading = (shading: XmlElement): boolean =>
  wAttribute(shading, "val") === "clear" &&
  HIGHLIGHT_FILLS.has((wAttribute(shading, "fill") ?? "").toUpperCase()) &&
  wAttribute(shading, "themeFill") === undefined;

const isHighlight = (property: XmlElement): boolean =>
  (isW(property, "highlight") && wAttribute(property, "val") !== "none") ||
  (isW(property, "shd") && isHighlightShading(property));

/**
 * Remove a run's highlight and highlighter shading from its direct
 * properties (`w:rPr`; a tracked formatting change keeps its old
 * properties). Returns whether anything was removed.
 */
export const dropRunHighlight = (run: XmlElement): boolean => {
  const properties = childElements(run).find((child) => isW(child, "rPr"));
  if (properties === undefined) return false;
  const kept = (properties.elements ?? []).filter(
    (child) => child.type !== "element" || !isHighlight(child),
  );
  if (kept.length === (properties.elements ?? []).length) return false;
  properties.elements = kept;
  return true;
};
