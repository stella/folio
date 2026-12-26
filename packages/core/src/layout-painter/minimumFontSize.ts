/**
 * Keeps painted text at the document's size in a browser that enforces a
 * minimum font size.
 *
 * The browser raises every CSS font size below its minimum, while canvas
 * measurement, and so the layout, keeps the size it was given. A line holding
 * text below the minimum is therefore painted magnified, every length in it by
 * the same factor, and transformed back. A transform changes neither line
 * breaking nor justification and is applied after the minimum, and the boxes
 * that selection and hit testing read already include it.
 */

import { minOf } from "../utils/extremes";
import { TEXT_SCALE_ATTRIBUTE } from "../utils/paintedScale";

const PROBE_TEXT = "M".repeat(50);
const PROBE_REFERENCE_PX = 1000;
/** A smaller reading is the browser rounding the advances of 1px text. */
const SMALLEST_MINIMUM_PX = 2;
const LINE_SELECTOR = ".layout-line";
const PX_LENGTH = /-?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?px/giu;

const knownMinimums = new WeakMap<Document, number>();

/**
 * The font size in px `doc`'s browser raises smaller text to, or 0. It is read
 * from painted text: a browser may report the size it was given instead.
 */
export const enforcedMinimumFontSize = (doc: Document): number => {
  const known = knownMinimums.get(doc);
  if (known !== undefined) {
    return known;
  }
  if (!doc.defaultView) {
    // A document no window shows lays nothing out.
    return 0;
  }
  const probe = doc.createElement("span");
  probe.textContent = PROBE_TEXT;
  probe.setAttribute("aria-hidden", "true");
  probe.style.cssText =
    "all:initial;position:absolute;top:0;left:0;visibility:hidden;white-space:pre;font-family:sans-serif";
  const widthAt = (fontSizePx: number): number => {
    probe.style.fontSize = `${fontSizePx}px`;
    return probe.getBoundingClientRect().width;
  };
  doc.body.append(probe);
  const smallest = widthAt(1);
  const reference = widthAt(PROBE_REFERENCE_PX);
  probe.remove();
  if (!(smallest > 0 && reference > 0)) {
    // Nothing is laid out yet, so the next paint asks again.
    return 0;
  }
  const paintedPx = (smallest / reference) * PROBE_REFERENCE_PX;
  // Rounded up: a size just under the minimum would be raised again.
  const minimum =
    paintedPx < SMALLEST_MINIMUM_PX ? 0 : Math.ceil(paintedPx - 0.05);
  knownMinimums.set(doc, minimum);
  return minimum;
};

const pxOf = (value: string): number => Number.parseFloat(value) || 0;

/** The font size a line inherits, from the inline styles it is painted in. */
const inheritedFontSizePx = (line: HTMLElement): number | undefined => {
  for (
    let element = line.parentElement;
    element !== null;
    element = element.parentElement
  ) {
    const size = pxOf(element.style.fontSize);
    if (size > 0) {
      return size;
    }
  }
  return undefined;
};

const magnifyLengths = ({ style }: HTMLElement, factor: number): void => {
  for (const property of Array.from(style)) {
    const value = style.getPropertyValue(property);
    if (
      property.startsWith("--") ||
      !value.includes("px") ||
      value.includes("url(")
    ) {
      continue;
    }
    style.setProperty(
      property,
      value.replace(
        PX_LENGTH,
        (length) => `${Number.parseFloat(length) * factor}px`,
      ),
      style.getPropertyPriority(property),
    );
  }
};

/** What places a line among its neighbors stays in the page's own pixels. */
const PLACEMENT = [
  "top",
  "left",
  "margin-top",
  "margin-right",
  "margin-left",
] as const;

const magnifyLine = (line: HTMLElement, minimumPx: number): void => {
  const descendants = Array.from(line.querySelectorAll<HTMLElement>("[style]"));
  const inherited = inheritedFontSizePx(line);
  // Text painted at size zero is hidden on purpose, and no minimum raises it.
  const sizes = [
    inherited ?? 0,
    ...descendants.map(({ style }) => pxOf(style.fontSize)),
  ].filter((size) => size > 0);
  const factor = minimumPx / minOf(sizes);
  if (factor <= 1) {
    return;
  }

  const { style } = line;
  const placement = PLACEMENT.map(
    (property) => [property, style.getPropertyValue(property)] as const,
  );
  const heightPx = pxOf(style.height);
  const inFlow = style.position !== "absolute";
  for (const element of [line, ...descendants]) {
    magnifyLengths(element, factor);
  }
  for (const [property, value] of placement) {
    if (value !== "") {
      style.setProperty(property, value);
    }
  }
  if (inherited !== undefined) {
    // The line's own font sets the baseline its text stands on.
    style.fontSize = `${inherited * factor}px`;
  }
  if (inFlow) {
    if (style.width === "") {
      const margins = pxOf(style.marginLeft) + pxOf(style.marginRight);
      const paddings = pxOf(style.paddingLeft) + pxOf(style.paddingRight);
      style.width = `calc((100% - ${margins}px) * ${factor} - ${paddings}px)`;
    }
    style.marginBottom = `${heightPx - heightPx * factor}px`;
    // The margin must not collapse out of the paragraph's own box.
    line.parentElement?.style.setProperty("display", "flow-root");
  }
  const isRtl = line.closest<HTMLElement>("[dir]")?.dir === "rtl";
  style.transformOrigin = inFlow && isRtl ? "100% 0" : "0 0";
  style.transform = `scale(${1 / factor})`;
  line.setAttribute(TEXT_SCALE_ATTRIBUTE, String(factor));
};

/** Paint the text of a fresh `page` at the document's size whatever the minimum. */
export const keepDocumentTextSize = (
  page: HTMLElement,
  minimumPx: number,
): void => {
  if (minimumPx === 0) {
    return;
  }
  for (const line of page.querySelectorAll<HTMLElement>(LINE_SELECTOR)) {
    // A line inside another line's inline content is magnified with it.
    if (line.parentElement?.closest(LINE_SELECTOR) == null) {
      magnifyLine(line, minimumPx);
    }
  }
};
