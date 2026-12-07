/**
 * The inherited text properties a painted page states at the values layout
 * measured with.
 *
 * Each of them moves glyphs, inherits, and is not always stated by the
 * painted text itself: a run states its weight only when bold, its character
 * spacing only when `w:spacing` (ECMA-376 Part 1, §17.3.2.35) sets one. Text
 * is measured at each property's initial value, so a page shell states that
 * value, and a host page that sets the property on an ancestor
 * (`body { letter-spacing: 0.02em }`) does not reach the document text.
 */
export type MeasuredTextProperty =
  | "fontWeight"
  | "fontStyle"
  | "fontVariant"
  | "fontStretch"
  | "fontFeatureSettings"
  | "fontVariationSettings"
  | "fontSizeAdjust"
  | "letterSpacing"
  | "wordSpacing"
  | "textIndent"
  | "textTransform"
  | "textRendering";

export const MEASURED_TEXT_STYLES: Readonly<
  Record<MeasuredTextProperty, string>
> = {
  fontWeight: "normal",
  fontStyle: "normal",
  fontVariant: "normal",
  fontStretch: "normal",
  fontFeatureSettings: "normal",
  fontVariationSettings: "normal",
  fontSizeAdjust: "none",
  // No extra spacing, stated as the length canvas measurement uses.
  letterSpacing: "0px",
  wordSpacing: "0px",
  textIndent: "0px",
  textTransform: "none",
  textRendering: "auto",
};

/** State every measured text property on `element`. */
export const applyMeasuredTextStyles = (element: HTMLElement): void => {
  for (const property of Object.keys(
    MEASURED_TEXT_STYLES,
  ) as MeasuredTextProperty[])
    element.style[property] = MEASURED_TEXT_STYLES[property];
};
