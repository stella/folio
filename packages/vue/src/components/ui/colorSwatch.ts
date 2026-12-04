import type { ColorValue, Theme } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";
import {
  resolveColor,
  resolveHighlightColor,
} from "@stll/folio-core/utils/colorResolver";

export type ColorPickerMode = "text" | "highlight" | "border";

export const COLOR_PICKER_ICON: {
  readonly text: "format_color_text";
  readonly highlight: "ink_highlighter";
  readonly border: "border_color";
} = {
  text: "format_color_text",
  highlight: "ink_highlighter",
  border: "border_color",
} as const satisfies Record<ColorPickerMode, string>;

/**
 * What a color picker's swatch shows for a value: a color, or the mode's empty
 * state (automatic text and borders are drawn black).
 */
export type ColorSwatch =
  { type: "automatic" } | { type: "none" } | { type: "color"; css: string };

const AUTOMATIC: ColorSwatch = { type: "automatic" };
const NONE: ColorSwatch = { type: "none" };

const hexSwatch = (hex: string): ColorSwatch => ({
  type: "color",
  css: (hex.startsWith("#") ? hex : `#${hex}`).toUpperCase(),
});

/** No color given: text and borders are automatic, a highlight or fill none. */
const emptySwatch = (mode: ColorPickerMode): ColorSwatch =>
  mode === "highlight" ? NONE : AUTOMATIC;

// OOXML writes automatic as `auto`, and core's resolver reads an `rgb` of
// `auto` without a theme color as automatic too.
const AUTO = "auto";

export function colorSwatch(
  mode: ColorPickerMode,
  value: DeepReadonly<ColorValue> | string | undefined,
  theme: DeepReadonly<Theme> | null | undefined,
): ColorSwatch {
  if (value === undefined || value === "" || value === AUTO) {
    return emptySwatch(mode);
  }
  if (typeof value === "string") {
    if (mode !== "highlight") return hexSwatch(value);
    if (value === "none") return NONE;
    // A run highlight is a named color ("yellow"); a fill is a hex.
    const named = resolveHighlightColor(value);
    return hexSwatch(named === "" ? value : named);
  }
  if (
    value.auto === true ||
    (value.themeColor === undefined &&
      (value.rgb === undefined || value.rgb === AUTO))
  ) {
    return emptySwatch(mode);
  }
  return hexSwatch(resolveColor(value, theme));
}

export function swatchCss(swatch: ColorSwatch): string {
  switch (swatch.type) {
    case "automatic":
      return "#000000";
    case "none":
      return "transparent";
    case "color":
      return swatch.css;
  }
}

/** A color too light to see against the toolbar without an outline. */
export function isLightColor(css: string): boolean {
  const h = css.replace(/^#/, "");
  if (h.length !== 6) return false;
  const r = parseInt(h.slice(0, 2), 16);
  const g = parseInt(h.slice(2, 4), 16);
  const b = parseInt(h.slice(4, 6), 16);
  return (r * 299 + g * 587 + b * 114) / 1000 > 230;
}
