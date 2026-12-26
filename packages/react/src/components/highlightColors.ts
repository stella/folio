import { resolveHighlightColor } from "@stll/folio-core/utils/colorResolver";

import type { ColorPreset } from "../ui/folio-ui";

/** The format's highlight names: a document holds one of these, no other colour. */
const HIGHLIGHT_LABELS = {
  yellow: "Yellow",
  green: "Bright Green",
  cyan: "Turquoise",
  magenta: "Pink",
  blue: "Blue",
  red: "Red",
  darkBlue: "Dark Blue",
  darkCyan: "Teal",
  darkGreen: "Green",
  darkMagenta: "Violet",
  darkRed: "Dark Red",
  darkYellow: "Dark Yellow",
  darkGray: "Dark Gray",
  lightGray: "Light Gray",
  black: "Black",
  white: "White",
} as const;

const HIGHLIGHTS = Object.entries(HIGHLIGHT_LABELS).map(([name, label]) => ({
  name,
  label,
  hex: resolveHighlightColor(name).replace("#", ""),
}));

export const HIGHLIGHT_PRESETS: ColorPreset[] = HIGHLIGHTS.map(
  ({ hex, label }) => ({ label, value: hex }),
);

const channels = (hex: string): number[] =>
  [0, 2, 4].map((at) => Number.parseInt(hex.slice(at, at + 2), 16));

const distance = (left: string, right: string): number => {
  const other = channels(right);
  let sum = 0;
  for (const [index, value] of channels(left).entries()) {
    sum += (value - (other[index] ?? 0)) ** 2;
  }
  return sum;
};

/** The highlighter closest to a picked colour, which may be any colour. */
export const nearestHighlightName = (hex: string): string => {
  let [nearest] = HIGHLIGHTS;
  for (const candidate of HIGHLIGHTS) {
    if (
      nearest === undefined ||
      distance(hex, candidate.hex) < distance(hex, nearest.hex)
    ) {
      nearest = candidate;
    }
  }
  return nearest?.name ?? "yellow";
};
