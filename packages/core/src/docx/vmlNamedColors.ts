/**
 * Supported VML named colors mapped to bare uppercase 6-digit RGB hex.
 *
 * Covers the 16 HTML 4 / VML `ST_ColorType` basic named colors plus the
 * `grey` spelling alias. Shared by VML preview rendering and VML watermark
 * parsing so both accept the same named-color vocabulary without drift.
 */
export const VML_NAMED_COLOR_HEX = {
  black: "000000",
  white: "FFFFFF",
  red: "FF0000",
  green: "008000",
  blue: "0000FF",
  yellow: "FFFF00",
  gray: "808080",
  grey: "808080",
  silver: "C0C0C0",
  maroon: "800000",
  purple: "800080",
  fuchsia: "FF00FF",
  lime: "00FF00",
  olive: "808000",
  navy: "000080",
  teal: "008080",
  aqua: "00FFFF",
} as const satisfies Record<string, string>;

const VML_NAMED_COLOR_MAP = new Map(Object.entries(VML_NAMED_COLOR_HEX));

/**
 * Resolve a VML named color (case-insensitive, surrounding whitespace ignored)
 * to its bare uppercase 6-digit RGB hex value, or `undefined` if unsupported.
 */
export const resolveVmlNamedColor = (value: string): string | undefined =>
  VML_NAMED_COLOR_MAP.get(value.trim().toLowerCase());

/**
 * Whether `value` is a supported VML named color (case-insensitive,
 * surrounding whitespace ignored).
 */
export const isSupportedVmlNamedColor = (value: string): boolean =>
  VML_NAMED_COLOR_MAP.has(value.trim().toLowerCase());
