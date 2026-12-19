import { isOoxmlSymbolCharacter } from "@stll/docx-core/model";

const SYMBOL_BULLET_MAP: ReadonlyMap<number, string> = new Map([
  [0x00_b7, "\u2022"],
  [0x00_6f, "\u25cb"],
  [0x00_a7, "\u25a0"],
  [0x00_fc, "\u2713"],
  [0x00_6e, "\u25a0"],
  [0x00_71, "\u25cb"],
  [0x00_75, "\u25c6"],
  [0x00_76, "\u2756"],
  [0x00_a8, "\u2713"],
  [0x00_fb, "\u2713"],
  [0x00_fe, "\u2713"],
  [0xf0_b7, "\u2022"],
  [0xf0_6e, "\u25a0"],
  [0xf0_6f, "\u25cb"],
  [0xf0_a7, "\u25a0"],
  [0xf0_fc, "\u2713"],
  [0x20_22, "\u2022"],
  [0x25_cf, "\u25cf"],
  [0x25_cb, "\u25cb"],
  [0x25_a0, "\u25a0"],
  [0x25_a1, "\u25a1"],
  [0x25_c6, "\u25c6"],
  [0x25_c7, "\u25c7"],
  [0x20_13, "\u2013"],
  [0x20_14, "\u2014"],
  [0x00_3e, ">"],
  [0x00_2d, "-"],
]);

const SYMBOL_FONT_NAMES: ReadonlySet<string> = new Set([
  "symbol",
  "wingdings",
  "wingdings 2",
  "wingdings 3",
  "webdings",
]);

const SYMBOL_DISPLAY_TWIN_CODES: ReadonlyMap<
  string,
  ReadonlySet<number>
> = new Map([
  ["symbol", new Set([0xf0_b7])],
  ["wingdings", new Set([0xf0_6e, 0xf0_a7, 0xf0_fc])],
]);

const SYMBOL_EMPTY_SQUARE_CODES: ReadonlyMap<
  string,
  ReadonlySet<number>
> = new Map([
  ["wingdings", new Set([0x00_6f, 0xf0_6f, 0x00_a8, 0xf0_a8])],
  ["wingdings 2", new Set([0x00_a3, 0xf0_a3])],
]);

const SYMBOL_SPACE_QUAD_BY_FONT: ReadonlyMap<string, string> = new Map([
  ["wingdings", "\u2001"],
  ["wingdings 2", "\u2001"],
  ["wingdings 3", "\u2001"],
  ["webdings", "\u2000"],
]);

const SYMBOL_SPACE_CODE_POINTS: ReadonlySet<number> = new Set([
  0x00_20, 0xf0_20,
]);

const SYMBOL_SPACE_PATTERN = /[ \uF020]/gu;

export const isOoxmlSymbolFont = (font: string): boolean =>
  SYMBOL_FONT_NAMES.has(font.trim().toLowerCase());

export const lookupOoxmlSymbolUnicodeTwin = (
  codePoint: number,
): string | undefined => SYMBOL_BULLET_MAP.get(codePoint);

export const decodeOoxmlSymbolCharacter = (value: string): string | null =>
  isOoxmlSymbolCharacter(value)
    ? String.fromCodePoint(Number.parseInt(value, 16))
    : null;

export const displayOoxmlSymbolText = (
  font: string | undefined,
  text: string,
): string => {
  if (!font) {
    return text;
  }
  const normalizedFont = font.trim().toLowerCase();
  const spaceQuad = SYMBOL_SPACE_QUAD_BY_FONT.get(normalizedFont);
  if (spaceQuad === undefined) {
    return text;
  }
  const spaced = text.replace(SYMBOL_SPACE_PATTERN, spaceQuad);
  const squares = SYMBOL_EMPTY_SQUARE_CODES.get(normalizedFont);
  // Only private-use codes in ordinary text are unambiguous. Keep Latin
  // letters intact even when the run inherits a symbol face.
  return squares
    ? spaced.replace(/[\uF000-\uF0FF]/gu, (char) =>
        squares.has(char.charCodeAt(0)) ? "\u25fb" : char,
      )
    : spaced;
};

export const displayOoxmlSymbolCharacter = (
  font: string,
  value: string,
): string | null => {
  if (!isOoxmlSymbolCharacter(value)) return null;
  const codePoint = Number.parseInt(value, 16);
  const normalizedFont = font.trim().toLowerCase();
  if (SYMBOL_SPACE_CODE_POINTS.has(codePoint)) {
    const spaceQuad = SYMBOL_SPACE_QUAD_BY_FONT.get(normalizedFont);
    if (spaceQuad !== undefined) {
      return spaceQuad;
    }
  }
  // These boxes are empty in their authored faces. The same bytes in other
  // symbol encodings can mean different glyphs, so keep them out of the
  // bullet map.
  if (SYMBOL_EMPTY_SQUARE_CODES.get(normalizedFont)?.has(codePoint)) {
    return "\u25fb";
  }
  const displayTwinCodes = SYMBOL_DISPLAY_TWIN_CODES.get(normalizedFont);
  if (!displayTwinCodes?.has(codePoint)) {
    return decodeOoxmlSymbolCharacter(value);
  }
  return (
    lookupOoxmlSymbolUnicodeTwin(codePoint) ?? decodeOoxmlSymbolCharacter(value)
  );
};
