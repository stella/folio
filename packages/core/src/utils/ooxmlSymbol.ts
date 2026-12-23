import { isOoxmlSymbolCharacter } from "@stll/docx-core/model";

/**
 * Expand single-byte symbol codes into a map covering both the low-byte
 * (`0x00xx`) and OpenType Private Use Area (`0xF0xx`) forms.
 */
const symbolFontMap = (
  entries: ReadonlyArray<readonly [number, string]>,
): ReadonlyMap<number, string> => {
  const map = new Map<number, string>();
  for (const [low, glyph] of entries) {
    map.set(low, glyph);
    map.set(0xf0_00 + low, glyph);
  }
  return map;
};

type SymbolFont =
  "symbol" | "wingdings" | "wingdings 2" | "wingdings 3" | "webdings";

/**
 * Per-font bullet-picker tables, verified against each font's `post` glyph
 * names. A named symbol font consults only its own table so a code in one
 * encoding (e.g. Symbol `0x6C`–`0x77`, which are Greek letters) is never
 * misread as another font's pictograph.
 */
export const SYMBOL_BULLET_ENTRIES_BY_FONT: Readonly<
  Record<SymbolFont, ReadonlyArray<readonly [number, string]>>
> = {
  symbol: [
    [0xae, "\u2192"], // arrowright
    [0xb7, "\u2022"], // bullet
    [0xde, "\u21d2"], // arrowdblright
    [0xe0, "\u25ca"], // lozenge
  ],
  wingdings: [
    [0x6c, "\u25cf"], // circle6
    [0x6d, "\u274d"], // circleshadowdwn
    [0x6e, "\u25a0"], // square6
    [0x6f, "\u25a1"], // box3
    [0x70, "\u25a1"], // box4
    [0x71, "\u2751"], // boxshadowdwn
    [0x72, "\u2752"], // boxshadowup
    [0x73, "\u25c6"], // lozenge4
    [0x74, "\u25c6"], // lozenge6
    [0x75, "\u25c6"], // rhombus6
    [0x76, "\u2756"], // xrhombus
    [0x77, "\u25c6"], // rhombus4
    [0x9f, "\u2022"], // circle4
    [0xa1, "\u25cb"], // ring2
    [0xa7, "\u25a0"], // square4
    [0xa8, "\u25a1"], // box2
    [0xd8, "\u27a2"], // head2right
    [0xdf, "\u2190"], // barb2left
    [0xe0, "\u2192"], // barb2right
    [0xe8, "\u2794"], // barb4right
    [0xf0, "\u21e8"], // bright
    [0xfb, "\u2717"], // xmarkbld
    [0xfc, "\u2713"], // checkbld
    [0xfd, "\u2612"], // boxxmarkbld
    [0xfe, "\u2611"], // boxcheckbld
  ],
  "wingdings 2": [
    [0x9f, "\u25aa"], // square1
    [0xa1, "\u25a0"], // square5
    [0xa3, "\u25a1"], // box1
    [0xae, "\u25c6"], // rhombus5
    [0xb7, "\u25c6"], // lozenge5
  ],
  "wingdings 3": [
    [0x70, "\u25b4"], // triangleup
    [0x71, "\u25be"], // triangledwn
    [0x74, "\u25c2"], // triangleleft
    [0x75, "\u25b8"], // trianglert
    [0x76, "\u25c3"], // triangleopenleft
    [0x77, "\u25b9"], // triangleopenrt
  ],
  webdings: [
    [0x6e, "\u25cf"], // circlesolid
  ],
};

const SYMBOL_BULLET_MAP_BY_FONT: ReadonlyMap<
  string,
  ReadonlyMap<number, string>
> = new Map(
  Object.entries(SYMBOL_BULLET_ENTRIES_BY_FONT).map(([font, entries]) => [
    font,
    symbolFontMap(entries),
  ]),
);

/**
 * Fallback map used only when no symbol face is named (preserving legacy
 * default behaviour for bare `w:lvlText` codes and PUA bullets in text faces).
 */
const UNNAMED_SYMBOL_BULLET_MAP: ReadonlyMap<number, string> = new Map([
  ...symbolFontMap([
    [0xb7, "\u2022"],
    [0x6f, "\u25cb"],
    [0xa7, "\u25a0"],
    [0xfc, "\u2713"],
    [0x6e, "\u25a0"],
  ]),
  // Only the private-use form: a bare U+00D8 is the letter.
  [0xf0_d8, "\u27a2"],
  [0x00_71, "\u25cb"],
  [0x00_75, "\u25c6"],
  [0x00_76, "\u2756"],
  [0x00_a8, "\u2713"],
  [0x00_fb, "\u2713"],
  [0x00_fe, "\u2713"],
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

const SYMBOL_FONT_NAMES: ReadonlySet<string> = new Set(
  Object.keys(SYMBOL_BULLET_ENTRIES_BY_FONT),
);

const SYMBOL_DISPLAY_TWIN_CODES: ReadonlyMap<
  string,
  ReadonlySet<number>
> = new Map([
  ["symbol", new Set([0xf0_b7])],
  ["wingdings", new Set([0xf0_6e, 0xf0_a7, 0xf0_d8, 0xf0_fc])],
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
  fontName?: string,
): string | undefined => {
  if (fontName !== undefined) {
    const normalized = fontName.trim().toLowerCase();
    const fontTable = SYMBOL_BULLET_MAP_BY_FONT.get(normalized);
    if (fontTable !== undefined) {
      return fontTable.get(codePoint);
    }
  }
  return UNNAMED_SYMBOL_BULLET_MAP.get(codePoint);
};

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
    lookupOoxmlSymbolUnicodeTwin(codePoint, normalizedFont) ??
    decodeOoxmlSymbolCharacter(value)
  );
};
