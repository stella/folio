/**
 * How a `folio fill` table fits its text width. Words are measured in the
 * font the template's styles give the cell text; every column is at least as
 * wide as its longest word plus its cell margins; the margins narrow before
 * a word has to break; and a table whose words cannot fit even then says so.
 */

import { type MeasuredFont, measureText } from "./cli-fonts";
import { maxOf } from "./extremes";
import {
  childElements,
  isW,
  localNameOf,
  wAttribute,
  type XmlElement,
} from "./ooxml-package";

/** The theme's body and heading Latin typefaces. */
export type ThemeFonts = { minor?: string; major?: string };

/** The run properties a style states that change how wide its text sets. */
export type RunLook = {
  family?: string;
  halfPoints?: number;
  bold?: boolean;
  italic?: boolean;
  caps?: boolean;
};

/** A cell's resolved text font. */
export type CellFont = MeasuredFont & { caps: boolean };

/** The conditional formats of a table style that can change a cell's font. */
export type TableRegion = "firstRow" | "lastRow" | "firstCol" | "lastCol";

/** The default left and right cell margins, when no style states any. */
export const DEFAULT_CELL_MARGIN = 108;
/** The narrowest left or right cell margin a fill table is given: 1 mm. */
export const MIN_CELL_MARGIN = 57;
/** Room for kerning and rounding a reader may lay a word out with. */
const WORD_SLACK = 1.02;
const WORD_SLACK_TWIPS = 10;
/** Longer words, as average characters, break inside a cell rather than widen its column. */
const MAX_WORD_CHARACTERS = 24;

const childNamed = (
  element: XmlElement | undefined,
  name: string,
): XmlElement | undefined =>
  childElements(element ?? {}).find((child) => isW(child, name));

const isOn = (element: XmlElement): boolean => {
  const value = wAttribute(element, "val");
  return value === undefined || !["0", "false", "off"].includes(value);
};

/** The Latin typefaces of a theme part's font scheme. */
export const themeFontsOf = (theme: XmlElement | null): ThemeFonts => {
  const named = (element: XmlElement | undefined, name: string) =>
    childElements(element ?? {}).find(
      (child) => localNameOf(child.name ?? "") === name,
    );
  const scheme = named(
    named(theme ?? undefined, "themeElements"),
    "fontScheme",
  );
  const latin = (slot: string): string | undefined => {
    const typeface = named(named(scheme, slot), "latin")?.attributes?.[
      "typeface"
    ];
    return typeface === undefined || typeface === ""
      ? undefined
      : String(typeface);
  };
  const fonts: ThemeFonts = {};
  const minor = latin("minorFont");
  const major = latin("majorFont");
  if (minor !== undefined) fonts.minor = minor;
  if (major !== undefined) fonts.major = major;
  return fonts;
};

/** What one `w:rPr` states about its text's width. */
export const runLookIn = (
  runProperties: XmlElement | undefined,
  theme: ThemeFonts,
): RunLook => {
  const look: RunLook = {};
  const fonts = childNamed(runProperties, "rFonts");
  if (fonts !== undefined) {
    const themed =
      wAttribute(fonts, "asciiTheme") ?? wAttribute(fonts, "hAnsiTheme");
    const themeFamily = themed?.startsWith("major") ? theme.major : theme.minor;
    const family =
      wAttribute(fonts, "ascii") ??
      wAttribute(fonts, "hAnsi") ??
      (themed === undefined ? undefined : themeFamily);
    if (family !== undefined && family !== "") look.family = family;
  }
  const size = Number(wAttribute(childNamed(runProperties, "sz") ?? {}, "val"));
  if (Number.isFinite(size) && size > 0) look.halfPoints = size;
  for (const [flag, name] of [
    ["bold", "b"],
    ["italic", "i"],
    ["caps", "caps"],
  ] as const) {
    const element = childNamed(runProperties, name);
    if (element !== undefined) look[flag] = isOn(element);
  }
  return look;
};

/** `over` laid on `under`: what `over` states wins. */
export const overRunLook = (under: RunLook, over: RunLook): RunLook => ({
  ...under,
  ...over,
});

/** A style's own entry and every style it is based on, nearest first. */
const styleChain = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string | undefined,
): XmlElement[] => {
  const chain: XmlElement[] = [];
  const seen = new Set<string>();
  let current = id;
  while (current !== undefined && !seen.has(current)) {
    seen.add(current);
    const style = byId.get(current);
    if (style === undefined) break;
    chain.push(style);
    const basedOn = childNamed(style, "basedOn");
    current = basedOn === undefined ? undefined : wAttribute(basedOn, "val");
  }
  return chain;
};

/** The run look a style gives its text, its base styles' included. */
export const styleRunLook = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string | undefined,
  theme: ThemeFonts,
): RunLook => {
  let look: RunLook = {};
  for (const style of styleChain(byId, id).toReversed())
    look = overRunLook(look, runLookIn(childNamed(style, "rPr"), theme));
  return look;
};

/** The run look a table style's conditional format for `region` adds. */
export const tableRegionRunLook = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string | undefined,
  region: TableRegion,
  theme: ThemeFonts,
): RunLook => {
  let look: RunLook = {};
  for (const style of styleChain(byId, id).toReversed()) {
    const conditional = childElements(style).find(
      (child) =>
        isW(child, "tblStylePr") && wAttribute(child, "type") === region,
    );
    if (conditional !== undefined)
      look = overRunLook(
        look,
        runLookIn(childNamed(conditional, "rPr"), theme),
      );
  }
  return look;
};

/** The left and right cell margin a table style states, its base styles' included. */
export const tableStyleCellMargin = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string | undefined,
): number | undefined => {
  for (const style of styleChain(byId, id)) {
    const margins = childNamed(childNamed(style, "tblPr"), "tblCellMar");
    if (margins === undefined) continue;
    const sides = ["left", "start", "right", "end"].flatMap((side) => {
      const element = childNamed(margins, side);
      const type =
        element === undefined ? undefined : wAttribute(element, "type");
      const width = Number(wAttribute(element ?? {}, "w"));
      return element !== undefined &&
        (type === undefined || type === "dxa") &&
        Number.isFinite(width) &&
        width >= 0
        ? [width]
        : [];
    });
    if (sides.length > 0) return maxOf(sides);
  }
  return undefined;
};

/** A cell font from a resolved look, with the format's defaults for what none states. */
export const cellFontOf = (look: RunLook, halfPoints: number): CellFont => ({
  family: look.family ?? "Times New Roman",
  halfPoints: look.halfPoints ?? halfPoints,
  bold: look.bold ?? false,
  italic: look.italic ?? false,
  caps: look.caps ?? false,
});

type InlineRun = { text: string; bold?: boolean; italic?: boolean };

/** One line of a cell, as words measured in twentieths of a point, and the space between them. */
export type MeasuredLine = { words: number[]; space: number };

/** A word's width in its cell's font, with room for a reader's rounding. */
const wordWidth = (text: string, font: CellFont): number =>
  measureText(font.caps ? text.toUpperCase() : text, font) * WORD_SLACK +
  WORD_SLACK_TWIPS;

/** The lines of a cell's text, each a list of measured words. */
export const measureCell = (
  runs: readonly InlineRun[],
  font: CellFont,
): { lines: MeasuredLine[]; texts: string[] } => {
  const space = measureText(" ", font);
  const lines: MeasuredLine[] = [{ words: [], space }];
  const texts: string[] = [];
  let width = 0;
  let text = "";
  const close = () => {
    if (text === "") return;
    lines.at(-1)?.words.push(width);
    texts.push(text);
    width = 0;
    text = "";
  };
  for (const run of runs) {
    const runFont: CellFont = {
      ...font,
      bold: font.bold || run.bold === true,
      italic: font.italic || run.italic === true,
    };
    for (const piece of run.text.split(/(\s+)/u)) {
      if (piece === "") continue;
      if (/\s/u.test(piece)) {
        close();
        for (const _ of piece.matchAll(/\n/gu))
          lines.push({ words: [], space });
        continue;
      }
      width += wordWidth(piece, runFont);
      text += piece;
    }
  }
  close();
  return { lines, texts };
};

/** A line's width set on one line. */
export const lineWidth = ({ words, space }: MeasuredLine): number =>
  words.reduce((sum, word) => sum + word, 0) +
  Math.max(0, words.length - 1) * space;

/** How many lines a cell's text takes at `width`, words breaking only when wider. */
export const lineCount = (
  lines: readonly MeasuredLine[],
  width: number,
): number => {
  let count = 0;
  for (const { words, space } of lines) {
    let used = 0;
    let wrapped = 1;
    for (const word of words) {
      if (used > 0 && used + space + word > width) {
        wrapped += 1;
        used = 0;
      }
      if (word > width) {
        const broken = Math.ceil(word / Math.max(width, 1));
        wrapped += broken - 1;
        used = word - (broken - 1) * width;
      } else {
        used = used === 0 ? word : used + space + word;
      }
    }
    count += wrapped;
  }
  return Math.max(count, 1);
};

/** What one column needs, in twentieths of a point, without its margins. */
export type ColumnNeed = {
  /** Its longest word. */
  word: number;
  /** Its longest line set unbroken. */
  line: number;
};

export type TableFit = {
  /** Column widths, margins included, summing to the available width. */
  widths: number[];
  /** The left and right cell margin the widths leave room for. */
  margin: number;
  /** Whether every longest word fits its column. */
  fits: boolean;
};

const total = (values: readonly number[]): number =>
  values.reduce((sum, value) => sum + value, 0);

/** Shares of `available`, with every column held at least at its minimum. */
const sharesAboveMinima = (
  shares: readonly number[],
  minima: readonly number[],
  available: number,
): number[] => {
  const held = new Set<number>();
  let widths: number[] = [];
  for (let round = 0; round <= shares.length; round += 1) {
    const room = available - total(minima.filter((_, i) => held.has(i)));
    const free = total(shares.filter((_, i) => !held.has(i)));
    widths = shares.map((share, i) =>
      held.has(i) ? (minima[i] ?? 0) : (room * share) / free,
    );
    const below = widths.flatMap((width, i) =>
      !held.has(i) && width < (minima[i] ?? 0) ? [i] : [],
    );
    if (below.length === 0) break;
    for (const i of below) held.add(i);
  }
  return widths;
};

/**
 * Column widths, in twentieths of a point, that sum to `available`. Every
 * column gets room for its longest word and its two cell margins; when the
 * words need more than the width, the margins narrow down to
 * {@link MIN_CELL_MARGIN} first. The rest of the width follows the stated
 * relative widths, or else (as browsers lay out automatic tables) how much
 * more room each column's longest line wants.
 */
export const fitTableColumns = (
  needs: readonly ColumnNeed[],
  available: number,
  margin: number = DEFAULT_CELL_MARGIN,
  relative?: readonly number[],
): TableFit => {
  const columns = Math.max(needs.length, 1);
  const words = total(needs.map(({ word }) => word));
  const floor = Math.min(margin, MIN_CELL_MARGIN);
  let fitted = margin;
  let fits = true;
  if (words + 2 * margin * columns > available) {
    fitted = Math.floor((available - words) / (2 * columns));
    if (fitted < floor) {
      fitted = floor;
      fits = false;
    }
  }
  const minima = needs.map(({ word }) => word + 2 * fitted);
  const maxima = needs.map(
    ({ word, line }) => Math.max(word, line) + 2 * fitted,
  );
  const minimum = total(minima);
  const maximum = total(maxima);
  let widths: number[];
  if (minimum >= available) {
    widths = minima.map((width) => (available * width) / minimum);
  } else if (relative?.length === needs.length) {
    widths = sharesAboveMinima(relative, minima, available);
  } else if (maximum <= available) {
    widths = maxima.map((width) => (available * width) / maximum);
  } else {
    widths = minima.map(
      (width, i) =>
        width +
        ((available - minimum) * ((maxima[i] ?? width) - width)) /
          (maximum - minimum),
    );
  }
  const rounded = widths.map((width) => Math.max(1, Math.floor(width)));
  const widest = rounded.indexOf(maxOf(rounded));
  rounded[widest] = (rounded[widest] ?? 0) + available - total(rounded);
  return { widths: rounded, margin: fitted, fits };
};

/** The width past which a word breaks inside its cell rather than widen its column. */
export const longestUnbrokenWord = (font: CellFont): number =>
  MAX_WORD_CHARACTERS * font.halfPoints * 5;
