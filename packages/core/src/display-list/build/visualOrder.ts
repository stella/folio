/**
 * The visual order of one line.
 *
 * Runs arrive in reading order, and a line that mixes directions does not
 * paint in it. The Unicode Bidirectional Algorithm (UAX #9) gives every
 * character a level; a stretch of one level is laid out in one direction, and
 * the levels order the stretches. The builder resolves both here, so a
 * `glyphRun` never spans a direction change and no backend reorders anything.
 */

import type { Run, TextRun } from "../../layout-engine/types";
import { isFloatingImageRun } from "../../layout-engine/types";
import { BIDI_DIRECTION, type Shaper } from "../../shaping/shaper";
import { maxOf } from "../../utils/extremes";
import { ordersRightToLeft } from "../../utils/scriptSegments";

/** A stretch of one run's text at one level; offsets are UTF-16 units. */
export type LevelPiece = {
  readonly start: number;
  readonly end: number;
  readonly level: number;
};

export type LineLevels = {
  /** Level of what is not text: a tab, an inline picture, an equation. */
  readonly levelOf: (runIndex: number) => number;
  /** One run's text between two offsets, split where the level changes. */
  readonly piecesOf: (
    runIndex: number,
    start: number,
    end: number,
  ) => readonly LevelPiece[];
};

/** What one run contributes to the line the algorithm reads. */
export type BidiRun = {
  readonly text: string;
  /** Controls around the run, shared by neighbours that state the same ones. */
  readonly open: string;
  readonly close: string;
};

const CONTROL = {
  embedLeftToRight: "\u202A",
  embedRightToLeft: "\u202B",
  popEmbedding: "\u202C",
  overrideLeftToRight: "\u202D",
  overrideRightToLeft: "\u202E",
  isolateLeftToRight: "\u2066",
  isolateRightToLeft: "\u2067",
  popIsolate: "\u2069",
} as const;

/** Stands for a picture or an equation: neutral, and never reordered within. */
const OBJECT_REPLACEMENT = "\uFFFC";

type DirectionalRun = Pick<TextRun, "rtl" | "bidiWrapper">;

/**
 * The direction the author stated for a run. Its own `w:rtl` comes before the
 * wrapper around it, as in the DOM painter, which writes both on one element.
 */
export const statedDirection = ({
  rtl,
  bidiWrapper,
}: DirectionalRun): "ltr" | "rtl" | undefined => {
  if (rtl !== undefined) {
    return rtl ? "rtl" : "ltr";
  }
  return bidiWrapper?.direction;
};

/**
 * The controls that say what the author stated around a run: a `w:bdo` or
 * `w:dir` wrapper, or the run's own `w:rtl`, which the DOM painter spells as a
 * `dir` attribute and so as an isolate.
 */
const controlsOf = (
  run: DirectionalRun,
  paragraphIsRtl: boolean,
): Pick<BidiRun, "open" | "close"> => {
  const stated = statedDirection(run);
  // A wrapper that states no direction keeps the one around it.
  const isRtl = stated === undefined ? paragraphIsRtl : stated === "rtl";
  switch (run.bidiWrapper?.control) {
    case "override":
      return {
        open: isRtl ? CONTROL.overrideRightToLeft : CONTROL.overrideLeftToRight,
        close: CONTROL.popEmbedding,
      };
    case "embedding":
      return {
        open: isRtl ? CONTROL.embedRightToLeft : CONTROL.embedLeftToRight,
        close: CONTROL.popEmbedding,
      };
    case undefined:
      return stated === undefined
        ? { open: "", close: "" }
        : {
            open: isRtl
              ? CONTROL.isolateRightToLeft
              : CONTROL.isolateLeftToRight,
            close: CONTROL.popIsolate,
          };
  }
};

const bidiRunOf = (
  run: Run,
  textOf: (run: Extract<Run, { kind: "text" | "field" }>) => string,
  paragraphIsRtl: boolean,
): BidiRun => {
  switch (run.kind) {
    case "text":
      return run.hidden
        ? { text: "", open: "", close: "" }
        : { text: textOf(run), ...controlsOf(run, paragraphIsRtl) };
    case "field":
      return { text: textOf(run), ...controlsOf(run, paragraphIsRtl) };
    case "tab":
      return { text: "\t", open: "", close: "" };
    case "image":
      return {
        text: isFloatingImageRun(run) ? "" : OBJECT_REPLACEMENT,
        open: "",
        close: "",
      };
    case "math":
      return { text: OBJECT_REPLACEMENT, open: "", close: "" };
    case "lineBreak":
    case "renderedPageBreak":
      return { text: "", open: "", close: "" };
    default:
      run satisfies never;
      return run;
  }
};

/** Whether any character of a line can sit at an odd level. */
const readsRightToLeft = (
  runs: readonly BidiRun[],
  paragraphIsRtl: boolean,
): boolean =>
  paragraphIsRtl ||
  runs.some(({ text, open }) => ordersRightToLeft(open + text));

export const LINE_ORDER: {
  readonly logical: "logical";
  readonly visual: "visual";
  readonly unresolved: "unresolved";
} = {
  /** Reading order is the visual order. */
  logical: "logical",
  /** The levels decide. */
  visual: "visual",
  /** The levels would decide, and the artifact that resolves them is not loaded. */
  unresolved: "unresolved",
};

export type LineOrder =
  | { readonly type: typeof LINE_ORDER.logical }
  | { readonly type: typeof LINE_ORDER.unresolved }
  | { readonly type: typeof LINE_ORDER.visual; readonly levels: LineLevels };

type ResolveLineOrderOptions = {
  readonly runs: readonly Run[];
  /** The text a run paints. */
  readonly textOf: (run: Extract<Run, { kind: "text" | "field" }>) => string;
  readonly paragraphIsRtl: boolean;
  readonly shaper: Shaper | null;
};

export const resolveLineOrder = ({
  runs,
  textOf,
  paragraphIsRtl,
  shaper,
}: ResolveLineOrderOptions): LineOrder => {
  const bidiRuns = runs.map((run) => bidiRunOf(run, textOf, paragraphIsRtl));
  if (!readsRightToLeft(bidiRuns, paragraphIsRtl)) {
    return { type: LINE_ORDER.logical };
  }
  if (shaper === null) {
    return { type: LINE_ORDER.unresolved };
  }

  let text = "";
  let codePoints = 0;
  const append = (part: string): void => {
    text += part;
    codePoints += [...part].length;
  };
  const firstCodePoints: number[] = [];
  let open = "";
  let close = "";
  for (const bidiRun of bidiRuns) {
    if (bidiRun.text.length > 0 && bidiRun.open !== open) {
      append(close);
      append(bidiRun.open);
      ({ open, close } = bidiRun);
    }
    firstCodePoints.push(codePoints);
    append(bidiRun.text);
  }
  append(close);

  const { levels } = shaper.resolveBidi({
    text,
    direction: paragraphIsRtl
      ? BIDI_DIRECTION.rightToLeft
      : BIDI_DIRECTION.leftToRight,
  });
  const paragraphLevel = paragraphIsRtl ? 1 : 0;
  const levelAt = (codePoint: number): number =>
    levels[codePoint] ?? paragraphLevel;

  return {
    type: LINE_ORDER.visual,
    levels: {
      levelOf: (runIndex) =>
        levelAt(firstCodePoints[runIndex] ?? levels.length),
      piecesOf: (runIndex, start, end) => {
        const pieces: { start: number; end: number; level: number }[] = [];
        let codePoint = firstCodePoints[runIndex] ?? levels.length;
        let offset = 0;
        for (const character of bidiRuns[runIndex]?.text ?? "") {
          if (offset >= start && offset < end) {
            const level = levelAt(codePoint);
            const last = pieces.at(-1);
            if (last?.level === level) {
              last.end = offset + character.length;
            } else {
              pieces.push({
                start: offset,
                end: offset + character.length,
                level,
              });
            }
          }
          offset += character.length;
          codePoint += 1;
        }
        return pieces;
      },
    },
  };
};

type LeveledItem = { readonly level: number; readonly widthPx: number };

/**
 * Where each item of a line starts, from the line's left edge (rule L2): from
 * the highest level down to the lowest odd one, every stretch at that level or
 * above is reversed.
 */
export const visualOffsets = (
  items: readonly LeveledItem[],
): readonly number[] => {
  const order = items.map((_, index) => index);
  const levels = items.map(({ level }) => level);
  const highest = maxOf(levels, 0);
  for (let level = highest; level > 0; level -= 1) {
    let start = 0;
    while (start < order.length) {
      let end = start;
      while (end < order.length && (levels[order[end] ?? 0] ?? 0) >= level) {
        end += 1;
      }
      if (end > start) {
        order.splice(start, end - start, ...order.slice(start, end).reverse());
      }
      start = end + 1;
    }
  }
  const offsets = items.map(() => 0);
  let xPx = 0;
  for (const index of order) {
    offsets[index] = xPx;
    xPx += items[index]?.widthPx ?? 0;
  }
  return offsets;
};

/** An odd level reads right to left. */
export const directionOfLevel = (level: number): "ltr" | "rtl" =>
  level % 2 === 1 ? "rtl" : "ltr";
