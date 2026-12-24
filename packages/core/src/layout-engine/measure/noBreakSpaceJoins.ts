import type { FieldTextValues, ParagraphAttrs, ParagraphBlock } from "../types";
import { isBreakAfterDash } from "./lineBreakProvider";
import {
  fieldMeasureText,
  isFieldRun,
  isTextRun,
} from "./paragraphMeasureShared";

/**
 * Spaces that touch a no-break space, read across a whole paragraph.
 *
 * A document from compatibility mode 14 on (`w:compatSetting` named
 * `compatibilityMode`, ECMA-376 Part 1, 17.15.3.4) lets a run of spaces
 * (U+0020) beside a no-break space (U+00A0) offer no line break, on either
 * side of the no-break space: "s ~§" and "a~ b" (with ~ for U+00A0) wrap as
 * one word. Earlier modes break after the space as after any other.
 *
 * The seam before the first space, the seams between the spaces and the seam
 * after the last one all close, whatever run each character is in and
 * whether a field result shows it. Only U+00A0 joins. A tab, a line break and
 * an inline object keep the break beside them, and spaces that end the
 * paragraph or stand before a line break still hang at the line end.
 *
 * From mode 15 on a hyphen or dash directly before a no-break space offers no
 * line break either. Mode 14 still breaks after the dash.
 */

export type NoBreakSpaceJoinKind = NonNullable<
  NonNullable<ParagraphAttrs["lineBreakRules"]>["noBreakSpaceJoins"]
>;

const NO_BREAK_SPACE = " ";
/** Stands for an inline object (picture, equation) in the paragraph text. */
const OBJECT = "￼";

const keepsItsBreak = (character: string | undefined): boolean =>
  character === "\t" || character === "\n" || character === OBJECT;

/**
 * The seams of `text` a no-break space closes; seam `p` lies between
 * `text[p - 1]` and `text[p]`. The two text edges never close.
 */
export function noBreakSpaceJoinSeams(
  text: string,
  joins: NoBreakSpaceJoinKind,
): Set<number> {
  const seams = new Set<number>();
  if (joins === "spacesAndDashes") {
    let space = text.indexOf(NO_BREAK_SPACE, 1);
    while (space !== -1) {
      if (isBreakAfterDash(text[space - 1] ?? "")) {
        seams.add(space);
      }
      space = text.indexOf(NO_BREAK_SPACE, space + 1);
    }
  }
  for (let index = 0; index < text.length; index += 1) {
    if (text[index] !== " ") {
      continue;
    }
    const from = index;
    while (text[index] === " ") {
      index += 1;
    }
    const before = text[from - 1];
    const after = text[index];
    if (before !== NO_BREAK_SPACE && after !== NO_BREAK_SPACE) {
      continue;
    }
    if (after === undefined || after === "\n") {
      continue;
    }
    const first = from === 0 || keepsItsBreak(before) ? from + 1 : from;
    const last = keepsItsBreak(after) ? index - 1 : index;
    for (let seam = first; seam <= last; seam += 1) {
      seams.add(seam);
    }
  }
  return seams;
}

/** Closed seams of one paragraph, addressed by run and offset in its text. */
export type NoBreakSpaceJoins = {
  /**
   * Whether the seam at `offset` of run `runIndex` is closed. Offset 0 is the
   * seam with what precedes the run, its text length the seam with what
   * follows it.
   */
  closed: (runIndex: number, offset: number) => boolean;
};

const inlineText = (
  run: ParagraphBlock["runs"][number],
  fieldValues: FieldTextValues,
): string => {
  if (isTextRun(run)) {
    return run.text ?? "";
  }
  if (isFieldRun(run)) {
    return fieldMeasureText(run, fieldValues);
  }
  switch (run.kind) {
    case "tab":
      return "\t";
    case "lineBreak":
      return "\n";
    case "renderedPageBreak":
      return "";
    default:
      return OBJECT;
  }
};

/**
 * The paragraph's closed seams, or `undefined` when its document does not
 * join spaces to a no-break space or nothing in it joins.
 */
export function paragraphNoBreakSpaceJoins(
  block: ParagraphBlock,
  fieldValues: FieldTextValues,
): NoBreakSpaceJoins | undefined {
  const joins = block.attrs?.lineBreakRules?.noBreakSpaceJoins;
  if (joins === undefined) {
    return undefined;
  }
  const starts: number[] = [];
  let text = "";
  for (const run of block.runs) {
    starts.push(text.length);
    text += inlineText(run, fieldValues);
  }
  if (!text.includes(NO_BREAK_SPACE)) {
    return undefined;
  }
  const seams = noBreakSpaceJoinSeams(text, joins);
  if (seams.size === 0) {
    return undefined;
  }
  return {
    closed: (runIndex, offset) => {
      const start = starts[runIndex];
      return start !== undefined && seams.has(start + offset);
    },
  };
}

/** `breaks` of run `runIndex` without the seams a no-break space closes. */
export const openWordBreaks = (
  breaks: number[],
  joins: NoBreakSpaceJoins | undefined,
  runIndex: number,
): number[] =>
  joins === undefined
    ? breaks
    : breaks.filter((offset) => !joins.closed(runIndex, offset));
