/**
 * Where a line may end in each run of a paragraph.
 *
 * Whether a line may end at a place depends on the text around it, not on the
 * runs that hold it, so neighbouring runs of one language are read as one text
 * and the breaks are handed back to the runs.
 */
import type {
  FieldRun,
  FieldTextValues,
  ParagraphBlock,
  TextRun,
} from "../types";
import { resolveEffectiveLineBreakPolicy } from "./effectiveLineBreakPolicy";
import { previousCodePoint } from "./lineBreakProvider";
import type { LineBreakPolicy } from "./lineBreakProvider";
import { findWordBreaks } from "./lineBreaks";
import { openWordBreaks } from "./noBreakSpaceJoins";
import type { NoBreakSpaceJoins } from "./noBreakSpaceJoins";
import {
  fieldMeasureText,
  isFieldRun,
  isTextRun,
} from "./paragraphMeasureShared";

/** Offsets in the run's shown text; its length when a line may end after it. */
export type RunWordBreaks = readonly (readonly number[])[];

type InlineStretch = {
  first: TextRun | FieldRun;
  text: string;
  parts: { runIndex: number; start: number; end: number }[];
};

type ComputeRunWordBreaksOptions = {
  block: ParagraphBlock;
  fieldValues: FieldTextValues;
  /** First character after each run, from `computeFollowingTextLeads`. */
  followingTextLeads: readonly (string | undefined)[];
  joins?: NoBreakSpaceJoins | undefined;
};

export function computeRunWordBreaks({
  block,
  fieldValues,
  followingTextLeads,
  joins,
}: ComputeRunWordBreaksOptions): RunWordBreaks {
  const runBreaks: number[][] = block.runs.map(() => []);
  let stretch: InlineStretch | undefined;

  const finishStretch = (): void => {
    if (stretch === undefined) {
      return;
    }
    const { first, text, parts } = stretch;
    stretch = undefined;
    const policy = resolveEffectiveLineBreakPolicy({
      attrs: block.attrs,
      run: { ...first, kind: "text", text },
    }).provider;
    const breaks = findWordBreaks(text, policy);
    const only = parts.length === 1 ? parts[0] : undefined;
    if (only !== undefined && followingTextLeads[only.runIndex] === undefined) {
      runBreaks[only.runIndex] = openWordBreaks(breaks, joins, only.runIndex);
      return;
    }
    let next = 0;
    for (const [position, { runIndex, start, end }] of parts.entries()) {
      const own: number[] = [];
      for (
        let offset = breaks[next];
        offset !== undefined && offset <= end;
        offset = breaks[next]
      ) {
        own.push(offset - start);
        next += 1;
      }
      const lead = followingTextLeads[runIndex];
      if (position === parts.length - 1 && lead !== undefined) {
        const length = end - start;
        if (own.at(-1) === length) {
          own.pop();
        }
        if (breaksBetween(text, lead, policy)) {
          own.push(length);
        }
      }
      runBreaks[runIndex] = openWordBreaks(own, joins, runIndex);
    }
  };

  for (const [runIndex, run] of block.runs.entries()) {
    if (!isTextRun(run) && !isFieldRun(run)) {
      finishStretch();
      continue;
    }
    const text = isTextRun(run) ? run.text : fieldMeasureText(run, fieldValues);
    if (!text) {
      continue;
    }
    if (stretch !== undefined && !sharesLanguage(stretch.first, run)) {
      finishStretch();
    }
    stretch ??= { first: run, text: "", parts: [] };
    const start = stretch.text.length;
    stretch.text += text;
    stretch.parts.push({ runIndex, start, end: stretch.text.length });
  }
  finishStretch();
  return runBreaks;
}

const sharesLanguage = (
  left: TextRun | FieldRun,
  right: TextRun | FieldRun,
): boolean =>
  (left.rtl === true) === (right.rtl === true) &&
  left.language?.val === right.language?.val &&
  left.language?.eastAsia === right.language?.eastAsia &&
  left.language?.bidi === right.language?.bidi;

/** Whether a line may end between `text` and `lead` in another language. */
const breaksBetween = (
  text: string,
  lead: string,
  policy: LineBreakPolicy,
): boolean => {
  const tail = previousCodePoint(text, text.length) ?? "";
  return findWordBreaks(tail + lead, policy).includes(tail.length);
};
