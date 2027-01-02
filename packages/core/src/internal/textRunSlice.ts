import type { FieldRun, ShownEnd, TextRun } from "../layout-engine/types";

/** A text run with the marker's end it shows, when several runs paint one value; each has the whole range. */
export type PreviewTextRun = TextRun & {
  shownEnd?: ShownEnd;
  /** The field whose result the run shows, and where its text starts in it. */
  field?: { readonly run: FieldRun; readonly from: number };
};

/** Whether a run's text stands in place of something it has no character in common with. */
export const isValueRun = ({
  templatePreview,
  field,
}: PreviewTextRun): boolean =>
  templatePreview !== undefined || field !== undefined;

/** The one end of its marker that a value's pieces on a line show, or undefined for both and neither. */
export const onlyEndShown = (
  shown: readonly (string | undefined)[],
): "start" | "end" | undefined => {
  const isStart = shown.some((end) => end === undefined || end === "start");
  const isEnd = shown.some((end) => end === undefined || end === "end");
  if (isStart === isEnd) return undefined;
  return isStart ? "start" : "end";
};

/**
 * The position of a character of a run's text. A value painted in place of its
 * marker has no character in common with it, so a place inside the value is
 * one of the marker's ends: the end a stretch beginning (`start`) or closing
 * (`end`) there covers.
 */
export const textRunPositionAt = (
  run: PreviewTextRun & { pmStart: number },
  char: number,
  edge: "start" | "end",
): number => {
  const { text, pmStart, pmEnd } = run;
  const end = pmEnd ?? pmStart + text.length;
  if (!isValueRun(run)) return Math.min(pmStart + char, end);
  if (char <= 0) return pmStart;
  if (char >= text.length) return end;
  return edge === "start" ? pmStart : end;
};

type ShownEndOptions = {
  length: number;
  from: number;
  to: number;
  /** What the text shows itself, when it is already a piece of a value. */
  shownEnd?: ShownEnd | undefined;
};

/** Which end of a value a stretch of its text shows, or undefined for both. */
export const shownEndOf = ({
  length,
  from,
  to,
  shownEnd,
}: ShownEndOptions): ShownEnd | undefined => {
  const showsStart =
    from <= 0 && (shownEnd === undefined || shownEnd === "start");
  const showsEnd =
    to >= length && (shownEnd === undefined || shownEnd === "end");
  if (showsStart) return showsEnd ? undefined : "start";
  return showsEnd ? "end" : "none";
};

/** A stretch of a text run, with the positions it stands for. */
export const sliceTextRun = (
  run: PreviewTextRun,
  from: number,
  to: number,
): PreviewTextRun => {
  if (from <= 0 && to >= run.text.length) return run;
  const { shownEnd: _whole, ...rest } = run;
  const { pmStart } = run;
  const shownEnd = isValueRun(run)
    ? shownEndOf({
        length: run.text.length,
        from,
        to,
        shownEnd: run.shownEnd,
      })
    : undefined;
  return {
    ...rest,
    text: run.text.slice(from, to),
    ...(shownEnd === undefined ? {} : { shownEnd }),
    ...(run.field === undefined
      ? {}
      : { field: { run: run.field.run, from: run.field.from + from } }),
    ...(pmStart === undefined
      ? {}
      : {
          pmStart: textRunPositionAt({ ...run, pmStart }, from, "start"),
          pmEnd:
            to >= run.text.length && run.pmEnd !== undefined
              ? run.pmEnd
              : textRunPositionAt({ ...run, pmStart }, to, "end"),
        }),
  };
};
