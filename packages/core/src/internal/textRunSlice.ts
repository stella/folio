import type { TextRun } from "../layout-engine/types";

/** A text run with the marker's end it shows, when several runs paint one value; each has the whole range. */
export type PreviewTextRun = TextRun & {
  templatePreviewEnd?: "start" | "end" | "none";
};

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
  { text, pmStart, pmEnd, templatePreview }: TextRun & { pmStart: number },
  char: number,
  edge: "start" | "end",
): number => {
  const end = pmEnd ?? pmStart + text.length;
  if (templatePreview === undefined) return Math.min(pmStart + char, end);
  if (char <= 0) return pmStart;
  if (char >= text.length) return end;
  return edge === "start" ? pmStart : end;
};

/** Which end of the marker a stretch of a value's text shows. */
const slicedPreviewEnd = (
  { text, templatePreviewEnd }: PreviewTextRun,
  from: number,
  to: number,
): PreviewTextRun["templatePreviewEnd"] => {
  const showsStart =
    from <= 0 &&
    (templatePreviewEnd === undefined || templatePreviewEnd === "start");
  const showsEnd =
    to >= text.length &&
    (templatePreviewEnd === undefined || templatePreviewEnd === "end");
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
  const { templatePreviewEnd: _whole, ...rest } = run;
  const { pmStart } = run;
  const templatePreviewEnd =
    run.templatePreview === undefined
      ? undefined
      : slicedPreviewEnd(run, from, to);
  return {
    ...rest,
    text: run.text.slice(from, to),
    ...(templatePreviewEnd === undefined ? {} : { templatePreviewEnd }),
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
