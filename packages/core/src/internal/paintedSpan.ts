import { readPaintedEnd, readPaintedStart } from "../utils/paintedPositions";
import { TEMPLATE_PREVIEW_RUN_CLASS } from "./templatePreviewRunClass";
import { onlyEndShown } from "./textRunSlice";

/** Whether a span paints a field result or a template value: a place in it is one of its ends. */
export const isPaintedAsOnePiece = (
  span: HTMLElement,
  textLength: number,
): boolean => {
  if (
    span.classList.contains(TEMPLATE_PREVIEW_RUN_CLASS) ||
    span.dataset["shownEnd"] !== undefined
  )
    return true;
  const start = readPaintedStart(span);
  const end = readPaintedEnd(span);
  return (
    textLength > 1 &&
    start !== undefined &&
    end !== undefined &&
    end - start === 1
  );
};

/** Whether the caret at a position stands in a span; of a value in several, the first or the last. */
export const spanHoldsCaret = (
  span: HTMLElement,
  pmPosition: number,
): boolean => {
  const start = readPaintedStart(span) ?? Number.NaN;
  const end = readPaintedEnd(span) ?? Number.NaN;
  if (!(pmPosition >= start && pmPosition <= end)) return false;
  const shown = span.dataset["shownEnd"];
  if (shown === undefined) return true;
  return shown === (pmPosition === start ? "start" : "end");
};

/** What a line shows of the value a span paints: its spans, and the marker's end if it is only one. */
export const valueOnLine = (span: HTMLElement) => {
  const start = readPaintedStart(span);
  const painted = span
    .closest(".layout-line")
    ?.querySelectorAll<HTMLElement>(
      `.${TEMPLATE_PREVIEW_RUN_CLASS}, [data-shown-end]`,
    );
  const beside = Array.from(painted ?? []).filter(
    (piece) => readPaintedStart(piece) === start,
  );
  const pieces = beside.includes(span) ? beside : [span];
  return {
    pieces,
    onlyEnd: onlyEndShown(pieces.map(({ dataset }) => dataset["shownEnd"])),
  };
};

/** The end of its value a span shows. */
const shownEndPosition = (span: HTMLElement): number | undefined => {
  switch (span.dataset["shownEnd"]) {
    case "start":
      return readPaintedStart(span);
    case "end":
      return readPaintedEnd(span);
    default:
      return undefined;
  }
};

/**
 * The first and last positions a caret can take in a span; of a value in
 * several spans only the end this one shows, and none in its middle.
 */
export const spanEdges = (
  span: HTMLElement,
): { start: number; end: number } | undefined => {
  const start = readPaintedStart(span);
  const end = readPaintedEnd(span);
  if (start === undefined || end === undefined) return undefined;
  if (span.dataset["shownEnd"] === undefined) return { start, end };
  const shownEnd = shownEndPosition(span);
  return shownEnd === undefined
    ? undefined
    : { start: shownEnd, end: shownEnd };
};

/** The end of a span on the side of it the pointer is. */
export const positionBesideSpan = (
  span: HTMLElement,
  clientX: number,
): number => {
  const shownEnd = shownEndPosition(span);
  if (shownEnd !== undefined) return shownEnd;
  const end =
    clientX < span.getBoundingClientRect().left
      ? readPaintedStart(span)
      : readPaintedEnd(span);
  return end ?? Number.NaN;
};

/** Where a position stands in the text a span paints, whose ends are the span's ends. */
export const spanTextOffset = (
  span: HTMLElement,
  pmPosition: number,
  textLength: number,
): number => {
  const pmStart = readPaintedStart(span) ?? Number.NaN;
  const pmEnd = readPaintedEnd(span) ?? Number.NaN;
  if (pmPosition >= pmEnd) return textLength;
  if (pmEnd - pmStart === 1) return 0;
  if (isPaintedAsOnePiece(span, textLength))
    return pmPosition > pmStart ? textLength : 0;
  return Math.max(0, Math.min(textLength, pmPosition - pmStart));
};
