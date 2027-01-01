/**
 * A field whose text is settled when it is measured is laid out as a text run
 * of that text, so it breaks where the same text in a plain run breaks. The
 * paragraph keeps the field as one run: a line's range counts it as one
 * character, and the line carries the piece of its text it shows.
 *
 * A field that shows each page's own text stays one box, as its lines on one
 * page need not be those on another; so do a checkbox, an empty result and
 * the blank results of a paragraph that shows nothing else.
 */
import { shownEndOf } from "../../internal/textRunSlice";
import type {
  FieldTextValues,
  MeasuredFieldText,
  MeasuredLine,
  ParagraphBlock,
} from "../types";
import {
  isEmptyTextRun,
  isFieldRun,
  isTextRun,
  measuredFieldText,
} from "./paragraphMeasureShared";

/** `block` with each such field as text; `block` itself when it has none. */
export const fixedFieldsAsText = (
  block: ParagraphBlock,
  fieldValues: FieldTextValues,
): ParagraphBlock => {
  let runs: ParagraphBlock["runs"] | undefined;
  for (const [index, run] of block.runs.entries()) {
    if (!isFieldRun(run) || run.resultShape === "checkbox") continue;
    const measured = measuredFieldText(run, fieldValues);
    if (measured.type !== "fixed" || measured.text === "") continue;
    runs ??= block.runs.slice();
    runs[index] = { ...run, kind: "text", text: measured.text };
  }
  return runs === undefined ||
    runs.every((run) => isTextRun(run) && isEmptyTextRun(run))
    ? block
    : { ...block, runs };
};

type AddFieldTextOptions = {
  block: ParagraphBlock;
  /** `block` as it was measured, from {@link fixedFieldsAsText}. */
  shown: ParagraphBlock;
  fieldValues: FieldTextValues;
};

/**
 * Give a line of `shown` the text of `block`'s fields on it, and a range that
 * counts each of them as one character.
 */
export const addFieldText = (
  line: MeasuredLine,
  { block, shown, fieldValues }: AddFieldTextOptions,
): void => {
  const fieldText = new Map<number, MeasuredFieldText>();
  const opening = shown.runs[line.fromRun];
  if (
    block.runs[line.fromRun]?.kind === "field" &&
    opening?.kind === "text" &&
    line.fromChar >= opening.text.length &&
    line.toRun > line.fromRun
  ) {
    // The line before ended with the last of this field.
    line.fromRun += 1;
    line.fromChar = 0;
  }
  const { fromRun, fromChar, toRun, toChar } = line;
  for (let index = fromRun; index <= toRun; index += 1) {
    const run = block.runs[index];
    const asText = shown.runs[index];
    if (run === undefined || !isFieldRun(run)) continue;
    if (asText === undefined || !isTextRun(asText)) {
      fieldText.set(index, measuredFieldText(run, fieldValues));
      continue;
    }
    const { text } = asText;
    const from = index === fromRun ? fromChar : 0;
    const to = index === toRun ? toChar : text.length;
    const shownEnd = shownEndOf({ length: text.length, from, to });
    fieldText.set(index, {
      type: "fixed",
      text: text.slice(from, to),
      ...(shownEnd === undefined ? {} : { piece: { from, shownEnd } }),
    });
    if (index === fromRun) line.fromChar = 0;
    if (index === toRun) line.toChar = 1;
  }
  if (fieldText.size > 0) line.fieldText = fieldText;
};

/** A field's text from the pieces its lines show, taken in line order. */
export const joinFieldPiece = (
  before: MeasuredFieldText | undefined,
  next: MeasuredFieldText,
): MeasuredFieldText =>
  next.type === "fixed" && next.piece !== undefined
    ? {
        type: "fixed",
        text: (before?.type === "fixed" ? before.text : "") + next.text,
      }
    : next;
