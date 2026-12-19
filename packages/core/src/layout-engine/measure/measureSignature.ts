/**
 * What a measure lays out, as a string a painter can compare.
 *
 * A painter that keeps already painted content while its signature is
 * unchanged must sign the measured lines the content is painted from, not
 * only the placed geometry. Re-measuring after a font face loads can move a
 * line break or change a line width while every fragment keeps its place
 * and size: a fixed-size text box rewraps inside the same box, and a
 * paragraph can break at other characters over the same number of lines.
 */

import type {
  Fragment,
  Measure,
  MeasuredLine,
  TableMeasure,
  TableRowMeasure,
} from "../types";

type LineFieldValue = string | number | boolean | undefined;

/**
 * Every field of a measured line, read for the signature. The painter draws
 * from each of them, so the mapped type requires a reader for every key: a
 * field added to `MeasuredLine` fails to compile here until it is signed.
 */
const LINE_FIELD_READERS: {
  readonly [Key in keyof MeasuredLine]-?: (
    line: MeasuredLine,
  ) => LineFieldValue;
} = {
  fromRun: (line) => line.fromRun,
  fromChar: (line) => line.fromChar,
  toRun: (line) => line.toRun,
  toChar: (line) => line.toChar,
  width: (line) => line.width,
  hangingPunctuationWidth: (line) => line.hangingPunctuationWidth,
  ascent: (line) => line.ascent,
  descent: (line) => line.descent,
  lineHeight: (line) => line.lineHeight,
  textHeight: (line) => line.textHeight,
  characterFillBand: (line) =>
    line.characterFillBand &&
    `${line.characterFillBand.topPx}/${line.characterFillBand.heightPx}`,
  justificationPaint: (line) =>
    line.justificationPaint &&
    `${line.justificationPaint.type}/${line.justificationPaint.contractionPx}`,
  leftOffset: (line) => line.leftOffset,
  rightOffset: (line) => line.rightOffset,
  floatSkipBefore: (line) => line.floatSkipBefore,
  discretionaryHyphen: (line) => line.discretionaryHyphen?.runIndex,
  renderedPageBreakBefore: (line) => line.renderedPageBreakBefore,
  fieldText: (line) =>
    line.fieldText &&
    JSON.stringify(
      [...line.fieldText].map(([runIndex, text]) => [
        runIndex,
        text.type,
        text.type === "fixed" ? text.text : text.measureText,
      ]),
    ),
};

const LINE_READERS = Object.values(LINE_FIELD_READERS);

function appendLines(
  lines: readonly MeasuredLine[],
  from: number,
  to: number,
  parts: string[],
): void {
  const end = Math.min(to, lines.length);
  for (let index = Math.max(0, from); index < end; index++) {
    const line = lines[index]!; // SAFETY: from <= index < min(to, lines.length)
    let signature = "l";
    for (const read of LINE_READERS) {
      signature += `,${String(read(line) ?? "")}`;
    }
    parts.push(signature);
  }
}

function appendRow(row: TableRowMeasure, parts: string[]): void {
  parts.push(`r${row.height}`);
  for (const cell of row.cells) {
    parts.push(
      `c${cell.width},${cell.height},${cell.colSpan ?? ""},${cell.rowSpan ?? ""}`,
    );
    for (const measure of cell.blocks) {
      appendMeasure(measure, parts);
    }
  }
}

function appendTable(measure: TableMeasure, parts: string[]): void {
  parts.push(
    `t${measure.totalWidth},${measure.totalHeight},${measure.bandSkipBefore ?? ""},${measure.columnWidths.join(" ")}`,
  );
}

function appendRows(
  measure: TableMeasure,
  from: number,
  to: number,
  parts: string[],
): void {
  const end = Math.min(to, measure.rows.length);
  for (let index = Math.max(0, from); index < end; index++) {
    appendRow(measure.rows[index]!, parts); // SAFETY: from <= index < min(to, rows.length)
  }
}

function appendMeasure(measure: Measure, parts: string[]): void {
  switch (measure.kind) {
    case "paragraph":
      parts.push(`p${measure.totalHeight}`);
      appendLines(measure.lines, 0, measure.lines.length, parts);
      return;
    case "table":
      appendTable(measure, parts);
      appendRows(measure, 0, measure.rows.length, parts);
      return;
    case "textBox":
      parts.push(`x${measure.width},${measure.height}`);
      for (const inner of measure.innerMeasures) {
        appendMeasure(inner, parts);
      }
      return;
    case "image":
      parts.push(
        `i${measure.width},${measure.height},${measure.bandSkipBefore ?? ""}`,
      );
      return;
    case "sectionBreak":
    case "pageBreak":
    case "columnBreak":
      parts.push(measure.kind);
      return;
    default: {
      const unhandled: never = measure;
      throw new TypeError(`Unhandled measure ${String(unhandled)}`);
    }
  }
}

/** The signature of a whole measure, nested content included. */
export function measureSignature(measure: Measure): string {
  const parts: string[] = [];
  appendMeasure(measure, parts);
  return parts.join(";");
}

/**
 * Where the rows a repeated header paints end: a header cell that spans down
 * into the body is repainted as tall as every row it spans.
 */
function repeatedHeaderRowsEnd(
  measure: TableMeasure,
  headerRowCount: number,
): number {
  let end = headerRowCount;
  for (let index = 0; index < headerRowCount; index++) {
    for (const cell of measure.rows[index]?.cells ?? []) {
      end = Math.max(end, index + (cell.rowSpan ?? 1));
    }
  }
  return end;
}

/**
 * The signature of the part of `measure` that `fragment` paints: the lines
 * of a paragraph fragment, the rows of a table fragment (with any repeated
 * header rows), or the whole measure of a text box or an image.
 */
export function fragmentMeasureSignature(
  fragment: Fragment,
  measure: Measure,
): string {
  const parts: string[] = [];
  if (fragment.kind === "paragraph" && measure.kind === "paragraph") {
    appendLines(measure.lines, fragment.fromLine, fragment.toLine, parts);
  } else if (fragment.kind === "table" && measure.kind === "table") {
    appendTable(measure, parts);
    appendRows(
      measure,
      0,
      repeatedHeaderRowsEnd(measure, fragment.headerRowCount ?? 0),
      parts,
    );
    appendRows(measure, fragment.fromRow, fragment.toRow, parts);
  } else {
    appendMeasure(measure, parts);
  }
  return parts.join(";");
}
