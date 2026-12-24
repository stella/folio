import type {
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../types";
import { NO_WRAP_MEASURE_WIDTH } from "./measureParagraph";
import {
  fittedCornerRadius,
  keepsTextOnOneLine,
  textBoxContentInsets,
  type TextBoxContentSize,
  textBoxFrame,
} from "./textBoxGeometry";
import { layoutTextBoxContent } from "./textBoxParagraphLayout";

/**
 * How often one box's content is measured at most. Only a rounded box that
 * takes its height from its text needs a second pass: the corners inset the
 * text, narrower text can take another line, and a taller box has larger
 * corners. Each pass starts from the corners the last one called for.
 */
export const MAX_TEXT_BOX_MEASURE_PASSES = 6;

type TextBoxContentMeasurer = {
  paragraph: (block: ParagraphBlock, width: number) => ParagraphMeasure;
  table: (block: TableBlock, width: number) => TableMeasure;
};

const paragraphExtent = (
  block: ParagraphBlock,
  measure: ParagraphMeasure,
): number => {
  const indent = block.attrs?.indent;
  const left = indent?.left ?? 0;
  const right = indent?.right ?? 0;
  let extent = 0;
  for (const [lineIndex, line] of measure.lines.entries()) {
    const firstLineOffset =
      lineIndex === 0 ? (indent?.firstLine ?? 0) - (indent?.hanging ?? 0) : 0;
    const start = left + firstLineOffset;
    const end = start + line.width + right;
    extent = Math.max(extent, Math.max(0, end) - Math.min(0, start));
  }
  return extent;
};

type MeasuredContent = {
  size: TextBoxContentSize;
  innerMeasures: TextBoxMeasure["innerMeasures"];
};

const measureContent = (
  block: TextBoxBlock,
  innerWidth: number,
  measurer: TextBoxContentMeasurer,
): MeasuredContent => {
  const innerMeasures: TextBoxMeasure["innerMeasures"] = [];
  let width = 0;
  for (const content of block.content) {
    if (content.kind === "table") {
      const measure = measurer.table(content, innerWidth);
      width = Math.max(width, measure.totalWidth);
      innerMeasures.push(measure);
      continue;
    }
    const measure = measurer.paragraph(
      content,
      keepsTextOnOneLine(block) ? NO_WRAP_MEASURE_WIDTH : innerWidth,
    );
    width = Math.max(width, paragraphExtent(content, measure));
    innerMeasures.push(measure);
  }
  const height = layoutTextBoxContent(block.content, innerMeasures).totalHeight;
  return { size: { width, height }, innerMeasures };
};

/**
 * Measure a text box: its content, its size, and the insets and corner radius
 * the content was measured with. Painters read these from the measure.
 *
 * The first pass uses the smallest corners the box can have, so its corners
 * only grow from pass to pass, and the box is settled when the content calls
 * for the corners it was measured with. If the last pass still calls for
 * larger ones, the box keeps the corners of its lines: they are a little small
 * for its height, and the text still fits.
 */
export const measureTextBox = (
  block: TextBoxBlock,
  measurer: TextBoxContentMeasurer,
): TextBoxMeasure => {
  let cornerRadius = fittedCornerRadius(block, { width: 0, height: 0 });
  for (let pass = 1; ; pass += 1) {
    const { left, right } = textBoxContentInsets(block, cornerRadius);
    const innerWidth = Math.max(1, block.width - left - right);
    const { size, innerMeasures } = measureContent(block, innerWidth, measurer);
    const settledRadius = fittedCornerRadius(block, size);
    if (
      settledRadius === cornerRadius ||
      pass === MAX_TEXT_BOX_MEASURE_PASSES
    ) {
      return {
        kind: "textBox",
        ...textBoxFrame(block, size, cornerRadius),
        innerMeasures,
      };
    }
    cornerRadius = settledRadius;
  }
};
