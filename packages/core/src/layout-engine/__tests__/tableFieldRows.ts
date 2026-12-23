import { expect } from "bun:test";

import { DEFAULT_TEXTBOX_MARGINS } from "../types";
import type {
  FieldRun,
  FlowBlock,
  Measure,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../types";

/** Unpadded cells, so a line's place in its row is the sum of the lines above it. */
const NO_PADDING = { top: 0, right: 0, bottom: 0, left: 0 };
const CELL_WIDTH_PX = 200;
const FIELD_LINE_HEIGHT_PX = 20;

const pageField = (pmStart: number): FieldRun => ({
  kind: "field",
  fieldType: "OTHER",
  instruction: "PAGE",
  pmStart,
  fallback: "?",
});

type Measured<Block, BlockMeasure> = {
  readonly block: Block;
  readonly measure: BlockMeasure;
};

type FieldCell = Measured<TableCell, TableCellMeasure>;
export type FieldTable = Measured<TableBlock, TableMeasure>;

type FieldLineMetrics = {
  readonly lineHeight: number;
  /**
   * The line height less its glyph box (ascent + descent), split evenly above
   * and below the glyphs; negative when the glyphs overhang the line.
   */
  readonly leading: number;
};

/** A paragraph with one `PAGE` field per line, keyed by the fields' `pmStart`. */
const fieldParagraph = (
  id: string,
  pmStarts: readonly number[],
  { lineHeight, leading }: FieldLineMetrics,
): Measured<ParagraphBlock, ParagraphMeasure> => ({
  block: { kind: "paragraph", id, runs: pmStarts.map(pageField) },
  measure: {
    kind: "paragraph",
    totalHeight: lineHeight * pmStarts.length,
    lines: pmStarts.map((_pmStart, index) => ({
      fromRun: index,
      fromChar: 0,
      toRun: index,
      toChar: 1,
      width: 10,
      ascent: (lineHeight - leading) * 0.8,
      descent: (lineHeight - leading) * 0.2,
      lineHeight,
    })),
  },
});

/** An inline text box of one paragraph of fields. */
export const fieldTextBox = (
  id: string,
  pmStarts: readonly number[],
): Measured<TextBoxBlock, TextBoxMeasure> => {
  const paragraph = fieldParagraph(`${id}-p`, pmStarts, {
    lineHeight: FIELD_LINE_HEIGHT_PX,
    leading: 0,
  });
  const height = paragraph.measure.totalHeight;
  return {
    block: {
      kind: "textBox",
      id,
      width: CELL_WIDTH_PX,
      height,
      content: [paragraph.block],
    },
    measure: {
      kind: "textBox",
      width: CELL_WIDTH_PX,
      height,
      cornerRadius: 0,
      contentInsets: DEFAULT_TEXTBOX_MARGINS,
      innerMeasures: [paragraph.measure],
    },
  };
};

const blockHeight = (measure: Measure): number => {
  switch (measure.kind) {
    case "paragraph":
    case "table":
      return measure.totalHeight;
    case "textBox":
      return measure.height;
    default:
      return expect.unreachable(`no fixture height for a ${measure.kind}`);
  }
};

type FieldCellOptions = {
  readonly id: string;
  readonly pmStarts: readonly number[];
  readonly lineHeight?: number;
  readonly leading?: number;
  /** A table or text box below the paragraph. */
  readonly after?: Measured<FlowBlock, Measure>;
};

export const fieldCell = ({
  id,
  pmStarts,
  lineHeight = FIELD_LINE_HEIGHT_PX,
  leading = 0,
  after,
}: FieldCellOptions): FieldCell => {
  const paragraph = fieldParagraph(`${id}-p`, pmStarts, {
    lineHeight,
    leading,
  });
  const blocks = after ? [paragraph, after] : [paragraph];
  return {
    block: {
      id,
      padding: NO_PADDING,
      blocks: blocks.map(({ block }) => block),
    },
    measure: {
      blocks: blocks.map(({ measure }) => measure),
      width: CELL_WIDTH_PX,
      height: blocks.reduce(
        (sum, { measure }) => sum + blockHeight(measure),
        0,
      ),
    },
  };
};

type FieldRow = {
  readonly cells: readonly FieldCell[];
  readonly isHeader?: true;
  /** An exact height (§17.4.81) in px, which clips the cells' content. */
  readonly exactHeight?: number;
};

export const fieldTable = (
  id: string,
  rows: readonly FieldRow[],
): FieldTable => {
  const heights = rows.map(
    ({ cells, exactHeight }) =>
      exactHeight ?? Math.max(...cells.map(({ measure }) => measure.height)),
  );
  return {
    block: {
      kind: "table",
      id,
      rows: rows.map(({ cells, isHeader, exactHeight }, index) => ({
        id: `${id}-r${String(index)}`,
        cells: cells.map(({ block }) => block),
        ...(isHeader && { isHeader }),
        ...(exactHeight === undefined
          ? {}
          : { height: exactHeight, heightRule: "exact" as const }),
      })),
    },
    measure: {
      kind: "table",
      rows: rows.map(({ cells }, index) => ({
        cells: cells.map(({ measure }) => measure),
        height: heights[index] ?? 0,
      })),
      columnWidths: [CELL_WIDTH_PX],
      totalWidth: CELL_WIDTH_PX,
      totalHeight: heights.reduce((sum, height) => sum + height, 0),
    },
  };
};
