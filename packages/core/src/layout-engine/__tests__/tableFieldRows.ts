import type {
  FieldRun,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableCellMeasure,
  TableMeasure,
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

/** A paragraph with one `PAGE` field per line, keyed by the fields' `pmStart`. */
const fieldParagraph = (
  id: string,
  pmStarts: readonly number[],
  lineHeight: number,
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
      ascent: lineHeight * 0.8,
      descent: lineHeight * 0.2,
      lineHeight,
    })),
  },
});

type FieldCellOptions = {
  readonly id: string;
  readonly pmStarts: readonly number[];
  readonly lineHeight?: number;
  /** A table below the paragraph. */
  readonly nested?: FieldTable;
};

export const fieldCell = ({
  id,
  pmStarts,
  lineHeight = FIELD_LINE_HEIGHT_PX,
  nested,
}: FieldCellOptions): FieldCell => {
  const paragraph = fieldParagraph(`${id}-p`, pmStarts, lineHeight);
  const blocks = nested ? [paragraph, nested] : [paragraph];
  return {
    block: {
      id,
      padding: NO_PADDING,
      blocks: blocks.map(({ block }) => block),
    },
    measure: {
      blocks: blocks.map(({ measure }) => measure),
      width: CELL_WIDTH_PX,
      height:
        paragraph.measure.totalHeight + (nested?.measure.totalHeight ?? 0),
    },
  };
};

type FieldRow = {
  readonly cells: readonly FieldCell[];
  readonly isHeader?: true;
};

export const fieldTable = (
  id: string,
  rows: readonly FieldRow[],
): FieldTable => {
  const heights = rows.map(({ cells }) =>
    Math.max(...cells.map(({ measure }) => measure.height)),
  );
  return {
    block: {
      kind: "table",
      id,
      rows: rows.map(({ cells, isHeader }, index) => ({
        id: `${id}-r${String(index)}`,
        cells: cells.map(({ block }) => block),
        ...(isHeader && { isHeader }),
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
