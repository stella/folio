import { paintsCssBorder } from "../../utils/borderCss";
import type {
  CellBorderSpec,
  TableBlock,
  TableFragment,
  TableMeasure,
} from "../types";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  type TableCellPlacements,
} from "./tableCellGrid";

type TableFragmentBottomBorder = {
  readonly left: number;
  readonly width: number;
  readonly border: CellBorderSpec;
};

type TableFragmentBottomBordersOptions = {
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TableMeasure;
  readonly placements?: TableCellPlacements;
};

/** The fragment row a cut at a band offset ends; a row boundary ends the row above. */
const rowAtBandOffset = (
  fragment: TableFragment,
  measure: TableMeasure,
  offset: number,
): number => {
  let rowBottom = 0;
  for (let r = fragment.fromRow; r < fragment.toRow; r++) {
    rowBottom += measure.rows[r]?.height ?? 0;
    if (offset <= rowBottom) return r;
  }
  return fragment.toRow - 1;
};

const isVisible = (
  border: CellBorderSpec | undefined,
): border is CellBorderSpec =>
  border !== undefined && paintsCssBorder(border.style);

export const tableFragmentBottomBorders = ({
  fragment,
  block,
  measure,
  placements: suppliedPlacements,
}: TableFragmentBottomBordersOptions): readonly TableFragmentBottomBorder[] => {
  if (fragment.continuesOnNext !== true || fragment.bottomClip === undefined)
    return [];

  // The cut crosses the row it falls in and every merged cell covering it.
  const cutRow = rowAtBandOffset(fragment, measure, fragment.bottomClip);
  const cutCells = block.rows
    .slice(fragment.fromRow, cutRow + 1)
    .flatMap((row, index) =>
      row.cells.filter(
        (cell) =>
          fragment.fromRow + index + Math.max(1, cell.rowSpan ?? 1) > cutRow,
      ),
    );
  if (cutCells.length === 0) return [];
  const placements =
    suppliedPlacements ??
    buildTableCellPlacements({
      grid: buildTableCellGrid(block.rows, measure.columnWidths.length),
      columnWidths: measure.columnWidths,
      bidi: block.bidi === true,
      cellSpacing: block.cellSpacing,
    });
  return cutCells.flatMap((cell) => {
    const placement = placements.get(cell);
    const border = cell.borders?.bottom;
    return placement && isVisible(border)
      ? [{ left: placement.left, width: placement.width, border }]
      : [];
  });
};
