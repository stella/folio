import { paintsCssBorder } from "../../utils/borderCss";
import type { CellBorderSpec, TableBlock, TableFragment } from "../types";
import {
  buildTableCellGrid,
  buildTableCellPlacements,
  effectiveCellBottomBorder,
  type TableCellPlacements,
} from "./tableCellGrid";
import {
  tableFragmentRowClips,
  type TablePlacedMeasure,
} from "./tableFragmentRows";

type TableFragmentBottomBorder = {
  readonly left: number;
  readonly width: number;
  readonly border: CellBorderSpec;
};

type TableFragmentBottomBordersOptions = {
  readonly fragment: TableFragment;
  readonly block: TableBlock;
  readonly measure: TablePlacedMeasure;
  readonly placements?: TableCellPlacements;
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

  // The cut crosses the row it ends and every merged cell covering that row.
  const cutRow =
    fragment.fromRow +
    (tableFragmentRowClips(fragment, measure)?.findLastIndex(
      (clip) => clip.bottom > 0,
    ) ?? 0);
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
    const border = effectiveCellBottomBorder(cell);
    return placement && isVisible(border)
      ? [{ left: placement.left, width: placement.width, border }]
      : [];
  });
};
