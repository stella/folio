import type { CSSProperties } from "vue";

import {
  BUILTIN_TABLE_STYLES,
  type TableCellBorderCommandSpec,
  type TableStylePreset,
} from "@stll/folio-core/prosemirror";
import { cssBorderStyle } from "@stll/folio-core/utils/borderCss";

export { BUILTIN_TABLE_STYLES, type TableStylePreset };
export type TableStyleBorder = TableCellBorderCommandSpec;

/** Get a built-in table style preset by ID. */
export function getBuiltinTableStyle(
  styleId: string,
): TableStylePreset | undefined {
  return BUILTIN_TABLE_STYLES.find((s) => s.id === styleId);
}

/**
 * Map from built-in style ID to folio-catalog translation key
 * (`table.styles.*`, resolved by `presetName` via the folio catalog).
 */
export const TABLE_STYLE_NAME_KEYS: Record<string, string> = {
  TableNormal: "table.styles.normalTable",
  TableGrid: "table.styles.tableGrid",
  TableGridLight: "table.styles.gridTableLight",
  PlainTable1: "table.styles.plainTable1",
  PlainTable2: "table.styles.plainTable2",
  PlainTable3: "table.styles.plainTable3",
  PlainTable4: "table.styles.plainTable4",
  "GridTable1Light-Accent1": "table.styles.gridTable1Light",
  "GridTable4-Accent1": "table.styles.gridTable4Accent1",
  "GridTable5Dark-Accent1": "table.styles.gridTable5Dark",
  "ListTable3-Accent2": "table.styles.listTable3Accent2",
  "ListTable4-Accent3": "table.styles.listTable4Accent3",
  "GridTable4-Accent5": "table.styles.gridTable4Accent5",
  "GridTable4-Accent6": "table.styles.gridTable4Accent6",
};

const PREVIEW_ROWS = 4;
const PREVIEW_COLS = 3;

function borderToCSS(border?: TableStyleBorder | null): string {
  // `cssBorderStyle` owns the `nil`/`none` decision; an edge that paints
  // nothing comes back as the CSS keyword for it.
  const css = border ? cssBorderStyle(border.style) : "none";
  if (!border || css === "none") return "none";
  const w = border.size ? Math.max(1, Math.round(border.size / 8)) : 1;
  const c = border.color?.rgb ? `#${border.color.rgb}` : "#000";
  return `${w}px ${css} ${c}`;
}

/**
 * Resolve one cell-edge border to CSS: a conditional border wins if present
 * (including an explicit `null`), otherwise the inside border is used between
 * cells and the outer border is used at the grid edge.
 */
function resolveEdgeBorder(
  condBorder: TableStyleBorder | null | undefined,
  useInside: boolean,
  insideBorder: TableStyleBorder | undefined,
  outerBorder: TableStyleBorder | undefined,
): string {
  if (condBorder !== undefined) return borderToCSS(condBorder);
  if (useInside) return borderToCSS(insideBorder ?? outerBorder);
  return borderToCSS(outerBorder);
}

/**
 * Build the per-cell inline styles for a small preview grid of the given
 * preset. Shared by TableStyleGallery and InsertTableDialog so the preview
 * rendering stays in one place.
 */
export function getPreviewCells(
  preset: TableStylePreset,
  rows = PREVIEW_ROWS,
  cols = PREVIEW_COLS,
): CSSProperties[] {
  const look = preset.look ?? {};
  const conds = preset.conditionals ?? {};
  const tb = preset.tableBorders;
  const cells: CSSProperties[] = [];
  let dataRowIdx = 0;

  for (let r = 0; r < rows; r++) {
    const isFirstRow = r === 0 && !!look.firstRow;
    const isLastRow = r === rows - 1 && !!look.lastRow;
    const bandingOn = look.noHBand !== true;
    let condType: string | undefined;

    if (isFirstRow) {
      condType = "firstRow";
    } else if (isLastRow) {
      condType = "lastRow";
    } else if (bandingOn) {
      condType = dataRowIdx % 2 === 0 ? "band1Horz" : "band2Horz";
      dataRowIdx++;
    } else {
      dataRowIdx++;
    }

    for (let c = 0; c < cols; c++) {
      let cellCond = condType;
      const isFirstCol = c === 0 && !!look.firstCol;
      const isLastCol = c === cols - 1 && !!look.lastCol;
      if (isFirstRow && isFirstCol && conds["nwCell"]) cellCond = "nwCell";
      else if (isFirstRow && isLastCol && conds["neCell"]) cellCond = "neCell";
      else if (isLastRow && isFirstCol && conds["swCell"]) cellCond = "swCell";
      else if (isLastRow && isLastCol && conds["seCell"]) cellCond = "seCell";
      else if (isFirstCol) cellCond = "firstCol";
      else if (isLastCol) cellCond = "lastCol";

      const cond = cellCond ? conds[cellCond] : undefined;
      const condBorders = cond?.borders;

      const style: CSSProperties = {
        width: "20px",
        height: "10px",
        boxSizing: "border-box",
        backgroundColor: cond?.backgroundColor ?? "transparent",
        borderTop: resolveEdgeBorder(
          condBorders?.top,
          r > 0,
          tb?.insideH,
          tb?.top,
        ),
        borderBottom: resolveEdgeBorder(
          condBorders?.bottom,
          r < rows - 1,
          tb?.insideH,
          tb?.bottom,
        ),
        borderLeft: resolveEdgeBorder(
          condBorders?.left,
          c > 0,
          tb?.insideV,
          tb?.left,
        ),
        borderRight: resolveEdgeBorder(
          condBorders?.right,
          c < cols - 1,
          tb?.insideV,
          tb?.right,
        ),
      };
      cells.push(style);
    }
  }
  return cells;
}
