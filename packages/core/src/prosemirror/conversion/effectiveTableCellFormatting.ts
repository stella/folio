import type {
  CellMargins,
  ShadingProperties,
  TableBorders,
  TableCellBorders,
  TableCellFormatting,
  TableWidthType,
  Theme,
} from "../../types/document";
import type { DeepReadonly, OwnRecord } from "../../types/documentModel";
import { resolveColor } from "../../utils/colorResolver";
import { resolveShadingFill } from "../../utils/formatToStyle";

export type TableCellMarginsAttrs = {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
};

/**
 * The cell margins of OOXML's built-in `Normal Table` style, in twips: what a
 * side renders with when no cell, row exception, table or table style states
 * one. A package without a default table style renders with these too.
 */
export const DEFAULT_TABLE_CELL_MARGIN_TWIPS = {
  top: 0,
  right: 108,
  bottom: 0,
  left: 108,
} as const satisfies Required<TableCellMarginsAttrs>;

type RenderedCellMarginsOptions = {
  /** The cell's own effective margins. */
  cell: TableCellMarginsAttrs | null | undefined;
  /** The table's (or the row exception's) default cell margins. */
  table: TableCellMarginsAttrs | null | undefined;
};

/**
 * The margin each side of a cell renders with: the cell's own, else the
 * table's, else the built-in default. Layout pads a cell by this, and a
 * comparison of two tables reads it, so a side stated as the default and a
 * side left to it are the same margin.
 */
export const renderedCellMargins = ({
  cell,
  table,
}: RenderedCellMarginsOptions): Required<TableCellMarginsAttrs> => ({
  top: cell?.top ?? table?.top ?? DEFAULT_TABLE_CELL_MARGIN_TWIPS.top,
  right: cell?.right ?? table?.right ?? DEFAULT_TABLE_CELL_MARGIN_TWIPS.right,
  bottom:
    cell?.bottom ?? table?.bottom ?? DEFAULT_TABLE_CELL_MARGIN_TWIPS.bottom,
  left: cell?.left ?? table?.left ?? DEFAULT_TABLE_CELL_MARGIN_TWIPS.left,
});

type EffectiveTableCellWidth =
  | { type: "none" }
  | {
      type: "value";
      source: "direct" | "grid";
      value: number;
      widthType: TableWidthType;
    };

type EffectiveTableCellBackground =
  | { type: "none"; source: "none" | "direct" | "style" }
  | { type: "color"; source: "direct" | "style"; rgb: string };

type CellVerticalAlign = NonNullable<TableCellFormatting["verticalAlign"]>;

type EffectiveTableCellFormatting = Readonly<{
  width: EffectiveTableCellWidth;
  background: EffectiveTableCellBackground;
  borders: DeepReadonly<TableCellBorders> | undefined;
  margins: TableCellMarginsAttrs | undefined;
  verticalAlign: CellVerticalAlign | undefined;
}>;

export type TableCellPosition = {
  isFirstRow?: boolean;
  isLastRow?: boolean;
  isFirstColumn?: boolean;
  isLastColumn?: boolean;
};

type ResolveEffectiveTableCellFormattingOptions = {
  directFormatting: TableCellFormatting | undefined;
  /** The table style's cell properties for this cell, conditional formats over the whole table's. */
  styleFormatting: DeepReadonly<TableCellFormatting> | undefined;
  /** The table style's whole-table `w:tcPr` alone. */
  wholeTableStyleFormatting: DeepReadonly<TableCellFormatting> | undefined;
  tableBorders: DeepReadonly<TableBorders> | undefined;
  position: TableCellPosition;
  gridWidthPercent: number | undefined;
  defaultMargins: TableCellMarginsAttrs | undefined;
  theme: DeepReadonly<Theme> | null | undefined;
};

const TABLE_BORDER_SIDES = [
  "top",
  "bottom",
  "left",
  "right",
  "insideH",
  "insideV",
  "topLeftToBottomRight",
  "topRightToBottomLeft",
] as const satisfies readonly (keyof TableCellBorders)[];

/**
 * Resolve the display-facing table-cell cascade without mutating authored
 * OOXML formatting. Source discriminators keep inherited values distinct from
 * direct values that the editor may later override.
 */
export const resolveEffectiveTableCellFormatting = ({
  directFormatting,
  styleFormatting,
  wholeTableStyleFormatting,
  tableBorders,
  position,
  gridWidthPercent,
  defaultMargins,
  theme,
}: ResolveEffectiveTableCellFormattingOptions): EffectiveTableCellFormatting => {
  const width = resolveEffectiveWidth(directFormatting, gridWidthPercent);
  const background = resolveEffectiveBackground({
    directFormatting,
    styleFormatting,
    theme,
  });
  const borders = resolveEffectiveBorders({
    directFormatting,
    styleFormatting,
    tableBorders,
    position,
    theme,
  });
  const margins = resolveEffectiveMargins({
    directFormatting,
    styleFormatting,
    defaultMargins,
  });

  const verticalAlign = resolveEffectiveVerticalAlign({
    directFormatting,
    styleFormatting,
    wholeTableStyleFormatting,
  });

  return { width, background, borders, margins, verticalAlign };
};

type ResolveEffectiveVerticalAlignOptions = Pick<
  ResolveEffectiveTableCellFormattingOptions,
  "directFormatting" | "styleFormatting" | "wholeTableStyleFormatting"
>;

/**
 * `w:vAlign`: the cell's own, then the table style's. A whole-table `center`
 * or `bottom` holds for every cell of the table, conditional formats
 * included; otherwise the strongest conditional format that states one
 * decides, over a whole-table `top`.
 */
const resolveEffectiveVerticalAlign = ({
  directFormatting,
  styleFormatting,
  wholeTableStyleFormatting,
}: ResolveEffectiveVerticalAlignOptions): CellVerticalAlign | undefined => {
  if (directFormatting?.verticalAlign !== undefined) {
    return directFormatting.verticalAlign;
  }
  const wholeTable = wholeTableStyleFormatting?.verticalAlign;
  if (wholeTable === "center" || wholeTable === "bottom") {
    return wholeTable;
  }
  return styleFormatting?.verticalAlign ?? wholeTable;
};

const resolveEffectiveWidth = (
  directFormatting: TableCellFormatting | undefined,
  gridWidthPercent: number | undefined,
): EffectiveTableCellWidth => {
  const directWidth = directFormatting?.width;
  if (directWidth) {
    return {
      type: "value",
      source: "direct",
      value: directWidth.value,
      widthType: directWidth.type,
    };
  }
  if (gridWidthPercent !== undefined) {
    return {
      type: "value",
      source: "grid",
      value: gridWidthPercent,
      widthType: "pct",
    };
  }
  return { type: "none" };
};

type ResolveEffectiveBackgroundOptions = Pick<
  ResolveEffectiveTableCellFormattingOptions,
  "directFormatting" | "styleFormatting" | "theme"
>;

const resolveEffectiveBackground = ({
  directFormatting,
  styleFormatting,
  theme,
}: ResolveEffectiveBackgroundOptions): EffectiveTableCellBackground => {
  const directShading = directFormatting?.shading;
  if (directShading !== undefined) {
    return resolveBackgroundColor({
      shading: directShading,
      source: "direct",
      theme,
    });
  }

  const styleShading = styleFormatting?.shading;
  if (styleShading !== undefined) {
    return resolveBackgroundColor({
      shading: styleShading,
      source: "style",
      theme,
    });
  }

  return { type: "none", source: "none" };
};

type ResolveBackgroundColorOptions = {
  shading: DeepReadonly<ShadingProperties>;
  source: "direct" | "style";
  theme: DeepReadonly<Theme> | null | undefined;
};

const resolveBackgroundColor = ({
  shading,
  source,
  theme,
}: ResolveBackgroundColorOptions): EffectiveTableCellBackground => {
  const rgb = resolveShadingFill(shading, theme).replace(/^#/u, "");

  if (!rgb) {
    return { type: "none", source };
  }
  return { type: "color", source, rgb };
};

type ResolveEffectiveBordersOptions = Pick<
  ResolveEffectiveTableCellFormattingOptions,
  "directFormatting" | "styleFormatting" | "tableBorders" | "position" | "theme"
>;

const resolveEffectiveBorders = ({
  directFormatting,
  styleFormatting,
  tableBorders,
  position,
  theme,
}: ResolveEffectiveBordersOptions):
  DeepReadonly<TableCellBorders> | undefined => {
  const baseBorders = tableBorders
    ? {
        top: position.isFirstRow ? tableBorders.top : tableBorders.insideH,
        bottom: position.isLastRow ? tableBorders.bottom : tableBorders.insideH,
        left: position.isFirstColumn ? tableBorders.left : tableBorders.insideV,
        right: position.isLastColumn
          ? tableBorders.right
          : tableBorders.insideV,
      }
    : undefined;
  const styleBorders = styleFormatting?.borders;
  const directBorders = directFormatting?.borders;
  const borders =
    baseBorders || styleBorders || directBorders
      ? { ...baseBorders, ...styleBorders, ...directBorders }
      : undefined;

  return resolveThemedBorderColors(borders, theme);
};

type ResolveEffectiveMarginsOptions = Pick<
  ResolveEffectiveTableCellFormattingOptions,
  "directFormatting" | "styleFormatting" | "defaultMargins"
>;

const resolveEffectiveMargins = ({
  directFormatting,
  styleFormatting,
  defaultMargins,
}: ResolveEffectiveMarginsOptions): TableCellMarginsAttrs | undefined => {
  if (directFormatting?.margins) {
    return cellMarginsToAttrs(directFormatting.margins);
  }
  if (styleFormatting?.margins) {
    return cellMarginsToAttrs(styleFormatting.margins);
  }
  return defaultMargins;
};

/**
 * One row's default cell margins: its `w:tblPrEx/w:tblCellMar` over
 * the table's, side by side. A side the exception leaves out keeps the
 * table's; a cell's own `w:tcMar` still sits over the result. Returns
 * `tableDefaults` itself when the row states no margin exception.
 */
export const rowExceptionCellMargins = (
  tableDefaults: TableCellMarginsAttrs | undefined,
  exception: DeepReadonly<CellMargins> | undefined,
): TableCellMarginsAttrs | undefined =>
  exception === undefined
    ? tableDefaults
    : { ...tableDefaults, ...cellMarginsToAttrs(exception) };

/** A `w:tblCellMar` / `w:tcMar` property set as per-side twips. */
export const cellMarginsToAttrs = (
  margins: DeepReadonly<CellMargins>,
): TableCellMarginsAttrs => {
  const result: TableCellMarginsAttrs = {};
  if (margins.top?.value !== undefined) {
    result.top = margins.top.value;
  }
  if (margins.bottom?.value !== undefined) {
    result.bottom = margins.bottom.value;
  }
  if (margins.left?.value !== undefined) {
    result.left = margins.left.value;
  }
  if (margins.right?.value !== undefined) {
    result.right = margins.right.value;
  }
  return result;
};

const resolveThemedBorderColors = (
  borders: DeepReadonly<TableCellBorders> | undefined,
  theme: DeepReadonly<Theme> | null | undefined,
): DeepReadonly<TableCellBorders> | undefined => {
  if (!borders || !theme?.colorScheme) {
    return borders;
  }

  let resolved: OwnRecord<TableCellBorders> | undefined;
  for (const side of TABLE_BORDER_SIDES) {
    const border = borders[side];
    if (!border?.color?.themeColor || border.color.auto) {
      continue;
    }

    resolved ??= { ...borders };
    resolved[side] = {
      ...border,
      color: {
        rgb: resolveColor(border.color, theme).replace(/^#/u, ""),
      },
    };
  }

  return resolved ?? borders;
};
