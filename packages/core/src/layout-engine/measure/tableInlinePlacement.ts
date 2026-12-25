import { readTableWidthKind } from "../../types/tableWidthKind";
import { resolveTablePlacementAlignment } from "../../utils/tablePlacement";
import { resolveTableCellPadding, type TableBlock } from "../types";

type TableInlinePlacement =
  { alignment: "center" } | { alignment: "left" | "right"; offset: number };

type LeadingCellTable = Pick<
  TableBlock,
  "bidi" | "indentCompatibility" | "rows"
>;

type LeadingEdgeTable = LeadingCellTable &
  Pick<TableBlock, "indent" | "justification">;

/**
 * Distance the leading border is pulled back so the leading cell's text lands
 * on `w:tblInd`. Zero unless the document uses the pre-Word-2013 indent
 * semantics, where the indent measures to that text edge rather than to the
 * border. Only the leading, indent-bearing edge compensates; centered and
 * trailing-edge tables are placed by their border box.
 */
export const resolveLegacyTableLeadingCellInset = (
  table: LeadingCellTable,
): number => {
  if (table.indentCompatibility?.type !== "legacy") {
    return 0;
  }
  const padding = resolveTableCellPadding(table.rows.at(0)?.cells.at(0));
  return table.bidi === true ? padding.right : padding.left;
};

/**
 * The width a table's preferred width is a share of. Where `w:tblInd` measures
 * to the leading cell's text, a percentage does too: 100 % puts the text of the
 * outer cells on the frame's edges, with the cell margins outside them.
 */
export const resolveTableWidthBasis = (
  table: LeadingCellTable & Pick<TableBlock, "widthType">,
  frameWidth: number,
): number => {
  if (
    table.indentCompatibility?.type !== "legacy" ||
    readTableWidthKind(table.widthType) !== "percentage"
  ) {
    return frameWidth;
  }
  const cells = table.rows.at(0)?.cells;
  const trailing = resolveTableCellPadding(cells?.at(-1));
  return (
    frameWidth +
    resolveLegacyTableLeadingCellInset(table) +
    (table.bidi === true ? trailing.left : trailing.right)
  );
};

/** Resolve an inline table's horizontal anchor without losing RTL leading-edge semantics. */
export const resolveTableInlinePlacement = (
  table: LeadingEdgeTable,
  rowJustification?: TableBlock["justification"],
): TableInlinePlacement => {
  const logicalJustification =
    rowJustification ?? table.justification ?? "left";
  if (logicalJustification === "center") {
    return { alignment: "center" };
  }

  // OOXML justification is logical: bidiVisual mirrors left/right only after
  // deciding whether the leading-edge indent applies.
  const offset =
    logicalJustification === "left"
      ? (table.indent ?? 0) - resolveLegacyTableLeadingCellInset(table)
      : 0;
  return {
    alignment: resolveTablePlacementAlignment(
      logicalJustification,
      table.bidi === true,
    ),
    offset,
  };
};

type InlineAvailableWidthTable = LeadingEdgeTable &
  Pick<TableBlock, "floating">;

/**
 * Horizontal width remaining between an inline table's leading border and the
 * trailing edge of its containing frame. Positive leading indents narrow the
 * budget; negative offsets and floating, centered, or trailing-aligned tables
 * keep the full frame width.
 */
export const resolveTableInlineAvailableWidth = (
  table: InlineAvailableWidthTable,
  frameWidth: number,
): number => {
  if (table.floating !== undefined) {
    return frameWidth;
  }
  const placement = resolveTableInlinePlacement(table);
  if (
    placement.alignment === "center" ||
    !Number.isFinite(placement.offset) ||
    placement.offset <= 0
  ) {
    return frameWidth;
  }
  return Math.max(0, frameWidth - placement.offset);
};

type ResolveTableInlineOffsetOptions = {
  table: LeadingEdgeTable;
  rowJustification?: TableBlock["justification"];
  frameWidth: number;
  tableWidth: number;
};

/** Resolve a table's physical inline offset within its current content frame. */
export const resolveTableInlineOffset = ({
  table,
  rowJustification,
  frameWidth,
  tableWidth,
}: ResolveTableInlineOffsetOptions): number => {
  const placement = resolveTableInlinePlacement(table, rowJustification);
  if (placement.alignment === "center") {
    return (frameWidth - tableWidth) / 2;
  }
  if (placement.alignment === "right") {
    return frameWidth - tableWidth - placement.offset;
  }
  return placement.offset;
};

/**
 * How far right of the cell's content a nested table's row starts. The page
 * places the table with auto margins, which a table wider than its cell
 * leaves at nothing, and each row from the table.
 */
export const nestedTableRowOffset = (
  row: Parameters<typeof resolveTableInlineOffset>[0],
): number => {
  const { rowJustification: _, ...table } = row;
  const tableOffset = resolveTableInlineOffset(table);
  const painted =
    resolveTableInlinePlacement(row.table).alignment === "left"
      ? tableOffset
      : Math.max(0, tableOffset);
  return painted + resolveTableInlineOffset(row) - tableOffset;
};
