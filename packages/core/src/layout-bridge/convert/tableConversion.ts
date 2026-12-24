/**
 * Converts tables, rows, and cells to TableBlocks, and text-box nodes to
 * TextBoxBlocks. The two live together because they are mutually recursive:
 * table cells host text boxes and text boxes host tables.
 */

import type { Node as PMNode } from "prosemirror-model";

import { gridSpanInColumns } from "@stll/docx-core/model";

import { decodeTableCellParagraphSourcePayload } from "../../docx/paragraphPropertySource";
import { statesNoShading } from "../../docx/shadingParser";
import {
  getTableGridColumnCount,
  tableRowsShowingHiddenMergeStarts,
} from "../../layout-engine/measure/tableCellGrid";
import { recordTextBoxAnchorBlockId } from "../../layout-engine/measure/textBoxAnchor";
import { setTextBoxGroupId } from "../../layout-engine/textBoxGroup";
import type {
  CellBorders,
  FloatingTablePosition,
  FlowBlock,
  ParagraphBlock,
  TableBlock,
  TableCell,
  TableRow,
  TextBoxBlock,
} from "../../layout-engine/types";
import {
  DEFAULT_TEXTBOX_MARGINS,
  DEFAULT_TEXTBOX_WIDTH,
} from "../../layout-engine/types";
import {
  expectParagraphAttrs,
  expectTableAttrs,
  expectTableCellAttrs,
  expectTableRowAttrs,
  expectTextBoxAttrs,
} from "../../prosemirror/attrs";
import {
  cellMarginsToAttrs,
  renderedCellMargins,
  rowExceptionCellMargins,
  type TableCellMarginsAttrs,
} from "../../prosemirror/conversion/effectiveTableCellFormatting";
import { getResolvedVMergeRowBorders } from "../../prosemirror/conversion/vMergeRowBorders";
import { rowGridOmissions } from "../../prosemirror/rowGridOmissions";
import type { TableAttrs } from "../../prosemirror/schema/nodes";
import { parseShapeGeometryAdjustments } from "../../prosemirror/shapeGeometryAdjustments";
import { textBoxHostParagraph } from "../../prosemirror/textBoxHostParagraph";
import type { TableCell as ModelTableCell, Theme } from "../../types/document";
import { normalizeShapeTextAnchor } from "../../types/documentEnumValues";
import type { DeepReadonly } from "../../types/documentModel";
import { resolveDrawingColor } from "../../utils/colorResolver";
import { resolveShadingFill } from "../../utils/formatToStyle";
import { convertAltChunkPlaceholder } from "./altChunkPlaceholder";
import { fixedTableColumnWidths } from "./fixedTableColumnWidths";
import {
  convertBorderSpecToLayout,
  convertCellBorderSpecToLayout,
} from "./flowBorders";
import type { ConvertibleBorder } from "./flowBorders";
import { nextBlockId, twipsToPixels } from "./flowConversionShared";
import type { FlowConversionOptions } from "./flowConversionShared";
import { convertParagraphAttrs } from "./paragraphAttrs";
import { convertParagraph } from "./paragraphConversion";
import { groupParagraphFrames } from "./paragraphFrames";
import { resolveParagraphMarkFormatting } from "./paragraphMarkFormatting";
import { inlineEffectExtentPx, resolveLinearGradientFill } from "./textBoxFill";

/**
 * Extract cell borders from ProseMirror attributes.
 * Borders are full BorderSpec objects with style/size/color.
 */
function extractCellBorders(
  borders: Record<string, ConvertibleBorder> | null | undefined,
  theme?: DeepReadonly<Theme> | null,
): CellBorders | undefined {
  if (!borders) {
    return undefined;
  }

  const result: CellBorders = {};
  const sides = ["top", "bottom", "left", "right"] as const;

  for (const side of sides) {
    const border = borders[side];
    const converted = border
      ? convertCellBorderSpecToLayout(border, theme)
      : undefined;
    if (!converted) {
      result[side] = { width: 0, style: "none" };
      continue;
    }

    result[side] = border?.size === 0 ? { ...converted, width: 0 } : converted;
  }

  const diagonalSides = [
    "topLeftToBottomRight",
    "topRightToBottomLeft",
  ] as const;
  for (const side of diagonalSides) {
    const border = borders[side];
    const converted = border
      ? convertBorderSpecToLayout(border, theme)
      : undefined;
    if (converted) {
      result[side] = converted;
    }
  }

  return Object.keys(result).length > 0 ? result : undefined;
}

type TableRowConversionContext = {
  cellMargins?: {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
  };
  preserveSoleHiddenMark?: true;
};

/**
 * Convert a table cell node.
 */
function convertTableCell(
  node: PMNode,
  startPos: number,
  options: FlowConversionOptions,
  { cellMargins, preserveSoleHiddenMark }: TableRowConversionContext,
): TableCell {
  const blocks: FlowBlock[] = [];
  let offset = startPos + 1; // +1 for opening tag
  const paragraphOptions = {
    ...options,
    paragraphContext: "tableCell",
  } as const;

  const convertCellChild = (child: PMNode, childStart: number): void => {
    if (child.type.name === "paragraph") {
      // A `w:br w:type="page"` or `w:type="column"` in a table cell does not
      // break the page or column: the break belongs to the main story's flow,
      // so the cell paragraph lays out as if the break were absent. No break
      // list is passed, which drops the break runs from the cell's runs.
      blocks.push(convertParagraph(child, childStart, paragraphOptions));
    } else if (child.type.name === "table") {
      // The holding cell's margins already set a nested table in, so its border,
      // not its text, stands on the edge of the cell's content.
      const { tableIndentCompatibility: _, ...nestedOptions } = options;
      blocks.push(
        convertTable({
          node: child,
          startPos: childStart,
          options: nestedOptions,
        }),
      );
    } else if (child.type.name === "textBox") {
      blocks.push(convertTextBoxNode(child, childStart, options));
    } else if (child.type.name === "preservedBlock") {
      blocks.push(...convertAltChunkPlaceholder(child, childStart, options));
    } else if (
      child.type.name === "blockSdt" ||
      child.type.name === "blockCustomXml"
    ) {
      // A `w:sdt` among a cell's block content wraps blocks of that cell:
      // what its `w:sdtContent` holds lays out as the cell's own blocks.
      let sdtChildStart = childStart + 1;
      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      child.forEach((sdtChild) => {
        convertCellChild(sdtChild, sdtChildStart);
        sdtChildStart += sdtChild.nodeSize;
      });
    }
  };
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    convertCellChild(child, offset);
    offset += child.nodeSize;
  });

  // A table cell whose final block is a nested table needs a trailing paragraph
  // as its editable cell-end marker. Keep that marker as a zero-height anchor.
  // Empty paragraphs after ordinary prose are authored content and retain their
  // normal line height.
  const trailingBlock = blocks.at(-1);
  const precedingBlock = blocks.at(-2);
  if (
    trailingBlock?.kind === "paragraph" &&
    trailingBlock.attrs?.collapsedHiddenMark
  ) {
    // Even when every run vanishes, the cell-end mark needs a line.
    delete trailingBlock.attrs.keepNext;
    delete trailingBlock.attrs.collapsedHiddenMark;
    delete trailingBlock.attrs.suppressEmptyParagraphHeight;
  }
  if (
    precedingBlock?.kind === "table" &&
    trailingBlock?.kind === "paragraph" &&
    trailingBlock.runs.every(
      (run) => run.kind === "text" && run.text.length === 0,
    )
  ) {
    trailingBlock.attrs = {
      ...trailingBlock.attrs,
      suppressEmptyParagraphHeight: true,
    };
  }

  const attrs = expectTableCellAttrs(node);
  if (
    attrs.hideMark &&
    (blocks.length > 1 || !preserveSoleHiddenMark) &&
    trailingBlock?.kind === "paragraph" &&
    trailingBlock.runs.every(
      (run) => run.kind === "text" && run.text.length === 0,
    )
  ) {
    trailingBlock.attrs = {
      ...trailingBlock.attrs,
      suppressEmptyParagraphHeight: true,
    };
  }

  // Convert cell margins (twips) to pixel padding
  const margins = renderedCellMargins({
    cell: attrs.margins,
    table: cellMargins,
  });
  const padding = {
    top: twipsToPixels(margins.top),
    right: twipsToPixels(margins.right),
    bottom: twipsToPixels(margins.bottom),
    left: twipsToPixels(margins.left),
  };

  const cell: TableCell = {
    id: nextBlockId(),
    blocks: groupParagraphFrames(blocks),
    colSpan: attrs.colspan,
    rowSpan: attrs.rowspan,
    padding,
  };
  if (attrs.width) {
    cell.width = twipsToPixels(attrs.width);
  }
  if (attrs._authoredWidth !== undefined) {
    cell.preferredWidth = attrs._authoredWidth;
  }
  if (attrs.verticalAlign) {
    cell.verticalAlign = attrs.verticalAlign;
  }
  if (attrs.textDirection) {
    cell.textDirection = attrs.textDirection;
  }
  if (attrs.backgroundColor) {
    cell.background = `#${attrs.backgroundColor}`;
  }
  const cellBorders = extractCellBorders(attrs.borders, options.theme);
  const rawRowBorders = getResolvedVMergeRowBorders(node);
  if (rawRowBorders && rawRowBorders.length > 1) {
    const rowBorders = rawRowBorders.map((memberBorders) =>
      extractCellBorders(memberBorders, options.theme),
    );
    cell.rowBorders = rowBorders;
    const lastBottom = rowBorders.at(-1)?.bottom;
    if (cellBorders || lastBottom) {
      cell.borders = {
        ...cellBorders,
        ...(lastBottom !== undefined ? { bottom: lastBottom } : {}),
      };
    }
  } else if (cellBorders) {
    cell.borders = cellBorders;
  }
  if (attrs._originalFormatting?.fitText) {
    cell.fitText = true;
  }
  if (attrs.noWrap) {
    cell.noWrap = true;
  }
  return cell;
}

/**
 * Resolve an `ST_JcTable` placement to the flow engine's logical alignment.
 *
 * `start` and `end` name an edge of the writing direction, not a side of the
 * page, the same distinction `ST_Jc` draws for a paragraph. The flow engine
 * applies `w:bidiVisual` when it resolves that logical alignment to a physical
 * side, so the bridge must not mirror it first.
 */
const resolveTablePlacement = (
  placement: NonNullable<TableAttrs["justification"]>,
): NonNullable<TableBlock["justification"]> => {
  switch (placement) {
    case "start":
      return "left";
    case "end":
      return "right";
    case "left":
    case "center":
    case "right":
      return placement;
    default:
      return placement satisfies never;
  }
};

type PhysicalRowContext = TableRowConversionContext & {
  rowIndex: number;
  continuations: Map<number, (TableCellMarginsAttrs | undefined)[]>;
  rowCount: number;
  /** The merges each row continues, by row index. */
  continuedMerges: Map<number, ContinuedMerge[]>;
};

/** A row's `w:tc` that continues a vertical merge, by its grid columns. */
type ContinuedMerge = {
  column: number;
  colspan: number;
  /** The source cell; a merge made in the editor has none. */
  cell: DeepReadonly<ModelTableCell> | undefined;
};

/**
 * Whether the cell's first paragraph carries `w:keepNext` (§17.3.1.15),
 * directly or through its paragraph style. Known limit: one that only the
 * table's style sets is not seen.
 */
const cellOpensWithKeepNext = (
  cell: DeepReadonly<ModelTableCell> | undefined,
  { styleResolver }: FlowConversionOptions,
): boolean => {
  const first = cell?.content.at(0);
  if (first?.type !== "paragraph") {
    return false;
  }
  const { keepNext, styleId } = first.formatting ?? {};
  return (
    (keepNext ??
      styleResolver.resolveParagraphStyle(styleId).paragraphFormatting
        ?.keepNext) === true
  );
};

/**
 * Convert a table row node.
 */
function convertTableRow(
  node: PMNode,
  startPos: number,
  options: FlowConversionOptions,
  context: PhysicalRowContext,
): TableRow {
  const cells: TableCell[] = [];
  let offset = startPos + 1; // +1 for opening tag
  const continuedMerges = (
    context.continuedMerges.get(context.rowIndex) ?? []
  ).toSorted((left, right) => left.column - right.column);
  let mergeIndex = 0;
  let column = 0;
  /** Grid column of the first cell the row holds itself. */
  let ownFirstColumn = Number.POSITIVE_INFINITY;

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    if (child.type.name === "tableCell" || child.type.name === "tableHeader") {
      const attrs = expectTableCellAttrs(child);
      // Merges from the rows above take their columns before the next cell.
      for (
        let merge = continuedMerges[mergeIndex];
        merge !== undefined && merge.column <= column;
        merge = continuedMerges[mergeIndex]
      ) {
        column = Math.max(column, merge.column + merge.colspan);
        mergeIndex += 1;
      }
      if (!attrs._omittedGridSlot) {
        ownFirstColumn = Math.min(ownFirstColumn, column);
        cells.push(convertTableCell(child, offset, options, context));
        // A vertical merge has one ProseMirror node but each physical row
        // owns a separate tcMar. Resolve omissions in the receiving row.
        const payload = attrs._docxVMergeContinuationCells;
        const members =
          attrs.rowspan > 1 && payload !== undefined && payload !== null
            ? decodeTableCellParagraphSourcePayload(payload).cells
            : [];
        const mergedRows = Math.min(
          attrs.rowspan,
          context.rowCount - context.rowIndex,
        );
        for (let index = 0; index < mergedRows - 1; index += 1) {
          const target = context.rowIndex + index + 1;
          const merges = context.continuedMerges.get(target) ?? [];
          const cell = members[index];
          // Each row of a merge states its own span.
          const colspan = cell
            ? gridSpanInColumns(cell.formatting?.gridSpan)
            : attrs.colspan;
          merges.push({ column, colspan, cell });
          context.continuedMerges.set(target, merges);
        }
        if (members.length > 0) {
          for (const [index, member] of members.entries()) {
            if (index >= attrs.rowspan - 1) break;
            const target = context.rowIndex + index + 1;
            const margins = member.formatting?.margins;
            const pending = context.continuations.get(target) ?? [];
            pending.push(margins && cellMarginsToAttrs(margins));
            context.continuations.set(target, pending);
          }
        }
      }
      column += attrs.colspan;
    }
    offset += child.nodeSize;
  });

  const attrs = expectTableRowAttrs(node);
  // Automatic and minimum-height rows align text in the largest vertical
  // bands across the row. Horizontal margins remain local to each cell.
  const members = context.continuations.get(context.rowIndex);
  const height = attrs.height ?? attrs._resolvedHeight;
  const hasHeight = height != null && height > 0;
  const rule =
    attrs.height == null ? attrs._resolvedHeightRule : attrs.heightRule;
  const heightRule = hasHeight ? rule : undefined;
  if (heightRule !== "exact" && (members || cells.length > 1)) {
    let top = 0;
    let bottom = 0;
    for (const cell of cells) {
      top = Math.max(top, cell.padding?.top ?? 0);
      bottom = Math.max(bottom, cell.padding?.bottom ?? 0);
    }
    for (const cell of members ?? []) {
      const margins = renderedCellMargins({ cell, table: context.cellMargins });
      top = Math.max(top, twipsToPixels(margins.top));
      bottom = Math.max(bottom, twipsToPixels(margins.bottom));
    }
    for (const cell of cells) {
      if (!cell.padding) continue;
      cell.padding.top = top;
      cell.padding.bottom = bottom;
    }
  }
  const row: TableRow = {
    id: nextBlockId(),
    cells,
  };
  const firstMerge = continuedMerges.at(0);
  if (firstMerge && firstMerge.column < ownFirstColumn) {
    row.continuedFirstCell = {
      keepNext: cellOpensWithKeepNext(firstMerge.cell, options),
    };
  }
  const { gridBefore, gridAfter } = rowGridOmissions(
    node,
    attrs._originalFormatting?.gridAfter ?? 0,
  );
  if (gridBefore > 0) {
    row.gridBefore = gridBefore;
  }
  if (gridAfter > 0) {
    row.gridAfter = gridAfter;
  }
  if (hasHeight) row.height = twipsToPixels(height);
  if (heightRule) row.heightRule = heightRule;
  if (attrs.isHeader) {
    row.isHeader = attrs.isHeader;
  }
  if (attrs._originalFormatting?.cantSplit) {
    row.cantSplit = true;
  }
  if (attrs.hidden) {
    row.hidden = attrs.hidden;
  }
  // The row's own `w:trPr/w:jc` outranks the placement its `w:tblPrEx`
  // restates for the table; both outrank the table style's row placement.
  const effectiveJustification =
    attrs._originalFormatting?.justification ??
    attrs._tablePropertyExceptions?.justification ??
    attrs._resolvedJustification;
  if (effectiveJustification) {
    row.justification = resolveTablePlacement(effectiveJustification);
  }
  return row;
}

type TableRowShading = NonNullable<
  NonNullable<TableAttrs["_originalFormatting"]>["shading"]
>;

type ApplyRowGapFillsOptions = {
  rows: readonly TableRow[];
  tableShading: DeepReadonly<TableRowShading> | undefined;
  rowExceptionShadings: readonly (DeepReadonly<TableRowShading> | undefined)[];
  theme: DeepReadonly<Theme> | null | undefined;
};

/**
 * The fill of each row's `w:tblCellSpacing` gaps: the table's `w:shd`
 * (§17.4.32), or the row's `w:tblPrEx/w:shd` in its place. A `nil` exception
 * leaves the table's fill showing; any other one, `auto` included, replaces it.
 */
function applyRowGapFills({
  rows,
  tableShading,
  rowExceptionShadings,
  theme,
}: ApplyRowGapFillsOptions): void {
  const tableFill = resolveShadingFill(tableShading, theme);
  for (const [index, row] of rows.entries()) {
    const exception = rowExceptionShadings[index];
    const fill =
      exception === undefined || statesNoShading(exception)
        ? tableFill
        : resolveShadingFill(exception, theme);
    if (fill) {
      row.gapFill = fill;
    }
  }
}

type ConvertTableOptions = {
  node: PMNode;
  startPos: number;
  options: FlowConversionOptions;
  opensStory?: boolean;
};

/** Convert a table node to a TableBlock. */
export function convertTable({
  node,
  startPos,
  options,
  opensStory = false,
}: ConvertTableOptions): TableBlock {
  const rows: TableRow[] = [];
  const continuations: PhysicalRowContext["continuations"] = new Map();
  const continuedMerges: PhysicalRowContext["continuedMerges"] = new Map();
  let offset = startPos + 1; // +1 for opening tag
  const attrs = expectTableAttrs(node);
  const rightToLeft =
    (attrs._resolvedBidi ?? attrs._originalFormatting?.bidi) === true;
  const rowContext: TableRowConversionContext = {
    ...(attrs.cellMargins === undefined
      ? {}
      : { cellMargins: attrs.cellMargins }),
  };
  // The first row of a story-opening table keeps a line for a sole end mark.
  const firstRowContext: TableRowConversionContext = opensStory
    ? { ...rowContext, preserveSoleHiddenMark: true }
    : rowContext;

  /** Each row's `w:tblPrEx/w:shd`, by row index. */
  const rowExceptionShadings: (DeepReadonly<TableRowShading> | undefined)[] =
    [];

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    if (child.type.name === "tableRow") {
      rowExceptionShadings.push(
        expectTableRowAttrs(child)._tablePropertyExceptions?.shading,
      );
      const tableContext = rows.length === 0 ? firstRowContext : rowContext;
      // A side a cell's `w:tcMar` leaves out falls back to the row's
      // `w:tblPrEx/w:tblCellMar` before the table's.
      const exceptionMargins =
        expectTableRowAttrs(child)._tablePropertyExceptions?.cellMargins;
      const cellMargins =
        exceptionMargins === undefined
          ? undefined
          : rowExceptionCellMargins(attrs.cellMargins, exceptionMargins);
      const context =
        cellMargins === undefined
          ? tableContext
          : { ...tableContext, cellMargins };
      rows.push(
        convertTableRow(child, offset, options, {
          ...context,
          rowIndex: rows.length,
          continuations,
          rowCount: node.childCount,
          continuedMerges,
        }),
      );
    }
    offset += child.nodeSize;
  });

  // Extract columnWidths from node attributes and convert from twips to pixels
  const columnWidthsTwips = attrs.columnWidths;
  const hasTableWidth =
    (attrs.widthType === "dxa" || attrs.widthType === "pct") &&
    (attrs.width ?? 0) > 0;
  const effectiveColumns =
    columnWidthsTwips &&
    attrs._originalFormatting?.layout === "fixed" &&
    !hasTableWidth
      ? fixedTableColumnWidths(node, columnWidthsTwips)
      : columnWidthsTwips;
  let columnWidths = effectiveColumns?.map(twipsToPixels);

  const width = attrs.width;
  const widthType = attrs.widthType;

  // Fallback: compute column widths from first row cell widths if table attr is missing
  if (!columnWidths && rows.length > 0) {
    // SAFETY: rows.length > 0 verified by condition above
    const firstRow = rows[0]!;
    const cellWidths = firstRow.cells.map((cell) => cell.width);
    // Only use if all cells have widths defined
    if (cellWidths.every((w) => w !== undefined && w > 0)) {
      columnWidths = cellWidths as number[];
    }
  }

  // Keep authored justification separate in ProseMirror so style-derived
  // placement never becomes direct formatting on save.
  const authoredJustification =
    attrs.justification ?? attrs._resolvedJustification;
  const justification =
    authoredJustification === undefined
      ? undefined
      : resolveTablePlacement(authoredJustification);

  // Extract table indent + RTL column order from _originalFormatting
  // (w:tblInd, w:bidiVisual). bidiVisual is import-only — folio has no UI to
  // toggle it — so reading the preserved formatting is sufficient
  // (eigenpal/docx-editor#940).
  const originalFormatting = attrs._originalFormatting;
  const resolvedIndent = attrs._resolvedIndent;
  const effectiveIndent = resolvedIndent ?? originalFormatting?.indent;
  const indentPx =
    effectiveIndent?.value !== undefined && effectiveIndent?.type === "dxa"
      ? twipsToPixels(effectiveIndent.value)
      : undefined;
  // An indent measurement folio cannot apply must not half-apply: pairing the
  // text-edge compensation with a dropped `w:tblInd` would shift the table by
  // the leading cell margin alone, which no indent asked for.
  const dropsAuthoredIndent =
    effectiveIndent?.value !== undefined && indentPx === undefined;

  const floating = attrs.floating as
    | {
        horzAnchor?: "margin" | "page" | "text";
        vertAnchor?: "margin" | "page" | "text";
        tblpX?: number;
        tblpXSpec?: "left" | "center" | "right" | "inside" | "outside";
        tblpY?: number;
        tblpYSpec?:
          "top" | "center" | "bottom" | "inside" | "outside" | "inline";
        topFromText?: number;
        bottomFromText?: number;
        leftFromText?: number;
        rightFromText?: number;
      }
    | undefined;

  let floatingPx: FloatingTablePosition | undefined;
  if (floating) {
    const fp: FloatingTablePosition = {};
    if (floating.horzAnchor) {
      fp.horzAnchor = floating.horzAnchor;
    }
    if (floating.vertAnchor) {
      fp.vertAnchor = floating.vertAnchor;
    }
    if (floating.tblpX !== undefined) {
      fp.tblpX = twipsToPixels(floating.tblpX);
    }
    if (floating.tblpXSpec) {
      fp.tblpXSpec = floating.tblpXSpec;
    }
    if (floating.tblpY !== undefined) {
      fp.tblpY = twipsToPixels(floating.tblpY);
    }
    if (floating.tblpYSpec) {
      fp.tblpYSpec = floating.tblpYSpec;
    }
    if (floating.topFromText !== undefined) {
      fp.topFromText = twipsToPixels(floating.topFromText);
    }
    if (floating.bottomFromText !== undefined) {
      fp.bottomFromText = twipsToPixels(floating.bottomFromText);
    }
    if (floating.leftFromText !== undefined) {
      fp.leftFromText = twipsToPixels(floating.leftFromText);
    }
    if (floating.rightFromText !== undefined) {
      fp.rightFromText = twipsToPixels(floating.rightFromText);
    }
    floatingPx = fp;
  }

  const tableBlock: TableBlock = {
    kind: "table",
    id: nextBlockId(),
    rows,
    pmStart: startPos,
    pmEnd: startPos + node.nodeSize,
  };
  if (columnWidths) {
    tableBlock.columnWidths = columnWidths;
  }
  if (width !== undefined) {
    tableBlock.width = width;
  }
  if (widthType !== undefined) {
    tableBlock.widthType = widthType;
  }
  if (originalFormatting?.layout !== undefined) {
    tableBlock.layout = originalFormatting.layout;
  }
  if (justification) {
    tableBlock.justification = justification;
  }
  if (indentPx !== undefined) {
    tableBlock.indent = indentPx;
  }
  // `w:tblCellSpacing` is only defined as an absolute width; `pct` and `auto`
  // have no length to resolve against.
  const cellSpacing = originalFormatting?.cellSpacing;
  if (cellSpacing?.type === "dxa" && cellSpacing.value > 0) {
    tableBlock.cellSpacing = twipsToPixels(cellSpacing.value);
    applyRowGapFills({
      rows,
      tableShading: originalFormatting?.shading,
      rowExceptionShadings,
      theme: options.theme,
    });
  }
  if (options.tableIndentCompatibility && !dropsAuthoredIndent) {
    tableBlock.indentCompatibility = options.tableIndentCompatibility;
  }
  if (
    options.tableSideBorderAlignment === "gridCenter" &&
    (widthType === undefined || widthType === "dxa" || widthType === "auto") &&
    !tableBlock.cellSpacing
  ) {
    tableBlock.sideBorderAlignment = "gridCenter";
  }
  if (floatingPx) {
    tableBlock.floating = floatingPx;
  }
  if (rightToLeft) {
    tableBlock.bidi = true;
  }
  tableBlock.rows = tableRowsShowingHiddenMergeStarts(
    tableBlock.rows,
    getTableGridColumnCount(tableBlock),
  );
  return tableBlock;
}

/** Convert a textBox PM node to a TextBoxBlock. */
export function convertTextBoxNode(
  node: PMNode,
  startPos: number,
  opts: FlowConversionOptions,
): TextBoxBlock {
  // A break inside a text box paginates nothing: the box is placed as a unit.
  // The run is still projected and still saved; refusing here would stop a
  // document Word opens from being laid out or exported at all.
  const attrs = expectTextBoxAttrs(node);
  const contentBlocks: (ParagraphBlock | TableBlock)[] = [];

  // Convert child blocks inside the text box. A control or custom XML wrapper
  // lays out as the blocks it holds.
  const convertBoxChildren = (container: PMNode, containerStart: number) => {
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    container.forEach((child, offset) => {
      const childPos = containerStart + offset;
      switch (child.type.name) {
        case "paragraph":
          contentBlocks.push(convertParagraph(child, childPos, opts));
          break;
        case "table":
          contentBlocks.push(
            convertTable({ node: child, startPos: childPos, options: opts }),
          );
          break;
        case "preservedBlock":
          contentBlocks.push(
            ...convertAltChunkPlaceholder(child, childPos, opts),
          );
          break;
        case "blockSdt":
        case "blockCustomXml":
          convertBoxChildren(child, childPos + 1);
          break;
        default:
          break;
      }
    });
  };
  convertBoxChildren(node, startPos + 1);

  const textBox: TextBoxBlock = {
    kind: "textBox",
    id: nextBlockId(),
    width: attrs.width ?? DEFAULT_TEXTBOX_WIDTH,
    margins: {
      top: attrs.marginTop ?? DEFAULT_TEXTBOX_MARGINS.top,
      bottom: attrs.marginBottom ?? DEFAULT_TEXTBOX_MARGINS.bottom,
      left: attrs.marginLeft ?? DEFAULT_TEXTBOX_MARGINS.left,
      right: attrs.marginRight ?? DEFAULT_TEXTBOX_MARGINS.right,
    },
    content: contentBlocks,
    pmStart: startPos,
    pmEnd: startPos + node.nodeSize,
  };
  const verticalAlign = normalizeShapeTextAnchor(attrs.verticalAlign);
  if (verticalAlign !== undefined) {
    textBox.verticalAlign = verticalAlign;
  }
  if (attrs.height !== undefined) {
    textBox.height = attrs.height;
  }
  if (attrs.autoFit !== undefined) {
    textBox.autoFit = attrs.autoFit;
  }
  if (attrs.textWrap !== undefined) {
    textBox.textWrap = attrs.textWrap;
  }
  const fillColor = resolveDrawingColor(
    attrs.fill?.color,
    opts.theme,
    opts.clrSchemeMapping,
  );
  const fillGradient = resolveLinearGradientFill(
    attrs.fill,
    opts.theme,
    opts.clrSchemeMapping,
  );
  if (fillColor !== undefined) {
    textBox.fillColor = fillColor;
  } else if (fillGradient !== undefined) {
    textBox.fillGradient = fillGradient;
  }
  if (attrs.outlineWidth !== undefined) {
    textBox.outlineWidth = attrs.outlineWidth;
  }
  const outlineColor = resolveDrawingColor(
    attrs.outlineColor,
    opts.theme,
    opts.clrSchemeMapping,
  );
  if (outlineColor !== undefined) {
    textBox.outlineColor = outlineColor;
  }
  if (attrs.outlineStyle !== undefined) {
    textBox.outlineStyle = attrs.outlineStyle;
  }
  if (attrs.shapeType !== undefined) {
    textBox.shapeType = attrs.shapeType;
  }
  const geometryAdjustments = parseShapeGeometryAdjustments(
    attrs.geometryAdjustments,
  );
  if (geometryAdjustments !== undefined) {
    textBox.geometryAdjustments = geometryAdjustments;
  }
  if (attrs.transform !== undefined) {
    textBox.transform = attrs.transform;
  }
  // Carry anchored-textbox wrap attributes through so the page renderer can
  // build exclusion rects (eigenpal #474).
  if (attrs.displayMode !== undefined) {
    textBox.displayMode = attrs.displayMode;
  }
  if (attrs.cssFloat !== undefined) {
    textBox.cssFloat = attrs.cssFloat;
  }
  if (attrs.wrapType !== undefined) {
    textBox.wrapType = attrs.wrapType;
  }
  if (attrs.wrapText !== undefined) {
    textBox.wrapText = attrs.wrapText;
  }
  if (attrs.distTop !== undefined) {
    textBox.distTop = attrs.distTop;
  }
  if (attrs.distBottom !== undefined) {
    textBox.distBottom = attrs.distBottom;
  }
  if (attrs.distLeft !== undefined) {
    textBox.distLeft = attrs.distLeft;
  }
  if (attrs.distRight !== undefined) {
    textBox.distRight = attrs.distRight;
  }
  if (attrs.position !== undefined) {
    textBox.position = attrs.position;
  }
  const effectExtent = inlineEffectExtentPx(
    attrs.wrapType,
    attrs.wrapEffectExtentSlots?.drawing,
  );
  if (effectExtent !== undefined) {
    textBox.effectExtent = effectExtent;
  }
  const host = textBoxHostParagraph(node);
  if (
    host &&
    attrs.position === undefined &&
    (attrs.wrapType ?? "inline") === "inline"
  ) {
    const hostAttrs = expectParagraphAttrs(host);
    textBox.hostParagraph = convertParagraphAttrs(hostAttrs, {
      theme: opts.theme,
      fontAlternates: opts.fontAlternates,
      listCounterStreams: opts.listCounterStreams,
      defaultTabStopTwips: opts.defaultTabStopTwips,
      doNotUseHTMLParagraphAutoSpacing:
        opts.doNotUseHTMLParagraphAutoSpacing === true,
      noExtraLineSpacing: opts.noExtraLineSpacing === true,
      paragraphMarkFormatting: () =>
        resolveParagraphMarkFormatting(hostAttrs, opts.styleResolver),
    });
  }
  if (attrs._docxGroupId !== undefined) {
    setTextBoxGroupId(textBox, attrs._docxGroupId);
  }
  const anchorBlockId = attrs._docxAnchorId
    ? opts.textBoxAnchorBlockIds.get(attrs._docxAnchorId)
    : undefined;
  if (anchorBlockId !== undefined) {
    recordTextBoxAnchorBlockId(textBox, anchorBlockId);
  }
  return textBox;
}
