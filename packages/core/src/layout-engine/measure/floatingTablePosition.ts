/**
 * Placement of a `w:tblpPr` positioned table.
 *
 * Wrap-zone extraction and final floating-table placement must agree on X.
 * Resolution order per `w:tblpPr` (§17.4.57): a `tblpXSpec` keyword supersedes
 * any `tblpX` offset ("that value is ignored"), then the explicit `tblpX`
 * offset, then the table's own `w:jc` justification, then the left margin.
 * `inside`/`outside` follow the physical page number. The result stays
 * signed when the table is wider than its
 * anchor frame; final placement owns the physical-page clamp.
 *
 * @packageDocumentation
 */

import type { FloatingTablePosition, FlowBlock, TableBlock } from "../types";
import { largestSideMargins } from "./floatingZones";
import { resolveLegacyTableLeadingCellInset } from "./tableInlinePlacement";

export const hasRaisedTableWrap = (block: FlowBlock): boolean => {
  if (block.kind !== "table" || block.floating?.vertAnchor !== "text") {
    return false;
  }
  const { tblpY, tblpYSpec, topFromText } = block.floating;
  return (tblpYSpec === undefined ? (tblpY ?? 0) : 0) < (topFromText ?? 0);
};

export type FacingTableOffsets = ReadonlyMap<FlowBlock["id"], number>;

export const isFacingTable = (block: FlowBlock): boolean =>
  block.kind === "table" &&
  (block.floating?.tblpXSpec === "inside" ||
    block.floating?.tblpXSpec === "outside");

export const isTextAnchoredTable = (block: FlowBlock | undefined): boolean =>
  block?.kind === "table" && block.floating?.vertAnchor === "text";

type FloatingTablePageXOptions = {
  anchor: FloatingTablePosition;
  table: Pick<
    TableBlock,
    "bidi" | "indentCompatibility" | "justification" | "rows"
  >;
  tableWidth: number;
  marginWidth: number;
  pageWidth: number;
  marginLeft: number;
  textFrameWidth: number;
  textFrameLeft: number;
  pageNumber?: number;
};

/**
 * X of the table's left edge relative to the content-box left edge, px.
 */
export function resolveFloatingTableX(
  anchor: FloatingTablePosition,
  justification: TableBlock["justification"],
  tableWidth: number,
  contentWidth: number,
  pageNumber = 1,
): number {
  const spec = anchor.tblpXSpec;
  if (spec === "inside" || spec === "outside") {
    const isInsideLeft = pageNumber % 2 !== 0;
    return (spec === "inside") === isInsideLeft ? 0 : contentWidth - tableWidth;
  }
  if (spec === "left") {
    return 0;
  }
  if (spec === "right") {
    return contentWidth - tableWidth;
  }
  if (spec === "center") {
    return (contentWidth - tableWidth) / 2;
  }
  if (anchor.tblpX !== undefined) {
    return anchor.tblpX;
  }
  if (justification === "center") {
    return (contentWidth - tableWidth) / 2;
  }
  if (justification === "right") {
    return contentWidth - tableWidth;
  }
  return 0;
}

/**
 * Absolute page X after resolving the selected anchor frame and constraining
 * the table to the physical page.
 */
export function resolveFloatingTablePageX({
  anchor,
  table,
  tableWidth,
  marginWidth,
  pageWidth,
  marginLeft,
  textFrameWidth,
  textFrameLeft,
  pageNumber,
}: FloatingTablePageXOptions): number {
  let frameWidth = marginWidth;
  let frameLeft = marginLeft;
  switch (anchor.horzAnchor) {
    case "page":
      frameWidth = pageWidth;
      frameLeft = 0;
      break;
    case "text":
      frameWidth = textFrameWidth;
      frameLeft = textFrameLeft;
      break;
    case "margin":
    case undefined:
      break;
    default:
      anchor.horzAnchor satisfies never;
  }
  const resolvedX =
    frameLeft +
    resolveFloatingTableX(
      anchor,
      table.justification,
      tableWidth,
      frameWidth,
      pageNumber,
    );
  // With implicit leading placement in the margin frame, the legacy anchor
  // aligns the first cell's text edge. Explicit positions place the border.
  const leadingCellInset =
    (anchor.horzAnchor === "margin" || anchor.horzAnchor === undefined) &&
    anchor.tblpXSpec === undefined &&
    anchor.tblpX === undefined &&
    (table.justification ?? "left") === "left" &&
    table.bidi !== true
      ? resolveLegacyTableLeadingCellInset(table)
      : 0;
  const maxX = Math.max(0, pageWidth - tableWidth);
  return Math.max(0, Math.min(resolvedX - leadingCellInset, maxX));
}

type FloatingTableWrapOptions = {
  /** Left edge of the table's exclusion box relative to the frame left, px. */
  exclusionLeft: number;
  /** Right edge of the table's exclusion box relative to the frame left, px. */
  exclusionRight: number;
  /** Width of the text frame being wrapped against, px. */
  frameWidth: number;
};

/** Use the same single wrapping strip for normal, raised and painted tables.
 * A table wider than half the frame can start in its left half but leave
 * room for text only on its left. */
export function resolveFloatingTableWrapMargins({
  exclusionLeft,
  exclusionRight,
  frameWidth,
}: FloatingTableWrapOptions) {
  if (exclusionRight <= 0 || exclusionLeft >= frameWidth) {
    return { leftMargin: 0, rightMargin: 0 };
  }
  const margins = largestSideMargins(exclusionLeft, exclusionRight, frameWidth);
  return {
    leftMargin: Math.min(margins.leftMargin, frameWidth),
    rightMargin: Math.min(margins.rightMargin, frameWidth),
  };
}

type FloatingTableYOptions = {
  anchor: FloatingTablePosition | undefined;
  tableHeight: number;
  pageHeight: number;
  marginTop: number;
  marginBottom: number;
};

type FloatingTableY = {
  frame: "anchor" | "page";
  top: number;
};

/**
 * Resolve body table Y for measurement and pagination. A vertical alignment
 * supersedes a numeric offset. Text-relative alignments pin to the anchor
 * paragraph's top. With no explicit position the table follows the cursor.
 */
export function resolveFloatingTableY({
  anchor,
  tableHeight,
  pageHeight,
  marginTop,
  marginBottom,
}: FloatingTableYOptions): FloatingTableY | undefined {
  if (!anchor) {
    return undefined;
  }

  const spec = anchor.tblpYSpec;
  const frameTop = anchor.vertAnchor === "page" ? 0 : marginTop;
  if (spec === undefined) {
    const offset = anchor.tblpY;
    if (offset === undefined) {
      return undefined;
    }
    return anchor.vertAnchor === "text"
      ? { frame: "anchor", top: offset }
      : { frame: "page", top: frameTop + offset };
  }

  if (anchor.vertAnchor === "text") {
    return { frame: "anchor", top: 0 };
  }

  const contentHeight = Math.max(0, pageHeight - marginTop - marginBottom);
  switch (spec) {
    case "top":
      return { frame: "page", top: frameTop };
    case "center":
      return {
        frame: "page",
        top: frameTop + (contentHeight - tableHeight) / 2,
      };
    case "bottom":
      return { frame: "page", top: frameTop + contentHeight - tableHeight };
    case "inside":
    case "outside":
    case "inline":
      return { frame: "anchor", top: 0 };
    default:
      spec satisfies never;
      return spec;
  }
}
