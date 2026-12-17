/**
 * Where a header or footer story puts what its flow does not: a floating table
 * (`w:tblpPr`), an anchored text box, an anchored picture.
 *
 * The DOM painter and the display list both place these, and the header/footer
 * layout measures how far they reach, so the rule has one owner. Coordinates are relative to the story's flow origin, which is
 * `flowLeft` / `flowTop` on the page: the painter hands them to a positioned
 * container, the display list adds the origin back.
 */

import { emuToPixels } from "../../utils/units";
import { isFloatingTextBoxBlock } from "../types";
import type {
  FlowBlock,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../types";
import { resolveFloatingTableX } from "./floatingTablePosition";
import { readTextBoxAnchorBlockId } from "./textBoxAnchor";

export type HeaderFooterLayoutInfo = {
  flowTop: number;
  flowLeft: number;
  contentWidth: number;
  pageWidth: number;
  pageHeight: number;
  margins: {
    top: number;
    right: number;
    bottom: number;
    left: number;
  };
};

/** Whether a paragraph has nothing but blank text. */
export function isVisuallyEmptyParagraph(block: FlowBlock): boolean {
  if (block.kind !== "paragraph") {
    return false;
  }
  return block.runs.every(
    (run) => run.kind === "text" && run.text.trim().length === 0,
  );
}

/**
 * Whether an empty paragraph was authored as a spacer, and so keeps the
 * spacing its style gives it.
 */
export function preservesInheritedSpacing(block: ParagraphBlock): boolean {
  if (!isVisuallyEmptyParagraph(block)) {
    return false;
  }
  return (
    block.attrs?.styleId !== undefined ||
    block.attrs?.hasDirectParagraphFormatting === true ||
    block.attrs?.hasDirectParagraphMarkFormatting === true
  );
}

/**
 * Whether a header or footer paragraph holds the space on this side. Spacing
 * from a style is dropped on a paragraph with text (#380), and kept on an
 * empty one that was authored as a spacer.
 */
export const headerFooterHoldsSpacing = (
  block: ParagraphBlock,
  side: "before" | "after",
): boolean =>
  block.attrs?.spacingExplicit?.[side] === true ||
  preservesInheritedSpacing(block);

/**
 * The space above a paragraph's first line. The measure reserves it and both
 * painters start the lines below it. A blank paragraph measured to no height
 * holds none.
 */
export const headerFooterSpaceBefore = (
  block: ParagraphBlock,
  measure: Pick<ParagraphMeasure, "totalHeight">,
): number =>
  measure.totalHeight > 0 && headerFooterHoldsSpacing(block, "before")
    ? (block.attrs?.spacing?.before ?? 0)
    : 0;

function getPositionAlignment(
  position: { align?: string; alignment?: string } | undefined,
): string | undefined {
  return position?.align ?? position?.alignment;
}

type HeaderFooterHorizontalAnchorPoint = {
  left: number;
  alignment: "left" | "center" | "right";
};

type HeaderFooterHorizontalPosition = {
  relativeTo?: string;
  posOffset?: number;
  align?: string;
  alignment?: string;
};

function resolveHeaderFooterHorizontalAnchorPoint(
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): HeaderFooterHorizontalAnchorPoint {
  if (!h) {
    return { left: 0, alignment: "left" };
  }

  if (h.posOffset !== undefined) {
    const pageOffset = h.relativeTo === "page" ? -layout.flowLeft : 0;
    return { left: emuToPixels(h.posOffset) + pageOffset, alignment: "left" };
  }

  let align = getPositionAlignment(h);
  if (align === "inside") {
    align = "left";
  } else if (align === "outside") {
    align = "right";
  }
  const alignment = align === "center" || align === "right" ? align : "left";
  const frameWidth =
    h.relativeTo === "page" ? layout.pageWidth : layout.contentWidth;
  const frameLeft = h.relativeTo === "page" ? -layout.flowLeft : 0;
  if (alignment === "center") {
    return { left: frameLeft + frameWidth / 2, alignment };
  }
  if (alignment === "right") {
    return { left: frameLeft + frameWidth, alignment };
  }
  return { left: frameLeft, alignment };
}

export function resolveHeaderFooterFloatTop(
  floatImg: {
    height: number;
    paragraphY: number;
    position: {
      vertical?: {
        relativeTo?: string;
        posOffset?: number;
        align?: string;
        alignment?: string;
      };
    };
  },
  layout: HeaderFooterLayoutInfo,
): number {
  const v = floatImg.position.vertical;
  if (!v) {
    return floatImg.paragraphY;
  }

  const align = getPositionAlignment(v);
  const offsetPx =
    v.posOffset !== undefined ? emuToPixels(v.posOffset) : undefined;

  if (v.relativeTo === "page") {
    if (offsetPx !== undefined) {
      return offsetPx - layout.flowTop;
    }
    if (align === "top") {
      return -layout.flowTop;
    }
    if (align === "bottom") {
      return layout.pageHeight - floatImg.height - layout.flowTop;
    }
    if (align === "center") {
      return (layout.pageHeight - floatImg.height) / 2 - layout.flowTop;
    }
  }

  if (v.relativeTo === "margin") {
    const marginTop = layout.margins.top;
    const marginHeight =
      layout.pageHeight - layout.margins.top - layout.margins.bottom;
    if (offsetPx !== undefined) {
      return marginTop + offsetPx - layout.flowTop;
    }
    if (align === "top") {
      return marginTop - layout.flowTop;
    }
    if (align === "bottom") {
      return marginTop + marginHeight - floatImg.height - layout.flowTop;
    }
    if (align === "center") {
      return marginTop + (marginHeight - floatImg.height) / 2 - layout.flowTop;
    }
  }

  if (offsetPx !== undefined) {
    return floatImg.paragraphY + offsetPx;
  }

  return floatImg.paragraphY;
}

/**
 * Resolve the on-page position of a floating header/footer table
 * (`<w:tbl><w:tblpPr ...>`). ECMA-376 §17.4.57. Returns coordinates
 * relative to the HF container (which itself is positioned at the page's
 * header or footer slot).
 */
export function resolveHeaderFooterFloatingTablePosition(
  floating: NonNullable<TableBlock["floating"]>,
  measure: TableMeasure,
  layout: HeaderFooterLayoutInfo,
  sourceY: number,
): { left: number; top: number } {
  // Anchor-aware spec resolution: "right"/"bottom"/"center" are computed
  // relative to whichever frame the anchor selects (page vs margin).
  // Coordinates are returned relative to the HF container, so the page
  // anchor subtracts the HF flow origin (`flowLeft` / `flowTop`).
  const horzAnchor = floating.horzAnchor ?? "margin";
  const vertAnchor = floating.vertAnchor ?? "margin";
  const horzFrameWidth =
    horzAnchor === "page" ? layout.pageWidth : layout.contentWidth;
  const horzFrameOffset = horzAnchor === "page" ? -layout.flowLeft : 0;
  const vertFrameHeight =
    vertAnchor === "page"
      ? layout.pageHeight
      : layout.pageHeight - layout.margins.top - layout.margins.bottom;
  const vertFrameOffset =
    vertAnchor === "page"
      ? -layout.flowTop
      : layout.margins.top - layout.flowTop;

  // Horizontal. Match the body's resolveFloatingTableX order (§17.4.57):
  // tblpXSpec supersedes tblpX; inside/outside alias left/right (no facing pages).
  const left =
    horzFrameOffset +
    resolveFloatingTableX(
      floating,
      undefined,
      measure.totalWidth,
      horzFrameWidth,
    );

  // Vertical. A text anchor is the paragraph the table precedes, which starts
  // where the flow stands; an alignment keeps the table there.
  if (vertAnchor === "text") {
    const offset = floating.tblpYSpec === undefined ? floating.tblpY : 0;
    return { left, top: sourceY + (offset ?? 0) };
  }
  let top = sourceY;
  if (floating.tblpYSpec === "top") {
    top = vertFrameOffset;
  } else if (floating.tblpYSpec === "bottom") {
    top = vertFrameOffset + vertFrameHeight - measure.totalHeight;
  } else if (floating.tblpYSpec === "center") {
    top = vertFrameOffset + (vertFrameHeight - measure.totalHeight) / 2;
  } else if (floating.tblpY !== undefined) {
    top = vertFrameOffset + floating.tblpY;
  }

  return { left, top };
}

/**
 * The left edge of an anchored object (image or text box) in a header/footer,
 * honoring `wp:positionH` (relativeTo page/margin, align
 * left/center/right, or posOffset). Shared by floating images and text boxes so
 * a page-centered banner in the header lands centered like Word, not pinned to
 * the left. Ported from eigenpal/docx-editor#700.
 */
export function resolveHeaderFooterFloatLeftPx(
  width: number,
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): number {
  const anchor = resolveHeaderFooterHorizontalAnchorPoint(h, layout);
  let widthFactor = 0;
  if (anchor.alignment === "right") {
    widthFactor = 1;
  } else if (anchor.alignment === "center") {
    widthFactor = 0.5;
  }
  return anchor.left - width * widthFactor;
}

/** {@link resolveHeaderFooterFloatLeftPx} as a CSS `left`. */
export function resolveHeaderFooterFloatLeft(
  width: number,
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): string {
  const left = resolveHeaderFooterFloatLeftPx(width, h, layout);
  return left === 0 ? "0" : `${left}px`;
}

export function resolveHeaderFooterIntrinsicFrameHorizontalPosition(
  h: HeaderFooterHorizontalPosition | undefined,
  layout: HeaderFooterLayoutInfo,
): { left: string; transform?: string } {
  const anchor = resolveHeaderFooterHorizontalAnchorPoint(h, layout);
  if (anchor.alignment === "center") {
    return { left: `${anchor.left}px`, transform: "translateX(-50%)" };
  }
  if (anchor.alignment === "right") {
    return { left: `${anchor.left}px`, transform: "translateX(-100%)" };
  }
  return { left: anchor.left === 0 ? "0" : `${anchor.left}px` };
}

/**
 * Whether a text box is out of its story's flow. An explicit display mode keeps
 * it in.
 */
export function isPositionedHeaderFooterTextBoxBlock(
  block: TextBoxBlock,
): boolean {
  if (block.displayMode === "block" || block.displayMode === "inline") {
    return false;
  }
  return isFloatingTextBoxBlock(block);
}

type HeaderFooterTextBoxOptions = {
  readonly block: TextBoxBlock;
  readonly measure: TextBoxMeasure;
  /** Where the flow stands when it reaches the box. */
  readonly flowY: number;
  /** Top of every paragraph the flow has passed, by block id. */
  readonly paragraphTopById: ReadonlyMap<ParagraphBlock["id"], number>;
  readonly layout: HeaderFooterLayoutInfo;
};

/**
 * A text box's top-left corner. A `paragraph`-relative offset measures from the
 * paragraph holding the anchor, which the flow may already have passed.
 */
export function resolveHeaderFooterTextBoxPosition({
  block,
  measure,
  flowY,
  paragraphTopById,
  layout,
}: HeaderFooterTextBoxOptions): { left: number; top: number } {
  if (!block.position) {
    return { left: 0, top: flowY };
  }
  const anchorBlockId = readTextBoxAnchorBlockId(block);
  const paragraphY =
    block.position.vertical?.relativeTo === "paragraph" &&
    typeof anchorBlockId === "string"
      ? (paragraphTopById.get(anchorBlockId) ?? flowY)
      : flowY;
  return {
    left: resolveHeaderFooterFloatLeftPx(
      measure.width,
      block.position.horizontal,
      layout,
    ),
    top: resolveHeaderFooterFloatTop(
      { height: measure.height, paragraphY, position: block.position },
      layout,
    ),
  };
}
