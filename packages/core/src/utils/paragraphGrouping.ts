import type {
  BorderStyle,
  FlowBlock,
  Fragment,
  ParagraphBlock,
  ParagraphBorders,
  ParagraphFragment,
} from "../layout-engine/types";
import { resolvePhysicalParagraphInlineLayout } from "./paragraphInlineLayout";
import { pixelsToTwips } from "./units";

export type ParagraphGroupNeighbor = {
  readonly block: ParagraphBlock;
  /** Vertical gap between this neighbor's fragment edge and the current fragment edge, in pixels. */
  readonly gapPx?: number;
};

export type ParagraphBoxEdges = {
  /** Physical inset from the left content-area edge, in pixels. */
  readonly leftPx: number;
  /** Physical inset from the right content-area edge, in pixels. */
  readonly rightPx: number;
};

const toWholeTwips = (px: number): number => Math.round(pixelsToTwips(px));

/**
 * Resolve the physical horizontal box edges of a paragraph, accounting for
 * hanging indents (ECMA-376 §17.3.1.12, §17.3.1.24).
 */
export const resolveParagraphBoxEdges = (
  block: ParagraphBlock,
): ParagraphBoxEdges => {
  const { indentLeft, indentRight } =
    resolvePhysicalParagraphInlineLayout(block);
  const hanging = Math.max(0, block.attrs?.indent?.hanging ?? 0);
  const mirrorsHorizontalSides = block.attrs?.bidi === true;
  return {
    leftPx: indentLeft - (mirrorsHorizontalSides ? 0 : hanging),
    rightPx: indentRight - (mirrorsHorizontalSides ? hanging : 0),
  };
};

/**
 * Check whether two paragraphs share the same horizontal box edges in whole
 * twips (ECMA-376 §17.3.1.24).
 */
export const paragraphBoxEdgesMatch = (
  a: ParagraphBlock,
  b: ParagraphBlock,
): boolean => {
  const aEdges = resolveParagraphBoxEdges(a);
  const bEdges = resolveParagraphBoxEdges(b);
  return (
    toWholeTwips(aEdges.leftPx) === toWholeTwips(bEdges.leftPx) &&
    toWholeTwips(aEdges.rightPx) === toWholeTwips(bEdges.rightPx)
  );
};

/** Check if two individual border definitions are equal. */
export const bordersEqual = (a?: BorderStyle, b?: BorderStyle): boolean => {
  if (!a && !b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return (
    a.style === b.style &&
    a.width === b.width &&
    a.color === b.color &&
    (a.space ?? 0) === (b.space ?? 0)
  );
};

/**
 * Check if two ParagraphBorders form a group (ECMA-376 §17.3.1.24).
 */
export const bordersFormGroup = (
  a?: ParagraphBorders,
  b?: ParagraphBorders,
): boolean =>
  Boolean(a) &&
  Boolean(b) &&
  bordersEqual(a?.top, b?.top) &&
  bordersEqual(a?.bottom, b?.bottom) &&
  bordersEqual(a?.left, b?.left) &&
  bordersEqual(a?.right, b?.right) &&
  bordersEqual(a?.between, b?.between);

/**
 * Check if two adjacent paragraphs form a single border group: matching border
 * definitions and matching horizontal box edges in whole twips.
 */
export const paragraphsFormBorderGroup = (
  a?: ParagraphBlock,
  b?: ParagraphBlock,
): boolean => {
  if (!a || !b || b.attrs?.pageBreakBefore) {
    return false;
  }
  return (
    bordersFormGroup(a.attrs?.borders, b.attrs?.borders) &&
    paragraphBoxEdgesMatch(a, b)
  );
};

function borderExtent(border: BorderStyle | undefined): number {
  return (border?.space ?? 0) + (border?.width ?? 0);
}

type BorderAdvances = {
  readonly top: number;
  readonly bottom: number;
  readonly group: ParagraphFragment["borderGroup"];
};
const NO_EDGES: BorderAdvances = { top: 0, bottom: 0, group: undefined };

// Only the outer edges of a logical group displace text. Interior rules
// paint in the existing gap between the two paragraphs.
export function paragraphBorderAdvances(
  blocks: readonly FlowBlock[],
  index: number,
): BorderAdvances {
  const block = blocks[index];
  if (block?.kind !== "paragraph" || !block.attrs?.borders) return NO_EDGES;
  const { top, bottom } = block.attrs.borders;
  const prev = blocks[index - 1];
  const next = blocks[index + 1];
  const joinsPrev =
    prev?.kind === "paragraph" && paragraphsFormBorderGroup(prev, block);
  const joinsNext =
    next?.kind === "paragraph" && paragraphsFormBorderGroup(block, next);
  let group: ParagraphFragment["borderGroup"];
  if (joinsPrev) group = joinsNext ? "interior" : "last";
  else if (joinsNext) group = "first";
  return {
    top: joinsPrev ? 0 : borderExtent(top),
    bottom: joinsNext ? 0 : borderExtent(bottom),
    group,
  };
}

export function lineBorderAdvance(
  borders: BorderAdvances,
  index: number,
  count: number,
) {
  return (
    (index === 0 ? borders.top : 0) + (index === count - 1 ? borders.bottom : 0)
  );
}

// A fragment at the edge of a page has no page-local neighbor. Keep its
// side borders, but never invent an outer edge at a continuation.
export function fragmentBorderEdges(
  fragment: Pick<
    ParagraphFragment,
    "borderGroup" | "continuesFromPrev" | "continuesOnNext"
  >,
  borders: ParagraphBorders,
) {
  const hideTop =
    fragment.continuesFromPrev ||
    fragment.borderGroup === "interior" ||
    fragment.borderGroup === "last";
  const hideBottom =
    fragment.continuesOnNext ||
    fragment.borderGroup === "interior" ||
    fragment.borderGroup === "first";
  if (!hideTop && !hideBottom) return borders;
  const edges = { ...borders };
  if (hideTop) delete edges.top;
  if (hideBottom) delete edges.bottom;
  if (fragment.continuesFromPrev) delete edges.between;
  return edges;
}

const normalizeShadingKey = (shading?: string): string | undefined => {
  if (!shading) {
    return undefined;
  }
  const trimmed = shading.trim().toLowerCase();
  return trimmed.length > 0 ? trimmed : undefined;
};

/**
 * Check if two adjacent paragraphs belong to a matching shaded group.
 */
export const paragraphsShareShadingGroup = (
  a?: ParagraphBlock,
  b?: ParagraphBlock,
): boolean => {
  if (!a || !b) {
    return false;
  }
  const aShading = normalizeShadingKey(a.attrs?.shading);
  const bShading = normalizeShadingKey(b.attrs?.shading);
  return aShading !== undefined && aShading === bShading;
};

/**
 * Resolve the top offset (relative to the lower paragraph's top edge) of a
 * `w:between` border (ECMA-376 §17.3.1.7), placed below the upper paragraph's
 * `spaceAfter` with `w:space` separation.
 */
export const resolveBetweenBorderTopOffsetPx = ({
  between,
  gapPx,
  prevSpaceAfterPx,
}: {
  readonly between: BorderStyle;
  readonly gapPx?: number;
  readonly prevSpaceAfterPx?: number;
}): number => {
  const spacePx = Math.max(0, between.space ?? 0);
  const widthPx = Math.max(0, between.width ?? 0);
  if (gapPx === undefined) {
    return -spacePx - widthPx;
  }
  const effectiveGapPx = Math.max(0, gapPx);
  const effectivePrevAfterPx = Math.min(
    effectiveGapPx,
    Math.max(0, prevSpaceAfterPx ?? 0),
  );
  const rawOffsetPx = -effectiveGapPx + effectivePrevAfterPx + spacePx;
  return Math.min(rawOffsetPx, -widthPx);
};

export type ParagraphBorderVerticalOffsets = {
  /** Offset from `fragment.y` to the top of the border box (typically <= 0). */
  readonly topOffsetPx: number;
  /** Extension below `fragment.y + fragment.height` to the bottom of the border box (>= 0). */
  readonly bottomExtendPx: number;
};

/**
 * Resolve vertical border-box offsets for a paragraph within a border group,
 * keeping side borders continuous across inter-paragraph spacing and placing
 * `w:between` below the upper paragraph's `spaceAfter`.
 */
export const resolveParagraphBorderVerticalOffsets = ({
  block,
  borders,
  groupedWithPrev,
  groupedWithNext,
  prevParagraph,
  nextParagraph,
}: {
  readonly block: ParagraphBlock;
  readonly borders: ParagraphBorders;
  readonly groupedWithPrev: boolean;
  readonly groupedWithNext: boolean;
  readonly prevParagraph?: ParagraphGroupNeighbor;
  readonly nextParagraph?: ParagraphGroupNeighbor;
}): ParagraphBorderVerticalOffsets => {
  let topOffsetPx: number;
  if (groupedWithPrev) {
    topOffsetPx = borders.between
      ? resolveBetweenBorderTopOffsetPx({
          between: borders.between,
          ...(prevParagraph?.gapPx !== undefined
            ? { gapPx: prevParagraph.gapPx }
            : {}),
          ...(prevParagraph?.block.attrs?.spacing?.after !== undefined
            ? { prevSpaceAfterPx: prevParagraph.block.attrs.spacing.after }
            : {}),
        })
      : 0;
  } else {
    topOffsetPx = -borderExtent(borders.top);
  }

  let bottomExtendPx: number;
  if (groupedWithNext) {
    if (nextParagraph?.gapPx !== undefined) {
      if (borders.between) {
        const nextBetweenTopOffsetPx = resolveBetweenBorderTopOffsetPx({
          between: borders.between,
          gapPx: nextParagraph.gapPx,
          ...(block.attrs?.spacing?.after !== undefined
            ? { prevSpaceAfterPx: block.attrs.spacing.after }
            : {}),
        });
        bottomExtendPx = Math.max(
          0,
          nextParagraph.gapPx + nextBetweenTopOffsetPx,
        );
      } else {
        bottomExtendPx = Math.max(0, nextParagraph.gapPx);
      }
    } else {
      bottomExtendPx = 0;
    }
  } else {
    bottomExtendPx = borderExtent(borders.bottom);
  }

  return { topOffsetPx, bottomExtendPx };
};

/**
 * Resolve how far upward paragraph shading should extend to fill spacing
 * between consecutive paragraphs in a matching shaded group.
 */
export const resolveParagraphShadingGapTopPx = ({
  block,
  prevParagraph,
}: {
  readonly block: ParagraphBlock;
  readonly prevParagraph?: ParagraphGroupNeighbor;
}): number => {
  if (
    prevParagraph === undefined ||
    prevParagraph.gapPx === undefined ||
    prevParagraph.gapPx <= 0
  ) {
    return 0;
  }
  if (!paragraphsShareShadingGroup(prevParagraph.block, block)) {
    return 0;
  }
  return prevParagraph.gapPx;
};

/**
 * Build a `ParagraphGroupNeighbor` from an adjacent page fragment when both
 * fragments are paragraphs in the same column.
 */
export const adjacentParagraphNeighbor = (
  current: ParagraphFragment,
  neighborFragment: Fragment | undefined,
  neighborBlock: FlowBlock | undefined,
  side: "prev" | "next",
): ParagraphGroupNeighbor | undefined => {
  if (
    neighborFragment?.kind !== "paragraph" ||
    neighborBlock?.kind !== "paragraph"
  ) {
    return undefined;
  }
  if (Math.abs(current.x - neighborFragment.x) > 1) {
    return undefined;
  }
  const gapPx =
    side === "prev"
      ? current.y - (neighborFragment.y + neighborFragment.height)
      : neighborFragment.y - (current.y + current.height);
  if (gapPx < -0.5) {
    return undefined;
  }
  return {
    block: neighborBlock,
    gapPx: Math.max(0, gapPx),
  };
};
