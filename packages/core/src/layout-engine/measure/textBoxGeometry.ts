import { DEFAULT_TEXTBOX_MARGINS } from "../types";
import type { TextBoxBlock, TextBoxMeasure } from "../types";

const ADJUSTMENT_SCALE = 100_000;
/** `roundRect` corner adjustment when `a:avLst` states none. */
const ROUND_RECT_DEFAULT_ADJUSTMENT = 16_667;
/** `roundRect` pins its adjustment here: the corners then meet. */
const ROUND_RECT_MAX_ADJUSTMENT = 50_000;
/** `roundRect` text rectangle: `il = x1 * 29289 / 100000`, where `x1` is the corner radius. */
const ROUND_RECT_TEXT_INSET_PER_RADIUS = 29_289 / ADJUSTMENT_SCALE;

const LITERAL_FORMULA_RE = /^val\s+(-?\d+)$/u;

type TextBoxGeometry = Pick<TextBoxBlock, "shapeType" | "geometryAdjustments">;

const statedAdjustment = (
  { geometryAdjustments }: TextBoxGeometry,
  name: string,
): number | undefined => {
  const formula = geometryAdjustments?.find((guide) => guide.name === name);
  const literal = LITERAL_FORMULA_RE.exec(formula?.formula.trim() ?? "")?.[1];
  return literal === undefined ? undefined : Number.parseInt(literal, 10);
};

/** The corner radius as a share of the box's short side, 0 to 0.5. */
export const textBoxCornerRatio = (geometry: TextBoxGeometry): number => {
  if (geometry.shapeType !== "roundRect") {
    return 0;
  }
  const adjustment =
    statedAdjustment(geometry, "adj") ?? ROUND_RECT_DEFAULT_ADJUSTMENT;
  return (
    Math.max(0, Math.min(ROUND_RECT_MAX_ADJUSTMENT, adjustment)) /
    ADJUSTMENT_SCALE
  );
};

/** The extent of a box's content, without insets. */
export type TextBoxContentSize = { width: number; height: number };

/** Whether each paragraph stays on one line, whatever the box's width. */
export const keepsTextOnOneLine = ({
  textWrap,
}: Pick<TextBoxBlock, "textWrap">): boolean => textWrap === "none";

const fitsWidth = (block: TextBoxBlock): boolean =>
  block.autoFit === "shape" && keepsTextOnOneLine(block);

/** The height the box states, or `undefined` when it follows its content. */
const statedHeight = (block: TextBoxBlock): number | undefined =>
  block.autoFit === "shape" ? undefined : block.height;

/**
 * The corner radius of a box holding `content`, in the size the box ends up
 * with. The radius insets the content, which makes a fitted side longer, which
 * makes the radius larger: a side of `s` px plus `growth` px per pixel of short
 * side closes at `s / (1 - growth)`, and `growth` is at most 0.3.
 */
export const fittedCornerRadius = (
  block: TextBoxBlock,
  content: TextBoxContentSize,
): number => {
  const ratio = textBoxCornerRatio(block);
  if (ratio === 0) {
    return 0;
  }
  const margins = block.margins ?? DEFAULT_TEXTBOX_MARGINS;
  const growth = 2 * ratio * ROUND_RECT_TEXT_INSET_PER_RADIUS;
  const width = fitsWidth(block)
    ? Math.max(
        block.width,
        (content.width + margins.left + margins.right) / (1 - growth),
      )
    : block.width;
  const height =
    statedHeight(block) ??
    (content.height + margins.top + margins.bottom) / (1 - growth);
  return Math.max(0, Math.min(width, height)) * ratio;
};

/** The body insets plus the distance the preset's text rectangle adds. */
export const textBoxContentInsets = (
  block: TextBoxBlock,
  cornerRadius: number,
): TextBoxMeasure["contentInsets"] => {
  const margins = block.margins ?? DEFAULT_TEXTBOX_MARGINS;
  const inset = cornerRadius * ROUND_RECT_TEXT_INSET_PER_RADIUS;
  return {
    top: margins.top + inset,
    right: margins.right + inset,
    bottom: margins.bottom + inset,
    left: margins.left + inset,
  };
};

/** The box around `content` whose corners have the given radius. */
export const textBoxFrame = (
  block: TextBoxBlock,
  content: TextBoxContentSize,
  cornerRadius: number,
): Omit<TextBoxMeasure, "kind" | "innerMeasures"> => {
  const contentInsets = textBoxContentInsets(block, cornerRadius);
  const { top, right, bottom, left } = contentInsets;
  return {
    width: fitsWidth(block)
      ? Math.max(block.width, content.width + left + right)
      : block.width,
    height: statedHeight(block) ?? content.height + top + bottom,
    cornerRadius,
    contentInsets,
  };
};
