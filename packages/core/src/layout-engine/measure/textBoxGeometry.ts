import type { ShapeGeometryAdjustment, ShapeType } from "@stll/docx-core/model";

import { DEFAULT_TEXTBOX_MARGINS } from "../types";

export type TextBoxMargins = {
  top: number;
  right: number;
  bottom: number;
  left: number;
};

export type TextBoxPresetGeometry = {
  borderRadius: number;
  textRectInset: TextBoxMargins;
};

const ZERO_INSET: TextBoxMargins = { top: 0, right: 0, bottom: 0, left: 0 };

/** Default `roundRect` corner adjustment per ECMA-376 §20.1.9.18 (`16667 / 100000`). */
const ROUND_RECT_DEFAULT_ADJ = 16_667;
const ROUND_RECT_MAX_ADJ = 50_000;
const ROUND_RECT_ADJ_SCALE = 100_000;
/**
 * Inner text-rectangle factor for `roundRect` per ECMA-376
 * `presetShapeDefinitions.xml`: `il = ssd2 * 29289 / 100000` (1 - sqrt(2)/2).
 */
const ROUND_RECT_TEXT_INSET_RATIO = 29_289 / 100_000;

function parseAdjustmentVal(
  adjustments: readonly ShapeGeometryAdjustment[] | undefined,
  name: string,
): number | undefined {
  if (!adjustments) {
    return undefined;
  }
  const entry = adjustments.find((gd) => gd.name === name);
  if (!entry) {
    return undefined;
  }
  const match = /^val\s+(-?\d+)$/u.exec(entry.formula.trim());
  if (!match?.[1]) {
    return undefined;
  }
  const parsed = Number.parseInt(match[1], 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

/**
 * Resolve DrawingML preset geometry corner radius and inner text-rectangle
 * inset for a text box (ECMA-376 §20.1.9.18).
 */
export function resolveTextBoxPresetGeometry(box: {
  width: number;
  height: number;
  shapeType?: ShapeType | undefined;
  geometryAdjustments?: readonly ShapeGeometryAdjustment[] | undefined;
}): TextBoxPresetGeometry {
  if (box.shapeType !== "roundRect") {
    return { borderRadius: 0, textRectInset: ZERO_INSET };
  }
  const shortSide = Math.max(0, Math.min(box.width, box.height));
  if (shortSide === 0) {
    return { borderRadius: 0, textRectInset: ZERO_INSET };
  }
  const rawAdj =
    parseAdjustmentVal(box.geometryAdjustments, "adj") ??
    ROUND_RECT_DEFAULT_ADJ;
  const clampedAdj = Math.max(0, Math.min(ROUND_RECT_MAX_ADJ, rawAdj));
  const borderRadius = shortSide * (clampedAdj / ROUND_RECT_ADJ_SCALE);
  const inset = borderRadius * ROUND_RECT_TEXT_INSET_RATIO;
  return {
    borderRadius,
    textRectInset: { top: inset, right: inset, bottom: inset, left: inset },
  };
}

/**
 * Combine `wps:bodyPr` margins with preset geometry text-rectangle insets.
 */
export function effectiveTextBoxMargins(box: {
  width: number;
  height: number;
  margins?: TextBoxMargins | undefined;
  shapeType?: ShapeType | undefined;
  geometryAdjustments?: readonly ShapeGeometryAdjustment[] | undefined;
}): TextBoxMargins {
  const base = box.margins ?? DEFAULT_TEXTBOX_MARGINS;
  const { textRectInset } = resolveTextBoxPresetGeometry(box);
  return {
    top: base.top + textRectInset.top,
    right: base.right + textRectInset.right,
    bottom: base.bottom + textRectInset.bottom,
    left: base.left + textRectInset.left,
  };
}
