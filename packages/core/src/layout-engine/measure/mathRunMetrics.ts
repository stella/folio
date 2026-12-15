import type { MathLayoutNode } from "../../types/mathLayout";
import { maxOf } from "../../utils/extremes";
import { getHorizontalScaleFactor } from "../../utils/horizontalScale";
import type { MathRun } from "../types";
import { DEFAULT_FONT_SIZE, ptToPx } from "./measureHelpers";
import { getFontMetrics, measureTextWidth } from "./measureProvider";
import type { FontStyle } from "./measureTypes";
import { toPaintedText } from "./textMeasurementPolicy";

const DEFAULT_MATH_FONT = "Cambria Math";
const SCRIPT_SCALE = 0.72;

type MathFontStyle = FontStyle & { fontFamily: string; fontSize: number };

export const mathRunFontStyle = (run: MathRun): MathFontStyle => {
  const fontFamily = run.fontFamily ?? DEFAULT_MATH_FONT;
  return {
    fontFamily,
    fontSize: run.fontSize ?? DEFAULT_FONT_SIZE,
    ...(fontFamily === DEFAULT_MATH_FONT
      ? {}
      : { alternateFontFamily: DEFAULT_MATH_FONT }),
    ...(run.embeddedFontFamilyMap === undefined
      ? {}
      : { embeddedFontFamilyMap: run.embeddedFontFamilyMap }),
    ...(run.documentFontFacts === undefined
      ? {}
      : { documentFontFacts: run.documentFontFacts }),
  };
};

type MathBox = { width: number; height: number };

const ELEMENT_WITH_SCRIPTS = new Set([
  "msub",
  "msup",
  "msubsup",
  "mmultiscripts",
  "munder",
  "mover",
  "munderover",
  "mroot",
]);

/** Use the painted tree so only visible tokens contribute to the estimate. */
const measureElement = (
  node: MathLayoutNode,
  style: FontStyle & { fontSize: number },
  glyphWidth: typeof measureTextWidth,
): MathBox => {
  const em = ptToPx(style.fontSize);
  if (node.kind === "token") {
    const tokenStyle = { ...style, bold: node.bold, italic: node.italic };
    return {
      width:
        glyphWidth(node.text, tokenStyle) +
        (node.operator && node.text ? em * 0.1 : 0),
      height: getFontMetrics(tokenStyle).lineHeight,
    };
  }
  if (node.kind === "space") {
    return { width: em * 0.2, height: 0 };
  }
  const { children, tag } = node;
  const boxes = children.map((child, index) =>
    measureElement(
      child,
      tag === "mfrac" || (index > 0 && ELEMENT_WITH_SCRIPTS.has(tag))
        ? { ...style, fontSize: style.fontSize * SCRIPT_SCALE }
        : style,
      glyphWidth,
    ),
  );
  const base = boxes.at(0) ?? { width: 0, height: 0 };
  const scripts = boxes.slice(1);
  const widest = maxOf(
    boxes.map(({ width }) => width),
    0,
  );
  const tallest = maxOf(
    boxes.map(({ height }) => height),
    0,
  );
  const totalHeight = boxes.reduce((sum, { height }) => sum + height, 0);
  switch (tag) {
    case "mfrac":
      return { width: widest + em * 0.2, height: totalHeight + em * 0.5 };
    case "munder":
    case "mover":
    case "munderover":
      return {
        width: widest,
        height: totalHeight + em * 0.12 * scripts.length,
      };
    case "msub":
    case "msup":
    case "msubsup":
    case "mmultiscripts":
      return {
        width:
          base.width +
          maxOf(
            scripts.map(({ width }) => width),
            0,
          ),
        height: Math.max(base.height, totalHeight - em * 0.3 * scripts.length),
      };
    case "msqrt":
    case "mroot":
      return {
        width:
          base.width +
          Math.max(glyphWidth("√", style), boxes.at(1)?.width ?? 0),
        height: tallest + em * 0.18,
      };
    case "mtable":
      return {
        width: widest,
        height: totalHeight + em * 0.2 * Math.max(0, boxes.length - 1),
      };
    case "mtr":
      return {
        width:
          boxes.reduce((sum, box) => sum + box.width, 0) +
          em * 0.5 * Math.max(0, boxes.length - 1),
        height: tallest,
      };
    default:
      return {
        width: boxes.reduce((sum, box) => sum + box.width, 0),
        height: tallest,
      };
  }
};

export const measureMathRun = (run: MathRun, glyphWidth = measureTextWidth) => {
  const style = mathRunFontStyle(run);
  const box =
    run.mathLayout === undefined
      ? {
          width: glyphWidth(toPaintedText(run.plainText || "[equation]"), {
            ...style,
            italic: true,
          }),
          height: getFontMetrics(style).lineHeight,
        }
      : measureElement(run.mathLayout, style, glyphWidth);
  return {
    height: box.height,
    naturalWidth: box.width,
    width: box.width * getHorizontalScaleFactor(run.horizontalScale),
  };
};
