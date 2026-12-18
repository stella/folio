/**
 * Tab measurement on a line: the width of content following a tab, decimal
 * tab prefixes, neighbouring tabs, and right-edge clamping.
 */

import { inlineImageBoundingBox } from "../../utils/rotationBoundingBox";
import type { Run } from "../types";
import { isFloatingImageRun } from "../types";
import { automaticRunGap } from "./automaticTextSpacing";
import { measureMathRun } from "./mathRunMetrics";
import { measureTextWidth } from "./measureProvider";
import {
  fieldMeasureText,
  isBlockLayoutImageRun,
  isFieldRun,
  isImageRun,
  isLineBreakRun,
  isMathRun,
  isTabRun,
  isTextRun,
  measureFieldWidth,
  runToFontStyle,
  WIDTH_TOLERANCE,
} from "./paragraphMeasureShared";

export function measureInlineWidthAfterTab(
  runs: Run[],
  tabIndex: number,
  fieldValues?: ReadonlyMap<number, string>,
): number {
  let width = 0;
  for (let i = tabIndex + 1; i < runs.length; i++) {
    const next = runs[i];
    if (!next || isTabRun(next) || isLineBreakRun(next)) {
      break;
    }
    if (isImageRun(next)) {
      if (isBlockLayoutImageRun(next)) {
        break;
      }
      if (!isFloatingImageRun(next)) {
        width += inlineImageBoundingBox(next).width || 0;
      }
      continue;
    }
    if (isTextRun(next)) {
      width += automaticRunGap(runs[i - 1], next);
      width += measureTextWidth(next.text || "", runToFontStyle(next));
    } else if (isFieldRun(next)) {
      width += measureFieldWidth(next, fieldMeasureText(next, fieldValues));
    } else if (isMathRun(next)) {
      width += measureMathRun(next).width;
    }
  }
  return width;
}

export function hasFollowingTabOnLine(runs: Run[], tabIndex: number): boolean {
  for (let i = tabIndex + 1; i < runs.length; i++) {
    const next = runs[i];
    if (!next || isLineBreakRun(next)) {
      break;
    }
    if (isImageRun(next) && isBlockLayoutImageRun(next)) {
      break;
    }
    if (isTabRun(next)) {
      return true;
    }
  }
  return false;
}

export function hasPriorTabOnLine(runs: Run[], tabIndex: number): boolean {
  for (let i = tabIndex - 1; i >= 0; i--) {
    const prior = runs[i];
    if (
      !prior ||
      isLineBreakRun(prior) ||
      (isImageRun(prior) && isBlockLayoutImageRun(prior))
    ) {
      break;
    }
    if (isTabRun(prior)) {
      return true;
    }
  }
  return false;
}

/**
 * Whether a tab to a default stop cannot reach it on the current line: the
 * next stop on the `w:defaultTabStop` grid lies past the line's right edge.
 * Such a tab moves to the next line instead of shrinking to the margin.
 * Authored `w:tab` stops keep their own handling.
 */
export function defaultTabStopPastLineEnd(
  tab: { alignment: string; explicit?: boolean },
  stopX: number,
  lineRightEdgeX: number,
): boolean {
  return (
    (tab.alignment === "start" || tab.alignment === "default") &&
    tab.explicit !== true &&
    stopX > lineRightEdgeX + WIDTH_TOLERANCE
  );
}

/** Preserved padding can span multiple differently styled runs. */
export function leadingSpaceWidthAfterTab(
  runs: readonly Run[],
  tabIndex: number,
): number {
  let width = 0;
  for (let i = tabIndex + 1; i < runs.length; i++) {
    const next = runs[i];
    if (!next || !isTextRun(next)) break;
    const spaces = next.text.match(/^ +/u)?.[0] ?? "";
    if (spaces) width += measureTextWidth(spaces, runToFontStyle(next));
    if (spaces.length !== next.text.length) break;
  }
  return width;
}

export function canClampTabToRightEdge(
  alignment: string,
  currentLineWidth: number,
  hasPriorTab: boolean,
  followingWidth: number,
  availableWidth: number,
): boolean {
  if (alignment === "start" || alignment === "default") {
    return (
      currentLineWidth > WIDTH_TOLERANCE &&
      (hasPriorTab || followingWidth <= availableWidth)
    );
  }
  return true;
}

/**
 * Width of the inline content preceding the first `.` in the runs that follow
 * a tab, used to anchor `decimal` tab stops. Mirrors `getTextAfterTab` +
 * decimal-prefix measurement in the painter (`renderParagraph.ts`) so the
 * measurer and painter agree on tab advance for decimal stops.
 *
 * Returns `undefined` when no decimal separator appears before the next tab
 * or line break: `calculateTabWidth` then aligns the end of that content.
 */
export function measureDecimalPrefixWidthAfterTab(
  runs: Run[],
  tabIndex: number,
  fieldValues?: ReadonlyMap<number, string>,
): number | undefined {
  let width = 0;
  for (let i = tabIndex + 1; i < runs.length; i++) {
    const next = runs[i];
    if (!next || isTabRun(next) || isLineBreakRun(next)) {
      break;
    }
    let text: string;
    if (isTextRun(next)) text = next.text;
    else if (isFieldRun(next)) text = fieldMeasureText(next, fieldValues);
    else if (isMathRun(next)) text = next.plainText || "[equation]";
    else continue;
    const decimalIndex = text.indexOf(".");
    width += automaticRunGap(runs[i - 1], next);
    width += measureTextWidth(
      decimalIndex === -1 ? text : text.slice(0, decimalIndex),
      runToFontStyle(next),
    );
    if (decimalIndex !== -1) return width;
  }
  return undefined;
}
