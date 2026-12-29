/**
 * What the canvas of a page under test does with font sizes, asked by the
 * probe folio itself uses, so that a spec expects of a browser what folio does.
 */

import { expect, type Page } from "@playwright/test";

import {
  CANVAS_PROBE_TEXT,
  canvasFontSize,
  learnCanvasSizes,
} from "../../packages/core/src/layout-engine/measure/canvasFontSize";

/** A canvas that states the widths in `widths` and keeps which fonts it lacks. */
const canvasOf = (widths: ReadonlyMap<string, number>, missing: string[]) => ({
  font: "",
  measureText(): TextMetrics {
    const width = widths.get(this.font);
    if (width === undefined) missing.push(this.font);
    // SAFETY: only the width is read.
    return { width: width ?? 0 } as TextMetrics;
  },
});

/** Has `canvasFontSize` answer for the browser that shows `page`. */
export const learnPageCanvasSizes = async (page: Page): Promise<void> => {
  const fonts: string[] = [];
  learnCanvasSizes(canvasOf(new Map(), fonts));
  const widths = await page.evaluate(
    ({ asked, text }) => {
      const canvas = document.createElement("canvas").getContext("2d");
      if (canvas === null) throw new Error("no 2d canvas");
      return asked.map((font): [string, number] => {
        canvas.font = font;
        return [font, canvas.measureText(text).width];
      });
    },
    { asked: fonts, text: CANVAS_PROBE_TEXT },
  );
  const missing: string[] = [];
  learnCanvasSizes(canvasOf(new Map(widths), missing));
  expect(missing).toEqual([]);
};

/**
 * How much wider text of a size is laid out than the browser paints it: both
 * its canvas and its page cut a size to hundredths of a pixel, and folio lays
 * out by the exact one. 1 where sizes are kept. Below 1.001 from 8pt up.
 */
export const cutOf = (fontSizePx: number): number =>
  canvasFontSize(fontSizePx).scale;
