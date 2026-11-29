/**
 * The faces the CLI lays out and measures with: the `@stll/folio-fonts`
 * bundle, read once per process.
 */

import {
  createFontsourceFaces,
  type FontsourceFaces,
} from "@stll/folio-core/fonts/fontsourceFaces";
import { createHeadlessMeasureProvider } from "@stll/folio-core/fonts/headlessMeasure";
import { folioFontFiles } from "@stll/folio-fonts/node";

let faces: FontsourceFaces | undefined;

/** The CLI's bundled faces from `@stll/folio-fonts`, shared by every render in the process. */
export const cliFontFaces = (): FontsourceFaces => {
  faces ??= createFontsourceFaces(folioFontFiles);
  return faces;
};

/** A run's face and size, as text is measured in it. */
export type MeasuredFont = {
  family: string;
  /** Font size in half-points, as `w:sz` states it. */
  halfPoints: number;
  bold: boolean;
  italic: boolean;
};

/** Twentieths of a point in one CSS pixel. */
const TWIPS_PER_PIXEL = 15;

let measureTextWidth:
  ((text: string, font: MeasuredFont) => number) | undefined;

/**
 * A text's advance width in twentieths of a point, from the bundled faces'
 * own metrics (a family the bundle lacks measures with its stand-in).
 */
export const measureText = (text: string, font: MeasuredFont): number => {
  if (measureTextWidth === undefined) {
    const { provider } = createHeadlessMeasureProvider(cliFontFaces().source, {
      shaper: null,
    });
    measureTextWidth = (value, { family, halfPoints, bold, italic }) =>
      provider.measureTextWidth(value, {
        fontFamily: family,
        fontSize: halfPoints / 2,
        bold,
        italic,
      }) * TWIPS_PER_PIXEL;
  }
  return measureTextWidth(text, font);
};
