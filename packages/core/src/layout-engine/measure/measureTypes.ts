/**
 * Measurement data shapes.
 *
 * Pure type declarations shared by the provider seam (`measureProvider.ts`),
 * the pure helpers (`measureHelpers.ts`), and the canvas implementation
 * (`measureContainer.ts`). Types only — this module has no runtime and never
 * pulls canvas/DOM into an importer's graph.
 */

import type { DocumentFontFacts } from "../../fonts/documentFontFacts";

export type AutomaticTextSpacingPolicy = {
  latin: boolean;
  numbers: boolean;
  reverseFontFamily?: string | null;
};

/**
 * Font styling properties for measurement
 */
export type FontStyle = {
  automaticTextSpacing?: AutomaticTextSpacingPolicy;
  /** Embedded families owned by this editor, never ambient process state. */
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  /** Authored font-table facts owned by this document. */
  documentFontFacts?: DocumentFontFacts;
  fontFamily?: string;
  alternateFontFamily?: string;
  hAnsiFontFamily?: string;
  hAnsiAlternateFontFamily?: string;
  /**
   * East-Asian font for CJK code points. When set, `measureTextWidth` /
   * `measureRun` measure CJK code points with this font and the rest with
   * `fontFamily`, matching the painter's per-script span split so wrapping
   * and click positioning stay in sync.
   */
  eastAsiaFontFamily?: string;
  eastAsiaAlternateFontFamily?: string;
  /**
   * The run's effective `w:hint="eastAsia"`: the code points it moves measure
   * with `eastAsiaFontFamily` too.
   */
  eastAsiaHint?: boolean;
  /**
   * Complex-script font for Arabic, Hebrew, Indic and South-East Asian code
   * points. Same contract as `eastAsiaFontFamily`, over a different slot.
   */
  complexScriptFontFamily?: string;
  complexScriptAlternateFontFamily?: string;
  complexScriptFontSize?: number;
  complexScriptBold?: boolean;
  complexScriptItalic?: boolean;
  forceComplexScript?: boolean;
  fontSize?: number; // in points
  bold?: boolean;
  italic?: boolean;
  letterSpacing?: number; // in pixels
  textTransform?: "uppercase";
  fontVariant?: "small-caps";
  horizontalScale?: number;
  /** Enable pair kerning for runs whose authored threshold is met. */
  kerning?: boolean;
};

/**
 * Typography metrics for a font
 */
export type FontMetrics = {
  fontSize: number;
  /** Ink extent above the baseline: how far the glyphs actually reach. */
  ascent: number;
  /** Ink extent below the baseline. */
  descent: number;
  /**
   * Extent of the font's own box (hhea/OS-2), which is wider than the ink and
   * is what a browser builds an inline content area from. Line typography
   * (`calculateTypographyMetrics`) and painters position baselines against
   * this box rather than ink extents; carried beside `ascent`/`descent` so
   * callers needing glyph ink bounds still have them.
   */
  fontBoxAscent: number;
  fontBoxDescent: number;
  lineHeight: number;
  fontFamily: string;
  /** OS/2 single-line ratio for OOXML line spacing calculation */
  singleLineRatio: number;
};

/**
 * Result of measuring a text string
 */
export type TextMeasurement = {
  width: number;
  height: number;
  ascent: number;
  descent: number;
};

/**
 * Result of measuring a run of text
 */
export type RunMeasurement = {
  width: number;
  charWidths: number[]; // Width of each character for click positioning
  metrics: FontMetrics;
};

/**
 * What a table fragment paints directly above a row on its page: nothing,
 * when the row opens the fragment, or the row whose cells share its top edge.
 */
export type TableRowAbove =
  | { readonly kind: "opensFragment" }
  | { readonly kind: "row"; readonly rowIndex: number };

/** A row height a placement gives a row instead of its measured one. */
export type TableRowPlacedHeight = {
  readonly rowIndex: number;
  readonly height: number;
};

/**
 * The whole row a table continuation opens with: what its page shows above
 * it, and the rows of its band whose height that changes (`tableFragmentOpening`):
 * the row itself, as its top edge bands do, and the row a merged cell starting
 * there grows, as measurement grows it.
 */
export type TableFragmentOpening = {
  readonly rowIndex: number;
  readonly rowAbove: TableRowAbove;
  readonly rows: readonly TableRowPlacedHeight[];
};
