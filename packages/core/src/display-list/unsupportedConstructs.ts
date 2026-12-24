/**
 * Every construct name the builder or a backend can report. Named rather than
 * free-form so a consumer can switch over them, and so a typo cannot invent a
 * new category.
 */
import type {
  DisplayUnsupportedConstruct,
  DisplayUnsupportedItemPart,
} from "./types";

export const UNSUPPORTED_CONSTRUCT: {
  readonly [Construct in DisplayUnsupportedConstruct]: Construct;
} = {
  /** `w:effect` animations (blinkBackground, shimmer, …). */
  textEffect: "textEffect",
  /** `w:w` horizontal scale: folded into advances, but the glyphs are not narrowed. */
  horizontalScale: "horizontalScale",
  /** `w:em` emphasis marks. */
  emphasisMark: "emphasisMark",
  /** `w:emboss` / `w:imprint` / `w:shadow` shadow effects. */
  textShadowEffect: "textShadowEffect",
  /** `w:vanish` hidden text, suppressed as Word's print view does. */
  hiddenRun: "hiddenRun",
  /** OMML equations, painted as `renderMathFallback`'s plain text. */
  mathRun: "mathRun",
  /** An image whose bytes are in no format a backend draws (WMF/EMF/TIFF/GIF). */
  imageFormat: "imageFormat",
  /** Part of a picture a backend draws: the rest of the picture is painted. */
  pictureOmission: "pictureOmission",
  /** An image whose bytes the builder could not reach (remote or opaque `src`). */
  imageSource: "imageSource",
  /** A colour literal the producer could not resolve to concrete channels. */
  unresolvedColor: "unresolvedColor",
  /** Runs placed in logical order because the builder runs no bidi algorithm. */
  bidiReordering: "bidiReordering",
  /** `w:textDirection` vertical cell text. */
  verticalCellText: "verticalCellText",
  /** Page borders, which the layout does not carry. */
  pageBorders: "pageBorders",
  /** Watermarks, which the layout does not carry. */
  watermark: "watermark",
  /** Footnote bodies, which the layout does not carry. */
  footnoteContent: "footnoteContent",
  /** Header and footer stories, which the layout does not carry. */
  headerFooterContent: "headerFooterContent",
  /** `a:bodyPr` vertical anchoring modes not painted inside a text box (distributed/justified). */
  textBoxVerticalAlign: "textBoxVerticalAlign",
  /** A text box's `a:gradFill`: the primitives carry no gradient. */
  textBoxGradientFill: "textBoxGradientFill",
  /** Rounded text box corners: a rect primitive carries no radius. */
  textBoxRoundedCorners: "textBoxRoundedCorners",
  /** A fragment kind with no builder. */
  fragmentKind: "fragmentKind",
  /** A fragment whose block or measure is missing from the block lookup. */
  missingBlock: "missingBlock",
  /** A block/measure pair whose kinds disagree. */
  measureMismatch: "measureMismatch",
};

/**
 * Which of a block's paints a report is about, for a block that paints more
 * than one item of its own: a text box's fill and its outline.
 */
export const UNSUPPORTED_ITEM_PARTS: {
  readonly [Part in DisplayUnsupportedItemPart]: Part;
} = {
  textBoxFill: "textBoxFill",
  textBoxOutline: "textBoxOutline",
};

export type UnsupportedConstruct = DisplayUnsupportedConstruct;
