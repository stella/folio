/**
 * Paragraph fragments → primitives.
 *
 * This is where the display list earns its keep. The DOM painter never
 * computes a line's start x: it sets `text-align` on the fragment, a
 * `text-indent` on the first line, margins for float offsets, and lets the
 * browser place the glyphs (`renderParagraph.ts:2957` onwards). A PDF has no
 * such engine, so alignment, first-line and hanging indent, list-marker
 * footprint, float offsets and `floatSkipBefore` are all resolved here into one
 * number per line, and justification is resolved into the advances themselves
 * rather than deferred to a backend.
 *
 * Two cursors run side by side. `layoutX` is the measurer's content-area
 * coordinate, which is what tab stops are measured from and what line breaking
 * was decided on; `paintX` is where the glyphs actually land after alignment
 * moved the line. They differ by a constant per line, and conflating them would
 * put a right-aligned line's tabs on the wrong stops.
 */

import {
  lineFieldText,
  paintedFieldText,
  shownFieldPiece,
} from "../../fields/paintedFieldText";
import { sliceTextRun } from "../../internal/textRunSlice";
import { automaticRunGap } from "../../layout-engine/measure/automaticTextSpacing";
import {
  getListMarkerInlineWidth,
  getListMarkerVisualOffset,
  resolveListMarkerFont,
} from "../../layout-engine/measure/listMarkerWidth";
import { mathRunFontStyle } from "../../layout-engine/measure/mathRunMetrics";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
  ptToPx,
} from "../../layout-engine/measure/measureHelpers";
import {
  getFontMetrics,
  measureTextWidth,
} from "../../layout-engine/measure/measureProvider";
import type { FontStyle } from "../../layout-engine/measure/measureTypes";
import { measureFieldWidth } from "../../layout-engine/measure/paragraphMeasureShared";
import { defaultTabStopPastLineEnd } from "../../layout-engine/measure/paragraphTabs";
import {
  SMALL_CAPS_SCALE,
  smallCapsSegments,
} from "../../layout-engine/measure/smallCapsCasing";
import {
  calculateTabWidth,
  pixelsToTwips,
  type TabContext,
  type TabStop as TabCalcStop,
  type TabWidthResult,
} from "../../layout-engine/measure/tabCalculator";
import {
  isTextOutsideBand,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import {
  countCompressibleSpaces,
  toPaintedText,
} from "../../layout-engine/measure/textMeasurementPolicy";
import type {
  BorderStyle,
  FieldRun,
  MathRun,
  MeasuredLine,
  ParagraphBlock,
  ParagraphBorders,
  ParagraphFragment,
  ParagraphMeasure,
  Run,
  TabRun,
  TabStop,
  TextRun,
} from "../../layout-engine/types";
import { resolveParagraphBorderHorizontalOutsets } from "../../layout-painter/borderStroke";
import { getAutomaticTextColorForBackground } from "../../layout-painter/documentColors";
import {
  getLeaderChar,
  getRenderableListMarkerColor,
  getRenderableTextColor,
  paragraphHasTrackedChanges,
  planJustifiedLineSpaces,
  sliceRunsForLine,
  splitCollapsibleLineEdgeSpaces,
  splitTextRunsByEastAsia,
  startsAfterSoftWrap,
  takesJustifiedSlack,
  UNICODE_BIDI_BY_WRAPPER_CONTROL,
} from "../../layout-painter/renderParagraph";
import { isFloatingImageRun } from "../../layout-painter/renderUtils";
import { resolvedShaper } from "../../shaping/shaper";
import { getParagraphFrame } from "../../utils/paragraphFrame";
import {
  bordersFormGroup,
  fragmentBorderEdges,
  type ParagraphGroupNeighbor,
  paragraphsFormBorderGroup,
  resolveParagraphBorderVerticalOffsets,
  resolveParagraphBoxEdges,
  resolveParagraphShadingGapTopPx,
} from "../../utils/paragraphGrouping";
import {
  hangingPunctuationOverflow,
  inlinePictureVisibleBounds,
  isInlinePictureRun,
  justifiedFinalLineStretches,
  resolveParagraphLineGeometryForBlock,
  resolvePhysicalParagraphInlineLayout,
} from "../../utils/paragraphInlineLayout";
import type {
  HorizontalClipViewport,
  ParagraphLineGeometry,
} from "../../utils/paragraphInlineLayout";
import { inlineImageBoundingBox } from "../../utils/rotationBoundingBox";
import {
  hasDistinctHAnsiFont,
  SCRIPT_CLASS,
  type ScriptSegment,
  segmentByScript,
} from "../../utils/scriptSegments";
import { sanitizeExternalUrl } from "../../utils/urlSecurity";
import {
  DOUBLE_STROKE_GAP_FACTOR,
  HIT_REGION_KINDS,
  strokeCrossExtentPx,
} from "../primitives";
import type {
  DisplayColor,
  DisplayGlyphRun,
  DisplayHitRegionKind,
  DisplayHitRegionModel,
  DisplayLine,
  DisplayLinkTarget,
  DisplayPrimitive,
  DisplayRect,
  DisplayStroke,
} from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import { type BuildContext, trackedChangeColor } from "./buildContext";
import { DOC_CANVAS_TEXT, parseDisplayColor } from "./colors";
import { buildGlyphs, glyphRunText, type Glyphs } from "./glyphs";
import { paintImage } from "./imagePrimitives";
import { previewBleedPx } from "./previewPrimitives";
import type { PageComposer, RegionDescriptor } from "./regions";
import {
  resolveBorderStroke,
  underlinePattern,
  underlineStrokeCount,
  underlineWeight,
} from "./strokes";
import {
  strikethroughCenterYPx,
  underlineCenterYPx,
  underlineThicknessPx,
} from "./textDecorations";
import { unsupportedRunItem } from "./unsupported";
import {
  directionOfLevel,
  type LevelPiece,
  LINE_ORDER,
  resolveLineOrder,
  statedDirection,
  visualOffsets,
} from "./visualOrder";

/** Word's default hyperlink colour, applied when the run carries no colour of its own. */
const HYPERLINK_COLOR: DisplayColor = { r: 0x05, g: 0x63, b: 0xc1, a: 1 };

/** Matches the editable DOM painter's review-range treatment. */
const COMMENT_BACKGROUND: DisplayColor = { r: 255, g: 212, b: 0, a: 0.08 };
const COMMENT_BORDER: DisplayColor = { r: 180, g: 130, b: 0, a: 0.24 };
const COMMENT_BORDER_WIDTH_PX = 1;

/** `renderParagraph.ts:603-616`: a raised run paints 0.4em up, a lowered one 0.2em down. */
const SUPERSCRIPT_RISE_RATIO = 0.4;
const SUBSCRIPT_DROP_RATIO = 0.2;

/** Matches `RIGHT_EDGE_EPSILON_PX` in the painter and `WIDTH_TOLERANCE` in the measurer. */
const WIDTH_EPSILON_PX = 0.5;

/** `w:pBdr` bar borders hang this far left of the text (`renderParagraph.ts:3072`). */
const BAR_BORDER_OFFSET_PX = 8;
/** Word's review indicator sits in the page margin outside the paragraph. */
const REVIEW_BAR_OFFSET_PX = 24;
const REVIEW_BAR_COLOR: DisplayColor = { r: 0, g: 0, b: 0, a: 1 };

const AUTOMATIC_TEXT_COLOR_VALUES = new Set(["auto", "windowtext"]);

/** `w:color w:val="auto"` and its `windowtext` spelling, normalized as the painter normalizes them. */
const isAutomaticTextColor = (color: string): boolean =>
  AUTOMATIC_TEXT_COLOR_VALUES.has(
    color.trim().toLowerCase().replace(/^#/u, ""),
  );

const isNoteReferenceRun = (run: TextRun | TabRun): boolean =>
  run.footnoteRefId !== undefined || run.endnoteRefId !== undefined;

type PaintableRun = TextRun | FieldRun | MathRun;

/**
 * The colour a run's glyphs are actually painted in.
 *
 * `applyRunStyles` (`renderParagraph.ts:250-258`) sets no inline `color` for a
 * black or `auto` run, on purpose: the editor's `--doc-canvas-text` then adapts
 * to dark mode. A backend with no stylesheet would paint nothing at all, so
 * black is re-materialized here. This is the one place that knows the dropped
 * value was black; drop the fallback and every default-coloured run in the
 * export turns invisible.
 */
const resolveRunColor = (run: TextRun, context: BuildContext): DisplayColor => {
  const explicit = getRenderableTextColor(run);
  let color = explicit === undefined ? undefined : parseDisplayColor(explicit);

  const background = run.highlight ?? run.shading;
  const isTracked = run.isInsertion === true || run.isDeletion === true;
  const hasComments = run.commentIds !== undefined && run.commentIds.length > 0;
  if (background && explicit === undefined && !isTracked && !hasComments) {
    color = parseDisplayColor(getAutomaticTextColorForBackground(background));
  }
  if (isTracked) {
    color = trackedChangeColor(
      context.authorColors,
      run.changeAuthor,
      run.isSuggestion,
    );
  }
  if (run.hyperlink && run.hyperlink.noDefaultStyle !== true) {
    const direct = run.color?.trim();
    const directWins =
      direct &&
      !isAutomaticTextColor(direct) &&
      run.textColorSource === "direct";
    color =
      (directWins ? parseDisplayColor(direct) : undefined) ??
      color ??
      HYPERLINK_COLOR;
  }

  return color ?? DOC_CANVAS_TEXT;
};

const runFontStyle = (run: PaintableRun | TabRun): FontStyle =>
  run.kind === "math"
    ? {
        ...mathRunFontStyle(run),
        italic: true,
        ...(run.horizontalScale === undefined
          ? {}
          : { horizontalScale: run.horizontalScale }),
      }
    : buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE);

/** A field paints the text its line was measured at. */
const resolveFieldText = (run: FieldRun, context: BuildContext): string =>
  paintedFieldText(run, context.lineFields, context);

const paintableText = (run: PaintableRun, context: BuildContext): string => {
  switch (run.kind) {
    case "text":
      return toPaintedText(run.text);
    case "field":
      return toPaintedText(resolveFieldText(run, context));
    case "math":
      return toPaintedText(run.plainText || "[equation]");
  }
};

const reportHiddenRun = (context: BuildContext): void => {
  context.unsupported.report({
    construct: UNSUPPORTED_CONSTRUCT.hiddenRun,
    pageIndex: context.pageIndex,
    detail: "w:vanish text is suppressed, as Word's print view suppresses it",
  });
};

const convertTabStop = (stop: TabStop): TabCalcStop => ({
  val: stop.val,
  pos: stop.pos,
  ...(stop.leader === undefined ? {} : { leader: stop.leader }),
});

type LineSink = {
  readonly visibleBand: VisibleBand | undefined;
  readonly backgrounds: DisplayPrimitive[];
  readonly glyphs: DisplayPrimitive[];
  readonly decorations: DisplayPrimitive[];
};

const horizontalLine = (
  xPx: number,
  widthPx: number,
  yPx: number,
  stroke: DisplayStroke,
): DisplayLine => ({
  kind: "line",
  x1Px: xPx,
  y1Px: yPx,
  x2Px: xPx + widthPx,
  y2Px: yPx,
  stroke,
});

export type ParagraphPaintOptions = {
  /** Where the primitives and the regions over them are collected. */
  readonly composer: PageComposer;
  readonly fragment: ParagraphFragment;
  readonly block: ParagraphBlock;
  readonly measure: ParagraphMeasure;
  readonly context: BuildContext;
  readonly inlinePictureViewport?: HorizontalClipViewport;
  /** Vertical slice shown by an enclosing split-row clip, in page coordinates. */
  readonly visibleBand?: VisibleBand;
  /** Borders of the adjacent paragraphs, for ECMA-376 §17.3.1.24 border grouping. */
  readonly prevBorders?: ParagraphBorders;
  readonly nextBorders?: ParagraphBorders;
  /** Adjacent paragraphs and vertical gaps for box-edge grouping, shading fill, and `w:between`. */
  readonly prevParagraph?: ParagraphGroupNeighbor;
  readonly nextParagraph?: ParagraphGroupNeighbor;
};

/** Paint the paragraph's own background and border box, before any line. */
const paintParagraphChrome = ({
  fragment,
  block,
  context,
  prevBorders,
  nextBorders,
  prevParagraph,
  nextParagraph,
}: ParagraphPaintOptions): DisplayPrimitive[] => {
  const primitives: DisplayPrimitive[] = [];

  const shading = block.attrs?.shading;
  if (shading) {
    const fill = parseDisplayColor(shading);
    if (fill) {
      const shadingGapTopPx = resolveParagraphShadingGapTopPx({
        block,
        ...(prevParagraph === undefined ? {} : { prevParagraph }),
      });
      primitives.push({
        kind: "rect",
        rect: {
          xPx: fragment.x,
          yPx: fragment.y - shadingGapTopPx,
          widthPx: fragment.width,
          heightPx: fragment.height + shadingGapTopPx,
        },
        fill,
      });
    } else {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `paragraph shading ${shading}`,
      });
    }
  }

  if (paragraphHasTrackedChanges(block)) {
    primitives.push({
      kind: "line",
      x1Px: fragment.x - REVIEW_BAR_OFFSET_PX,
      y1Px: fragment.y,
      x2Px: fragment.x - REVIEW_BAR_OFFSET_PX,
      y2Px: fragment.y + fragment.height,
      stroke: { color: REVIEW_BAR_COLOR, thicknessPx: 2, pattern: "solid" },
    });
  }

  const allBorders = block.attrs?.borders;
  if (!allBorders) {
    return primitives;
  }

  const groupedWithPrev = prevParagraph
    ? paragraphsFormBorderGroup(prevParagraph.block, block)
    : bordersFormGroup(prevBorders, allBorders);
  const groupedWithNext = nextParagraph
    ? paragraphsFormBorderGroup(block, nextParagraph.block)
    : bordersFormGroup(allBorders, nextBorders);
  const borders = fragmentBorderEdges(fragment, allBorders);
  const topBorder = groupedWithPrev ? borders.between : borders.top;
  const bottomBorder = groupedWithNext ? undefined : borders.bottom;
  const outsets = resolveParagraphBorderHorizontalOutsets(
    borders,
    topBorder !== undefined || bottomBorder !== undefined,
  );
  const boxEdges = resolveParagraphBoxEdges(block);
  const verticalOffsets = resolveParagraphBorderVerticalOffsets({
    block,
    borders,
    groupedWithPrev,
    groupedWithNext,
    ...(prevParagraph === undefined ? {} : { prevParagraph }),
    ...(nextParagraph === undefined ? {} : { nextParagraph }),
  });

  const boxLeft = fragment.x + boxEdges.leftPx - outsets.left;
  const boxRight =
    fragment.x + fragment.width - (boxEdges.rightPx - outsets.right);
  const boxTop = fragment.y + verticalOffsets.topOffsetPx;
  const boxBottom =
    fragment.y + fragment.height + verticalOffsets.bottomExtendPx;

  const push = (
    border: BorderStyle | undefined,
    line: (stroke: DisplayStroke) => DisplayLine,
  ) => {
    if (!border) {
      return;
    }
    const { stroke, unresolvedColor } = resolveBorderStroke(border);
    if (unresolvedColor !== undefined) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `paragraph border colour ${unresolvedColor}`,
      });
    }
    if (stroke) {
      primitives.push(line(stroke));
    }
  };

  // `box-sizing: border-box` puts the stroke inside the border box, and a
  // display-list stroke is centred on its path, so each edge sits half a
  // thickness inside the box it belongs to.
  push(topBorder, (stroke) => ({
    kind: "line",
    x1Px: boxLeft,
    y1Px: boxTop + stroke.thicknessPx / 2,
    x2Px: boxRight,
    y2Px: boxTop + stroke.thicknessPx / 2,
    stroke,
  }));
  push(bottomBorder, (stroke) => ({
    kind: "line",
    x1Px: boxLeft,
    y1Px: boxBottom - stroke.thicknessPx / 2,
    x2Px: boxRight,
    y2Px: boxBottom - stroke.thicknessPx / 2,
    stroke,
  }));
  push(borders.left, (stroke) => ({
    kind: "line",
    x1Px: boxLeft + stroke.thicknessPx / 2,
    y1Px: boxTop,
    x2Px: boxLeft + stroke.thicknessPx / 2,
    y2Px: boxBottom,
    stroke,
  }));
  push(borders.right, (stroke) => ({
    kind: "line",
    x1Px: boxRight - stroke.thicknessPx / 2,
    y1Px: boxTop,
    x2Px: boxRight - stroke.thicknessPx / 2,
    y2Px: boxBottom,
    stroke,
  }));
  push(borders.bar, (stroke) => ({
    kind: "line",
    x1Px: fragment.x - BAR_BORDER_OFFSET_PX + stroke.thicknessPx / 2,
    y1Px: fragment.y,
    x2Px: fragment.x - BAR_BORDER_OFFSET_PX + stroke.thicknessPx / 2,
    y2Px: fragment.y + fragment.height,
    stroke,
  }));

  return primitives;
};

type JustificationPlan = {
  /** Added to every compressible space's advance. Negative contracts the line. */
  readonly spaceDeltaPx: number;
};

type ResolveJustificationOptions = {
  readonly line: MeasuredLine;
  readonly alignment: "left" | "center" | "right" | "justify";
  /** The line's text room, from the geometry that places its glyphs. */
  readonly textWidthPx: number;
  readonly isLastLine: boolean;
  readonly finalLineStretches: boolean;
  readonly shrinkableSpaces: number;
};

/**
 * Resolve `renderParagraph.ts:2404-2437` into one number.
 *
 * The painter has three branches (explicit contraction via `word-spacing`, an
 * explicit expansion for tab-bearing lines, and CSS `text-align: justify` for
 * the rest) that all mean the same thing: spread the difference between the
 * measured line and its capacity across the compressible spaces. A display list
 * has no CSS branch, so all three collapse to the delta.
 *
 * The capacity is the geometry's text width, the span between where the
 * line's glyphs start and its right edge, so a first line that starts past
 * a list marker or an indent fills to the margin and no further.
 */
const resolveJustification = ({
  line,
  alignment,
  textWidthPx,
  isLastLine,
  finalLineStretches,
  shrinkableSpaces,
}: ResolveJustificationOptions): JustificationPlan => {
  if (alignment !== "justify" || shrinkableSpaces === 0) {
    return { spaceDeltaPx: 0 };
  }

  const overfullPx =
    line.width - textWidthPx - hangingPunctuationOverflow(line, textWidthPx);

  const finalContractionPx =
    line.justificationPaint?.type === "space-contraction"
      ? line.justificationPaint.contractionPx
      : undefined;
  const compressFinalLine =
    isLastLine &&
    finalContractionPx !== undefined &&
    finalContractionPx > WIDTH_EPSILON_PX &&
    overfullPx > WIDTH_EPSILON_PX;

  if (compressFinalLine) {
    return { spaceDeltaPx: -(finalContractionPx ?? 0) / shrinkableSpaces };
  }
  if (!isLastLine || finalLineStretches) {
    if (Math.abs(overfullPx) <= WIDTH_EPSILON_PX) {
      return { spaceDeltaPx: 0 };
    }
    return { spaceDeltaPx: -overfullPx / shrinkableSpaces };
  }
  return { spaceDeltaPx: 0 };
};

/**
 * The editable-model range a run's glyphs came from, or `undefined` when they
 * have no counterpart there.
 *
 * Every story qualifies, named. A header, footer or note run's positions belong
 * to that story's own document, and a range that said only "start 12" could be
 * used against the body and address unrelated content; one that says which
 * document it came from can be routed into it instead.
 */
const modelRangeOf = (
  run: TextRun,
  context: BuildContext,
): DisplayGlyphRun["pmRange"] =>
  run.pmStart === undefined || run.pmEnd === undefined
    ? undefined
    : { start: run.pmStart, end: run.pmEnd, story: context.story };

type DirectionPiece = LevelPiece & {
  readonly direction: DisplayGlyphRun["direction"];
};

/** A stretch of a text run, with the model range its characters hold. */
const textRunPiece = (run: TextRun, { start, end }: LevelPiece): TextRun =>
  sliceTextRun(run, start, end);

type EmitGlyphRunOptions = {
  readonly sink: LineSink;
  readonly context: BuildContext;
  readonly run: TextRun;
  readonly glyphs: Glyphs;
  readonly style: FontStyle;
  readonly paintXPx: number;
  readonly baselineYPx: number;
  readonly lineTopYPx: number;
  readonly lineHeightPx: number;
  readonly characterFillBand?: MeasuredLine["characterFillBand"];
  readonly direction: DisplayGlyphRun["direction"];
  /**
   * Absent for glyphs the model does not contain: a list marker, a substituted
   * field value, a tab leader. An approximate range is worse than none, since
   * an editing surface maps clicks and selections through it.
   */
  readonly pmRange?: DisplayGlyphRun["pmRange"];
  readonly decorationRange?: DisplayGlyphRun["decorationRange"];
  /** Set for a line-edge space run painted at no width. */
  readonly collapsedEdge?: DisplayGlyphRun["collapsedEdge"];
};

/**
 * The direction of a run whose level nothing resolved: the wrapper the author
 * wrote around it (`w:bdo`, `w:dir`), or the paragraph's own.
 */
const unresolvedDirection = (
  run: Run,
  paragraphIsRtl: boolean,
): DisplayGlyphRun["direction"] =>
  (run.kind === "text" || run.kind === "field"
    ? statedDirection(run)
    : undefined) ?? (paragraphIsRtl ? "rtl" : "ltr");

const reportUnresolvedOrder = (context: BuildContext): void => {
  context.unsupported.report({
    construct: UNSUPPORTED_CONSTRUCT.bidiReordering,
    pageIndex: context.pageIndex,
    detail:
      "a right-to-left line is placed in logical order; the text shaper is not loaded",
  });
};

/**
 * The wrapper's control, for the backend that resolves the order itself.
 *
 * The direction alone does not separate the two: an override forces the
 * order, an embedding leaves the algorithm to resolve within it.
 */
const runUnicodeBidi = (run: TextRun): DisplayGlyphRun["unicodeBidi"] =>
  run.bidiWrapper === undefined
    ? undefined
    : UNICODE_BIDI_BY_WRAPPER_CONTROL[run.bidiWrapper.control];

/** One same-size stretch of a split `w:smallCaps` run, ready to paint. */
type SmallCapsGlyphRunSegment = {
  readonly text: string;
  readonly fontSizePx: number;
  readonly advancesPx: readonly number[];
  readonly widthPx: number;
};

/**
 * `glyphs` split into same-size stretches for a `w:smallCaps` run, or
 * `undefined` when it has no lowercase letter (a heading typed in caps, a run
 * of digits and punctuation): that run paints as the single glyph run it
 * always did, no backend work spent on a split it does not need.
 *
 * Every backend draws one glyph size per `glyphRun` (a PDF's `Tf` sets the
 * whole text-showing operation's size; a DOM span sets one `font-size`), so a
 * mixed-size run becomes a short run of primitives instead of one primitive
 * with glyphs a backend cannot all draw at the size it is told. `advancesPx`
 * is sliced from the already-measured run — the widths line breaking decided
 * on — never re-measured, so the split cannot disagree with the width the
 * line was fitted at.
 */
const smallCapsGlyphRunSegments = (
  glyphs: Glyphs,
  fontSizePx: number,
): readonly SmallCapsGlyphRunSegment[] | undefined => {
  const segments = smallCapsSegments(glyphs.text);
  if (!segments.some((segment) => segment.small)) {
    return undefined;
  }
  const smallFontSizePx = fontSizePx * SMALL_CAPS_SCALE;
  const result: SmallCapsGlyphRunSegment[] = [];
  let advanceIndex = 0;
  for (const segment of segments) {
    const codePointCount = [...segment.text].length;
    const advancesPx = glyphs.advancesPx.slice(
      advanceIndex,
      advanceIndex + codePointCount,
    );
    advanceIndex += codePointCount;
    result.push({
      text: segment.text,
      fontSizePx: segment.small ? smallFontSizePx : fontSizePx,
      advancesPx,
      widthPx: advancesPx.reduce((sum, advance) => sum + advance, 0),
    });
  }
  return result;
};

/**
 * One `glyphRun` plus everything painted around it: the run's background rect
 * first, then the glyphs, then the decorations whose geometry CSS would have
 * derived from the font.
 */
const emitGlyphRun = ({
  sink,
  context,
  run,
  glyphs,
  style,
  paintXPx,
  baselineYPx,
  lineTopYPx,
  lineHeightPx,
  characterFillBand,
  direction,
  pmRange,
  decorationRange,
  collapsedEdge,
}: EmitGlyphRunOptions): void => {
  if (glyphs.text.length === 0) {
    return;
  }

  const fontSizePx = ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE);
  const color = resolveRunColor(run, context);

  let runBaselineYPx = baselineYPx - (run.positionPx ?? 0);
  if (run.superscript) {
    runBaselineYPx -= fontSizePx * SUPERSCRIPT_RISE_RATIO;
  } else if (run.subscript) {
    runBaselineYPx += fontSizePx * SUBSCRIPT_DROP_RATIO;
  }

  // Clipping alone leaves invisible text available to PDF search and copy.
  // An overhanging picture can be visible even when its adjacent text is not.
  if (sink.visibleBand) {
    const metrics = getFontMetrics(style);
    if (
      isTextOutsideBand(
        sink.visibleBand,
        runBaselineYPx - metrics.fontBoxAscent,
        runBaselineYPx + metrics.fontBoxDescent,
      )
    )
      return;
  }

  const commentIds = run.commentIds ?? [];
  const background = run.highlight ?? run.shading;
  if (commentIds.length > 0 && glyphs.widthPx > 0) {
    const metrics = getFontMetrics(style);
    const rect = {
      xPx: paintXPx,
      yPx: runBaselineYPx - metrics.fontBoxAscent,
      widthPx: glyphs.widthPx,
      heightPx: metrics.fontBoxAscent + metrics.fontBoxDescent,
    };
    sink.backgrounds.push({ kind: "rect", rect, fill: COMMENT_BACKGROUND });
    sink.decorations.push(
      horizontalLine(paintXPx, glyphs.widthPx, rect.yPx + rect.heightPx - 0.5, {
        color: COMMENT_BORDER,
        thicknessPx: COMMENT_BORDER_WIDTH_PX,
        pattern: "solid",
      }),
    );
    for (const commentId of commentIds) {
      const rects = context.commentRects.get(commentId);
      if (rects === undefined) {
        context.commentRects.set(commentId, [rect]);
      } else {
        rects.push(rect);
      }
    }
  } else if (background && glyphs.widthPx > 0) {
    const fill = parseDisplayColor(background);
    if (fill) {
      let yPx: number;
      let heightPx: number;
      if (characterFillBand) {
        yPx = lineTopYPx + characterFillBand.topPx;
        heightPx = characterFillBand.heightPx;
      } else {
        const metrics = getFontMetrics(style);
        yPx = runBaselineYPx - metrics.fontBoxAscent;
        heightPx = metrics.fontBoxAscent + metrics.fontBoxDescent;
      }
      sink.backgrounds.push({
        kind: "rect",
        rect: {
          xPx: paintXPx,
          yPx,
          widthPx: glyphs.widthPx,
          heightPx,
        },
        fill,
      });
    } else {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `run background ${background}`,
      });
    }
  }

  const font = context.fonts.intern({
    fontFamily: style.fontFamily ?? DEFAULT_FONT_FAMILY,
    ...(style.alternateFontFamily === undefined
      ? {}
      : { alternateFontFamily: style.alternateFontFamily }),
    ...(style.bold === undefined ? {} : { bold: style.bold }),
    ...(style.italic === undefined ? {} : { italic: style.italic }),
    measureStyle: style,
  });

  // `w:outline` paints the glyph as an outline; the painter emits a 1px
  // `-webkit-text-stroke` in the run's own colour.
  const stroke: DisplayStroke | undefined = run.textOutline
    ? { color, thicknessPx: 1, pattern: "solid" }
    : undefined;

  const unicodeBidi = runUnicodeBidi(run);

  const commonFields = {
    font,
    color,
    baselineYPx: runBaselineYPx,
    direction,
    ...(unicodeBidi === undefined ? {} : { unicodeBidi }),
    ...(stroke === undefined ? {} : { stroke }),
    ...(pmRange === undefined ? {} : { pmRange }),
    ...(decorationRange === undefined ? {} : { decorationRange }),
    ...(collapsedEdge === undefined ? {} : { collapsedEdge }),
  } as const;

  // A `w:smallCaps` run whose lowercase letters need shrinking paints as one
  // `glyphRun` per same-size stretch — a backend has no way to draw two
  // glyph sizes from one `fontSizePx` — left to right in reading order (safe
  // because a script `smallCapsSegments` ever marks "small" is always LTR: no
  // cased script is also right-to-left).
  const smallCapsRuns =
    style.fontVariant === "small-caps" && direction === "ltr"
      ? smallCapsGlyphRunSegments(glyphs, fontSizePx)
      : undefined;
  if (smallCapsRuns === undefined) {
    sink.glyphs.push({
      kind: "glyphRun",
      fontSizePx,
      xPx: paintXPx,
      ...glyphRunText(glyphs),
      ...commonFields,
    });
  } else {
    // Uniform per-run CSS (letter/word spacing, horizontal scale): identical
    // on every segment the split emits, same as it would be on the one
    // primitive this run would otherwise paint as.
    const adjustments =
      glyphs.adjustments === undefined
        ? {}
        : { adjustments: glyphs.adjustments };
    let segmentXPx = paintXPx;
    let segmentTextOffset = 0;
    for (const segment of smallCapsRuns) {
      sink.glyphs.push({
        kind: "glyphRun",
        fontSizePx: segment.fontSizePx,
        xPx: segmentXPx,
        text: segment.text,
        advancesPx: segment.advancesPx,
        kerning: glyphs.kerning,
        smallCaps: true,
        ...adjustments,
        ...commonFields,
        ...(decorationRange === undefined
          ? {}
          : {
              decorationRange: {
                ...decorationRange,
                textOffset: decorationRange.textOffset + segmentTextOffset,
              },
            }),
      });
      segmentXPx += segment.widthPx;
      segmentTextOffset += segment.text.length;
    }
  }

  emitDecorations({
    sink,
    run,
    color,
    context,
    xPx: paintXPx,
    glyphs,
    baselineYPx: runBaselineYPx,
    fontSizePx,
  });

  if (run.hyperlink) {
    const target = resolveLinkTarget(run.hyperlink.href, context);
    if (target) {
      context.links.push({
        rect: {
          xPx: paintXPx,
          yPx: lineTopYPx,
          widthPx: glyphs.widthPx,
          heightPx: lineHeightPx,
        },
        target,
        ...(run.hyperlink.tooltip === undefined
          ? {}
          : { tooltip: run.hyperlink.tooltip }),
      });
    }
  }

  reportRunEffects(run, context);
};

type UnderlineSpan = { readonly xPx: number; readonly widthPx: number };

/**
 * The ordinary space, the only character `words` breaks an underline at.
 *
 * It is the same character justification stretches (`countCompressibleSpaces`):
 * a no-break space holds two words together, so Word underlines through it.
 */
const WORD_SEPARATOR = " ";

/**
 * Where an underline is drawn under a run: the whole run, or one span per word.
 *
 * Word's `words` member underlines the words and not the gaps between them.
 * CSS cannot express that, so the editor underlines the run whole
 * (`text-decoration-skip-ink` skips descender ink, and
 * `text-decoration-skip: spaces` never shipped). A display list carries one
 * advance per code point, so here the member is exact rather than approximated.
 */
const underlineSpans = (
  glyphs: Glyphs,
  xPx: number,
  perWord: boolean,
): readonly UnderlineSpan[] => {
  if (!perWord) {
    return [{ xPx, widthPx: glyphs.widthPx }];
  }
  const spans: UnderlineSpan[] = [];
  let cursorPx = xPx;
  let wordStartPx: number | undefined;
  let index = 0;
  const pushWord = (endPx: number): void => {
    if (wordStartPx !== undefined && endPx > wordStartPx) {
      spans.push({ xPx: wordStartPx, widthPx: endPx - wordStartPx });
    }
    wordStartPx = undefined;
  };
  // `advancesPx` is one entry per painted code point, in the order `for…of`
  // yields them, so the index walks both together.
  for (const char of glyphs.text) {
    const advancePx = glyphs.advancesPx[index] ?? 0;
    index += 1;
    if (char === WORD_SEPARATOR) {
      pushWord(cursorPx);
    } else if (wordStartPx === undefined) {
      wordStartPx = cursorPx;
    }
    cursorPx += advancePx;
  }
  pushWord(cursorPx);
  return spans;
};

/**
 * Where each stroke of a stacked decoration sits, relative to the path.
 *
 * One stroke sits on the path. Two are pushed apart by the band each occupies
 * plus the gap a `double` stroke leaves between its rules, so `wavyDouble`'s
 * waves clear each other by the same margin and stay centred on the underline.
 */
const stackedStrokeOffsetsPx = (
  stroke: DisplayStroke,
  count: number,
): readonly number[] => {
  if (count < 2) {
    return [0];
  }
  const separationPx =
    strokeCrossExtentPx(stroke) + DOUBLE_STROKE_GAP_FACTOR * stroke.thicknessPx;
  return Array.from(
    { length: count },
    (_, index) => (index - (count - 1) / 2) * separationPx,
  );
};

type EmitDecorationsOptions = {
  readonly sink: LineSink;
  readonly run: TextRun;
  readonly color: DisplayColor;
  readonly context: BuildContext;
  readonly xPx: number;
  readonly glyphs: Glyphs;
  readonly baselineYPx: number;
  readonly fontSizePx: number;
};

const emitDecorations = ({
  sink,
  run,
  color,
  context,
  xPx,
  glyphs,
  baselineYPx,
  fontSizePx,
}: EmitDecorationsOptions): void => {
  const { widthPx } = glyphs;
  if (widthPx <= 0) {
    return;
  }
  const plainThicknessPx = underlineThicknessPx(fontSizePx);
  const trackedColor =
    run.isInsertion || run.isDeletion
      ? trackedChangeColor(
          context.authorColors,
          run.changeAuthor,
          run.isSuggestion,
        )
      : undefined;

  const wantsUnderline = Boolean(run.underline) && !isNoteReferenceRun(run);
  if (wantsUnderline || run.isInsertion) {
    const authored =
      typeof run.underline === "object" ? run.underline : undefined;
    const authoredColor =
      authored?.color === undefined
        ? undefined
        : parseDisplayColor(authored.color);
    // A suggested insertion strokes dotted; an author's insertion strokes solid
    // in the author's hue (`renderParagraph.ts:513-545`). That presentation
    // replaces the authored member whole, weight and word gaps included.
    const style = run.isSuggestion ? undefined : authored?.style;
    const pattern = run.isSuggestion ? "dotted" : underlinePattern(style);
    // `w:u w:val="none"` cancels an inherited underline rather than drawing
    // one. `textFormattingToMarks` already drops the mark, so this is the
    // second reader agreeing rather than a fallback.
    if (pattern !== "none") {
      const stroke: DisplayStroke = {
        color: trackedColor ?? authoredColor ?? color,
        thicknessPx: plainThicknessPx * underlineWeight(style),
        pattern,
      };
      const centerYPx = underlineCenterYPx(baselineYPx, fontSizePx);
      for (const span of underlineSpans(glyphs, xPx, style === "words")) {
        for (const offsetPx of stackedStrokeOffsetsPx(
          stroke,
          underlineStrokeCount(style),
        )) {
          sink.decorations.push(
            horizontalLine(
              span.xPx,
              span.widthPx,
              centerYPx + offsetPx,
              stroke,
            ),
          );
        }
      }
    }
  }

  if (run.strike || run.isDeletion) {
    sink.decorations.push(
      horizontalLine(
        xPx,
        widthPx,
        strikethroughCenterYPx(baselineYPx, fontSizePx),
        {
          color: trackedColor ?? color,
          thicknessPx: plainThicknessPx,
          pattern: run.isSuggestion ? "dotted" : "solid",
        },
      ),
    );
  }
};

/**
 * Run-level typography the display list cannot express. The glyphs and their
 * advances are still correct; only the treatment is missing, so this reports
 * rather than skips.
 */
const reportRunEffects = (run: TextRun, context: BuildContext): void => {
  const { unsupported, pageIndex } = context;
  if (run.textEffect) {
    unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.textEffect,
      pageIndex,
      detail: `w:effect ${run.textEffect}`,
    });
  }
  if (run.emphasisMark) {
    unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.emphasisMark,
      pageIndex,
      detail: `w:em ${run.emphasisMark}`,
    });
  }
  if (run.emboss || run.imprint || run.textShadow) {
    unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.textShadowEffect,
      pageIndex,
      detail: "w:emboss / w:imprint / w:shadow paint as plain glyphs",
    });
  }
};

const resolveLinkTarget = (
  href: string,
  context: BuildContext,
): DisplayLinkTarget | undefined => {
  if (href.startsWith("#")) {
    return context.bookmarkTargets.get(href.slice(1));
  }
  const safe = sanitizeExternalUrl(href);
  return safe === undefined ? undefined : { kind: "external", href: safe };
};

type PaintLineOptions = {
  readonly visibleBand: VisibleBand | undefined;
  readonly slicedRuns: ReturnType<typeof sliceRunsForLine>;
  readonly block: ParagraphBlock;
  readonly line: MeasuredLine;
  readonly geometry: ParagraphLineGeometry;
  readonly context: BuildContext;
  readonly alignment: "left" | "center" | "right" | "justify";
  readonly isRtl: boolean;
  readonly isFirstLine: boolean;
  readonly isLastLine: boolean;
  readonly finalLineStretches: boolean;
  readonly markerInlineWidthPx: number;
  readonly inlinePictureViewport?: HorizontalClipViewport;
};

/**
 * One thing a line holds, measured in reading order and painted once the
 * visual order has placed it.
 */
type LineItem = {
  readonly level: number;
  /** What the item adds to the line; a picture set apart from it adds none. */
  readonly widthPx: number;
  /** Where reading order alone puts it. */
  readonly logicalXPx: number;
  readonly paint: (xPx: number) => void;
};

type PaintedLine = {
  readonly primitives: DisplayPrimitive[];
  readonly tabRegions: readonly RegionDescriptor[];
};

const paintLine = ({
  visibleBand,
  slicedRuns,
  block,
  line,
  geometry,
  context: storyContext,
  alignment,
  isRtl,
  isFirstLine,
  isLastLine,
  finalLineStretches,
  markerInlineWidthPx,
  inlinePictureViewport,
}: PaintLineOptions): PaintedLine => {
  const sink: LineSink = {
    visibleBand,
    backgrounds: [],
    glyphs: [],
    decorations: [],
  };
  const tabRegions: RegionDescriptor[] = [];
  // The painter's own splitter decides which line-edge spaces collapse, and it
  // splits a part-word part-space run so the collapsed span is a whole run.
  // Reusing it is the only way the editor and the export cannot come to
  // disagree about a space.
  const {
    runs: lineRuns,
    fields: lineFields,
    collapsedLeadingRuns,
    collapsedTrailingRuns,
  } = splitCollapsibleLineEdgeSpaces(splitTextRunsByEastAsia(slicedRuns), {
    collapseLeading: startsAfterSoftWrap(block, line),
    fields: lineFieldText(block, line),
  });
  const context: BuildContext = { ...storyContext, lineFields };
  // The painter's own plan, too, decides which spaces take a justified line's
  // slack, and splits off the spaces that sit at the last tab's stop.
  const justifiedSpaces = planJustifiedLineSpaces(
    lineRuns,
    alignment === "justify",
  );
  const { runs } = justifiedSpaces;
  const order = resolveLineOrder({
    runs,
    textOf: (run) =>
      run.kind === "text" ? run.text : paintableText(run, context),
    paragraphIsRtl: isRtl,
    shaper: resolvedShaper(),
  });
  if (order.type === LINE_ORDER.unresolved) {
    reportUnresolvedOrder(context);
  }
  const levelOf = (index: number): number =>
    order.type === LINE_ORDER.visual ? order.levels.levelOf(index) : 0;
  /** A stretch of one run's text, split where its direction changes. */
  const directionPiecesOf = (
    index: number,
    start: number,
    end: number,
  ): readonly DirectionPiece[] => {
    if (order.type === LINE_ORDER.visual) {
      return order.levels
        .piecesOf(index, start, end)
        .map(({ start: from, end: to, level }) => ({
          start: from,
          end: to,
          level,
          direction: directionOfLevel(level),
        }));
    }
    // SAFETY: the callers index the runs this line paints.
    const direction = unresolvedDirection(runs[index]!, isRtl);
    return [{ start, end, level: 0, direction }];
  };
  const isCollapsedEdgeRun = (run: TextRun | FieldRun): boolean =>
    collapsedLeadingRuns.has(run) || collapsedTrailingRuns.has(run);

  /**
   * What a collapsed line-edge run is worth to a caret.
   *
   * The run paints at no width, so there is nothing for a caret to step over
   * and an editing surface steps by this instead: one space in the run's own
   * style, which is what the painter measured for the same purpose.
   */
  const collapsedEdgeOf = (
    run: TextRun | FieldRun,
    style: FontStyle,
    leading: ReadonlySet<TextRun | FieldRun>,
  ): DisplayGlyphRun["collapsedEdge"] =>
    isCollapsedEdgeRun(run)
      ? {
          side: leading.has(run) ? "leading" : "trailing",
          spaceAdvancePx: measureTextWidth(" ", style),
        }
      : undefined;

  const hasVisibleMarker =
    Boolean(block.attrs?.listMarker) && block.attrs?.listMarkerHidden !== true;
  let shrinkableSpaces = 0;
  for (const run of runs.slice(justifiedSpaces.stretchStartIndex)) {
    if (run.kind === "text") {
      if (!isCollapsedEdgeRun(run)) {
        shrinkableSpaces += countCompressibleSpaces(run.text);
      }
    } else if (run.kind === "field" && !isCollapsedEdgeRun(run)) {
      shrinkableSpaces += countCompressibleSpaces(
        resolveFieldText(run, context),
      );
    }
  }

  const { spaceDeltaPx: lineSpaceDeltaPx } = resolveJustification({
    line,
    alignment,
    textWidthPx: geometry.textWidthPx,
    isLastLine,
    finalLineStretches,
    shrinkableSpaces,
  });
  // The alignment of the stop the line's last tab reached, once painted.
  let lastTabStop: TabWidthResult["alignment"] | undefined;

  let layoutXPx = geometry.layoutStartXPx;
  const alignShiftPx = geometry.paintStartXPx - geometry.layoutStartXPx;
  const items: LineItem[] = [];
  const place = (
    level: number,
    widthPx: number,
    paint: LineItem["paint"],
  ): void => {
    items.push({
      level,
      widthPx,
      logicalXPx: layoutXPx + alignShiftPx,
      paint,
    });
    layoutXPx += widthPx;
  };

  const tabContext: TabContext = {
    ...(block.attrs?.tabs === undefined
      ? {}
      : { explicitStops: block.attrs.tabs.map(convertTabStop) }),
    ...(block.attrs?.defaultTabStopTwips === undefined
      ? {}
      : { defaultTabInterval: block.attrs.defaultTabStopTwips }),
    // The tab grid is measured from the content-area left edge, so the authored
    // (logical) indent is what defines it, not the mirrored physical one.
    leftIndent: pixelsToTwips(block.attrs?.indent?.left ?? 0),
  };

  for (let index = 0; index < runs.length; index += 1) {
    // SAFETY: index < runs.length.
    const run = runs[index]!;
    const spaceDeltaPx = takesJustifiedSlack(
      justifiedSpaces,
      index,
      lastTabStop,
    )
      ? lineSpaceDeltaPx
      : 0;
    switch (run.kind) {
      case "text": {
        if (run.hidden) {
          reportHiddenRun(context);
          break;
        }
        const pieces = directionPiecesOf(index, 0, run.text.length);
        for (const [pieceIndex, piece] of pieces.entries()) {
          const pieceRun = textRunPiece(run, piece);
          const style = runFontStyle(pieceRun);
          const isLastPiece = pieceIndex === pieces.length - 1;
          const glyphs = buildGlyphs({
            text: toPaintedText(pieceRun.text),
            style,
            allCaps: run.allCaps === true,
            spaceDeltaPx,
            collapsed: isCollapsedEdgeRun(run),
            trailingAutomaticSpacingPx: isLastPiece
              ? automaticRunGap(run, runs[index + 1])
              : 0,
          });
          const pmRange = modelRangeOf(pieceRun, context);
          const collapsedEdge = collapsedEdgeOf(
            run,
            style,
            collapsedLeadingRuns,
          );
          place(piece.level, glyphs.widthPx, (paintXPx) => {
            emitGlyphRun({
              sink,
              context,
              run: pieceRun,
              glyphs,
              style,
              paintXPx,
              baselineYPx: geometry.baselineYPx,
              lineTopYPx: geometry.lineTopYPx,
              lineHeightPx: line.lineHeight,
              characterFillBand: line.characterFillBand,
              direction: piece.direction,
              ...(pmRange === undefined ? {} : { pmRange }),
              ...(collapsedEdge === undefined ? {} : { collapsedEdge }),
            });
          });
        }
        break;
      }
      case "field": {
        if (run.hidden) {
          reportHiddenRun(context);
          break;
        }
        const text = paintableText(run, context);
        const textRun = { ...run, kind: "text" as const, text };
        let textOffset = 0;
        const shown = resolveFieldText(run, context);
        const cached = run.fallback ?? "";
        const shownPiece = shownFieldPiece(run, lineFields);
        const shownFrom = lineFields.get(run)?.from ?? 0;
        // Spaces that hang past the line's end are not painted.
        const showsCachedResult =
          shownPiece === undefined
            ? shown.trim() === cached.trim()
            : cached.startsWith(shown, shownFrom);
        // A field result carries the field run's whole `w:rPr`; painting it
        // through the text path is what keeps a footer page number in the
        // footer's font rather than the document default.
        for (const segment of splitTextRunsByEastAsia([textRun])) {
          if (segment.kind !== "text") continue;
          const fieldSegment = {
            ...segment,
            ...(run.pmStart === undefined || run.pmEnd === undefined
              ? {}
              : { pmStart: run.pmStart, pmEnd: run.pmEnd }),
          };
          const style = runFontStyle(fieldSegment);
          for (const piece of directionPiecesOf(
            index,
            textOffset,
            textOffset + segment.text.length,
          )) {
            const pieceText = text.slice(piece.start, piece.end);
            const glyphs = buildGlyphs({
              text: pieceText,
              style,
              allCaps: run.allCaps === true,
              spaceDeltaPx,
              collapsed: isCollapsedEdgeRun(run),
            });
            const collapsedEdge = collapsedEdgeOf(
              run,
              style,
              collapsedLeadingRuns,
            );
            const decorationRange =
              run.pmStart === undefined ||
              run.pmEnd === undefined ||
              run.partlyHiddenResult !== undefined ||
              !showsCachedResult
                ? undefined
                : {
                    start: run.pmStart,
                    end: run.pmEnd,
                    story: context.story,
                    textOffset: shownFrom + piece.start,
                  };
            const widthPx =
              run.resultShape === "checkbox"
                ? measureFieldWidth(run, pieceText)
                : glyphs.widthPx;
            place(piece.level, widthPx, (paintXPx) => {
              emitGlyphRun({
                sink,
                context,
                run: { ...fieldSegment, text: pieceText },
                ...(decorationRange === undefined ? {} : { decorationRange }),
                ...(collapsedEdge === undefined ? {} : { collapsedEdge }),
                glyphs,
                style,
                paintXPx,
                baselineYPx: geometry.baselineYPx,
                lineTopYPx: geometry.lineTopYPx,
                lineHeightPx: line.lineHeight,
                characterFillBand: line.characterFillBand,
                direction: piece.direction,
              });
            });
          }
          textOffset += segment.text.length;
        }
        break;
      }
      case "math": {
        const style = runFontStyle(run);
        const glyphs = buildGlyphs({
          text: paintableText(run, context),
          style,
          allCaps: false,
          spaceDeltaPx: 0,
          collapsed: false,
        });
        place(levelOf(index), glyphs.widthPx, (paintXPx) => {
          emitGlyphRun({
            sink,
            context,
            run: { ...run, kind: "text", text: glyphs.text },
            glyphs,
            style,
            paintXPx,
            baselineYPx: geometry.baselineYPx,
            lineTopYPx: geometry.lineTopYPx,
            lineHeightPx: line.lineHeight,
            characterFillBand: line.characterFillBand,
            direction: "ltr",
          });
        });
        context.unsupported.report({
          construct: UNSUPPORTED_CONSTRUCT.mathRun,
          pageIndex: context.pageIndex,
          detail:
            "OMML painted as renderMathFallback's plain text, not as typeset math",
        });
        break;
      }
      case "tab": {
        const tab = resolveTab({
          context,
          runs,
          index,
          tabContext,
          layoutXPx,
          layoutRightEdgeXPx: geometry.layoutRightEdgeXPx,
          isLastLine,
        });
        place(levelOf(index), tab.widthPx, (paintXPx) => {
          paintTabLeader({
            sink,
            context,
            run,
            tab,
            paintXPx,
            baselineYPx: geometry.baselineYPx,
          });
          tabRegions.push({
            kind: HIT_REGION_KINDS.tab,
            rect: {
              xPx: paintXPx,
              yPx: geometry.lineTopYPx,
              widthPx: tab.widthPx,
              heightPx: line.lineHeight,
            },
            model: {
              blockId: String(block.id),
              ...(run.pmStart === undefined || run.pmEnd === undefined
                ? {}
                : {
                    pmRange: {
                      start: run.pmStart,
                      end: run.pmEnd,
                      story: context.story,
                    },
                  }),
            },
          });
        });
        if (index === justifiedSpaces.lastTabIndex) {
          lastTabStop = tab.alignment;
        }
        break;
      }
      case "image": {
        if (isFloatingImageRun(run)) {
          break;
        }
        const boundingBox = inlineImageBoundingBox(run);
        const isSetApart =
          run.displayMode === "block" || run.wrapType === "topAndBottom";
        const widthPx = isSetApart ? 0 : boundingBox.width;
        place(levelOf(index), widthPx, (paintXPx) => {
          // Word seats an inline image as a tall glyph on the text baseline.
          const imageRect = {
            xPx: paintXPx,
            yPx:
              geometry.baselineYPx -
              boundingBox.height -
              (run.baselineOffsetPx ?? 0),
            widthPx: boundingBox.width,
            heightPx: boundingBox.height,
          };
          // A turned picture keeps its own size in the middle of the box it
          // takes, as the painter's wrapper centres it.
          const primitives = paintImage({
            source: run,
            rect: {
              xPx: imageRect.xPx + (imageRect.widthPx - run.width) / 2,
              yPx: imageRect.yPx + (imageRect.heightPx - run.height) / 2,
              widthPx: run.width,
              heightPx: run.height,
            },
            context,
            label: "inline image",
            item: unsupportedRunItem(context, block, run),
          });
          if (
            inlinePictureViewport === undefined ||
            primitives.length === 0 ||
            !isInlinePictureRun(run)
          ) {
            sink.glyphs.push(...primitives);
          } else {
            const bleedPx = previewBleedPx(run.preview);
            const visible = inlinePictureVisibleBounds({
              pictureLeft: imageRect.xPx - bleedPx,
              pictureWidth: imageRect.widthPx + 2 * bleedPx,
              viewport: inlinePictureViewport,
            });
            sink.glyphs.push({
              kind: "clipGroup",
              rect: {
                xPx: visible.left,
                yPx: imageRect.yPx - bleedPx,
                widthPx: visible.right - visible.left,
                heightPx: imageRect.heightPx + 2 * bleedPx,
              },
              children: primitives,
              regions: [],
            });
          }
        });
        break;
      }
      case "lineBreak":
      case "renderedPageBreak":
        break;
    }
  }

  // A right-to-left line is held by its right edge: space it was stretched by,
  // and a trailing space the measure left out, go to its left.
  const leadingEdgeXPx = isRtl
    ? geometry.paintStartXPx + line.width
    : geometry.paintStartXPx;
  const visualLeftXPx = isRtl
    ? leadingEdgeXPx - items.reduce((sum, { widthPx }) => sum + widthPx, 0)
    : leadingEdgeXPx;
  const offsetsPx =
    order.type === LINE_ORDER.visual ? visualOffsets(items) : undefined;

  if (isFirstLine && hasVisibleMarker) {
    const visualOffsetPx = getListMarkerVisualOffset(block);
    // The marker occupies the slot the body text's leading edge stands past:
    // before the text, which in a right-to-left line is to the right of it.
    paintListMarker({
      sink,
      block,
      context,
      edge:
        isRtl && offsetsPx !== undefined
          ? {
              type: "right",
              xPx: leadingEdgeXPx + markerInlineWidthPx - visualOffsetPx,
            }
          : {
              type: "left",
              xPx:
                geometry.paintStartXPx - markerInlineWidthPx + visualOffsetPx,
            },
      baselineYPx: geometry.baselineYPx,
      isRtl,
    });
  }

  // Painted in reading order whatever the visual one, so text taken back out
  // of the page reads as it was written.
  for (const [index, item] of items.entries()) {
    const offsetPx = offsetsPx?.[index];
    item.paint(
      offsetPx === undefined ? item.logicalXPx : visualLeftXPx + offsetPx,
    );
  }

  return {
    primitives: [...sink.backgrounds, ...sink.glyphs, ...sink.decorations],
    tabRegions,
  };
};

type PaintListMarkerOptions = {
  readonly sink: LineSink;
  readonly block: ParagraphBlock;
  readonly context: BuildContext;
  /** The marker's edge nearest the margin, and the side it is on. */
  readonly edge: { readonly type: "left" | "right"; readonly xPx: number };
  readonly baselineYPx: number;
  readonly isRtl: boolean;
};

const parseMarkerColor = (
  color: string | undefined,
): DisplayColor | undefined =>
  color === undefined ? undefined : parseDisplayColor(color);

const paintListMarker = ({
  sink,
  block,
  context,
  edge,
  baselineYPx,
  isRtl,
}: PaintListMarkerOptions): void => {
  const marker = block.attrs?.listMarker;
  if (marker === undefined || marker.length === 0) {
    return;
  }
  const formatting = resolveListMarkerFont(block);
  const style: FontStyle = formatting;
  const baseFontFamily = formatting.fontFamily;
  // A folded LISTNUM marker carries both slots separated by a tab; without the
  // second-slot offset there is nothing to align it to, so paint it as one run.
  const text = toPaintedText(marker.replaceAll("\t", " "));
  const segments: ScriptSegment[] = hasDistinctHAnsiFont(style)
    ? segmentByScript(text, { hasHAnsiFont: true })
    : [{ text, script: SCRIPT_CLASS.western }];

  const revision = block.attrs?.listMarkerRevision;
  const color = revision
    ? trackedChangeColor(context.authorColors, revision.author, undefined)
    : (parseMarkerColor(getRenderableListMarkerColor(formatting.color)) ??
      DOC_CANVAS_TEXT);

  const fontSizePx = ptToPx(formatting.fontSize);
  const markerIsRtl = formatting.rtl ?? isRtl;
  const order = resolveLineOrder({
    runs: segments.map((segment) => ({ kind: "text", text: segment.text })),
    textOf: (run) => (run.kind === "text" ? run.text : ""),
    paragraphIsRtl: markerIsRtl,
    shaper: resolvedShaper(),
  });
  if (order.type === LINE_ORDER.unresolved) {
    reportUnresolvedOrder(context);
  }
  const items: {
    level: number;
    widthPx: number;
    glyphRun: Omit<DisplayGlyphRun, "xPx">;
  }[] = [];
  for (const [segmentIndex, segment] of segments.entries()) {
    let segmentStyle = style;
    if (segment.script === SCRIPT_CLASS.hAnsi) {
      segmentStyle = {
        ...style,
        fontFamily: formatting.hAnsiFontFamily ?? formatting.fontFamily,
      };
      delete segmentStyle.alternateFontFamily;
      if (formatting.hAnsiAlternateFontFamily !== undefined) {
        segmentStyle.alternateFontFamily = formatting.hAnsiAlternateFontFamily;
      }
    }
    const font = context.fonts.intern({
      fontFamily: segmentStyle.fontFamily ?? baseFontFamily,
      ...(segmentStyle.alternateFontFamily === undefined
        ? {}
        : { alternateFontFamily: segmentStyle.alternateFontFamily }),
      ...(formatting.bold === undefined ? {} : { bold: formatting.bold }),
      ...(formatting.italic === undefined ? {} : { italic: formatting.italic }),
      measureStyle: segmentStyle,
    });
    const whole = {
      start: 0,
      end: segment.text.length,
      level: markerIsRtl ? 1 : 0,
    };
    for (const piece of order.type === LINE_ORDER.visual
      ? order.levels.piecesOf(segmentIndex, 0, segment.text.length)
      : [whole]) {
      const glyphs = buildGlyphs({
        text: segment.text.slice(piece.start, piece.end),
        style: segmentStyle,
        allCaps: false,
        spaceDeltaPx: 0,
        collapsed: false,
      });
      items.push({
        level: piece.level,
        widthPx: glyphs.widthPx,
        glyphRun: {
          kind: "glyphRun",
          font,
          fontSizePx,
          color,
          baselineYPx,
          ...glyphRunText(glyphs),
          direction: directionOfLevel(piece.level),
        },
      });
    }
  }
  const markerWidthPx = items.reduce((sum, { widthPx }) => sum + widthPx, 0);
  const paintXPx = edge.type === "left" ? edge.xPx : edge.xPx - markerWidthPx;
  const offsetsPx = visualOffsets(
    order.type === LINE_ORDER.visual
      ? items
      : items.map(({ widthPx }) => ({ level: 0, widthPx })),
  );
  for (const [index, { glyphRun }] of items.entries()) {
    sink.glyphs.push({ ...glyphRun, xPx: paintXPx + (offsetsPx[index] ?? 0) });
  }

  if (revision) {
    const stroke: DisplayStroke = {
      color,
      thicknessPx: underlineThicknessPx(fontSizePx),
      pattern: "solid",
    };
    sink.decorations.push(
      revision.kind === "ins"
        ? horizontalLine(
            paintXPx,
            markerWidthPx,
            underlineCenterYPx(baselineYPx, fontSizePx),
            stroke,
          )
        : horizontalLine(
            paintXPx,
            markerWidthPx,
            strikethroughCenterYPx(baselineYPx, fontSizePx),
            stroke,
          ),
    );
  }
};

type ResolveTabOptions = {
  readonly context: BuildContext;
  readonly runs: readonly Run[];
  readonly index: number;
  readonly tabContext: TabContext;
  readonly layoutXPx: number;
  readonly layoutRightEdgeXPx: number;
  readonly isLastLine: boolean;
};

type ResolvedTab = {
  readonly widthPx: number;
  readonly alignment: TabWidthResult["alignment"];
  readonly leader: TabWidthResult["leader"];
};

/**
 * A tab's advance, and the alignment and leader of the stop it reached.
 *
 * The end-aligned clamp mirrors `measureParagraph.ts:1795-1802` rather than the
 * painter's flex "right anchor": both put the trailing content flush against
 * the line's right edge, but the measurer's version is the one the line width
 * was decided on, and in an explicit-x world it is just arithmetic.
 */
const resolveTab = ({
  context,
  runs,
  index,
  tabContext,
  layoutXPx,
  layoutRightEdgeXPx,
  isLastLine,
}: ResolveTabOptions): ResolvedTab => {
  let followingWidthPx = 0;
  let followingText = "";
  for (let next = index + 1; next < runs.length; next += 1) {
    // SAFETY: next < runs.length.
    const following = runs[next]!;
    if (following.kind === "tab" || following.kind === "lineBreak") {
      break;
    }
    if (
      following.kind === "text" ||
      following.kind === "field" ||
      following.kind === "math"
    ) {
      const text = paintableText(following, context);
      followingWidthPx += automaticRunGap(runs[next - 1], following);
      followingText += text;
      followingWidthPx += measureTextWidth(
        following.kind === "text" && following.allCaps
          ? text.toLocaleUpperCase()
          : text,
        runFontStyle(following),
      );
    } else if (following.kind === "image" && !isFloatingImageRun(following)) {
      followingWidthPx += inlineImageBoundingBox(following).width;
    }
  }

  // Text without a decimal separator states no prefix: a decimal stop aligns
  // its end instead. A separator that opens the text states a zero prefix.
  const decimalIndex = followingText.indexOf(".");
  const result = calculateTabWidth(layoutXPx, tabContext, {
    followingWidth: followingWidthPx,
    ...(decimalIndex === -1
      ? {}
      : {
          decimalPrefixWidth: measureDecimalPrefixWidth(
            runs,
            index,
            decimalIndex,
            context,
          ),
        }),
  });

  let widthPx = result.width;
  if (
    !isLastLine &&
    index > 0 &&
    index === runs.length - 1 &&
    defaultTabStopPastLineEnd(result, layoutXPx + widthPx, layoutRightEdgeXPx)
  ) {
    widthPx = 0;
  } else if (
    result.alignment === "end" &&
    layoutXPx + widthPx + followingWidthPx >
      layoutRightEdgeXPx + WIDTH_EPSILON_PX
  ) {
    widthPx = Math.max(1, layoutRightEdgeXPx - layoutXPx - followingWidthPx);
  }

  return { widthPx, alignment: result.alignment, leader: result.leader };
};

type PaintTabLeaderOptions = {
  readonly sink: LineSink;
  readonly context: BuildContext;
  readonly run: TabRun;
  readonly tab: ResolvedTab;
  readonly paintXPx: number;
  readonly baselineYPx: number;
};

/** The leader glyphs a tab stop sets, clipped to the tab. */
const paintTabLeader = ({
  sink,
  context,
  run,
  tab: { widthPx, leader },
  paintXPx,
  baselineYPx,
}: PaintTabLeaderOptions): void => {
  const leaderChar = leader === undefined ? null : getLeaderChar(leader);
  if (leaderChar !== null && widthPx > 0) {
    const style = runFontStyle(run);
    const unitWidthPx = measureTextWidth(leaderChar, style);
    if (unitWidthPx > 0) {
      const count = Math.floor(widthPx / unitWidthPx);
      if (count > 0) {
        const glyphs = buildGlyphs({
          text: leaderChar.repeat(count),
          style,
          allCaps: false,
          spaceDeltaPx: 0,
          collapsed: false,
        });
        const font = context.fonts.intern({
          fontFamily: style.fontFamily ?? DEFAULT_FONT_FAMILY,
          ...(style.bold === undefined ? {} : { bold: style.bold }),
          ...(style.italic === undefined ? {} : { italic: style.italic }),
          measureStyle: style,
        });
        const clip: DisplayRect = {
          xPx: paintXPx,
          yPx: baselineYPx - ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE),
          widthPx,
          heightPx: ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE) * 2,
        };
        sink.glyphs.push({
          kind: "clipGroup",
          rect: clip,
          regions: [],
          children: [
            {
              kind: "glyphRun",
              font,
              fontSizePx: ptToPx(style.fontSize ?? DEFAULT_FONT_SIZE),
              color:
                run.color === undefined
                  ? DOC_CANVAS_TEXT
                  : (parseDisplayColor(run.color) ?? DOC_CANVAS_TEXT),
              xPx: paintXPx,
              baselineYPx,
              ...glyphRunText(glyphs),
              direction: "ltr",
            },
          ],
        });
      }
    }
  }
};

const measureDecimalPrefixWidth = (
  runs: readonly Run[],
  tabIndex: number,
  decimalIndex: number,
  context: BuildContext,
): number => {
  let width = 0;
  let consumed = 0;
  for (
    let index = tabIndex + 1;
    index < runs.length && consumed < decimalIndex;
    index += 1
  ) {
    // SAFETY: index < runs.length.
    const run = runs[index]!;
    if (run.kind === "tab" || run.kind === "lineBreak") {
      break;
    }
    if (run.kind !== "text" && run.kind !== "field" && run.kind !== "math") {
      continue;
    }
    const text = paintableText(run, context);
    const take = Math.min(text.length, decimalIndex - consumed);
    if (take > 0) {
      width += automaticRunGap(runs[index - 1], run);
      width += measureTextWidth(text.slice(0, take), runFontStyle(run));
    }
    consumed += text.length;
  }
  return width;
};

/** Every primitive a paragraph fragment paints, back to front. */
export const paintParagraphFragment = (
  options: ParagraphPaintOptions,
): void => {
  const { fragment, block, measure, context, composer } = options;
  // Filter glyphs at their final page position. Skipping entire note blocks
  // would also hide floating pictures that extend into the visible window.
  const visibleBand = options.visibleBand ?? context.footnoteTextBand;
  const paragraphFrame = getParagraphFrame(block);
  const inlinePictureViewport =
    paragraphFrame === undefined
      ? (options.inlinePictureViewport ?? context.inlinePictureViewport)
      : { left: fragment.x, right: fragment.x + fragment.width };
  composer.push(paintParagraphChrome(options));

  const { alignment, isRtl } = resolvePhysicalParagraphInlineLayout(block);
  const markerInlineWidthPx = getListMarkerInlineWidth(block);
  const finalLineStretches = justifiedFinalLineStretches(block);
  const totalLines = measure.lines.length;

  let cursorYPx = fragment.y;
  for (
    let offset = 0;
    offset < fragment.toLine - fragment.fromLine;
    offset += 1
  ) {
    const lineIndex = fragment.fromLine + offset;
    const line = measure.lines[lineIndex];
    if (!line) {
      continue;
    }
    cursorYPx += line.floatSkipBefore ?? 0;

    const isFirstLine = lineIndex === 0 && fragment.continuesFromPrev !== true;
    const lineRuns = sliceRunsForLine(block, line);
    const geometry = resolveParagraphLineGeometryForBlock({
      fragment,
      block,
      line,
      lineTopYPx: cursorYPx,
      isFirstLine,
    });

    cursorYPx += line.lineHeight;
    // A row border can leave only leading in the next fragment. Skip plain
    // lines there, but let pictures and raised text paint their overhangs.
    if (
      visibleBand &&
      isTextOutsideBand(
        visibleBand,
        geometry.baselineYPx - line.ascent,
        geometry.baselineYPx + line.descent,
      ) &&
      !block.attrs?.listMarker &&
      line.characterFillBand === undefined &&
      lineRuns.every(
        (run) =>
          run.kind === "lineBreak" ||
          (run.kind === "text" &&
            !run.positionPx &&
            !run.superscript &&
            !run.subscript),
      )
    )
      continue;

    // The line's own runs, from the same slice the painting below uses.
    // The line's own box spans the fragment's width, not the glyphs': a click
    // to the right of the last word is still on that line, and that is where
    // the caret goes.
    composer.region(
      {
        kind: lineRegionKind(lineRuns),
        rect: {
          xPx: fragment.x,
          yPx: geometry.lineTopYPx,
          widthPx: fragment.width,
          heightPx: line.lineHeight,
        },
        model: lineModel({ block, line, runs: lineRuns, context }),
      },
      () => {
        const painted = paintLine({
          visibleBand,
          slicedRuns: lineRuns,
          block,
          line,
          geometry,
          context,
          alignment,
          isRtl,
          isFirstLine,
          isLastLine: lineIndex === totalLines - 1,
          finalLineStretches,
          markerInlineWidthPx,
          ...(inlinePictureViewport === undefined
            ? {}
            : { inlinePictureViewport }),
        });
        composer.push(painted.primitives);
        for (const tab of painted.tabRegions) {
          composer.region(tab, () => undefined);
        }
      },
    );
  }
};

/**
 * A line with no text of its own is where a caret lands in an empty paragraph,
 * and the surface has always needed to tell the two apart: one has characters
 * to put the caret between, the other has only a position.
 */
const lineRegionKind = (runs: readonly Run[]): DisplayHitRegionKind =>
  runs.some(
    (run) =>
      (run.kind === "text" && run.text.length > 0) ||
      run.kind === "field" ||
      run.kind === "math" ||
      run.kind === "image" ||
      run.kind === "tab",
  )
    ? HIT_REGION_KINDS.line
    : HIT_REGION_KINDS.emptyRun;

/**
 * What a click on this line resolves to: the characters it holds, and the
 * comment threads anchored on them.
 */
type LineModelOptions = {
  readonly block: ParagraphBlock;
  readonly line: MeasuredLine;
  readonly runs: readonly Run[];
  readonly context: BuildContext;
};

const lineModel = ({
  block,
  line,
  runs,
  context,
}: LineModelOptions): DisplayHitRegionModel => {
  const fields = lineFieldText(block, line);
  const positions = runs.flatMap((run) =>
    (run.kind === "text" ||
      (run.kind === "field" && shownFieldPiece(run, fields) !== undefined)) &&
    run.pmStart !== undefined &&
    run.pmEnd !== undefined
      ? [{ start: run.pmStart, end: run.pmEnd }]
      : [],
  );
  const commentIds = [
    ...new Set(
      runs.flatMap((run) =>
        run.kind === "text" ? (run.commentIds ?? []) : [],
      ),
    ),
  ];
  const trailingRun = block.runs.at(-1);
  const trailingBreakEnd =
    runs.length === 0 &&
    line.fromRun > block.runs.length - 1 &&
    trailingRun?.kind === "lineBreak"
      ? trailingRun.pmEnd
      : undefined;
  const emptyStart =
    trailingBreakEnd ??
    (block.pmStart === undefined ? undefined : block.pmStart + 1);
  const start = positions.at(0)?.start ?? emptyStart;
  const end =
    positions.at(-1)?.end ??
    (trailingBreakEnd === undefined
      ? (block.pmEnd ?? emptyStart)
      : trailingBreakEnd);
  return {
    blockId: String(block.id),
    ...(start === undefined || end === undefined
      ? {}
      : { pmRange: { start, end, story: context.story } }),
    ...(commentIds.length === 0 ? {} : { commentIds }),
  };
};
