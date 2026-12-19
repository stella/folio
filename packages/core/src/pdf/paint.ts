/**
 * Display list to content stream.
 *
 * Everything here is emitted in display-list coordinates: CSS px, origin at
 * the page's top-left, y down. The page's base CTM (see `pageSpace.ts`)
 * converts once, at the stream's first operator, which is why no primitive
 * below does any arithmetic on the page height.
 */

import {
  panic,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";

import {
  DOUBLE_STROKE_GAP_FACTOR,
  glyphCellOffsetsPx,
  STROKE_DASH_FACTORS,
  strokeCrossExtentPx,
  WAVY_STROKE_AMPLITUDE_FACTOR,
  WAVY_STROKE_PERIOD_FACTOR,
} from "../display-list/primitives";
import type {
  DisplayGlyphRun,
  DisplayImagePrimitive,
  DisplayImageSource,
  DisplayLine,
  DisplayPage,
  DisplayPolyline,
  DisplayPrimitive,
  DisplayRect,
  DisplayRectPrimitive,
  DisplayStroke,
  DisplayVectorMark,
  DisplayVectorPath,
  DisplayVectorPicture,
} from "../display-list/types";
import { isMirroredIn, needsShaping } from "../shaping/placeRun";
import {
  type ContentPart,
  type ContentStream,
  createContentStream,
  type PositionedGlyph,
  TEXT_RENDER_MODE,
} from "./contentStream";
import type { EmbeddedPdfFont, PreparedFont, ShapedRunRequest } from "./fonts";
import { basePageMatrix, transformMatrix } from "./pageSpace";

const PaintErrorBase: TaggedErrorClass<"PaintError"> =
  TaggedError("PaintError");

export class PaintError extends PaintErrorBase<{
  message: string;
}> {}

/** Thousandths of an em, the unit of a `TJ` adjustment. */
const TEXT_SPACE_UNITS_PER_EM = 1000;

const OPAQUE = 1;

/** Points sampled along one period of a `wavy` stroke. */
const WAVY_SAMPLES_PER_PERIOD = 8;

/** A `double` stroke is drawn as two lines, one either side of the path. */
const DOUBLE_STROKE_LINES = 2;

const MAX_HATCH_SLOTS_PER_EDGE = 8192;

type PaintContext = {
  readonly stream: ContentStream;
  readonly fonts: ReadonlyMap<number, PreparedFont>;
  /** Images the file carries. One it does not carry leaves its box empty. */
  readonly images: ReadonlySet<number>;
  /** Those of them that are vector pictures, in their own space. */
  readonly pictures: ReadonlyMap<number, DisplayVectorPicture>;
  /** Alpha inherited from enclosing opacity groups. */
  readonly alpha: number;
};

const withAlpha = (context: PaintContext, alpha: number): PaintContext => ({
  ...context,
  alpha,
});

/**
 * Opens a graphics-state block for one primitive. Alpha is multiplied down
 * from the enclosing groups rather than replaced, so a half-transparent run
 * inside a half-transparent watermark paints at a quarter and not at a half.
 * PDF's `/ca` is per-object, so a group's alpha reaches its children this way
 * instead of compositing the group as a unit; overlapping children inside one
 * opacity group therefore show their seams where a true transparency group
 * would not.
 */
const beginPrimitive = (context: PaintContext, alpha: number) => {
  context.stream.save();
  if (alpha < OPAQUE) {
    context.stream.setAlpha(alpha);
  }
};

const applyStrokeState = (
  stream: ContentStream,
  stroke: DisplayStroke,
  widthPx: number,
) => {
  stream.setStrokeColor(stroke.color);
  stream.setLineWidth(widthPx);
  if (stroke.pattern === "dashed" && stroke.dashArrayPx !== undefined) {
    stream.setDash(stroke.dashArrayPx, 0);
    return;
  }
  const dash = STROKE_DASH_FACTORS[stroke.pattern];
  if (dash !== null) {
    stream.setDash(
      [dash.dash * stroke.thicknessPx, dash.gap * stroke.thicknessPx],
      0,
    );
  }
};

type Segment = {
  readonly x1Px: number;
  readonly y1Px: number;
  readonly x2Px: number;
  readonly y2Px: number;
};

/** Unit normal of a segment, or null when the segment has no length. */
const segmentNormal = (
  segment: Segment,
): { readonly nx: number; readonly ny: number } | null => {
  const dx = segment.x2Px - segment.x1Px;
  const dy = segment.y2Px - segment.y1Px;
  const length = Math.hypot(dx, dy);
  if (length === 0) {
    return null;
  }
  return { nx: -dy / length, ny: dx / length };
};

/**
 * Clips to the band a stroke of `stroke`'s cross extent covers along
 * `segment`, butt-ended: the box the DOM backend paints the stroke in.
 */
const clipToSegmentBand = (
  stream: ContentStream,
  stroke: DisplayStroke,
  segment: Segment,
) => {
  const normal = segmentNormal(segment);
  if (normal === null) {
    return;
  }
  const reach = strokeCrossExtentPx(stroke) / 2;
  const nx = normal.nx * reach;
  const ny = normal.ny * reach;
  stream.moveTo(segment.x1Px + nx, segment.y1Px + ny);
  stream.lineTo(segment.x2Px + nx, segment.y2Px + ny);
  stream.lineTo(segment.x2Px - nx, segment.y2Px - ny);
  stream.lineTo(segment.x1Px - nx, segment.y1Px - ny);
  stream.closePath();
  stream.clipToCurrentPath();
};

const strokeWavy = (
  stream: ContentStream,
  stroke: DisplayStroke,
  segment: Segment,
) => {
  const normal = segmentNormal(segment);
  if (normal === null) {
    return;
  }
  const dx = segment.x2Px - segment.x1Px;
  const dy = segment.y2Px - segment.y1Px;
  const length = Math.hypot(dx, dy);
  const period = WAVY_STROKE_PERIOD_FACTOR * stroke.thicknessPx;
  const amplitude = (WAVY_STROKE_AMPLITUDE_FACTOR * stroke.thicknessPx) / 2;
  const steps = Math.max(
    WAVY_SAMPLES_PER_PERIOD,
    Math.ceil((length / period) * WAVY_SAMPLES_PER_PERIOD),
  );
  for (let step = 0; step <= steps; step += 1) {
    const along = (length * step) / steps;
    const offset = amplitude * Math.sin((2 * Math.PI * along) / period);
    const x = segment.x1Px + (dx * step) / steps + normal.nx * offset;
    const y = segment.y1Px + (dy * step) / steps + normal.ny * offset;
    if (step === 0) {
      stream.moveTo(x, y);
    } else {
      stream.lineTo(x, y);
    }
  }
  stream.stroke();
};

const strokeDouble = (
  stream: ContentStream,
  stroke: DisplayStroke,
  segment: Segment,
) => {
  const normal = segmentNormal(segment);
  if (normal === null) {
    return;
  }
  // Two lines of the authored thickness with one thickness of gap between
  // them, centred on the path: their centres sit one thickness apart.
  const offset =
    (DOUBLE_STROKE_GAP_FACTOR * stroke.thicknessPx * DOUBLE_STROKE_LINES) / 2;
  for (const side of [-1, 1]) {
    stream.moveTo(
      segment.x1Px + normal.nx * offset * side,
      segment.y1Px + normal.ny * offset * side,
    );
    stream.lineTo(
      segment.x2Px + normal.nx * offset * side,
      segment.y2Px + normal.ny * offset * side,
    );
    stream.stroke();
  }
};

const paintSegment = (
  context: PaintContext,
  stroke: DisplayStroke,
  segment: Segment,
) => {
  const alpha = context.alpha * stroke.color.a;
  beginPrimitive(context, alpha);
  const { stream } = context;
  switch (stroke.pattern) {
    case "solid":
    case "dashed":
    case "dotted":
      applyStrokeState(stream, stroke, stroke.thicknessPx);
      stream.moveTo(segment.x1Px, segment.y1Px);
      stream.lineTo(segment.x2Px, segment.y2Px);
      stream.stroke();
      break;
    case "double":
      applyStrokeState(stream, stroke, stroke.thicknessPx);
      strokeDouble(stream, stroke, segment);
      break;
    case "wavy":
      // The sampled curve's end chords and mitred peaks reach past its cross
      // extent; it paints within the band, as the DOM backend's box does.
      clipToSegmentBand(stream, stroke, segment);
      applyStrokeState(stream, stroke, stroke.thicknessPx);
      strokeWavy(stream, stroke, segment);
      break;
    default: {
      const unreachable: never = stroke.pattern;
      panic(`unhandled stroke pattern: ${String(unreachable)}`);
    }
  }
  stream.restore();
};

function paintHatchedEdge(context: PaintContext, line: DisplayLine): void {
  const { x1Px, y1Px, x2Px, y2Px, stroke, hatch } = line;
  if (!hatch) return;
  const horizontal = y1Px === y2Px;
  const vertical = x1Px === x2Px;
  if (!horizontal && !vertical) return;

  const halfBand = stroke.thicknessPx / 2;
  const x = horizontal ? Math.min(x1Px, x2Px) : x1Px - halfBand;
  const y = horizontal ? y1Px - halfBand : Math.min(y1Px, y2Px);
  const width = horizontal ? Math.abs(x2Px - x1Px) : stroke.thicknessPx;
  const height = horizontal ? stroke.thicknessPx : Math.abs(y2Px - y1Px);
  const projection = width + height;
  const { pitchPx, lineWidthPx, slots } = hatch;
  if (!(width > 0 && height > 0 && pitchPx > 0 && lineWidthPx > 0)) return;
  const slotCount = Math.ceil(projection / pitchPx);
  if (!Number.isFinite(slotCount) || slots.length === 0) return;
  if (slotCount > MAX_HATCH_SLOTS_PER_EDGE) {
    paintSegment(context, stroke, { x1Px, y1Px, x2Px, y2Px });
    return;
  }

  beginPrimitive(context, context.alpha * stroke.color.a);
  const { stream } = context;
  stream.appendRect(x, y, width, height);
  stream.clipToCurrentPath();
  stream.setStrokeColor(stroke.color);
  stream.setLineWidth(lineWidthPx);
  // A hatch line has x + y = offset in band-local coordinates. Centre
  // the stroke half an ink width past the corresponding gradient stop.
  const inkCenter = lineWidthPx / Math.SQRT2;
  for (let slot = 0; slot < slotCount; slot += 1) {
    if (!slots[slot % slots.length]) continue;
    const offset = slot * pitchPx + inkCenter;
    const start = Math.max(0, offset - height) - lineWidthPx;
    const end = Math.min(width, offset) + lineWidthPx;
    stream.moveTo(x + start, y + offset - start);
    stream.lineTo(x + end, y + offset - end);
  }
  stream.stroke();
  stream.restore();
}

const paintPolyline = (context: PaintContext, primitive: DisplayPolyline) => {
  const first = primitive.points.at(0);
  if (first === undefined || primitive.points.length < 2) return;
  beginPrimitive(context, context.alpha * primitive.stroke.color.a);
  applyStrokeState(
    context.stream,
    primitive.stroke,
    primitive.stroke.thicknessPx,
  );
  context.stream.moveTo(first.xPx, first.yPx);
  for (const point of primitive.points.slice(1))
    context.stream.lineTo(point.xPx, point.yPx);
  context.stream.stroke();
  context.stream.restore();
};

const paintRect = (context: PaintContext, primitive: DisplayRectPrimitive) => {
  const { rect, fill, stroke } = primitive;
  if (fill !== undefined) {
    beginPrimitive(context, context.alpha * fill.a);
    context.stream.setFillColor(fill);
    context.stream.appendRect(rect.xPx, rect.yPx, rect.widthPx, rect.heightPx);
    context.stream.fill();
    context.stream.restore();
  }
  if (stroke === undefined) {
    return;
  }
  if (stroke.pattern === "solid") {
    beginPrimitive(context, context.alpha * stroke.color.a);
    applyStrokeState(context.stream, stroke, stroke.thicknessPx);
    context.stream.appendRect(rect.xPx, rect.yPx, rect.widthPx, rect.heightPx);
    context.stream.stroke();
    context.stream.restore();
    return;
  }
  // Every non-solid border is drawn edge by edge rather than as one
  // rectangle path, because that is what the DOM backend does: a dash array
  // applied to a closed path restarts its phase somewhere else than four
  // separate edges do, and the two would disagree at every corner.
  const { xPx, yPx, widthPx, heightPx } = rect;
  const edges = [
    { x1Px: xPx, y1Px: yPx, x2Px: xPx + widthPx, y2Px: yPx },
    {
      x1Px: xPx + widthPx,
      y1Px: yPx,
      x2Px: xPx + widthPx,
      y2Px: yPx + heightPx,
    },
    {
      x1Px: xPx + widthPx,
      y1Px: yPx + heightPx,
      x2Px: xPx,
      y2Px: yPx + heightPx,
    },
    { x1Px: xPx, y1Px: yPx + heightPx, x2Px: xPx, y2Px: yPx },
  ];
  for (const edge of edges) {
    paintSegment(context, stroke, edge);
  }
};

/**
 * Left edge of every code point, from the ordering the display list pins
 * down. The mirroring rule is shared with the DOM backend rather than stated
 * twice: two backends agreeing by coincidence is the divergence the display
 * list exists to prevent.
 */
const glyphOrigins = (run: DisplayGlyphRun): readonly number[] =>
  glyphCellOffsetsPx(run).map((offsetPx) => run.xPx + offsetPx);

/**
 * One glyph of a run, placed on the page.
 *
 * Both paths through a run end here: the glyphs shaping chose, and the glyphs a
 * `cmap` lookup chose where the script does not shape. Painting reads only this,
 * so the two cannot be positioned by different rules.
 */
type PlacedRunGlyph = {
  readonly resourceIndex: number;
  readonly glyphId: number;
  /** The width this file declares for the glyph, in 1000ths of an em. */
  readonly widthUnits: number;
  /** Where the glyph is drawn, left edge, in page space. */
  readonly xPx: number;
  /** Baseline for this glyph: a mark that hangs off a letter moves it. */
  readonly yPx: number;
  /** What the pen advances by after it, which is not its drawn width. */
  readonly advancePx: number;
  /**
   * True for a glyph the shaper displaced from the pen. It is positioned on its
   * own rather than shown after its neighbour, because a text-showing operator
   * has no way to draw one glyph off the pen and leave the pen where it was.
   */
  readonly displaced: boolean;
};

/**
 * The mirrored characters WinAnsi can encode. A stand-in face has no program to
 * shape with, so its brackets are turned here.
 */
const WIN_ANSI_MIRROR: Readonly<Record<string, string>> = {
  "(": ")",
  ")": "(",
  "<": ">",
  ">": "<",
  "[": "]",
  "]": "[",
  "{": "}",
  "}": "{",
  "«": "»",
  "»": "«",
  "‹": "›",
  "›": "‹",
};

/**
 * A maximal consecutive stretch of glyphs one text-showing operator can draw:
 * one font resource, one baseline, and no glyph the shaper displaced. A face
 * split into script subsets embeds as several fonts, each with its own glyph
 * space, so a run crossing from one subset to the other has to change font
 * mid-run.
 */
type GlyphSpan = {
  readonly resourceIndex: number;
  readonly xPx: number;
  readonly yPx: number;
  readonly glyphs: PositionedGlyph[];
};

/**
 * Literal horizontal tab (U+0009): non-inking layout whitespace whose advance
 * is carried in `advancesPx`, not a glyph to look up in a font's `cmap` or
 * WinAnsi table.
 */
const HORIZONTAL_TAB = "\t";

type PaintableRunSegment = {
  /** Code-point offset into the enclosing run's `origins` and `advancesPx`. */
  readonly startIndex: number;
  readonly codePoints: readonly string[];
  readonly text: string;
};

const paintableRunSegments = (
  text: string,
  codePoints: readonly string[],
): readonly PaintableRunSegment[] => {
  if (!text) return [];
  if (!text.includes(HORIZONTAL_TAB))
    return [{ startIndex: 0, text, codePoints }];

  const segments: PaintableRunSegment[] = [];
  let startIndex = 0;
  for (const part of text.split(HORIZONTAL_TAB)) {
    const points = [...part];
    if (points.length > 0) {
      segments.push({ startIndex, codePoints: points, text: part });
    }
    // Advances index Unicode scalars, including consecutive and leading tabs.
    startIndex += points.length + 1;
  }
  return segments;
};

type PlaceEmbeddedSegmentOptions = {
  readonly run: DisplayGlyphRun;
  readonly segment: PaintableRunSegment;
  readonly font: EmbeddedPdfFont;
  readonly origins: readonly number[];
  readonly horizontalScale: number;
};

/**
 * Where each glyph of an embedded run segment goes.
 *
 * Cluster origins come from the display list's own advances whichever path
 * produced the glyphs, so letter spacing and every other adjustment the
 * measurer applied survive: the line was broken on those numbers. What shaping
 * contributes is which glyphs there are and where they sit inside their
 * cluster.
 */
const placeEmbeddedSegment = ({
  run,
  segment,
  font,
  origins,
  horizontalScale,
}: PlaceEmbeddedSegmentOptions): readonly PlacedRunGlyph[] => {
  const shaped = font.placeShapedRun({
    text: segment.text,
    direction: run.direction,
    fontSizePx: run.fontSizePx,
  });
  if (shaped === null) {
    return segment.codePoints.map((character, offset) => {
      const index = segment.startIndex + offset;
      const { resourceIndex, glyphId, widthUnits } = font.glyphFor(
        character.codePointAt(0) ?? 0,
      );
      return {
        resourceIndex,
        glyphId,
        widthUnits,
        xPx: origins[index] ?? run.xPx,
        yPx: run.baselineYPx,
        advancePx: run.advancesPx[index] ?? 0,
        displaced: false,
      };
    });
  }

  const placed: PlacedRunGlyph[] = [];
  let penPx = origins[segment.startIndex] ?? run.xPx;
  let openCluster: number | null = null;
  for (const glyph of shaped) {
    if (glyph.clusterIndex !== openCluster) {
      penPx = origins[segment.startIndex + glyph.clusterIndex] ?? penPx;
      openCluster = glyph.clusterIndex;
    }
    const xOffsetPx = glyph.xOffsetPx * horizontalScale;
    const xAdvancePx = glyph.xAdvancePx * horizontalScale;
    const displaced = xOffsetPx !== 0 || glyph.yOffsetPx !== 0;
    placed.push({
      resourceIndex: glyph.resourceIndex,
      glyphId: glyph.glyphId,
      widthUnits: glyph.widthUnits,
      xPx: penPx + xOffsetPx,
      // Display-list space runs y down, so a mark raised above the baseline
      // sits at a smaller y.
      yPx: run.baselineYPx - glyph.yOffsetPx,
      advancePx: xAdvancePx,
      displaced,
    });
    penPx += xAdvancePx;
  }
  return placed;
};

type SpanGlyphsOptions = {
  readonly placed: readonly PlacedRunGlyph[];
  readonly fontSizePx: number;
  readonly horizontalScale: number;
};

/** Glyphs one text-showing operator can draw together, in painting order. */
const spanGlyphs = ({
  placed,
  fontSizePx,
  horizontalScale,
}: SpanGlyphsOptions): readonly GlyphSpan[] => {
  const spans: GlyphSpan[] = [];
  const scaledFontSizePx = fontSizePx * horizontalScale;
  for (const [index, glyph] of placed.entries()) {
    const next = placed[index + 1];
    const open = spans.at(-1);
    const continues =
      open !== undefined &&
      !glyph.displaced &&
      open.resourceIndex === glyph.resourceIndex &&
      open.yPx === glyph.yPx;
    // The measurer's advance wins over the font's own, always: line breaking
    // and pagination were decided on these numbers, so a page positioned on
    // the font's metrics is a page the engine never laid out. The correction
    // is against the width *this file* declares for the glyph, which is what a
    // reader will actually advance by; dividing by `fontSizePx * horizontalScale`
    // expresses the painted page-space delta in the text matrix's scaled units.
    const delta =
      next === undefined || next.displaced || next.yPx !== glyph.yPx
        ? glyph.advancePx
        : next.xPx - glyph.xPx;
    const positioned = {
      glyphId: glyph.glyphId,
      adjustment:
        glyph.widthUnits - (delta * TEXT_SPACE_UNITS_PER_EM) / scaledFontSizePx,
    };
    if (continues && open !== undefined) {
      open.glyphs.push(positioned);
      continue;
    }
    spans.push({
      resourceIndex: glyph.resourceIndex,
      xPx: glyph.xPx,
      yPx: glyph.yPx,
      glyphs: [positioned],
    });
  }
  return spans;
};

const paintGlyphRun = (context: PaintContext, run: DisplayGlyphRun) => {
  const codePoints = [...run.text];
  const segments = paintableRunSegments(run.text, codePoints);
  const horizontalScale = run.adjustments?.horizontalScale ?? 1;
  // A run with no paintable glyphs, or at zero size or zero horizontal scale,
  // has zero extent: there is nothing to paint, and the adjustment arithmetic
  // below divides by both.
  if (
    segments.length === 0 ||
    run.fontSizePx <= 0 ||
    !Number.isFinite(horizontalScale) ||
    horizontalScale <= 0
  ) {
    return;
  }
  const font =
    context.fonts.get(run.font) ??
    panic(`glyph run refers to unprepared font ${String(run.font)}`);
  const origins = glyphOrigins(run);
  const { stream } = context;

  beginPrimitive(context, context.alpha * run.color.a);
  stream.setFillColor(run.color);
  if (run.stroke !== undefined) {
    stream.setStrokeColor(run.stroke.color);
    stream.setLineWidth(run.stroke.thicknessPx);
  }
  stream.beginText();

  switch (font.kind) {
    case "embedded": {
      const spans = segments.flatMap((segment) =>
        spanGlyphs({
          placed: placeEmbeddedSegment({
            run,
            segment,
            font,
            origins,
            horizontalScale,
          }),
          fontSizePx: run.fontSizePx,
          horizontalScale,
        }),
      );
      for (const [spanIndex, span] of spans.entries()) {
        stream.setFont(span.resourceIndex, run.fontSizePx);
        // The render mode is text state, not font state: one setting covers
        // every span of the text object.
        if (spanIndex === 0 && run.stroke !== undefined) {
          stream.setTextRenderMode(TEXT_RENDER_MODE.fillThenStroke);
        }
        // The text matrix flips y back and applies any horizontal glyph scale
        // (`w:w`) without scaling the span's positioned origin.
        stream.setTextMatrix([horizontalScale, 0, 0, -1, span.xPx, span.yPx]);
        stream.showGlyphs(span.glyphs);
      }
      break;
    }
    case "standard": {
      stream.setFont(font.resourceIndex, run.fontSizePx);
      if (run.stroke !== undefined) {
        stream.setTextRenderMode(TEXT_RENDER_MODE.fillThenStroke);
      }
      // A base-14 stand-in has no width table here, so every code point is
      // positioned outright rather than corrected against an advance nobody
      // in this process knows.
      for (const segment of segments) {
        for (const [offset, codePoint] of segment.codePoints.entries()) {
          const index = segment.startIndex + offset;
          stream.setTextMatrix([
            horizontalScale,
            0,
            0,
            -1,
            origins[index] ?? run.xPx,
            run.baselineYPx,
          ]);
          const shown =
            run.direction === "rtl"
              ? (WIN_ANSI_MIRROR[codePoint] ?? codePoint)
              : codePoint;
          stream.showBytes([font.byteFor(shown.codePointAt(0) ?? 0)]);
        }
      }
      break;
    }
    default: {
      const unreachable: never = font;
      panic(`unhandled prepared font: ${JSON.stringify(unreachable)}`);
    }
  }

  stream.endText();
  stream.restore();
};

/** Draws an image over `box`, in the space its object is written in. */
const drawInBox = (
  { stream, pictures }: PaintContext,
  image: number,
  { xPx, yPx, widthPx, heightPx }: DisplayRect,
) => {
  const picture = pictures.get(image);
  if (picture === undefined) {
    // The unit square's v axis runs bottom-to-top through the image, so the
    // height is negated to land the image's first row at the box's top edge
    // in this y-down space.
    stream.concat([widthPx, 0, 0, -heightPx, xPx, yPx + heightPx]);
  } else {
    // As a browser does, a vector picture keeps its proportions in the box.
    const scale = Math.min(
      widthPx / picture.widthPx,
      heightPx / picture.heightPx,
    );
    stream.concat([
      scale,
      0,
      0,
      scale,
      xPx + (widthPx - picture.widthPx * scale) / 2,
      yPx + (heightPx - picture.heightPx * scale) / 2,
    ]);
  }
  stream.drawImage(image);
};

const paintImage = (
  context: PaintContext,
  primitive: DisplayImagePrimitive,
) => {
  if (!context.images.has(primitive.image)) {
    return;
  }
  const { rect, crop, opacity } = primitive;
  const { stream } = context;
  beginPrimitive(context, context.alpha * opacity);
  if (crop === undefined) {
    drawInBox(context, primitive.image, rect);
    stream.restore();
    return;
  }
  const visibleWidth = 1 - crop.l - crop.r;
  const visibleHeight = 1 - crop.t - crop.b;
  if (visibleWidth <= 0 || visibleHeight <= 0) {
    // A crop that keeps nothing paints nothing.
    stream.restore();
    return;
  }
  stream.appendRect(rect.xPx, rect.yPx, rect.widthPx, rect.heightPx);
  stream.clipToCurrentPath();
  const fullWidth = rect.widthPx / visibleWidth;
  const fullHeight = rect.heightPx / visibleHeight;
  drawInBox(context, primitive.image, {
    xPx: rect.xPx - crop.l * fullWidth,
    yPx: rect.yPx - crop.t * fullHeight,
    widthPx: fullWidth,
    heightPx: fullHeight,
  });
  stream.restore();
};

/** Appends a path's commands, as they stand in the picture's own space. */
const appendPath = (stream: ContentStream, { commands }: DisplayVectorPath) => {
  for (const command of commands) {
    switch (command.op) {
      case "M":
        stream.moveTo(command.xPx, command.yPx);
        break;
      case "L":
        stream.lineTo(command.xPx, command.yPx);
        break;
      case "C":
        stream.curveTo(
          { xPx: command.x1Px, yPx: command.y1Px },
          { xPx: command.x2Px, yPx: command.y2Px },
          command,
        );
        break;
      case "Z":
        stream.closePath();
        break;
      default: {
        const unreachable: never = command;
        panic(`unhandled path command: ${JSON.stringify(unreachable)}`);
      }
    }
  }
};

const paintVectorMark = (context: PaintContext, mark: DisplayVectorMark) => {
  const { stream } = context;
  stream.save();
  for (const clip of mark.clips) {
    appendPath(stream, clip);
    stream.clipToCurrentPath(clip.rule);
  }
  switch (mark.kind) {
    case "path": {
      const { path, fill, stroke, matrix } = mark;
      if (matrix !== undefined) {
        stream.concat(matrix);
      }
      if (fill !== undefined) {
        beginPrimitive(context, context.alpha * fill.a);
        stream.setFillColor(fill);
        appendPath(stream, path);
        stream.fill(path.rule);
        stream.restore();
      }
      if (stroke !== undefined) {
        beginPrimitive(context, context.alpha * stroke.color.a);
        stream.setStrokeColor(stroke.color);
        stream.setLineWidth(stroke.widthPx);
        stream.setLineCap(stroke.cap);
        stream.setLineJoin(stroke.join);
        stream.setMiterLimit(stroke.miterLimit);
        appendPath(stream, path);
        stream.stroke();
        stream.restore();
      }
      break;
    }
    case "text":
      stream.concat(mark.matrix);
      paintGlyphRun(context, mark.run);
      break;
    case "image": {
      if (context.images.has(mark.image)) {
        const [a, b, c, d, e, f] = mark.matrix;
        // An image's own rows run upwards, so its unit square is turned over.
        stream.concat([a, b, -c, -d, e + c, f + d]);
        stream.drawImage(mark.image);
      }
      break;
    }
    default: {
      const unreachable: never = mark;
      panic(`unhandled vector mark: ${JSON.stringify(unreachable)}`);
    }
  }
  stream.restore();
};

const paintPrimitive = (context: PaintContext, primitive: DisplayPrimitive) => {
  switch (primitive.kind) {
    case "glyphRun":
      paintGlyphRun(context, primitive);
      return;
    case "rect":
      paintRect(context, primitive);
      return;
    case "line":
      if (primitive.hatch) {
        paintHatchedEdge(context, primitive);
        return;
      }
      paintSegment(context, primitive.stroke, {
        x1Px: primitive.x1Px,
        y1Px: primitive.y1Px,
        x2Px: primitive.x2Px,
        y2Px: primitive.y2Px,
      });
      return;
    case "polygon": {
      const first = primitive.points.at(0);
      if (!first) return;
      beginPrimitive(context, context.alpha * primitive.fill.a);
      context.stream.setFillColor(primitive.fill);
      context.stream.moveTo(first.xPx, first.yPx);
      for (const point of primitive.points.slice(1))
        context.stream.lineTo(point.xPx, point.yPx);
      context.stream.lineTo(first.xPx, first.yPx);
      context.stream.fill();
      context.stream.restore();
      return;
    }
    case "polyline":
      paintPolyline(context, primitive);
      return;
    case "image":
      paintImage(context, primitive);
      return;
    case "clipGroup": {
      context.stream.save();
      context.stream.appendRect(
        primitive.rect.xPx,
        primitive.rect.yPx,
        primitive.rect.widthPx,
        primitive.rect.heightPx,
      );
      context.stream.clipToCurrentPath();
      for (const child of primitive.children) {
        paintPrimitive(context, child);
      }
      context.stream.restore();
      return;
    }
    case "rotateGroup": {
      context.stream.save();
      context.stream.concat(transformMatrix(primitive));
      for (const child of primitive.children) {
        paintPrimitive(context, child);
      }
      context.stream.restore();
      return;
    }
    case "opacityGroup": {
      const alpha = context.alpha * primitive.opacity;
      context.stream.save();
      context.stream.setAlpha(alpha);
      const inner = withAlpha(context, alpha);
      for (const child of primitive.children) {
        paintPrimitive(inner, child);
      }
      context.stream.restore();
      return;
    }
    default: {
      const unreachable: never = primitive;
      panic(`unhandled display primitive: ${JSON.stringify(unreachable)}`);
    }
  }
};

export type PaintPageOptions = {
  readonly page: DisplayPage;
  readonly fonts: ReadonlyMap<number, PreparedFont>;
  /** Indices of the images written into the file. */
  readonly images: ReadonlySet<number>;
  /** The vector pictures among the images, by image index. */
  readonly pictures: ReadonlyMap<number, DisplayVectorPicture>;
};

export const paintPage = ({
  page,
  fonts,
  images,
  pictures,
}: PaintPageOptions): readonly ContentPart[] => {
  const stream = createContentStream();
  // The one conversion from display-list space to PDF space, at the stream's
  // first operator. Everything after it is written in CSS px, y down.
  stream.concat(basePageMatrix(page.heightPx));
  const context: PaintContext = {
    stream,
    fonts,
    images,
    pictures,
    alpha: OPAQUE,
  };
  for (const primitive of page.primitives) {
    paintPrimitive(context, primitive);
  }
  return stream.parts();
};

/** A vector picture's own content, in its own y-down space. */
export const paintPicture = ({
  picture,
  fonts,
  images,
}: Pick<PaintPageOptions, "fonts" | "images"> & {
  readonly picture: DisplayVectorPicture;
}): readonly ContentPart[] => {
  const stream = createContentStream();
  const context: PaintContext = {
    stream,
    fonts,
    images,
    // The builder flattens a picture inside a picture into its marks.
    pictures: new Map(),
    alpha: OPAQUE,
  };
  for (const mark of picture.marks) {
    paintVectorMark(context, mark);
  }
  return stream.parts();
};

/** What the file must carry, gathered before anything is written. */
export type DisplayUsage = {
  readonly codePointsByFont: ReadonlyMap<number, ReadonlySet<number>>;
  /**
   * Runs whose glyphs shaping has to choose, by font index. Collected here
   * because the subset has to carry those glyphs before the first page is
   * written, and they are not reachable from any code point.
   */
  readonly shapedRunsByFont: ReadonlyMap<number, readonly ShapedRunRequest[]>;
  /** The pages each used image is drawn on, in page order. */
  readonly imagePages: ReadonlyMap<number, ReadonlySet<number>>;
};

type UsageAccumulator = {
  readonly codePointsByFont: Map<number, Set<number>>;
  readonly shapedRunsByFont: Map<number, ShapedRunRequest[]>;
  readonly imagePages: Map<number, Set<number>>;
};

type CollectContext = {
  readonly pageIndex: number;
  readonly fontCount: number;
  readonly images: readonly DisplayImageSource[];
  readonly into: UsageAccumulator;
};

function collectImage(
  image: number,
  context: CollectContext,
): PaintError | null {
  const { pageIndex, images, into } = context;
  const source = images[image];
  if (source === undefined) {
    return new PaintError({
      message: `image primitive refers to image ${String(image)}, outside the image table`,
    });
  }
  const pages = into.imagePages.get(image) ?? new Set<number>();
  if (pages.has(pageIndex)) {
    return null;
  }
  pages.add(pageIndex);
  into.imagePages.set(image, pages);
  if (source.format !== "svg" || source.vector?.status !== "drawn") {
    return null;
  }
  for (const mark of source.vector.picture.marks) {
    if (mark.kind === "path") {
      continue;
    }
    const error =
      mark.kind === "text"
        ? collectPrimitive(mark.run, context)
        : collectImage(mark.image, context);
    if (error !== null) {
      return error;
    }
  }
  return null;
}

const collectPrimitive = (
  primitive: DisplayPrimitive,
  context: CollectContext,
): PaintError | null => {
  const { fontCount, into } = context;
  switch (primitive.kind) {
    case "glyphRun": {
      if (primitive.font < 0 || primitive.font >= fontCount) {
        return new PaintError({
          message: `glyph run refers to font ${String(primitive.font)}, outside the font table`,
        });
      }
      const codePoints = [...primitive.text];
      if (codePoints.length !== primitive.advancesPx.length) {
        return new PaintError({
          message: `glyph run carries ${String(primitive.advancesPx.length)} advances for ${String(codePoints.length)} code points`,
        });
      }
      const segments = paintableRunSegments(primitive.text, codePoints);
      if (segments.length === 0) {
        return null;
      }
      const seen =
        into.codePointsByFont.get(primitive.font) ?? new Set<number>();
      for (const segment of segments) {
        for (const codePoint of segment.codePoints) {
          seen.add(codePoint.codePointAt(0) ?? 0);
        }
        if (
          needsShaping(segment.text) ||
          isMirroredIn(segment.text, primitive.direction)
        ) {
          const runs = into.shapedRunsByFont.get(primitive.font) ?? [];
          runs.push({
            text: segment.text,
            direction: primitive.direction,
            fontSizePx: primitive.fontSizePx,
          });
          into.shapedRunsByFont.set(primitive.font, runs);
        }
      }
      into.codePointsByFont.set(primitive.font, seen);
      return null;
    }
    case "rect":
    case "line":
    case "polygon":
    case "polyline":
      return null;
    case "image": {
      return collectImage(primitive.image, context);
    }
    case "clipGroup":
    case "rotateGroup":
    case "opacityGroup": {
      for (const child of primitive.children) {
        const error = collectPrimitive(child, context);
        if (error !== null) {
          return error;
        }
      }
      return null;
    }
    default: {
      const unreachable: never = primitive;
      return panic(
        `unhandled display primitive: ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

/**
 * Walks the pages once before anything is written, because subsetting needs
 * every glyph the document uses before the first one is emitted.
 */
export const collectUsage = (
  pages: readonly DisplayPage[],
  fontCount: number,
  images: readonly DisplayImageSource[],
): Result<DisplayUsage, PaintError> => {
  const into: UsageAccumulator = {
    codePointsByFont: new Map(),
    shapedRunsByFont: new Map(),
    imagePages: new Map(),
  };
  for (const [pageIndex, page] of pages.entries()) {
    const context = { pageIndex, fontCount, images, into };
    for (const primitive of page.primitives) {
      const error = collectPrimitive(primitive, context);
      if (error !== null) {
        return Result.err(error);
      }
    }
  }
  return Result.ok(into);
};
