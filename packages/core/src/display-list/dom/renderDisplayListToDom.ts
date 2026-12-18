/**
 * The DOM backend for the display list.
 *
 * Every mark is positioned absolutely from the coordinates the producer
 * already decided. Nothing here re-derives a position from inline flow
 * (`text-align`, `text-indent`, floats, line boxes): a second opinion about
 * where a glyph goes is the divergence the display list exists to remove.
 *
 * A glyph run is one element, and the display list places its origin. Where
 * each glyph lands inside the run is the browser's, because shaping is the
 * only thing that forms a ligature, applies a kern, or picks a cursive
 * letter's initial, medial or final form, and none of those can be recovered
 * from advances alone. The painted extent of a run can therefore differ from
 * its declared extent by the shaper's rounding.
 *
 * That residue is measured rather than assumed. It is small when the list was
 * built by the same engine that paints it, which is the editor's own path, and
 * larger when a list built from font-table advances is painted by a shaper
 * that kerns; the harness reports both and gates only on the first.
 *
 * This module takes a type-only edge to the paint IR and a runtime edge to its
 * companions in `../primitives`, which carry no layout fact. It has no access
 * to the layout engine, so a fact it needs and the display list does not carry
 * has to be added to the contract, where the PDF backend sees it too.
 *
 * `DisplayList.unsupported` is not paint and is not consumed here: the caller
 * surfaces it, because a page missing marks must say so.
 *
 * Object URLs minted for images and embedded fonts outlive this call, one per
 * image and one embedded face for the whole render. A caller that discards a
 * rendered page must release its resources with `releaseDisplayPageResources`
 * before removing the page.
 */

import { panic } from "better-result";

import { LAYOUT_IMAGE_CLASSES } from "../../layout-painter/imageClassNames";
import { writeCommentAnchorIds } from "../../render-dom/commentAnchorAttributes";
import { bytesToDataUrl } from "../../utils/base64";
import { cssString } from "../../utils/cssString";
import { diagonalHatchGradient } from "../../utils/diagonalHatch";
import { imageLuminanceFilter } from "../../utils/imageLuminance";
import { applyMeasuredTextStyles } from "../../utils/measuredTextStyles";
import { writePaintedRange } from "../../utils/paintedPositions";
import { repeatingStrokeGradient } from "../../utils/repeatingStrokeGradient";
import { applyTextAdvanceGaps } from "../../utils/textAdvanceGapsDom";
import { anchorTargetAttrs } from "../../utils/urlSecurity";
import { retainObjectUrl } from "../pageResourceOwnership";
import {
  DOUBLE_STROKE_GAP_FACTOR,
  STROKE_DASH_FACTORS,
  strokeCrossExtentPx,
  walkRegions,
  WAVY_STROKE_PERIOD_FACTOR,
} from "../primitives";
import type {
  DisplayClipGroup,
  DisplayColor,
  DisplayEmbeddedFont,
  DisplayFontFace,
  DisplayFontRef,
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayHitRegionKind,
  DisplayImagePrimitive,
  DisplayImageRef,
  DisplayImageSource,
  DisplayLine,
  DisplayLink,
  DisplayLinkTarget,
  DisplayList,
  DisplayModelRange,
  DisplayOpacityGroup,
  DisplayPage,
  DisplayPolyline,
  DisplayPrimitive,
  DisplayRect,
  DisplayRectPrimitive,
  DisplayRotateGroup,
  DisplayRunAdjustments,
  DisplayStroke,
  DisplayStrokePattern,
} from "../types";

const PAGE_CLASS_NAME = "layout-page";

/**
 * Anchor ids are the display list's own page indices, not `pageNumber`, which
 * the engine may restart or skip. One numbering, so a link target and the id
 * it addresses cannot drift apart.
 */
const PAGE_ELEMENT_ID_PREFIX = "page-";

const DEGREES_PER_RADIAN = 180 / Math.PI;

const IMAGE_MIME_TYPES = {
  png: "image/png",
  jpeg: "image/jpeg",
  bmp: "image/bmp",
  svg: "image/svg+xml",
} as const satisfies Record<DisplayImageSource["format"], string>;

/**
 * The display list does not say whether an embedded face is sfnt or WOFF, so a
 * data URL declares neither and the browser sniffs; an `@font-face` `src` needs
 * no `format()` hint to load.
 */
const FONT_MIME_TYPE = "application/octet-stream";

/**
 * Which implementation draws a rect's stroke. Every pattern with a period or a
 * second line goes through the `line` renderer, so a dashed cell border and a
 * dashed underline cannot come out as two different dashes. `solid` has no
 * pattern to get wrong, so a CSS border expresses it exactly and cheaply.
 */
const RECT_STROKE_PAINTERS = {
  solid: "border",
  dashed: "edges",
  dotted: "edges",
  double: "edges",
  wavy: "edges",
} as const satisfies Record<DisplayStrokePattern, "border" | "edges">;

const px = (value: number) => `${value}px`;

/**
 * `rgb()` when opaque so serialized styles stay stable and diffable against
 * the PDF backend's colour dump.
 */
const cssColor = ({ r, g, b, a }: DisplayColor) =>
  a === 1 ? `rgb(${r}, ${g}, ${b})` : `rgba(${r}, ${g}, ${b}, ${a})`;

/**
 * An embedded face wins over any installed face of the same name by being
 * named first, under the id its `@font-face` rule was registered with.
 */
/**
 * The stack the measurer resolved, rebuilt in CSS.
 *
 * Every entry, not just the first: the browser picks the first family it has,
 * and so did the measurement. A shorter stack here paints a different face on
 * any host missing the first one.
 */
const fontFamilyStack = ({
  family,
  fallbacks,
  generic,
  embedded,
}: DisplayFontFace) => {
  const names = [family, ...fallbacks].map(cssString).join(", ");
  const resolved = `${names}, ${generic}`;
  return embedded === undefined
    ? resolved
    : `${cssString(embedded.id)}, ${resolved}`;
};

const resolveFont = (
  ref: DisplayFontRef,
  fonts: readonly DisplayFontFace[],
) => {
  const face = ref < 0 ? undefined : fonts.at(ref);
  if (face === undefined) {
    panic(
      `renderDisplayListToDom: font ref ${ref} is out of range (${fonts.length} faces)`,
    );
  }
  return face;
};

const resolveImage = (
  ref: DisplayImageRef,
  images: readonly DisplayImageSource[],
) => {
  const source = ref < 0 ? undefined : images.at(ref);
  if (source === undefined) {
    panic(
      `renderDisplayListToDom: image ref ${ref} is out of range (${images.length} images)`,
    );
  }
  return source;
};

/** A `Blob` part cannot be backed by shared memory, so prove it is not. */
const isBlobPart = (bytes: Uint8Array): bytes is Uint8Array<ArrayBuffer> =>
  bytes.buffer instanceof ArrayBuffer;

/**
 * How the backend addresses image and embedded-font bytes: `objectUrl` mints
 * a `blob:` URL where the runtime can (a live page, which revokes them), and
 * `dataUrl` always inlines the bytes (markup that leaves the process, such as
 * a serialized page, where a `blob:` URL would resolve to nothing).
 */
export type DisplayBinaryUrls = "objectUrl" | "dataUrl";

const binarySrc = (
  bytes: Uint8Array,
  mimeType: string,
  urls: DisplayBinaryUrls,
) => {
  if (
    urls === "objectUrl" &&
    isBlobPart(bytes) &&
    typeof Blob === "function" &&
    typeof URL !== "undefined" &&
    typeof URL.createObjectURL === "function"
  ) {
    return URL.createObjectURL(new Blob([bytes], { type: mimeType }));
  }
  return bytesToDataUrl(bytes, mimeType);
};

const fontFaceRule = (
  face: DisplayFontFace,
  embedded: DisplayEmbeddedFont,
  src: string,
) =>
  `@font-face { font-family: ${cssString(embedded.id)}; src: url("${src}"); font-weight: ${face.weight}; font-style: ${face.italic ? "italic" : "normal"}; }`;

/**
 * `@font-face` rules for the faces whose bytes travel with the list. Resolved
 * once per render and shared by every page: an id maps to one blob, so the
 * bytes are held once and one revoke releases them.
 */
const embeddedFontFaceCss = (
  fonts: readonly DisplayFontFace[],
  urls: DisplayBinaryUrls,
): { readonly css: string; readonly objectUrls: readonly string[] } => {
  const srcById = new Map<string, string>();
  const objectUrls: string[] = [];
  const rules: string[] = [];
  for (const face of fonts) {
    const embedded = face.embedded;
    if (embedded === undefined) {
      continue;
    }
    const cached = srcById.get(embedded.id);
    const src = cached ?? binarySrc(embedded.bytes, FONT_MIME_TYPE, urls);
    if (cached === undefined) {
      srcById.set(embedded.id, src);
      if (src.startsWith("blob:")) objectUrls.push(src);
    }
    rules.push(fontFaceRule(face, embedded, src));
  }
  return { css: rules.join("\n"), objectUrls };
};

/**
 * The paint target plus the page-absolute coordinate of its origin. Primitive
 * coordinates are page-absolute; a container that establishes its own origin
 * (a clip box) subtracts it once, here, rather than at every call site.
 */
type PaintContext = {
  readonly doc: Document;
  readonly binaryUrls: DisplayBinaryUrls;
  readonly fonts: readonly DisplayFontFace[];
  readonly images: readonly DisplayImageSource[];
  readonly parent: HTMLElement;
  readonly originXPx: number;
  readonly originYPx: number;
};

const createAbsoluteDiv = (context: PaintContext, rect: DisplayRect) => {
  const element = context.doc.createElement("div");
  element.style.position = "absolute";
  element.style.left = px(rect.xPx - context.originXPx);
  element.style.top = px(rect.yPx - context.originYPx);
  element.style.width = px(rect.widthPx);
  element.style.height = px(rect.heightPx);
  return element;
};

const createFilledDiv = (
  context: PaintContext,
  rect: DisplayRect,
  fill: DisplayColor | undefined,
) => {
  const element = createAbsoluteDiv(context, rect);
  if (fill !== undefined) {
    element.style.backgroundColor = cssColor(fill);
  }
  return element;
};

/**
 * A group that transforms its children without changing their coordinates: a
 * zero-sized positioned box at the container's origin is the containing block,
 * so a child keeps the coordinates it had one level up.
 */
const createTransparentGroupDiv = (context: PaintContext) => {
  const element = context.doc.createElement("div");
  element.style.position = "absolute";
  element.style.left = "0px";
  element.style.top = "0px";
  element.style.width = "0px";
  element.style.height = "0px";
  return element;
};

/** Gradient directions in a bar's local space: along it, then across it. */
type BarAxes = {
  readonly main: string;
  readonly cross: string;
};

const HORIZONTAL_BAR_AXES = { main: "to right", cross: "to bottom" } as const;
const VERTICAL_BAR_AXES = { main: "to bottom", cross: "to right" } as const;

const repeatingBars = (
  color: string,
  axis: string,
  barPx: number,
  gapPx: number,
) =>
  `repeating-linear-gradient(${axis}, ${color} 0px, ${color} ${barPx}px, transparent ${barPx}px, transparent ${barPx + gapPx}px)`;

const strokeBackground = (stroke: DisplayStroke, axes: BarAxes) => {
  const color = cssColor(stroke.color);
  if (stroke.pattern === "dashed" && stroke.dashArrayPx !== undefined) {
    return repeatingStrokeGradient({
      color,
      direction: axes.main,
      dashArrayPx: stroke.dashArrayPx,
    });
  }
  switch (stroke.pattern) {
    case "solid":
      return color;
    case "dashed":
    case "dotted": {
      // Dotted dots are square: a round dot needs a repeating radial gradient,
      // whose period a PDF dash array cannot reproduce.
      const { dash, gap } = STROKE_DASH_FACTORS[stroke.pattern];
      return repeatingBars(
        color,
        axes.main,
        stroke.thicknessPx * dash,
        stroke.thicknessPx * gap,
      );
    }
    case "double": {
      // Two lines and one gap fill the cross extent, so each is one third of it
      // whenever the gap is a single thickness.
      const rulePercent = 100 / (2 + DOUBLE_STROKE_GAP_FACTOR);
      return `linear-gradient(${axes.cross}, ${color} 0%, ${color} ${rulePercent}%, transparent ${rulePercent}%, transparent ${100 - rulePercent}%, ${color} ${100 - rulePercent}%)`;
    }
    case "wavy": {
      // Approximate. No CSS gradient draws a sine wave, so this is a diagonal
      // hatch of the contract's period across the contract's amplitude; a
      // backend comparison must treat `wavy` as inexact, not as a mismatch.
      const halfPeriod = (stroke.thicknessPx * WAVY_STROKE_PERIOD_FACTOR) / 2;
      return repeatingBars(color, "45deg", halfPeriod, halfPeriod);
    }
    default: {
      const unreachable: never = stroke.pattern;
      panic(
        `renderDisplayListToDom: unhandled stroke pattern ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

/** Strokes are centred on their path, so half the cross extent falls each side. */
const paintLineSegment = (line: DisplayLine, context: PaintContext) => {
  const { x1Px, y1Px, x2Px, y2Px, stroke, hatch } = line;
  const hatchedBackground =
    hatch === undefined
      ? undefined
      : diagonalHatchGradient(cssColor(stroke.color), hatch);
  const crossExtentPx = strokeCrossExtentPx(stroke);
  const halfCrossExtentPx = crossExtentPx / 2;
  const element = context.doc.createElement("div");
  element.style.position = "absolute";
  element.style.boxSizing = "content-box";

  if (y1Px === y2Px) {
    element.style.left = px(Math.min(x1Px, x2Px) - context.originXPx);
    element.style.top = px(y1Px - halfCrossExtentPx - context.originYPx);
    element.style.width = px(Math.abs(x2Px - x1Px));
    element.style.height = px(crossExtentPx);
    element.style.background =
      hatchedBackground ?? strokeBackground(stroke, HORIZONTAL_BAR_AXES);
  } else if (x1Px === x2Px) {
    element.style.left = px(x1Px - halfCrossExtentPx - context.originXPx);
    element.style.top = px(Math.min(y1Px, y2Px) - context.originYPx);
    element.style.width = px(crossExtentPx);
    element.style.height = px(Math.abs(y2Px - y1Px));
    element.style.background =
      hatchedBackground ?? strokeBackground(stroke, VERTICAL_BAR_AXES);
  } else {
    const dx = x2Px - x1Px;
    const dy = y2Px - y1Px;
    element.style.left = px(x1Px - context.originXPx);
    element.style.top = px(y1Px - halfCrossExtentPx - context.originYPx);
    element.style.width = px(Math.hypot(dx, dy));
    element.style.height = px(crossExtentPx);
    element.style.transformOrigin = "0 50%";
    element.style.transform = `rotate(${Math.atan2(dy, dx) * DEGREES_PER_RADIAN}deg)`;
    element.style.background =
      hatchedBackground ?? strokeBackground(stroke, HORIZONTAL_BAR_AXES);
  }

  context.parent.append(element);
};

const paintPolyline = (
  { points, stroke }: DisplayPolyline,
  context: PaintContext,
) => {
  for (let index = 1; index < points.length; index += 1) {
    const from = points[index - 1];
    const to = points[index];
    if (from === undefined || to === undefined) continue;
    paintLineSegment(
      {
        kind: "line",
        x1Px: from.xPx,
        y1Px: from.yPx,
        x2Px: to.xPx,
        y2Px: to.yPx,
        stroke,
      },
      context,
    );
  }
};

/**
 * Reapply what the measurer added to the advances.
 *
 * The browser shapes the run's text and advances it by what the font says, and
 * none of these three is in the font: without them the painted run is as wide
 * as the glyphs alone, which is not the width the line was fitted at. The CSS
 * is the same CSS the legacy painter emits, so the two agree by construction
 * rather than by coincidence.
 *
 * Spacing goes on before the transform scales it, so the painted-pixel numbers
 * the list carries are divided by the scale first.
 */
const applyAdjustments = (
  span: HTMLElement,
  adjustments: DisplayRunAdjustments | undefined,
): void => {
  if (adjustments === undefined) {
    return;
  }
  const { letterSpacingPx, horizontalScale, wordSpacingPx } = adjustments;
  if (letterSpacingPx !== 0) {
    span.style.letterSpacing = px(letterSpacingPx / horizontalScale);
  }
  if (wordSpacingPx !== 0) {
    span.style.wordSpacing = px(wordSpacingPx / horizontalScale);
  }
  if (horizontalScale !== 1) {
    // The run's own box is already the scaled width, so the transform must not
    // widen it again: it scales the glyphs inside a box the list sized.
    span.style.transform = `scaleX(${String(horizontalScale)})`;
    span.style.transformOrigin = "left center";
  }
};

/**
 * Where a run's glyphs came from in the editable model, on the element that
 * paints them.
 *
 * An editing surface maps a click and a selection through these, and the
 * browser's own hit-tester resolves the offset inside the run. The story is
 * written beside the range because a page is not one document: the same number
 * addresses a different character in the body, in each header and footer part,
 * and in each note, so a surface has to know which one it landed in before it
 * can use the number at all.
 */
const applyModelRange = (
  span: HTMLElement,
  range: DisplayModelRange | undefined,
  purpose: "editing" | "decoration" = "editing",
): void => {
  if (range === undefined) {
    return;
  }
  if (purpose === "editing") {
    span.className = "layout-run-text";
    writePaintedRange(span, range.start, range.end);
  } else {
    span.dataset["decorationStart"] = String(range.start);
    span.dataset["decorationEnd"] = String(range.end);
  }
  const { story } = range;
  span.dataset["story"] = story.kind;
  switch (story.kind) {
    case "body":
      break;
    case "header":
    case "footer":
      if (story.rId !== null) {
        span.dataset["hfRid"] = story.rId;
      }
      break;
    case "footnote":
    case "endnote":
      span.dataset["noteKind"] = story.kind;
      span.dataset["noteId"] = String(story.id);
      break;
    default: {
      const unreachable: never = story;
      panic(
        `renderDisplayListToDom: unhandled story ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

/**
 * CSS word separators other than U+0020. CSS `word-spacing` widens every one
 * of them, but a justified line's advances stretch only U+0020
 * (`buildGlyphs`), so a no-break space painted under the run's word spacing
 * would push the rest of the run past its declared extent: into the next run
 * when the line stretches, short of it when the line shrinks.
 */
const FIXED_WORD_SEPARATOR =
  /[^\S ]|[\u1361\u{10100}\u{10101}\u{1039F}\u{1091F}]/u;
const FIXED_WORD_SEPARATOR_RUNS =
  /((?:[^\S ]|[\u1361\u{10100}\u{10101}\u{1039F}\u{1091F}])+)/u;

/**
 * The run's text, with any fixed separators under a justified line's word
 * spacing set apart at no word spacing, so the painted run keeps the width
 * the line was fitted at.
 */
const fillGlyphText = (
  span: HTMLElement,
  run: DisplayGlyphRun,
  doc: Document,
): void => {
  if (
    (run.adjustments?.wordSpacingPx ?? 0) === 0 ||
    !FIXED_WORD_SEPARATOR.test(run.text)
  ) {
    span.textContent = run.text;
    return;
  }
  for (const segment of run.text.split(FIXED_WORD_SEPARATOR_RUNS)) {
    if (segment === "") continue;
    const part = doc.createElement("span");
    part.textContent = segment;
    if (FIXED_WORD_SEPARATOR.test(segment)) part.style.wordSpacing = "0";
    span.append(part);
  }
};

const paintGlyphRun = (run: DisplayGlyphRun, context: PaintContext) => {
  if ([...run.text].length !== run.advancesPx.length) {
    panic(
      `renderDisplayListToDom: glyph run carries ${run.advancesPx.length} advances for ${[...run.text].length} code points`,
    );
  }
  const face = resolveFont(run.font, context.fonts);
  const advanceSum = run.advancesPx.reduce(
    (total, advance) => total + advance,
    0,
  );
  const ascentPx = face.fontBoxAscentRatio * run.fontSizePx;
  const descentPx = face.fontBoxDescentRatio * run.fontSizePx;

  const span = context.doc.createElement("span");
  // A browser builds an inline box from the font box, so a line box of exactly
  // that box's height puts its baseline one ascent below its top: subtracting
  // the ascent from the baseline is exact, with no metric guessed here.
  span.style.position = "absolute";
  span.style.left = px(run.xPx - context.originXPx);
  span.style.top = px(run.baselineYPx - ascentPx - context.originYPx);
  span.style.lineHeight = px(ascentPx + descentPx);
  span.style.display = "inline-block";
  span.style.boxSizing = "content-box";
  // The declared extent. The browser shapes and advances the glyphs inside it,
  // so the painted extent can differ from this by the shaper's rounding; that
  // residue is measured rather than assumed (see the module header). A scaled
  // run's box is stated before the transform, which then scales it to the
  // declared width.
  span.style.width = px(advanceSum / (run.adjustments?.horizontalScale ?? 1));
  span.style.whiteSpace = "pre";
  span.style.fontFamily = fontFamilyStack(face);
  span.style.fontSize = px(run.fontSizePx);
  span.style.fontWeight = String(face.weight);
  span.style.fontStyle = face.italic ? "italic" : "normal";
  span.style.color = cssColor(run.color);
  // The run never spans a direction change, so the browser's ordering within
  // it is the producer's ordering. A wrapper the author wrote around it says
  // which ordering that is: under `bidi-override` the browser must not resolve
  // the run's own scripts, or a Latin word inside an `rtl` override reads
  // forwards here and backwards in Word.
  span.style.direction = run.direction;
  if (run.unicodeBidi !== undefined) {
    span.style.unicodeBidi = run.unicodeBidi;
  }
  if (run.stroke !== undefined) {
    // A glyph outline can only be one solid width in CSS: the stroke's pattern
    // is lost here, where PDF can dash it.
    span.style.webkitTextStroke = `${px(run.stroke.thicknessPx)} ${cssColor(run.stroke.color)}`;
  }
  // Stated, never defaulted: a browser asked nothing kerns whenever the face
  // has the table, and these advances may have been measured with it off.
  span.style.fontKerning = run.kerning ? "normal" : "none";
  // `run.smallCaps` marks a glyph run the producer already split and sized at
  // `fontSizePx` (see paragraphPrimitives.ts's `smallCapsGlyphRunSegments`):
  // this span paints its text as-is, at that size. It is not spelled as CSS
  // `font-variant: small-caps` — a browser's own synthesis of that scales at
  // its own, uncontrollable, narrower ratio.
  applyAdjustments(span, run.adjustments);
  // The producer's own number, readable back out of the DOM by the
  // equivalence harness without measuring anything.
  span.dataset["advanceSum"] = String(advanceSum);
  applyModelRange(span, run.pmRange);
  applyModelRange(span, run.decorationRange, "decoration");
  if (run.decorationRange)
    span.dataset["decorationTextOffset"] = String(
      run.decorationRange.textOffset,
    );
  if (run.collapsedEdge !== undefined) {
    // Addressable and painted at no width, as the line was fitted: the browser
    // must not advance the spaces this run holds, and a surface steps the caret
    // by the advance the producer states instead.
    span.dataset[
      run.collapsedEdge.side === "leading"
        ? "collapsedLeadingSpaces"
        : "collapsedTrailingSpaces"
    ] = "true";
    span.dataset["collapsedSpaceAdvance"] = String(
      run.collapsedEdge.spaceAdvancePx,
    );
    span.style.fontSize = "0";
    span.style.letterSpacing = "0";
    span.style.wordSpacing = "0";
  }

  // One text node, shaped by the browser. The display list places the run's
  // origin; where each glyph lands inside it is the shaper's business, which
  // is the only thing that can form a ligature, apply a kern or choose a
  // cursive positional form. Placing code points independently would override
  // all three to buy a sub-pixel advance nobody sees. Only a fixed separator
  // under word spacing is set apart (see `fillGlyphText`).
  fillGlyphText(span, run, context.doc);
  applyTextAdvanceGaps(span, run.adjustments?.automaticTextSpacingGaps ?? []);

  context.parent.append(span);
};

const grownRect = (rect: DisplayRect, amountPx: number) => ({
  xPx: rect.xPx - amountPx / 2,
  yPx: rect.yPx - amountPx / 2,
  widthPx: rect.widthPx + amountPx,
  heightPx: rect.heightPx + amountPx,
});

const rectEdges = ({ xPx, yPx, widthPx, heightPx }: DisplayRect) => {
  const rightPx = xPx + widthPx;
  const bottomPx = yPx + heightPx;
  return [
    { x1Px: xPx, y1Px: yPx, x2Px: rightPx, y2Px: yPx },
    { x1Px: rightPx, y1Px: yPx, x2Px: rightPx, y2Px: bottomPx },
    { x1Px: xPx, y1Px: bottomPx, x2Px: rightPx, y2Px: bottomPx },
    { x1Px: xPx, y1Px: yPx, x2Px: xPx, y2Px: bottomPx },
  ];
};

const paintRect = (
  { rect, fill, stroke }: DisplayRectPrimitive,
  context: PaintContext,
) => {
  if (stroke === undefined) {
    context.parent.append(createFilledDiv(context, rect, fill));
    return;
  }

  const painter = RECT_STROKE_PAINTERS[stroke.pattern];
  switch (painter) {
    case "border": {
      // Grown by the thickness so a border-box border straddles the path.
      const element = createFilledDiv(
        context,
        grownRect(rect, stroke.thicknessPx),
        fill,
      );
      element.style.boxSizing = "border-box";
      element.style.border = `${px(stroke.thicknessPx)} solid ${cssColor(stroke.color)}`;
      context.parent.append(element);
      return;
    }
    case "edges": {
      context.parent.append(createFilledDiv(context, rect, fill));
      for (const edge of rectEdges(rect)) {
        paintLineSegment({ kind: "line", ...edge, stroke }, context);
      }
      return;
    }
    default: {
      const unreachable: never = painter;
      panic(
        `renderDisplayListToDom: unhandled rect stroke painter ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

const paintImage = (
  { image, rect, crop, opacity, brightness, contrast }: DisplayImagePrimitive,
  context: PaintContext,
) => {
  const source = resolveImage(image, context.images);
  const clip = createAbsoluteDiv(context, rect);
  clip.style.overflow = "hidden";

  const element = context.doc.createElement("img");
  element.style.position = "absolute";
  element.style.opacity = String(opacity);
  const filter = imageLuminanceFilter({
    ...(brightness === undefined ? {} : { brightness }),
    ...(contrast === undefined ? {} : { contrast }),
  });
  if (filter !== undefined) {
    element.style.filter = filter;
  }
  element.style.left = "0px";
  element.style.top = "0px";
  element.style.width = px(rect.widthPx);
  element.style.height = px(rect.heightPx);

  if (crop !== undefined) {
    const visibleWidth = 1 - crop.l - crop.r;
    const visibleHeight = 1 - crop.t - crop.b;
    if (visibleWidth <= 0 || visibleHeight <= 0) {
      panic(
        `renderDisplayListToDom: image crop leaves nothing visible (${JSON.stringify(crop)})`,
      );
    }
    // Oversize the image so the destination box shows exactly the crop.
    const fullWidth = rect.widthPx / visibleWidth;
    const fullHeight = rect.heightPx / visibleHeight;
    element.style.left = px(-crop.l * fullWidth);
    element.style.top = px(-crop.t * fullHeight);
    element.style.width = px(fullWidth);
    element.style.height = px(fullHeight);
  }

  // The display list carries no description for an image.
  element.alt = "";
  const src = binarySrc(
    source.bytes,
    IMAGE_MIME_TYPES[source.format],
    // An SVG may hold a script, which would run as this page's own if its
    // object URL were opened as a document. A data: URL has no origin.
    source.format === "svg" ? "dataUrl" : context.binaryUrls,
  );
  element.src = src;
  if (src.startsWith("blob:")) retainObjectUrl(element, src);
  clip.append(element);
  context.parent.append(clip);
};

const paintClipGroup = (
  { rect, children, regions }: DisplayClipGroup,
  context: PaintContext,
) => {
  const element = createAbsoluteDiv(context, rect);
  element.style.overflow = "hidden";
  context.parent.append(element);

  const inner = {
    ...context,
    parent: element,
    originXPx: rect.xPx,
    originYPx: rect.yPx,
  };
  paintRegionTree({ primitives: children, regions }, inner);
};

const paintRotateGroup = (
  {
    degrees,
    originXPx,
    originYPx,
    scaleX,
    scaleY,
    children,
  }: DisplayRotateGroup,
  context: PaintContext,
) => {
  const element = createTransparentGroupDiv(context);
  element.style.transformOrigin = `${px(originXPx - context.originXPx)} ${px(originYPx - context.originYPx)}`;
  const transforms = [`rotate(${degrees}deg)`];
  if (scaleX === -1) {
    transforms.push("scaleX(-1)");
  }
  if (scaleY === -1) {
    transforms.push("scaleY(-1)");
  }
  element.style.transform = transforms.join(" ");
  context.parent.append(element);

  const inner = { ...context, parent: element };
  for (const child of children) {
    paintPrimitive(child, inner);
  }
};

const paintOpacityGroup = (
  { opacity, children }: DisplayOpacityGroup,
  context: PaintContext,
) => {
  const element = createTransparentGroupDiv(context);
  element.style.opacity = String(opacity);
  context.parent.append(element);

  const inner = { ...context, parent: element };
  for (const child of children) {
    paintPrimitive(child, inner);
  }
};

const paintPrimitive = (
  primitive: DisplayPrimitive,
  context: PaintContext,
): void => {
  switch (primitive.kind) {
    case "glyphRun":
      return paintGlyphRun(primitive, context);
    case "rect":
      return paintRect(primitive, context);
    case "line":
      return paintLineSegment(primitive, context);
    case "polygon": {
      const element = context.doc.createElement("div");
      element.style.position = "absolute";
      element.style.inset = "0";
      element.style.width = "100%";
      element.style.height = "100%";
      element.style.clipPath = `polygon(${primitive.points
        .map(
          ({ xPx, yPx }) =>
            `${px(xPx - context.originXPx)} ${px(yPx - context.originYPx)}`,
        )
        .join(", ")})`;
      element.style.background = cssColor(primitive.fill);
      context.parent.append(element);
      return;
    }
    case "polyline":
      return paintPolyline(primitive, context);
    case "image":
      return paintImage(primitive, context);
    case "clipGroup":
      return paintClipGroup(primitive, context);
    case "rotateGroup":
      return paintRotateGroup(primitive, context);
    case "opacityGroup":
      return paintOpacityGroup(primitive, context);
    default: {
      const unreachable: never = primitive;
      panic(
        `renderDisplayListToDom: unhandled display primitive ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

/**
 * A page target loses its `yPx`: a fragment identifier addresses an element,
 * not an offset within one.
 */
const linkHref = (target: DisplayLinkTarget) => {
  switch (target.kind) {
    case "external":
      return target.href;
    case "page":
      return `#${PAGE_ELEMENT_ID_PREFIX}${target.pageIndex}`;
    default: {
      const unreachable: never = target;
      panic(
        `renderDisplayListToDom: unhandled link target ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

const paintLink = (
  { rect, target, tooltip }: DisplayLink,
  context: PaintContext,
) => {
  const element = context.doc.createElement("a");
  element.style.position = "absolute";
  element.style.left = px(rect.xPx - context.originXPx);
  element.style.top = px(rect.yPx - context.originYPx);
  element.style.width = px(rect.widthPx);
  element.style.height = px(rect.heightPx);
  element.href = linkHref(target);
  // An in-document page link stays in this context; anything else leaves it,
  // through the one owner of what a link may target.
  if (target.kind !== "page") {
    const anchor = anchorTargetAttrs(undefined);
    element.target = anchor.target;
    element.rel = anchor.rel;
  }
  if (tooltip !== undefined) {
    element.title = tooltip;
  }
  context.parent.append(element);
};

export type RenderDisplayListOptions = {
  /** Document to create elements in. */
  readonly doc: Document;
  /** Page background, painted before any primitive. */
  readonly pageBackground?: DisplayColor;
  /** Defaults to `objectUrl`. */
  readonly binaryUrls?: DisplayBinaryUrls;
};

/**
 * A page's glyph runs and images index tables that live on the list, and an
 * internal link addresses a page by its index in the same list, so rendering
 * one page needs all three passed alongside it.
 */
export type RenderDisplayPageOptions = RenderDisplayListOptions & {
  /** `DisplayList.fonts`. */
  readonly fonts: readonly DisplayFontFace[];
  /** `DisplayList.images`. */
  readonly images: readonly DisplayImageSource[];
  /** The page's index in `DisplayList.pages`, which names its anchor. */
  readonly pageIndex: number;
};

type RenderPageOptions = RenderDisplayPageOptions & {
  /** Resolved once per render so every page shares one blob per face. */
  readonly fontFaceCss: ReturnType<typeof embeddedFontFaceCss>;
};

const renderPage = (page: DisplayPage, options: RenderPageOptions) => {
  const element = options.doc.createElement("div");
  element.className = PAGE_CLASS_NAME;
  element.id = `${PAGE_ELEMENT_ID_PREFIX}${options.pageIndex}`;
  element.style.position = "relative";
  element.style.width = px(page.widthPx);
  element.style.height = px(page.heightPx);
  element.style.overflow = "hidden";
  applyMeasuredTextStyles(element);
  if (options.pageBackground !== undefined) {
    element.style.backgroundColor = cssColor(options.pageBackground);
  }

  if (options.fontFaceCss.css.length > 0) {
    const style = options.doc.createElement("style");
    style.textContent = options.fontFaceCss.css;
    for (const url of options.fontFaceCss.objectUrls)
      retainObjectUrl(style, url);
    element.append(style);
  }

  const context = {
    doc: options.doc,
    binaryUrls: options.binaryUrls ?? "objectUrl",
    fonts: options.fonts,
    images: options.images,
    parent: element,
    originXPx: 0,
    originYPx: 0,
  };
  // Painted back to front: DOM order is the display list's order, with no
  // z-index to re-sort what the producer already stacked. A region becomes an
  // element the primitives inside it are painted into, so the structure a
  // surface hit-tests against is the structure the producer laid out.
  paintRegionTree(page, context);
  // Links sit above the paint by coming last.
  for (const link of page.links) {
    paintLink(link, context);
  }

  return element;
};

/**
 * The element a region becomes.
 *
 * The class names are the ones the interaction layer has always read; naming
 * them here rather than in a painter is what lets a reader keep working while
 * the thing that emits them changes underneath.
 */
const REGION_CLASS = {
  pageContent: "layout-page-content",
  headerSlot: "layout-page-header",
  footerSlot: "layout-page-footer",
  note: "layout-note",
  paragraph: "layout-paragraph",
  line: "layout-line",
  emptyRun: "layout-empty-run",
  tab: "layout-run-tab",
  image: LAYOUT_IMAGE_CLASSES.runImage,
  table: "layout-table",
  tableRow: "layout-table-row",
  tableCell: "layout-table-cell",
  textBox: "layout-text-box",
} as const satisfies Record<DisplayHitRegionKind, string>;

/** Model facts a surface reads off the element, as the painter wrote them. */
const applyRegionModel = (
  element: HTMLElement,
  region: DisplayHitRegion,
): void => {
  const model = region.model;
  if (model === undefined) {
    return;
  }
  if (model.pmRange !== undefined) {
    writePaintedRange(element, model.pmRange.start, model.pmRange.end);
  }
  if (model.blockId !== undefined) {
    element.dataset["blockId"] = model.blockId;
  }
  if (model.commentIds !== undefined) {
    writeCommentAnchorIds(element, model.commentIds);
  }
  if (model.rowIndex !== undefined) {
    element.dataset["rowIndex"] = String(model.rowIndex);
  }
  if (model.columnIndex !== undefined) {
    element.dataset["columnIndex"] = String(model.columnIndex);
  }
  const story = model.story ?? model.pmRange?.story;
  if (story === undefined) {
    return;
  }
  element.dataset["story"] = story.kind;
  switch (story.kind) {
    case "body":
      break;
    case "header":
    case "footer":
      if (story.rId === null) {
        break;
      }
      // Slot identity is the part's relationship id: two sections that share a
      // part share its painted spans and its editor.
      //
      // Four names for two facts, because readers grew separately and each
      // learned the spelling in front of it. One fact each is written here to
      // every name that is read; unifying them is a change to those readers.
      element.dataset["rid"] = story.rId;
      element.dataset["hfRid"] = story.rId;
      element.dataset["hfRId"] = story.rId;
      element.dataset["hfSlotKind"] = story.kind;
      element.dataset["hfKind"] = story.kind;
      break;
    case "footnote":
    case "endnote":
      element.dataset["noteKind"] = story.kind;
      element.dataset["noteId"] = String(story.id);
      break;
    default: {
      const unreachable: never = story;
      panic(
        `renderDisplayListToDom: unhandled story ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

/**
 * Paint a page's primitives into the elements its regions describe.
 *
 * A region's children are positioned inside it, so the origin follows the
 * nesting; everything else about the paint is unchanged, and a page with no
 * regions paints exactly as a flat list.
 */
type RegionTree = Pick<DisplayPage, "primitives" | "regions">;

const paintRegionTree = (
  { primitives, regions }: RegionTree,
  context: PaintContext,
): void => {
  let current = context;
  const stack: PaintContext[] = [];
  walkRegions(primitives, regions, {
    onPrimitive: (primitive) => {
      paintPrimitive(primitive, current);
    },
    enter: (region) => {
      const element = current.doc.createElement("div");
      element.className = REGION_CLASS[region.kind];
      element.style.position = "absolute";
      element.style.left = px(region.rect.xPx - current.originXPx);
      element.style.top = px(region.rect.yPx - current.originYPx);
      element.style.width = px(region.rect.widthPx);
      element.style.height = px(region.rect.heightPx);
      applyRegionModel(element, region);
      current.parent.append(element);
      stack.push(current);
      current = {
        ...current,
        parent: element,
        originXPx: region.rect.xPx,
        originYPx: region.rect.yPx,
      };
    },
    exit: () => {
      current = stack.pop() ?? context;
    },
  });
};

/** Render one page; release its resources before discarding the element. */
export const renderDisplayPageToDom = (
  page: DisplayPage,
  options: RenderDisplayPageOptions,
): HTMLElement =>
  renderPage(page, {
    ...options,
    fontFaceCss: embeddedFontFaceCss(
      options.fonts,
      options.binaryUrls ?? "objectUrl",
    ),
  });

/** One `div.layout-page` per display page, in page order. Release each page's resources before discarding it. */
export const renderDisplayListToDom = (
  list: DisplayList,
  options: RenderDisplayListOptions,
): HTMLElement[] => {
  if (list.pages.length === 0) return [];
  const fontFaceCss = embeddedFontFaceCss(
    list.fonts,
    options.binaryUrls ?? "objectUrl",
  );
  return list.pages.map((page, pageIndex) =>
    renderPage(page, {
      ...options,
      fonts: list.fonts,
      images: list.images,
      pageIndex,
      fontFaceCss,
    }),
  );
};
