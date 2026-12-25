import { panic, Result } from "better-result";
/**
 * Run Serializer - Serialize runs to OOXML XML
 *
 * Converts Run objects back to <w:r> XML format for DOCX files.
 * Handles all formatting properties and content types.
 *
 * OOXML Reference:
 * - Run: w:r
 * - Run properties: w:rPr
 * - Text content: w:t
 */

import {
  escapeXmlAttribute,
  escapeXmlText,
  isValidOoxmlNumericId,
  requiresXmlSpacePreserve,
} from "@stll/docx-core";
import {
  getSingularRunPropertyChange,
  knownThemeColor,
  presetLineDashToken,
  SCHEME_COLOR_VALUE_BY_THEME_COLOR,
} from "@stll/docx-core/model";

import { replayableNumberingChangeXml } from "../../internal/paragraphFormattingSerialization";
import type {
  BlockContent,
  BreakContent,
  DrawingColorValue,
  DrawingContent,
  FieldCharContent,
  Image,
  ImagePadding,
  ImagePosition,
  ImageTransform,
  ImageWrap,
  InstrTextContent,
  NoBreakHyphenContent,
  NoteReferenceContent,
  Run,
  RunContent,
  RunPropertyChange,
  ShapeContent,
  ShapeFill,
  ShapeOutline,
  ShapeTextBody,
  SoftHyphenContent,
  SymbolContent,
  TabContent,
  TextContent,
  TextFormatting,
  WrapDistances,
} from "../../types/document";
import { isValidHexColor } from "../../utils/colorResolver";
import { normalizeImageLuminancePercent } from "../../utils/imageLuminance";
import { serializePreservedAttributes } from "../attributeRemainder";
import {
  resolveEffectExtents,
  resolveWrapDistances,
  serializeAnchorAttributes,
  serializeEffectExtent,
  serializeInlineAttributes,
  serializeSimplePos,
  serializeWrapDistances,
} from "../drawingAnchor";
import { fieldStateAttributes } from "../fieldState";
import { serializeGraphicFrameLocks } from "../graphicFrameLocks";
import { DECORATIVE_EXTENSION_URI, DECORATIVE_NAMESPACE } from "../imageParser";
import { canReplayEditableImageRawXml } from "../imageRawXml";
import { serializeNonVisualDrawingNames } from "../nonVisualDrawingProps";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitDirectParagraphRuns,
  visitInlineContentSlots,
  visitInlineContentSlotsInContent,
} from "../paragraphTraversal";
import { serializeBoundaryJoins } from "../reviewResolutionProvenance";
import { runHoldsPayload } from "../runPayload";
import {
  serializeEmptyRunProperties,
  serializePreviousRunProperties,
} from "../runPropertyPresence";
import {
  replayableShapeAlternateContent,
  synchronizedTextShapeAlternateContent,
} from "../shapeAlternateContent";
import { requiredWrapPolygon, serializeWrapPolygon } from "../wrapPolygon";
// oxlint-disable-next-line import/no-cycle -- OOXML model is mutually recursive: shape textboxes hold paragraphs, paragraphs hold runs
import { serializeParagraph } from "./paragraphSerializer";
import { serializeCellContent } from "./tableSerializer";
import { serializeTextFormatting } from "./textFormattingSerializer";
import { serializeTrackedChangeAttributes } from "./trackedChangeAttributes";
import {
  trackedCapturedSimpleField,
  UnrepresentableTrackedFieldChildError,
} from "./trackedSimpleField";
import { intAttr } from "./xmlUtils";

// ============================================================================
// CONSTANTS
// ============================================================================

/**
 * Auto-incrementing counter for generating unique image/shape IDs.
 * Used when a model id cannot identify a DrawingML object (e.g., a VML lexical id).
 * Starts high (100000) to avoid collisions with IDs parsed from existing DOCX content.
 */
let nextAutoId = 100_000;

/**
 * Reset the auto-incrementing ID counter. Call before each serialization pass
 * to keep IDs deterministic across saves.
 */
export function resetAutoIdCounter(): void {
  nextAutoId = 100_000;
}

const hasDrawingId = (id: string | number | undefined) =>
  id !== undefined && isValidOoxmlNumericId(id, "unsigned32");

const replayDrawing = (content: DrawingContent | ShapeContent) => {
  if (content.type === "shape") return replayableShapeAlternateContent(content);
  return content.rawXml && canReplayEditableImageRawXml(content)
    ? content.rawXml
    : undefined;
};

// Replaying an outer shape also skips its entire text box.
export const allocatesDrawingId = (block: BlockContent): boolean => {
  let allocates = false;
  const visitRun = (run: Run) => {
    for (const item of run.content) {
      if (item.type !== "drawing" && item.type !== "shape") continue;
      // Group write-back can regenerate a child's text before drawing replay.
      if (item.type === "shape" && item.shape.groupChild !== undefined) {
        allocates = true;
        return;
      }
      if (replayDrawing(item) !== undefined) continue;
      if (
        !hasDrawingId(
          item.type === "drawing" ? item.image.id : item.shape.id,
        ) ||
        (item.type === "shape" &&
          item.shape.shapeType === "textBox" &&
          item.shape.textBody?.content.some(allocatesDrawingId))
      ) {
        allocates = true;
        return;
      }
    }
  };
  visitBlockTreeRecords([block], (record) => {
    if (record.type !== "paragraph") return BLOCK_TREE_DESCENT.descend;
    visitInlineContentSlots(record, ({ item }) => {
      if (allocates) return;
      visitDirectParagraphRuns(item, visitRun);
      if (
        item.type !== "insertion" &&
        item.type !== "deletion" &&
        item.type !== "moveFrom" &&
        item.type !== "moveTo"
      )
        return;
      visitInlineContentSlotsInContent(item.content, ({ item: capture }) => {
        if (
          allocates ||
          capture.type !== "preservedInline" ||
          !/<(?:[^<>\s:]+:)?(?:drawing|pict)(?=[\s/>])/u.test(capture.xml)
        )
          return;
        // An unlowerable capture stays in the source and consumes no id.
        const lowered = Result.try(() => trackedCapturedSimpleField(capture));
        if (lowered.isErr()) {
          if (
            lowered.error.cause instanceof UnrepresentableTrackedFieldChildError
          )
            return;
          throw lowered.error.cause;
        }
        if (lowered.value)
          allocates = allocatesDrawingId({
            type: "paragraph",
            content: lowered.value,
          });
      });
    });
    return BLOCK_TREE_DESCENT.prune;
  });
  return allocates;
};

/** Get an unsigned integer ID, using the provided value or generating one */
function getUniqueId(id: string | number | undefined): string {
  // VML shape ids are strings; rebuilding as DrawingML must not copy that
  // lexical identity into unsigned numeric docPr/cNvPr attributes.
  if (hasDrawingId(id)) {
    return String(id);
  }
  if (!isValidOoxmlNumericId(nextAutoId, "unsigned32")) {
    panic("DrawingML generated id space is exhausted.");
  }
  return String(nextAutoId++);
}

function serializeRunPropertyChange(change: RunPropertyChange): string {
  // The snapshot is `CT_RPrOriginal`, and an empty one is legal: the revision
  // is its author, date and id, and a change that set every property the run
  // now has had nothing of its own before.
  const previousRPrXml =
    serializeTextFormatting(change.previousFormatting) || "<w:rPr/>";
  return `<w:rPrChange ${serializeTrackedChangeAttributes(change.info)}${serializeBoundaryJoins(change.boundaryJoins)}${serializePreviousRunProperties(change.previousFormatting)}>${previousRPrXml}</w:rPrChange>`;
}

function serializeRunProperties(
  formatting: TextFormatting | undefined,
  propertyChanges: RunPropertyChange[] | undefined,
): string {
  const propertyChange = getSingularRunPropertyChange(propertyChanges);
  // `w:rPrChange` closes `CT_RPr`, and the one writer places it there from the
  // generated sequence rather than from this call's concatenation order.
  return serializeTextFormatting(
    formatting,
    propertyChange
      ? [["rPrChange", serializeRunPropertyChange(propertyChange)]]
      : [],
  );
}

// ============================================================================
// RUN CONTENT SERIALIZATION
// ============================================================================

/**
 * Serialize text content (w:t)
 */
function serializeTextContent(content: TextContent): string {
  const needsPreserve = requiresXmlSpacePreserve(content.text);

  const spaceAttr = needsPreserve ? ' xml:space="preserve"' : "";

  return `<w:t${spaceAttr}>${escapeXmlText(content.text)}</w:t>`;
}

/**
 * Serialize tab content (w:tab)
 */
function serializeTabContent(content: TabContent): string {
  if (!content.positional) {
    return "<w:tab/>";
  }
  const attrs = [
    content.positional.relativeTo
      ? ` w:relativeTo="${escapeXmlAttribute(content.positional.relativeTo)}"`
      : "",
    content.positional.alignment
      ? ` w:alignment="${escapeXmlAttribute(content.positional.alignment)}"`
      : "",
    content.positional.leader
      ? ` w:leader="${escapeXmlAttribute(content.positional.leader)}"`
      : "",
  ].join("");
  return `<w:ptab${attrs}/>`;
}

/**
 * Serialize break content (w:br)
 */
function serializeBreakContent(content: BreakContent): string {
  if (content.sourceElement === "cr") {
    return "<w:cr/>";
  }

  const attrs: string[] = [];

  if (content.breakType === "page") {
    attrs.push('w:type="page"');
  } else if (content.breakType === "column") {
    attrs.push('w:type="column"');
  } else if (content.breakType === "textWrapping") {
    attrs.push('w:type="textWrapping"');
  }

  if (content.clear !== undefined) {
    attrs.push(`w:clear="${content.clear}"`);
  }

  if (attrs.length === 0) {
    return "<w:br/>";
  }

  return `<w:br ${attrs.join(" ")}/>`;
}

/**
 * Serialize symbol content (w:sym)
 */
function serializeSymbolContent(content: SymbolContent): string {
  // Both attributes are optional on `CT_Sym`. An empty one is the parser's
  // record of an attribute the source did not write, so writing it back as
  // `w:font=""` would invent a value the document never had.
  const font =
    content.font === "" ? "" : ` w:font="${escapeXmlAttribute(content.font)}"`;
  const char =
    content.char === "" ? "" : ` w:char="${escapeXmlAttribute(content.char)}"`;
  return `<w:sym${font}${char}/>`;
}

/**
 * Serialize footnote/endnote reference
 */
function serializeNoteReference(content: NoteReferenceContent): string {
  let customMarkFollows = "";
  if (content.customMarkFollows !== undefined) {
    customMarkFollows = ` w:customMarkFollows="${content.customMarkFollows ? "1" : "0"}"`;
  }
  if (content.type === "footnoteRef") {
    return `<w:footnoteReference w:id="${content.id}"${customMarkFollows}/>`;
  }
  return `<w:endnoteReference w:id="${content.id}"${customMarkFollows}/>`;
}

/**
 * Serialize field character (w:fldChar)
 */
function serializeFieldChar(content: FieldCharContent): string {
  const attrs: string[] = [
    `w:fldCharType="${content.charType}"`,
    ...fieldStateAttributes(content),
  ];

  const numberingChange = replayableNumberingChangeXml(
    content.numberingChangeXml,
  );
  return numberingChange === null
    ? `<w:fldChar ${attrs.join(" ")}/>`
    : `<w:fldChar ${attrs.join(" ")}>${numberingChange}</w:fldChar>`;
}

/**
 * Serialize field instruction text (w:instrText)
 */
function serializeInstrText(content: InstrTextContent): string {
  const needsPreserve =
    content.text.startsWith(" ") ||
    content.text.endsWith(" ") ||
    content.text.includes("  ");

  const spaceAttr = needsPreserve ? ' xml:space="preserve"' : "";

  return `<w:instrText${spaceAttr}>${escapeXmlText(content.text)}</w:instrText>`;
}

/**
 * Serialize soft hyphen (w:softHyphen)
 */
function serializeSoftHyphen(_content: SoftHyphenContent): string {
  return "<w:softHyphen/>";
}

/**
 * Serialize non-breaking hyphen (w:noBreakHyphen)
 */
function serializeNoBreakHyphen(_content: NoBreakHyphenContent): string {
  return "<w:noBreakHyphen/>";
}

// ============================================================================
// DRAWING / IMAGE / SHAPE SERIALIZATION
// ============================================================================

/** A two-digit hex modifier in the 100,000ths a DrawingML transform is stated in. */
const colorModifierValue = (hex: string | undefined): number | undefined => {
  const value = hex === undefined ? Number.NaN : Number.parseInt(hex, 16);
  return Number.isNaN(value)
    ? undefined
    : Math.round((Math.min(255, Math.max(0, value)) / 255) * 100_000);
};

/** The transforms a color states, as the children of its element. */
const serializeColorTransforms = (color: DrawingColorValue): string =>
  Object.entries({
    tint: colorModifierValue(color.themeTint),
    shade: colorModifierValue(color.themeShade),
    lumMod: color.luminanceModulation,
    lumOff: color.luminanceOffset,
    alpha: color.alpha,
  })
    .map(([name, value]) =>
      value === undefined ? "" : `<a:${name} val="${intAttr(value)}"/>`,
    )
    .join("");

type DrawingColorElement = {
  name: "schemeClr" | "srgbClr";
  val: string;
  color: DrawingColorValue;
};

const drawingColorElement = ({
  name,
  val,
  color,
}: DrawingColorElement): string => {
  const transforms = serializeColorTransforms(color);
  const open = `<a:${name} val="${escapeXmlAttribute(val)}"`;
  return transforms === "" ? `${open}/>` : `${open}>${transforms}</a:${name}>`;
};

/** Serialize a color value to its DrawingML color element. */
function serializeDrawingColor(color: DrawingColorValue | undefined): string {
  if (!color) {
    return "";
  }
  if (color.rawXml) {
    return color.rawXml;
  }
  if (color.rgb && isValidHexColor(color.rgb)) {
    return drawingColorElement({
      name: "srgbClr",
      val: color.rgb.replace("#", ""),
      color,
    });
  }
  // A theme colour outside `ST_ThemeColor`, and `none`, name no DrawingML
  // scheme colour; the reference is then written as no fill at all.
  const themeColor = color.themeColor && knownThemeColor(color.themeColor);
  const schemeColor = themeColor
    ? SCHEME_COLOR_VALUE_BY_THEME_COLOR[themeColor]
    : null;
  return schemeColor === null
    ? ""
    : drawingColorElement({ name: "schemeClr", val: schemeColor, color });
}

/** Serialize shape fill to DrawingML */
function serializeFill(fill: ShapeFill | undefined): string {
  if (!fill) {
    return "";
  }
  if (fill.rawXml) {
    return fill.rawXml;
  }
  if (fill.type === "none") {
    return "<a:noFill/>";
  }
  if (fill.type === "solid" && fill.color) {
    return `<a:solidFill>${serializeDrawingColor(fill.color)}</a:solidFill>`;
  }
  if (fill.type === "gradient" && fill.gradient) {
    const g = fill.gradient;
    const stops = g.stops
      .map(
        (s) =>
          `<a:gs pos="${s.position}">${serializeDrawingColor(s.color)}</a:gs>`,
      )
      .join("");
    const direction = (() => {
      if (g.type === "linear") {
        return `<a:lin ang="${(g.angle ?? 0) * 60_000}" scaled="${g.scaled === false ? 0 : 1}"/>`;
      }
      let path = "shape";
      if (g.type === "radial") {
        path = "circle";
      } else if (g.type === "rectangular") {
        path = "rect";
      }
      return `<a:path path="${path}"/>`;
    })();
    return `<a:gradFill><a:gsLst>${stops}</a:gsLst>${direction}</a:gradFill>`;
  }
  return "";
}

/** Serialize shape outline to DrawingML a:ln */
function serializeLineCap(cap: NonNullable<ShapeOutline["cap"]>): string {
  if (cap === "round") {
    return "rnd";
  }
  if (cap === "square") {
    return "sq";
  }
  return "flat";
}

/** `a:headEnd` / `a:tailEnd` with only the attributes the model states. */
function serializeLineEnd(
  name: "headEnd" | "tailEnd",
  end: NonNullable<ShapeOutline["headEnd"]>,
): string {
  const attrs = [
    end.type === undefined ? "" : ` type="${end.type}"`,
    end.width === undefined ? "" : ` w="${end.width}"`,
    end.length === undefined ? "" : ` len="${end.length}"`,
  ].join("");
  return `<a:${name}${attrs}/>`;
}

function serializeOutline(outline: ShapeOutline | undefined): string {
  if (!outline) {
    return "";
  }
  if (outline.rawXml) {
    return outline.rawXml;
  }
  const attrs: string[] = [];
  if (typeof outline.width === "number") {
    attrs.push(`w="${outline.width}"`);
  }
  if (outline.cap) {
    attrs.push(`cap="${serializeLineCap(outline.cap)}"`);
  }

  const parts: string[] = [];
  if (outline.color) {
    parts.push(
      `<a:solidFill>${serializeDrawingColor(outline.color)}</a:solidFill>`,
    );
  }
  if (outline.dash) {
    parts.push(
      `<a:prstDash val="${escapeXmlAttribute(presetLineDashToken(outline.dash))}"/>`,
    );
  }
  if (outline.join === "bevel") {
    parts.push("<a:bevel/>");
  } else if (outline.join === "round") {
    parts.push("<a:round/>");
  } else if (outline.join === "miter") {
    parts.push("<a:miter/>");
  }
  if (outline.headEnd) {
    parts.push(serializeLineEnd("headEnd", outline.headEnd));
  }
  if (outline.tailEnd) {
    parts.push(serializeLineEnd("tailEnd", outline.tailEnd));
  }

  if (parts.length === 0 && attrs.length === 0) {
    return "";
  }
  const open = `<a:ln${attrs.length ? ` ${attrs.join(" ")}` : ""}`;
  // An outline with no child elements is written as an empty element, the
  // spelling the parser's verbatim capture of this element replays: writing
  // it with a separate end tag made a second save differ from the first.
  return parts.length === 0 ? `${open}/>` : `${open}>${parts.join("")}</a:ln>`;
}

/** Build wp:positionH and wp:positionV for floating drawings */
function serializePosition(pos: ImagePosition): string {
  const parts: string[] = [];

  // Horizontal
  const h = pos.horizontal;
  parts.push(`<wp:positionH relativeFrom="${h.relativeTo}">`);
  if (h.alignment) {
    parts.push(`<wp:align>${h.alignment}</wp:align>`);
  } else {
    parts.push(`<wp:posOffset>${intAttr(h.posOffset)}</wp:posOffset>`);
  }
  parts.push("</wp:positionH>");

  // Vertical
  const v = pos.vertical;
  parts.push(`<wp:positionV relativeFrom="${v.relativeTo}">`);
  if (v.alignment) {
    parts.push(`<wp:align>${v.alignment}</wp:align>`);
  } else {
    parts.push(`<wp:posOffset>${intAttr(v.posOffset)}</wp:posOffset>`);
  }
  parts.push("</wp:positionV>");

  return parts.join("");
}

/**
 * The insets each `EG_WrapType` member's own type declares.
 *
 * Total over the wrap kinds, so a kind added to the model has to say which of
 * the four its element may carry. A key this map does not list cannot be
 * written on that element without failing the schema, whatever the drawing's
 * slots hold.
 */
const WRAP_CHILD_DISTANCE_KEYS = {
  square: ["distT", "distB", "distL", "distR"],
  tight: ["distL", "distR"],
  through: ["distL", "distR"],
  topAndBottom: ["distT", "distB"],
  behind: [],
  inFront: [],
  inline: [],
} as const satisfies Record<
  ImageWrap["type"],
  readonly (keyof WrapDistances)[]
>;

/**
 * Which `EG_WrapType` members declare a `wp:effectExtent` of their own.
 *
 * Total over the wrap kinds for {@link WRAP_CHILD_DISTANCE_KEYS}'s reason: a
 * kind added to the model has to say whether its element may carry one, and
 * writing it where the type does not declare it fails the schema.
 */
const WRAP_CHILD_DECLARES_EFFECT_EXTENT = {
  square: true,
  tight: false,
  through: false,
  topAndBottom: true,
  behind: false,
  inFront: false,
  inline: false,
} as const satisfies Record<ImageWrap["type"], boolean>;

/** Serialize wrap type to wp:wrap* element */
function serializeWrap(
  wrap: ImageWrap,
  effectExtent: ImagePadding | undefined,
): string {
  const wrapText = wrap.wrapText
    ? ` wrapText="${wrap.wrapText}"`
    : ' wrapText="bothSides"';
  const authored = resolveWrapDistances(wrap).wrapChild;
  const distances: WrapDistances = {};
  for (const key of WRAP_CHILD_DISTANCE_KEYS[wrap.type]) {
    const value = authored[key];
    if (value !== undefined) {
      distances[key] = value;
    }
  }
  const dist = serializeWrapDistances(distances);
  const extent =
    effectExtent !== undefined && WRAP_CHILD_DECLARES_EFFECT_EXTENT[wrap.type]
      ? serializeEffectExtent(effectExtent)
      : "";

  switch (wrap.type) {
    case "square":
      return extent
        ? `<wp:wrapSquare${wrapText}${dist}>${extent}</wp:wrapSquare>`
        : `<wp:wrapSquare${wrapText}${dist}/>`;
    case "tight":
      return `<wp:wrapTight${wrapText}${dist}>${serializeWrapPolygon(requiredWrapPolygon(wrap.polygon))}</wp:wrapTight>`;
    case "through":
      return `<wp:wrapThrough${wrapText}${dist}>${serializeWrapPolygon(requiredWrapPolygon(wrap.polygon))}</wp:wrapThrough>`;
    case "topAndBottom":
      return extent
        ? `<wp:wrapTopAndBottom${dist}>${extent}</wp:wrapTopAndBottom>`
        : `<wp:wrapTopAndBottom${dist}/>`;
    case "behind":
    case "inFront":
      return "<wp:wrapNone/>";
    case "inline":
      // Inline images don't get a wrap element — they're laid out
      // inline with text via wp:inline. Caller should not invoke
      // serializeWrap for inline images, but if it slips through we
      // fall back to wrapNone (matches Word's degenerate handling).
      return "<wp:wrapNone/>";
  }
}

/**
 * `a:xfrm` attributes for an authored transform.
 *
 * Written iff authored: `rot="0"` and `flipH="0"` are OOXML's defaults, so a
 * truthiness guard cannot tell "the author said none" from "the author said
 * nothing", and a save erased an authored zero.
 */
const serializeTransformAttrs = (
  transform: ImageTransform | undefined,
): string => {
  if (transform === undefined) {
    return "";
  }
  const rot =
    transform.rotation === undefined
      ? ""
      : ` rot="${Math.round(transform.rotation * 60_000)}"`;
  const flipH =
    transform.flipH === undefined ? "" : ` flipH="${transform.flipH ? 1 : 0}"`;
  const flipV =
    transform.flipV === undefined ? "" : ` flipV="${transform.flipV ? 1 : 0}"`;
  return `${rot}${flipH}${flipV}`;
};

/**
 * Build the common a:graphic > pic:pic element for images.
 *
 * Takes the relationship id as a separate argument so the caller has to have
 * one. There is no default: a picture written against an invented id binds to
 * whichever relationship the part happens to hold under that name.
 */
function serializePicGraphic(
  image: Image,
  imageRId: string,
  sharedId: string,
): string {
  const cx = image.size.width;
  const cy = image.size.height;
  const rId = escapeXmlAttribute(imageRId);
  const id = sharedId;
  // `pic:cNvPr` is the picture's accessible name and alt text. The rebuild
  // spelled `@name` from the media filename, so an authored name was replaced
  // by `image1.png` on every edit and `@descr` was written from the drawing's
  // alt text rather than the picture's. `@name` is schema-required, so a
  // picture that was never named still gets the media-derived one.
  const picNames = serializeNonVisualDrawingNames({
    ...image.pictureNames,
    name: image.pictureNames?.name ?? image.filename ?? `image${id}`,
  });

  const xfrmAttrs = serializeTransformAttrs(image.transform);

  // eigenpal #424: emit <a:srcRect/> for wp:srcRect crop. Each side is a
  // fraction in [0, 1]; OOXML expects 1/100000 units. Zero sides are
  // omitted so the element stays terse for the common case.
  const cropAttrs: string[] = [];
  if (image.crop?.left) {
    cropAttrs.push(`l="${Math.round(image.crop.left * 100_000)}"`);
  }
  if (image.crop?.top) {
    cropAttrs.push(`t="${Math.round(image.crop.top * 100_000)}"`);
  }
  if (image.crop?.right) {
    cropAttrs.push(`r="${Math.round(image.crop.right * 100_000)}"`);
  }
  if (image.crop?.bottom) {
    cropAttrs.push(`b="${Math.round(image.crop.bottom * 100_000)}"`);
  }
  const srcRectEl =
    cropAttrs.length > 0 ? `<a:srcRect ${cropAttrs.join(" ")}/>` : "";

  const luminanceAttrs: string[] = [];
  if (
    image.effects?.brightness !== undefined &&
    Number.isFinite(image.effects.brightness)
  ) {
    luminanceAttrs.push(
      `bright="${Math.round(normalizeImageLuminancePercent(image.effects.brightness) * 1_000)}"`,
    );
  }
  if (
    image.effects?.contrast !== undefined &&
    Number.isFinite(image.effects.contrast)
  ) {
    luminanceAttrs.push(
      `contrast="${Math.round(normalizeImageLuminancePercent(image.effects.contrast) * 1_000)}"`,
    );
  }
  const luminanceChild =
    luminanceAttrs.length === 0 ? "" : `<a:lum ${luminanceAttrs.join(" ")}/>`;

  // <a:blip> with optional luminance and transparency children.
  // OOXML stores the alpha amount in 1/100000 units. Mirrors eigenpal #424.
  // `image.opacity < 1` is guaranteed by the branch, so only clamp the
  // lower bound.
  const alphaChild =
    image.opacity !== undefined && image.opacity < 1
      ? `<a:alphaModFix amt="${Math.round(Math.max(0, image.opacity) * 100_000)}"/>`
      : "";
  const blipChildren = `${luminanceChild}${alphaChild}`;
  const blipEl = blipChildren
    ? `<a:blip r:embed="${rId}">${blipChildren}</a:blip>`
    : `<a:blip r:embed="${rId}"/>`;

  return [
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    "<pic:nvPicPr>",
    `<pic:cNvPr id="${id}"${picNames}/>`,
    "<pic:cNvPicPr/>",
    "</pic:nvPicPr>",
    "<pic:blipFill>",
    blipEl,
    srcRectEl,
    "<a:stretch><a:fillRect/></a:stretch>",
    "</pic:blipFill>",
    "<pic:spPr>",
    `<a:xfrm${xfrmAttrs}>`,
    '<a:off x="0" y="0"/>',
    `<a:ext cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
    "</a:xfrm>",
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
    image.outline ? serializeOutline(image.outline) : "",
    "</pic:spPr>",
    "</pic:pic>",
    "</a:graphicData>",
    "</a:graphic>",
  ].join("");
}

/**
 * Serialize the `wp:docPr` extension list.
 *
 * The decorative flag is the one extension folio models; every other `a:ext`
 * the source carried is replayed as it was captured, in its original order,
 * because an extension dropped on save is a fact the document had and lost.
 * The decorative extension goes first: it is the one folio may have added.
 */
function serializeDocPrExtensions(image: Image): string {
  const preserved = image.docPrExtensions ?? [];
  const decorative =
    image.decorative === undefined
      ? ""
      : `<a:ext uri="${DECORATIVE_EXTENSION_URI}"><adec:decorative xmlns:adec="${DECORATIVE_NAMESPACE}" val="${image.decorative ? "1" : "0"}"/></a:ext>`;
  const entries = `${decorative}${preserved.join("")}`;
  return entries ? `<a:extLst>${entries}</a:extLst>` : "";
}

/**
 * Serialize `wp:docPr`'s two link children, in the order the schema declares.
 *
 * The click element is replayed from the source while the model still names the
 * target it named, which keeps `tooltip`, `tgtFrame`, `history` and the rest of
 * `CT_Hyperlink` that the model has no field for. A link the editor retargeted
 * no longer agrees with those bytes, so it is rebuilt from the target instead —
 * the alternative is writing a tooltip that points somewhere else. The hover
 * element has no modelled half to disagree with it, so it always replays.
 */
function serializeDocPrLinks(image: Image): string {
  const hover = image.hlinkHoverXml ?? "";
  const source = image.hlinkClickSource;
  if (source !== undefined && source.rId === image.hlinkRId) {
    return `${source.xml}${hover}`;
  }
  if (image.hlinkRId === undefined) {
    return hover;
  }
  return `<a:hlinkClick r:id="${escapeXmlAttribute(image.hlinkRId)}"/>${hover}`;
}

/**
 * Serialize drawing/image content (w:drawing) to full DrawingML XML
 */
function serializeDrawingContent(content: DrawingContent): string {
  const image = content.image;
  const isFloating = image.wrap.type !== "inline";
  const cx = image.size.width;
  const cy = image.size.height;
  // ECMA-376 §20.4.2.8: dist* on wp:inline / wp:anchor are text-wrap
  // distances. Per §20.4.2.5, the visual-effect reservation lives on the
  // separate <wp:effectExtent> element. Don't fold `image.padding`
  // (effectExtent) into wrap dist* — that's the eigenpal #424 fix.
  const effectExtents = resolveEffectExtents(image.wrap, image.padding);
  const effectExtentEl = serializeEffectExtent(effectExtents.drawing);
  const docPrId = getUniqueId(image.id);
  const docPrNames = serializeNonVisualDrawingNames({
    ...(image.docPrName !== undefined ? { name: image.docPrName } : {}),
    ...(image.alt !== undefined ? { alt: image.alt } : {}),
    ...(image.title !== undefined ? { title: image.title } : {}),
  });
  const hlinkClick = serializeDocPrLinks(image);
  // `@hidden` is the drawing not being displayed; it says nothing about
  // whether the image carries information. One `wp:docPr` for both anchorings:
  // an attribute written on one and omitted on the other loses the fact the
  // moment an inline image is anchored, or the reverse.
  const docPrHidden =
    image.hidden === undefined ? "" : ` hidden="${image.hidden ? "1" : "0"}"`;
  const docPrAttrs = `id="${docPrId}"${docPrNames}${docPrHidden}`;
  const docPrChildren = `${hlinkClick}${serializeDocPrExtensions(image)}`;
  const docPr = docPrChildren
    ? `<wp:docPr ${docPrAttrs}>${docPrChildren}</wp:docPr>`
    : `<wp:docPr ${docPrAttrs}/>`;

  const graphicFramePr = serializeGraphicFrameLocks(image.frameLocks);

  // A drawing with no picture relationship had no `a:blip` to read one from,
  // so it had no `pic:pic` either: a chart, an OLE frame, or an anchor with no
  // graphic at all. The anchor is written back as what it was, without a
  // graphic, rather than upgraded into a picture bound to a borrowed id.
  const graphic =
    image.rId === undefined
      ? ""
      : serializePicGraphic(image, image.rId, docPrId);

  if (!isFloating) {
    // Inline image
    return [
      "<w:drawing>",
      `<wp:inline${serializeInlineAttributes(image.wrap)}>`,
      `<wp:extent cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
      effectExtentEl,
      docPr,
      graphicFramePr,
      graphic,
      "</wp:inline>",
      "</w:drawing>",
    ].join("");
  }

  // Floating (anchored) image
  const position = image.position
    ? serializePosition(image.position)
    : '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>';
  const wrap = serializeWrap(image.wrap, effectExtents.wrapChild);

  return [
    "<w:drawing>",
    `<wp:anchor${serializeAnchorAttributes({
      anchor: image.anchor,
      wrap: image.wrap,
      behindDoc: image.wrap.type === "behind",
    })}>`,
    serializeSimplePos(image.anchor),
    position,
    `<wp:extent cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
    effectExtentEl,
    wrap,
    docPr,
    graphicFramePr,
    graphic,
    "</wp:anchor>",
    "</w:drawing>",
  ].join("");
}

/** Serialize text body content for shapes/textboxes */
export function serializeShapeTextBody(
  blocks: readonly BlockContent[],
): string {
  return blocks.length === 0
    ? ""
    : serializeCellContent(blocks, serializeParagraph);
}

const serializeTextBodyAnchor = (
  anchor: NonNullable<ShapeTextBody["anchor"]>,
): string => {
  switch (anchor) {
    case "top":
      return "t";
    case "middle":
      return "ctr";
    case "bottom":
      return "b";
    case "distributed":
      return "dist";
    case "justified":
      return "just";
    default:
      return anchor satisfies never;
  }
};

function serializeGeometryAdjustments(shape: ShapeContent["shape"]): string {
  if (!shape.geometryAdjustments || shape.geometryAdjustments.length === 0) {
    return "<a:avLst/>";
  }
  const adjustments = shape.geometryAdjustments
    .map(
      ({ name, formula }) =>
        `<a:gd name="${escapeXmlAttribute(name)}" fmla="${escapeXmlAttribute(formula)}"/>`,
    )
    .join("");
  return `<a:avLst>${adjustments}</a:avLst>`;
}

/**
 * Serialize shape content to full DrawingML XML (wps:wsp inside w:drawing)
 */
function serializeShapeContent(content: ShapeContent): string {
  const shape = content.shape;
  const { width: cx = 0, height: cy = 0 } = shape.size;
  const isTextBox = shape.shapeType === "textBox";
  const isFloating = shape.wrap && shape.wrap.type !== "inline";
  const docPrId = getUniqueId(shape.id);
  const docPrNames = serializeNonVisualDrawingNames({
    ...(shape.name !== undefined ? { name: shape.name } : {}),
    ...(shape.alt !== undefined ? { alt: shape.alt } : {}),
    ...(shape.title !== undefined ? { title: shape.title } : {}),
  });
  // `wps:cNvPr` is the shape's own `CT_NonVisualDrawingProps`, separate from
  // the drawing's `wp:docPr` above. Written only where the source had one: the
  // element is optional, and an invented one would name every rebuilt shape.
  const shapeNames =
    shape.shapeNames === undefined
      ? ""
      : `<wps:cNvPr id="${docPrId}"${serializeNonVisualDrawingNames(shape.shapeNames)}/>`;

  const xfrmAttrs = serializeTransformAttrs(shape.transform);

  // Build wps:spPr
  const spPr = [
    "<wps:spPr>",
    `<a:xfrm${xfrmAttrs}>`,
    '<a:off x="0" y="0"/>',
    `<a:ext cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
    "</a:xfrm>",
    `<a:prstGeom prst="${shape.shapeType === "textBox" ? (shape.presetGeometry ?? "rect") : shape.shapeType}">${serializeGeometryAdjustments(shape)}</a:prstGeom>`,
    serializeFill(shape.fill),
    // A style kept beside an outline that states none would draw its own line.
    shape.outline === undefined &&
    shape.style !== undefined &&
    shape.style.line === undefined
      ? "<a:ln><a:noFill/></a:ln>"
      : serializeOutline(shape.outline),
    "</wps:spPr>",
    shape.style?.rawXml ?? "",
  ].join("");

  // Build text body if present
  let textBody = "";
  if (shape.textBody) {
    const tb = shape.textBody;
    const bpAttrs: string[] = ['rot="0"', 'vert="horz"'];
    if (tb.wordArt?.fromWordArt !== undefined) {
      bpAttrs.push(`fromWordArt="${tb.wordArt.fromWordArt ? "1" : "0"}"`);
    }
    if (tb.textWrap) {
      bpAttrs.push(`wrap="${tb.textWrap}"`);
    }
    if (tb.anchor) {
      bpAttrs.push(`anchor="${serializeTextBodyAnchor(tb.anchor)}"`);
    }
    if (tb.anchorCenter) {
      bpAttrs.push('anchorCtr="1"');
    }
    if (tb.margins) {
      if (tb.margins.left != null) {
        bpAttrs.push(`lIns="${intAttr(tb.margins.left)}"`);
      }
      if (tb.margins.top != null) {
        bpAttrs.push(`tIns="${intAttr(tb.margins.top)}"`);
      }
      if (tb.margins.right != null) {
        bpAttrs.push(`rIns="${intAttr(tb.margins.right)}"`);
      }
      if (tb.margins.bottom != null) {
        bpAttrs.push(`bIns="${intAttr(tb.margins.bottom)}"`);
      }
    }

    let autoFitXml = "";
    if (tb.autoFit === "shape") {
      autoFitXml = "<a:spAutoFit/>";
    } else if (tb.autoFit === "normal") {
      autoFitXml = "<a:normAutofit/>";
    } else if (tb.autoFit === "none") {
      autoFitXml = "<a:noAutofit/>";
    }
    const wordArtWarp = tb.wordArt?.preset
      ? `<a:prstTxWarp prst="${escapeXmlAttribute(tb.wordArt.preset)}">${
          tb.wordArt.adjustments && tb.wordArt.adjustments.length > 0
            ? `<a:avLst>${tb.wordArt.adjustments
                .map(
                  ({ name, formula }) =>
                    `<a:gd name="${escapeXmlAttribute(name)}" fmla="${escapeXmlAttribute(formula)}"/>`,
                )
                .join("")}</a:avLst>`
            : "<a:avLst/>"
        }</a:prstTxWarp>`
      : "";
    const bodyPrChildren = `${wordArtWarp}${autoFitXml}`;
    const bodyPrXml = bodyPrChildren
      ? `<wps:bodyPr ${bpAttrs.join(" ")}>${bodyPrChildren}</wps:bodyPr>`
      : `<wps:bodyPr ${bpAttrs.join(" ")}/>`;

    if (isTextBox) {
      textBody = [
        "<wps:txbx><w:txbxContent>",
        serializeShapeTextBody(tb.content),
        "</w:txbxContent></wps:txbx>",
        bodyPrXml,
      ].join("");
    } else {
      textBody = bodyPrXml;
    }
  }

  // `wps:bodyPr` closes the shape's content model whether or not the shape has
  // text, so a shape with no text body still writes an empty one.
  const wsp = [
    "<wps:wsp>",
    shapeNames,
    `<wps:cNvSpPr${isTextBox ? ' txBox="1"' : ""}/>`,
    spPr,
    textBody === "" ? "<wps:bodyPr/>" : textBody,
    "</wps:wsp>",
  ].join("");

  // Wrap in a:graphic
  const graphic = [
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">',
    wsp,
    "</a:graphicData>",
    "</a:graphic>",
  ].join("");

  // A shape and a text box hold no reservation of their own, so the drawing's
  // authored slot is the value in force: nothing can have moved it.
  const shapeEffectExtents = resolveEffectExtents(
    shape.wrap,
    shape.wrap?.effectExtentSlots?.drawing,
  );

  if (!isFloating) {
    return [
      "<w:drawing>",
      `<wp:inline${serializeInlineAttributes(shape.wrap)}>`,
      `<wp:extent cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
      serializeEffectExtent(shapeEffectExtents.drawing),
      `<wp:docPr id="${docPrId}"${docPrNames}/>`,
      "<wp:cNvGraphicFramePr/>",
      graphic,
      "</wp:inline>",
      "</w:drawing>",
    ].join("");
  }

  // Floating shape
  const position = shape.position
    ? serializePosition(shape.position)
    : '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>';
  if (!shape.wrap) {
    panic("Floating shape must have a wrap property");
  }
  const wrap = serializeWrap(shape.wrap, shapeEffectExtents.wrapChild);

  return [
    "<w:drawing>",
    `<wp:anchor${serializeAnchorAttributes({
      anchor: shape.anchor,
      wrap: shape.wrap,
      behindDoc: shape.wrap.type === "behind",
    })}>`,
    serializeSimplePos(shape.anchor),
    position,
    `<wp:extent cx="${intAttr(cx)}" cy="${intAttr(cy)}"/>`,
    serializeEffectExtent(shapeEffectExtents.drawing),
    wrap,
    `<wp:docPr id="${docPrId}"${docPrNames}/>`,
    "<wp:cNvGraphicFramePr/>",
    graphic,
    "</wp:anchor>",
    "</w:drawing>",
  ].join("");
}

/**
 * Serialize a single run content item
 */
function serializeRunContent(content: RunContent): string {
  switch (content.type) {
    case "text":
      return serializeTextContent(content);
    case "tab":
      return serializeTabContent(content);
    case "break":
      return serializeBreakContent(content);
    case "symbol":
      return serializeSymbolContent(content);
    case "footnoteRef":
    case "endnoteRef":
      return serializeNoteReference(content);
    case "noteMarker":
      return content.kind === "footnote"
        ? "<w:footnoteRef/>"
        : "<w:endnoteRef/>";
    case "fieldChar":
      return serializeFieldChar(content);
    case "instrText":
      return serializeInstrText(content);
    case "softHyphen":
      return serializeSoftHyphen(content);
    case "noBreakHyphen":
      return serializeNoBreakHyphen(content);
    case "renderedPageBreak":
      return "<w:lastRenderedPageBreak/>";
    case "preservedXml":
      return content.xml;
    case "drawing":
      return replayDrawing(content) ?? serializeDrawingContent(content);
    case "shape": {
      const alternateContent = replayDrawing(content);
      if (alternateContent !== undefined) {
        return alternateContent;
      }
      const drawingXml = serializeShapeContent(content);
      return (
        synchronizedTextShapeAlternateContent(content, drawingXml) ?? drawingXml
      );
    }
    default:
      return "";
  }
}

// ============================================================================
// MAIN SERIALIZATION
// ============================================================================

/**
 * Serialize a run to OOXML XML (w:r)
 *
 * @param run - The run to serialize
 * @returns XML string for the run
 */
export function serializeRun(run: Run): string {
  // A run holding no payload is not written. The reader drops such a run, so
  // writing one makes save 2 differ from save 1 over a run neither save shows:
  // the writer asks the reader's question rather than a second one. `w:rPr`
  // alone is not a payload — it says how a payload looks, and there is none.
  if (!runHoldsPayload(run)) {
    return "";
  }

  const parts: string[] = [];

  // Add run properties if present
  const rPrXml = serializeRunProperties(run.formatting, run.propertyChanges);
  if (rPrXml) {
    parts.push(rPrXml);
  }

  // Add run content
  for (const content of run.content) {
    const contentXml = serializeRunContent(content);
    if (contentXml) {
      parts.push(contentXml);
    }
  }

  // The run models no attribute of its own, so every one it writes comes from
  // the remainder the parser kept.
  const attrs = serializePreservedAttributes(
    serializeEmptyRunProperties(run),
    run.preservedAttributes,
  );
  return `<w:r${attrs.length > 0 ? ` ${attrs.join(" ")}` : ""}>${parts.join("")}</w:r>`;
}

/**
 * Serialize multiple runs to OOXML XML
 *
 * @param runs - The runs to serialize
 * @returns XML string for all runs
 */
export function serializeRuns(runs: Run[]): string {
  return runs.map(serializeRun).join("");
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Check if a run has formatting
 */
export function hasRunFormatting(run: Run): boolean {
  return run.formatting !== undefined && Object.keys(run.formatting).length > 0;
}

/**
 * Get plain text from a run (for comparison/debugging)
 */
export function getRunPlainText(run: Run): string {
  return run.content
    .filter((c): c is TextContent => c.type === "text")
    .map((c) => c.text)
    .join("");
}

/**
 * Create an empty run
 */
export function createEmptyRun(): Run {
  return {
    type: "run",
    content: [],
  };
}

/**
 * Create a text run
 */
export function createTextRun(text: string, formatting?: TextFormatting): Run {
  return {
    type: "run",
    ...(formatting !== undefined ? { formatting } : {}),
    content: [{ type: "text", text }],
  };
}

/**
 * Create a break run
 */
export function createBreakRun(
  breakType?: "page" | "column" | "textWrapping",
  formatting?: TextFormatting,
): Run {
  return {
    type: "run",
    ...(formatting !== undefined ? { formatting } : {}),
    content: [
      {
        type: "break" as const,
        ...(breakType !== undefined ? { breakType } : {}),
      },
    ],
  };
}

/**
 * Create a tab run
 */
export function createTabRun(formatting?: TextFormatting): Run {
  return {
    type: "run",
    ...(formatting !== undefined ? { formatting } : {}),
    content: [{ type: "tab" }],
  };
}
