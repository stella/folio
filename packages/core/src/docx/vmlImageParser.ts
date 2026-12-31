/**
 * VML image parser — legacy `w:pict` inline pictures.
 *
 * Older Word documents (and some exporters) embed inline pictures such as
 * header logos as VML instead of DrawingML:
 *
 *   <w:r><w:pict>
 *     <v:shape id="Picture 1" type="#_x0000_t75" style="width:120pt;height:40pt">
 *       <v:imagedata r:id="rId7" o:title="logo"/>
 *     </v:shape>
 *   </w:pict></w:r>
 *
 * The run parser used to drop `w:pict` entirely, so these pictures never
 * rendered. This resolves `<v:imagedata r:id>` to the same media part a
 * DrawingML image uses and produces the identical `DrawingContent` / `Image`
 * node, so the rest of the pipeline (ProseMirror conversion, layout, painter)
 * renders it through the existing inline-image path.
 *
 * The original VML is preserved verbatim on the returned drawing's `rawXml`:
 * the serializer has no VML synthesis path (it only emits DrawingML), so
 * without this a `w:pict` would round-trip as a `<w:drawing>`. Emitting the
 * captured XML keeps save byte-for-byte for these runs.
 *
 * A watermark `watermarkParser` claimed is detached from its hosting
 * paragraph, so modelling it here as well would paint it twice; the
 * `isWatermarkShape` guard below keeps this reader off that shape. It does not
 * decide whether the markup survives: what nothing claims is preserved
 * verbatim by `shouldPreserveRawVmlPict`.
 *
 * Ported from eigenpal/docx-editor `vmlImageParser.ts`.
 */

import { DRAWING_RAW_XML_MODES, relationshipIdOf } from "@stll/docx-core/model";

import type {
  DrawingContent,
  Image,
  ImagePosition,
  MediaFile,
  RelationshipMap,
} from "../types/document";
import { sanitizeImageSrc } from "../utils/sanitizeImageSrc";
import { pixelsToEmu } from "../utils/units";
import { resolveImageData } from "./imageParser";
import { imageRawXmlFingerprint } from "./imageRawXml";
import type { PreviewLedger } from "./previewBudget";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  fitsVmlSvgCap,
  isValidVmlPreviewDimension,
  parseVmlNumber,
  parseVmlStyle,
  renderStandaloneVmlPreview,
  renderVmlGroupPreview,
  vmlCssLengthToPx,
  type VmlPreviewResult,
} from "./vmlPreview";
import { isWatermarkShape } from "./watermarkParser";
import {
  cloneWithXmlnsDeclarations,
  findAllDeep,
  findChild,
  findChildByNamespaceUri,
  findDeep,
  getAttribute,
  getChildElements,
  getLocalName,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const VML_POSITION_ABSOLUTE = "absolute";
const IMAGE_WRAP_INLINE = "inline";
const IMAGE_WRAP_BEHIND = "behind";
const IMAGE_WRAP_IN_FRONT = "inFront";

const pixelsToSafeEmu = (pixels: number): number | undefined => {
  const emu = pixelsToEmu(pixels);
  return Number.isSafeInteger(emu) ? emu : undefined;
};

const horizontalRelativeTo = (
  value: string | undefined,
): ImagePosition["horizontal"]["relativeTo"] => {
  switch (value?.toLowerCase()) {
    case "char":
      return "character";
    case "text":
      return "column";
    case "margin":
      return "margin";
    case "page":
      return "page";
    case "left-margin-area":
      return "leftMargin";
    case "right-margin-area":
      return "rightMargin";
    case "inner-margin-area":
      return "insideMargin";
    case "outer-margin-area":
      return "outsideMargin";
    default:
      return "character";
  }
};

const verticalRelativeTo = (
  value: string | undefined,
): ImagePosition["vertical"]["relativeTo"] => {
  switch (value?.toLowerCase()) {
    case "line":
      return "line";
    case "text":
      return "paragraph";
    case "margin":
      return "margin";
    case "page":
      return "page";
    case "top-margin-area":
      return "topMargin";
    case "bottom-margin-area":
      return "bottomMargin";
    case "inner-margin-area":
      return "insideMargin";
    case "outer-margin-area":
      return "outsideMargin";
    default:
      return "paragraph";
  }
};

const vmlImageLayout = (
  style: Record<string, string>,
): Pick<Image, "wrap"> & { position?: ImagePosition } => {
  if (style["position"]?.toLowerCase() !== VML_POSITION_ABSOLUTE) {
    return { wrap: { type: IMAGE_WRAP_INLINE } };
  }

  const leftPx = vmlCssLengthToPx(style["margin-left"] ?? style["left"]) ?? 0;
  const topPx = vmlCssLengthToPx(style["margin-top"] ?? style["top"]) ?? 0;
  const zIndex = parseVmlNumber(style["z-index"]);
  return {
    wrap: {
      type:
        zIndex !== undefined && zIndex < 0
          ? IMAGE_WRAP_BEHIND
          : IMAGE_WRAP_IN_FRONT,
    },
    position: {
      horizontal: {
        relativeTo: horizontalRelativeTo(
          style["mso-position-horizontal-relative"],
        ),
        posOffset: pixelsToSafeEmu(leftPx) ?? 0,
      },
      vertical: {
        relativeTo: verticalRelativeTo(style["mso-position-vertical-relative"]),
        posOffset: pixelsToSafeEmu(topPx) ?? 0,
      },
    },
  };
};

type RenderedVmlPreview = Extract<VmlPreviewResult, { type: "rendered" }>;

/** A render the model may retain: one that painted, within the SVG output cap. */
const retainableRender = (
  preview: VmlPreviewResult,
): RenderedVmlPreview | null => {
  switch (preview.type) {
    case "rendered":
      return fitsVmlSvgCap(preview.svg) ? preview : null;
    case "empty":
    case "invalid":
      return null;
    default:
      return preview satisfies never;
  }
};

/**
 * The render folio draws a `w:pict` as when it holds no picture: its first
 * group or standalone shape that renders within the cap, or null.
 *
 * Deciding this builds nothing, so the text-box pass can ask whether the run
 * parser claims a pict without making a second preview of it.
 */
const vmlPictPreview = (pictElement: XmlElement): RenderedVmlPreview | null => {
  for (const child of getChildElements(pictElement)) {
    const localName = getLocalName(child.name ?? "");
    if (localName === "group") {
      const preview = retainableRender(renderVmlGroupPreview(child));
      if (preview) {
        return preview;
      }
      continue;
    }
    if (
      localName === "rect" ||
      localName === "roundrect" ||
      localName === "oval"
    ) {
      const preview = retainableRender(renderStandaloneVmlPreview(child));
      if (preview) {
        return preview;
      }
    }
  }
  return null;
};

const previewDrawing = (
  pictElement: XmlElement,
  { svg, widthPx, heightPx, style }: RenderedVmlPreview,
  rootXmlns: Record<string, string>,
  previews: PreviewLedger,
): DrawingContent => {
  const leftPx = vmlCssLengthToPx(style["margin-left"] ?? style["left"]) ?? 0;
  const topPx = vmlCssLengthToPx(style["margin-top"] ?? style["top"]) ?? 0;
  const horizontalRelative =
    style["mso-position-horizontal-relative"] === "page";
  const verticalRelative = style["mso-position-vertical-relative"] === "page";
  const zIndex = parseVmlNumber(style["z-index"]);
  const image = previews.svgImage("vmlShape", svg, {
    size: { width: pixelsToEmu(widthPx), height: pixelsToEmu(heightPx) },
    wrap: { type: zIndex !== undefined && zIndex >= 0 ? "inFront" : "behind" },
    position: {
      horizontal: {
        relativeTo: horizontalRelative ? "page" : "character",
        posOffset: pixelsToSafeEmu(leftPx) ?? 0,
      },
      vertical: {
        relativeTo: verticalRelative ? "page" : "paragraph",
        posOffset: pixelsToSafeEmu(topPx) ?? 0,
      },
    },
  });
  // A render of the VML, not a projection of it: folio writes DrawingML and
  // has no VML writer at all, so the capture is the only representation of the
  // shape there is. Classifying it keeps the editor off it and keeps the
  // capture on the replay path; without the mode an edit dropped the capture
  // and the save regenerated a `pic:pic` around folio's own SVG, which
  // replaced the shape with a picture of it.
  return {
    type: "drawing",
    image,
    rawXml: captureVerbatimXml(
      cloneWithXmlnsDeclarations(pictElement, rootXmlns),
    ),
    rawImageFingerprint: imageRawXmlFingerprint(image),
    rawXmlMode: DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
  };
};

/** VML elements that paint something, i.e. content a save must not lose. */
const VML_DRAWABLE_SHAPES = [
  "shape",
  "group",
  "rect",
  "roundrect",
  "oval",
  "line",
  "polyline",
  "curve",
  "arc",
  "image",
] as const;

/** VML shapes a text box is drawn in. */
const VML_TEXT_BOX_HOSTS = ["shape", "rect", "roundrect", "oval"] as const;

/** An editable shape alone cannot reproduce a pict with other artwork. */
export const hasOtherVmlDrawing = (
  pict: XmlElement,
  shape: XmlElement,
  content: XmlElement,
): boolean =>
  VML_DRAWABLE_SHAPES.some(
    (name) =>
      name !== "group" &&
      findAllDeep(pict, "v", name).some(
        (part) =>
          part !== shape && !findAllDeep(content, "v", name).includes(part),
      ),
  ) || findAllDeep(pict, "v", "textbox").length !== 1;

export type VmlTextBoxParts = {
  shape: XmlElement;
  textBox: XmlElement;
  content: XmlElement;
};

/**
 * The text box a `w:pict` draws, when the text-box enrichment rebuilds it as
 * an editable shape: a sized VML shape holding a `v:textbox` with its
 * `w:txbxContent`. A text box without one of those is kept verbatim by the
 * run parser instead, so the two owners never both or neither claim it.
 */
export const vmlTextBoxParts = (
  pictElement: XmlElement,
): VmlTextBoxParts | null => {
  for (const host of VML_TEXT_BOX_HOSTS) {
    const shape = findDeep(pictElement, "v", host);
    const textBox = shape ? findDeep(shape, "v", "textbox") : null;
    const content = findChildByNamespaceUri(
      textBox,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "txbxContent",
    );
    if (!shape || !textBox || !content) continue;
    const style = parseVmlStyle(getAttribute(shape, null, "style"));
    const width = vmlCssLengthToPx(style["width"]);
    const height = vmlCssLengthToPx(style["height"]);
    if (width === undefined || height === undefined) continue;
    if (width <= 0 || height <= 0) continue;
    return { shape, textBox, content };
  }
  return null;
};

/**
 * Whether a `w:pict` that resolved to no image must still be kept verbatim.
 *
 * VML has no serializer of its own, so an unresolved `w:pict` is only ever
 * preserved or lost. One owner is excluded: a text box the text-box
 * enrichment pass rebuilds as an editable shape ({@link vmlTextBoxParts}),
 * which preserving here as well would emit twice. Any other text box is
 * kept here, since nothing else would keep it.
 *
 * A watermark shape is not a second exclusion. Declining for one was a guess
 * about another module, and `watermarkParser` claims by a far narrower rule
 * than `isWatermarkShape` states: a direct `v:shape` child of a `w:pict`,
 * carrying a non-empty `v:textpath` or a `v:imagedata`, alone in its paragraph,
 * in a header. A `v:oval`, a shape nested in a `v:group`, a shape sharing its
 * paragraph with text, and every `w:pict` in a footer or in the body fall
 * outside it, so their artwork was declined here and claimed by no one. The
 * watermark owner removes its own artwork from the model instead, by emptying
 * the paragraph it detached, so this predicate need not guess who claimed what.
 */
export function shouldPreserveRawVmlPict(pictElement: XmlElement): boolean {
  if (findDeep(pictElement, "v", "textbox")) {
    return vmlTextBoxParts(pictElement) === null;
  }
  return VML_DRAWABLE_SHAPES.some(
    (localName) => findDeep(pictElement, "v", localName) !== null,
  );
}

/**
 * Read the relationship id off a `v:imagedata` element. Word writes `r:id`;
 * some legacy / third-party generators use `r:embed` or the office-namespace
 * `o:relid` instead, so fall back through those before the bare `id`.
 */
function readImageDataRId(imagedata: XmlElement): string | undefined {
  return (
    getAttribute(imagedata, "r", "id") ??
    getAttribute(imagedata, "r", "embed") ??
    getAttribute(imagedata, "o", "relid") ??
    getAttribute(imagedata, null, "id") ??
    undefined
  );
}

/**
 * The picture a `w:pict` carries: the first shape whose `<v:imagedata>`
 * names a relationship, skipping watermarks, or null.
 */
const vmlPictPicture = (
  pictElement: XmlElement,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
): Image | null => {
  // A VML picture's image lives in <v:imagedata r:id> inside a shape
  // (v:shape / v:rect / v:roundrect / v:oval). Walk each shape kind and look
  // for an imagedata child within it.
  const shapes = [
    ...findAllDeep(pictElement, "v", "shape"),
    ...findAllDeep(pictElement, "v", "rect"),
    ...findAllDeep(pictElement, "v", "roundrect"),
    ...findAllDeep(pictElement, "v", "oval"),
  ];

  for (const shape of shapes) {
    const imagedata = findChild(shape, "v", "imagedata");
    if (!imagedata) {
      continue;
    }

    const rId = relationshipIdOf(readImageDataRId(imagedata));
    if (rId === undefined) {
      continue;
    }

    // Watermarks are owned by watermarkParser; rendering them here too would
    // duplicate them.
    if (isWatermarkShape(shape)) {
      continue;
    }

    const { src, mimeType, filename } = resolveImageData(
      rId,
      rels ?? undefined,
      media ?? undefined,
    );

    const shapeStyle = parseVmlStyle(getAttribute(shape, null, "style"));
    const widthPx = vmlCssLengthToPx(shapeStyle["width"]);
    const heightPx = vmlCssLengthToPx(shapeStyle["height"]);
    const isEmbeddedObject = getLocalName(pictElement.name ?? "") === "object";
    if (
      isEmbeddedObject &&
      ((widthPx !== undefined && !isValidVmlPreviewDimension(widthPx)) ||
        (heightPx !== undefined && !isValidVmlPreviewDimension(heightPx)))
    ) {
      continue;
    }

    // Static VML pictures participate in the run's inline flow. Absolute VML
    // pictures are page artwork: preserve their authored anchor so they paint
    // at the correct location without contributing to paragraph height.
    const image: Image = {
      type: "image",
      rId,
      size: {
        width: widthPx != null ? (pixelsToSafeEmu(widthPx) ?? 0) : 0,
        height: heightPx != null ? (pixelsToSafeEmu(heightPx) ?? 0) : 0,
      },
      ...vmlImageLayout(shapeStyle),
    };
    const safeSrc = sanitizeImageSrc(src);
    if (safeSrc) {
      image.src = safeSrc;
    }
    if (mimeType) {
      image.mimeType = mimeType;
    }
    if (filename) {
      image.filename = filename;
    }
    const title = getAttribute(imagedata, "o", "title");
    if (title) {
      image.title = title;
    }
    return image;
  }
  return null;
};

/**
 * Parse a `w:pict` element into an inline image, or null when it carries no
 * ordinary VML picture (no resolvable `<v:imagedata>`, or a watermark shape).
 *
 * `rootXmlns` carries the source document/header namespace declarations. They
 * are injected onto the captured VML so the raw replay stays self-contained
 * when the producer bound WordprocessingML / relationship / VML namespaces to
 * non-canonical prefixes the serializer's root does not declare.
 */
export function parseVmlImageContent(
  pictElement: XmlElement,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  previews: PreviewLedger,
  rootXmlns: Record<string, string> = {},
): DrawingContent | null {
  const image = vmlPictPicture(pictElement, rels, media);
  if (image) {
    // Preserve the exact VML so the serializer replays it instead of emitting a
    // synthesized DrawingML `<w:drawing>`. Inject the source root's namespace
    // declarations so a non-canonical prefix still resolves in the replay.
    return {
      type: "drawing",
      image,
      rawXml: captureVerbatimXml(
        cloneWithXmlnsDeclarations(pictElement, rootXmlns),
      ),
    };
  }
  const preview = vmlPictPreview(pictElement);
  return preview
    ? previewDrawing(pictElement, preview, rootXmlns, previews)
    : null;
}

/**
 * Whether the run parser turns this `w:pict` into run content of its own.
 *
 * Exactly one owner may represent a `w:pict`: the run parser, whose drawing
 * carries the whole element as captured XML, or the text-box enrichment pass,
 * which rebuilds one `v:textbox` as an editable shape. Two owners write the
 * same artwork twice, and when the pict holds text, the saved document says it
 * twice.
 *
 * The enrichment asks this rather than re-deriving the answer from the markup:
 * its own reading (`v:imagedata` present) named only the picture path, so a
 * `v:group` claimed by the preview path was represented by both owners. It
 * reads the two decisions {@link parseVmlImageContent} makes without building
 * either result: a preview built here would be registered against the package
 * budget for a drawing the model never holds.
 */
export const isVmlPictParsedByRunParser = (
  pictElement: XmlElement,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
): boolean =>
  vmlPictPicture(pictElement, rels, media) !== null ||
  vmlPictPreview(pictElement) !== null ||
  shouldPreserveRawVmlPict(pictElement);
