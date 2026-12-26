import { escapeXmlAttribute } from "@stll/docx-core";
/**
 * Header/Footer Serializer - Serialize headers/footers to OOXML XML
 *
 * Converts HeaderFooter objects back to valid header*.xml / footer*.xml format.
 * Reuses paragraph and table serializers for content.
 *
 * OOXML Reference:
 * - Header root: w:hdr
 * - Footer root: w:ftr
 * - Content: w:p, w:tbl (same as document body)
 */
import type { ForeignNamespaces } from "@stll/docx-core/model";

import type {
  BlockContent,
  HeaderFooter,
  Watermark,
} from "../../types/document";
import {
  canReplayHeaderFooterBlocks,
  canReplayHeaderFooterVerbatim,
  getHeaderFooterSourceBaseline,
  getHeaderFooterVerbatimXml,
} from "../headerFooterVerbatim";
import { isEmptyParagraph } from "../paragraphParser";
import type { SaveDiagnosticOptions } from "../saveDiagnostics";
import {
  holdsRefilled,
  type SourceReplayOptions,
} from "../sourceBlockMatching";
import { buildStoryBlockReplay, spelledForKeptRoot } from "../storyBlockReplay";
import { captureVerbatimXml } from "../verbatimCapture";
import { getLocalName, parseXmlDocument } from "../xmlParser";
import { serializeBlockCustomXml } from "./blockCustomXmlSerializer";
import { serializeBlockSdt } from "./blockSdtSerializer";
import {
  serializeBookmarkMarker,
  serializeCommentRangeMarker,
  serializeMoveRangeMarker,
} from "./markupRangeAttributes";
import { serializeParagraph } from "./paragraphSerializer";
import {
  type OoxmlNamespacePrefix,
  serializePartElement,
  type SourcePart,
} from "./partNamespaces";
import { serializeTable } from "./tableSerializer";

// Prefixes a header/footer declares whether or not the body uses them. Mirrors
// the document serializer's baseline so any raw replay path (`rawEndPropertiesXml`,
// unmodeled OOXML extensions inside a captured SDT) lands on a root that
// declares every standard prefix it might use. `a` and `pic` cover DrawingML
// watermarks: `rawWatermarkXml` carries `<a:graphic>` / `<a:txBody>` /
// `<pic:pic>` descendants, but the hosting paragraph does not preserve the
// original header's ancestor declarations.
const HEADER_FOOTER_BASELINE_PREFIXES = [
  "wpc",
  "mc",
  "o",
  "r",
  "m",
  "v",
  "a",
  "pic",
  "wp14",
  "wp",
  "w10",
  "w",
  "w14",
  "w15",
  "w16",
  "w16cex",
  "w16cid",
  "w16sdtdh",
  "w16se",
  "wpg",
  "wps",
] as const satisfies readonly OoxmlNamespacePrefix[];

/**
 * Serialize a block content item (paragraph, table, or block-level SDT) for
 * header/footer.
 */
function serializeBlock(block: BlockContent): string {
  switch (block.type) {
    case "paragraph":
      return serializeParagraph(block);
    case "table":
      return serializeTable(block, serializeParagraph);
    case "blockSdt":
      return serializeBlockSdt(block, serializeBlock);
    case "blockCustomXml":
      return serializeBlockCustomXml(block, serializeBlock);
    case "preservedBlock":
      return block.xml;
    // The container declares the marker beside its blocks and the model keeps
    // it there, so the save writes it back between the same two siblings.
    case "bookmarkStart":
    case "bookmarkEnd":
      return serializeBookmarkMarker(block);
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return serializeMoveRangeMarker(block);
    case "commentRangeStart":
    case "commentRangeEnd":
      return serializeCommentRangeMarker(block);
    default: {
      const unreachable: never = block;
      return unreachable;
    }
  }
}

/**
 * Serialize a HeaderFooter object to valid OOXML XML
 *
 * @param hf - HeaderFooter object to serialize
 * @param source - The part being replaced, so a prefix only the source
 *   document bound keeps its URI
 * @returns Complete XML string for header*.xml or footer*.xml
 */
type HeaderFooterSerializeOptions = SourcePart &
  SaveDiagnosticOptions &
  SourceReplayOptions & {
    originalBuffer?: ArrayBuffer | undefined;
    claimed?: ForeignNamespaces | undefined;
  };

export function serializeHeaderFooter(
  hf: HeaderFooter,
  source?: HeaderFooterSerializeOptions,
): string {
  const baseline = getHeaderFooterSourceBaseline(hf, source?.originalBuffer);
  if (baseline.type === "mismatch")
    source?.onDiagnostic?.({ type: "sourceReplayMismatch", part: source.path });
  const verbatim = getHeaderFooterVerbatimXml(hf);
  if (
    baseline.type === "captured" &&
    verbatim &&
    !holdsRefilled(hf.content, source?.refilledParagraphs) &&
    canReplayHeaderFooterVerbatim(hf)
  ) {
    return verbatim;
  }

  hf = spelledForKeptRoot({
    model: hf,
    claimed: source?.claimed,
    bindings: source?.bindings,
  });
  const rootTag = hf.type === "header" ? "w:hdr" : "w:ftr";

  // Watermark replay. The parser retains the empty hosting paragraph in
  // `content` so its formatting participates in header layout. Merge the
  // captured watermark run into that modeled paragraph so structural saves
  // preserve later formatting edits without emitting a second host line. If
  // the host acquired visible content, preserve it and insert the captured
  // paragraph beside it. Model-driven watermarks keep insertion semantics.
  const watermarkXml = serializeWatermarkParagraph(hf);
  const watermarkInsertIndex =
    hf.watermarkBlockIndex !== undefined
      ? Math.max(0, Math.min(hf.watermarkBlockIndex, hf.content.length))
      : 0;

  const blocksXml = hf.content.map((block) => serializeBlock(block));
  let contentXml: string;
  if (watermarkXml) {
    const watermarkHost = hf.content.at(watermarkInsertIndex);
    const rawWatermarkXml = hf.rawWatermarkXml;
    const mergesIntoRetainedHost =
      rawWatermarkXml !== undefined &&
      watermarkHost?.type === "paragraph" &&
      isEmptyParagraph(watermarkHost);
    if (mergesIntoRetainedHost) {
      blocksXml[watermarkInsertIndex] = serializeRawWatermarkIntoHost({
        hostXml:
          blocksXml[watermarkInsertIndex] ?? serializeParagraph(watermarkHost),
        rawWatermarkXml,
      });
    }
    contentXml =
      blocksXml.slice(0, watermarkInsertIndex).join("") +
      (mergesIntoRetainedHost ? "" : watermarkXml) +
      blocksXml.slice(watermarkInsertIndex).join("");
  } else {
    contentXml = blocksXml.join("");
  }

  // An empty part stays empty. `CT_HdrFtr` holds one `EG_BlockLevelElts`
  // occurrence, and every member of that group's choice is itself `minOccurs=0`,
  // so `<w:hdr/>` satisfies the schema; Word writes such parts and reads them
  // back. Synthesising a paragraph here would add a line to a header the author
  // left blank, on every rebuild, and only on the rebuild path — verbatim
  // replay returns the part as written.
  const serializedXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    serializePartElement({
      partPath: source?.path ?? `word/${hf.type}.xml`,
      rootName: rootTag,
      baselinePrefixes: HEADER_FOOTER_BASELINE_PREFIXES,
      sourceBindings: source?.bindings,
      model: hf,
      body: contentXml,
    });
  if (
    baseline.type === "captured" &&
    verbatim &&
    canReplayHeaderFooterBlocks(hf, baseline.content)
  ) {
    const replayed = buildStoryBlockReplay({
      sourceXml: verbatim,
      baselineContent: baseline.content,
      currentContent: hf.content,
      serializedXml,
      refilledParagraphs: source?.refilledParagraphs,
    });
    if (replayed !== null) return replayed;
  }
  return serializedXml;
}

type SerializeRawWatermarkIntoHostOptions = {
  hostXml: string;
  rawWatermarkXml: string;
};

function serializeRawWatermarkIntoHost({
  hostXml,
  rawWatermarkXml,
}: SerializeRawWatermarkIntoHostOptions): string {
  const rawHost = parseXmlDocument(rawWatermarkXml);
  if (!rawHost || getLocalName(rawHost.name ?? "") !== "p") {
    return rawWatermarkXml;
  }

  const watermarkContent = (rawHost.elements ?? [])
    .filter(
      (child) =>
        child.type === "element" && getLocalName(child.name ?? "") !== "pPr",
    )
    .map((child) => captureVerbatimXml(child))
    .join("");
  if (!watermarkContent) {
    return rawWatermarkXml;
  }

  const namespaceAttributes = Object.entries(rawHost.attributes ?? {})
    .filter(
      ([name, value]) =>
        value !== undefined && (name === "xmlns" || name.startsWith("xmlns:")),
    )
    .map(([name, value]) => ` ${name}="${escapeXmlAttribute(String(value))}"`)
    .join("");
  const namespacedHost = hostXml.replace(
    /^<w:p(?=[\s>])/u,
    `<w:p${namespaceAttributes}`,
  );
  return namespacedHost.replace("</w:p>", `${watermarkContent}</w:p>`);
}

function serializeWatermarkParagraph(hf: HeaderFooter): string {
  if (hf.rawWatermarkXml) {
    return hf.rawWatermarkXml;
  }
  if (hf.watermark) {
    return synthesizeWatermarkParagraph(hf.watermark);
  }
  return "";
}

function synthesizeWatermarkParagraph(watermark: Watermark): string {
  if (watermark.kind === "text") {
    return synthesizeTextWatermark(watermark);
  }
  return synthesizePictureWatermark(watermark);
}

function synthesizeTextWatermark(
  watermark: Extract<Watermark, { kind: "text" }>,
): string {
  // VML shape values mirror what Word's "Insert → Watermark" UI emits.
  // The shapetype id 136 is the WordArt template the model is anchored
  // on (gating in the parser); the size and offset numbers come from
  // Word's default text-watermark layout. Sufficient for round-trip
  // when the caller programmatically built the watermark; a parsed-
  // then-saved DOCX takes the raw replay path above.
  const rotation = watermark.diagonal === false ? 0 : 315;
  // `color: "auto"` is a documented model value meaning "use the
  // producer default"; we map it to Word's silver fallback rather than
  // emitting an invalid VML `fillcolor="#auto"`.
  const fillcolor =
    watermark.color && watermark.color !== "auto"
      ? `#${watermark.color}`
      : "#C0C0C0";
  const fontFamily = watermark.font ?? "Calibri";
  const text = escapeXmlAttribute(watermark.text);
  // VML opacity rides on a `<v:fill>` child rather than the shape's
  // own `fillcolor` attribute. Word reads the decimal form (`opacity=
  // ".5"`) and the fixed-point form (`opacity="32768f"`); we use the
  // decimal form for clarity. Skip emission when the model carries no
  // explicit opacity so the saved DOCX matches what Word emits at the
  // default transparency.
  const fillChild =
    watermark.opacity !== undefined
      ? `<v:fill opacity="${watermark.opacity}"/>`
      : "";
  return `<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:415pt;height:207pt;rotation:${rotation};z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" fillcolor="${fillcolor}" stroked="f">${fillChild}<v:textpath style="font-family:&quot;${escapeXmlAttribute(fontFamily)}&quot;;font-size:1pt" string="${text}"/></v:shape></w:pict></w:r></w:p>`;
}

// Default picture-watermark dimensions Word's "Insert → Watermark"
// UI emits when no scale is specified. `scale` in the model is a
// multiplicative factor (1.0 = native), so 0.5 → half-size, 1.5 →
// one-and-a-half size; we apply it to both axes to preserve the
// caller's intended ratio.
const PICTURE_WATERMARK_DEFAULT_WIDTH_PT = 415;
const PICTURE_WATERMARK_DEFAULT_HEIGHT_PT = 207;
const PICTURE_WATERMARK_WASHOUT_GAIN = "19661f";
const PICTURE_WATERMARK_WASHOUT_BLACKLEVEL = "22938f";

function synthesizePictureWatermark(
  watermark: Extract<Watermark, { kind: "picture" }>,
): string {
  // Same VML shapetype convention as Word's UI: shape id begins with
  // `WordPictureWatermark` so a future round-trip parses cleanly via
  // the id-prefix guard.
  const rId = escapeXmlAttribute(watermark.imageRId);
  // `scale` (Word's default-box multiplier) wins when set: it is the documented
  // resize knob, and the parser only records it for uniform (2:1) watermarks
  // where it agrees with the captured dimensions. When absent — e.g. a non-2:1
  // source — the captured per-image dimensions preserve the aspect ratio.
  const widthPt =
    watermark.scale === undefined
      ? (watermark.widthPt ?? PICTURE_WATERMARK_DEFAULT_WIDTH_PT)
      : PICTURE_WATERMARK_DEFAULT_WIDTH_PT * watermark.scale;
  const heightPt =
    watermark.scale === undefined
      ? (watermark.heightPt ?? PICTURE_WATERMARK_DEFAULT_HEIGHT_PT)
      : PICTURE_WATERMARK_DEFAULT_HEIGHT_PT * watermark.scale;
  const washoutAttrs =
    watermark.washout === false
      ? ""
      : ` gain="${PICTURE_WATERMARK_WASHOUT_GAIN}" blacklevel="${PICTURE_WATERMARK_WASHOUT_BLACKLEVEL}"`;
  return (
    `<w:p><w:r><w:pict>` +
    `<v:shape id="WordPictureWatermark1" type="#_x0000_t75" ` +
    `style="position:absolute;margin-left:0;margin-top:0;width:${widthPt}pt;height:${heightPt}pt;z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin">` +
    `<v:imagedata r:id="${rId}" o:title=""${washoutAttrs}/>` +
    `</v:shape></w:pict></w:r></w:p>`
  );
}
