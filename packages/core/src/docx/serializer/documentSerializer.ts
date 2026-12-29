import { escapeXmlAttribute } from "@stll/docx-core";
import {
  assertDocumentWritable,
  foreignAttributesOf,
  NO_READER_CAPTURES,
  themeColorToken,
} from "@stll/docx-core/model";

import type {
  BlockContent,
  Document,
  DocumentBackground,
  DocumentBody,
} from "../../types/document";
/**
 * Document Serializer - Serialize complete document.xml
 *
 * Converts Document objects back to valid document.xml OOXML format.
 * Combines all content (paragraphs, tables) with section properties
 * and proper namespace declarations.
 *
 * OOXML Reference:
 * - Document root: w:document
 * - Document body: w:body
 * - Section properties: w:sectPr
 */
import { canonicalJson } from "../../utils/canonicalJson";
import { getDocumentSourceBaseline } from "../headerFooterVerbatim";
import type { SaveDiagnosticOptions } from "../saveDiagnostics";
import type { SerializedPart } from "../selectiveXmlPatch";
import {
  holdsRefilled,
  sameDocumentBody,
  type SourceReplayOptions,
} from "../sourceBlockMatching";
import {
  buildDocumentBlockReplay,
  canReplayDocumentSource,
  planDocumentBlocks,
  type ReplayFragmentValidation,
  spelledForKeptRoot,
} from "../storyBlockReplay";
import {
  buildStructuralDocumentPatch,
  type StructuralPatchResult,
} from "../structuralXmlPatch";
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
  readBodyNamespaceBindings,
  readRootNamespaceBindings,
  serializePartElement,
} from "./partNamespaces";
import { allocatesDrawingId, resetAutoIdCounter } from "./runSerializer";
import { serializeSectionProperties } from "./sectionPropertiesSerializer";
import { serializeTable } from "./tableSerializer";

/**
 * Prefixes document.xml declares whether or not the body uses them.
 *
 * A canonical `<w:sdtPr>` legitimately carries `<w16sdtdh:dataHash>` /
 * `<w16cex:*>` / `<w16cid:*>` children the parser stores opaquely, and the
 * drawing prefixes host raw-replayed shapes, so the part keeps the shape Word
 * writes even when this particular save emits none of them.
 */
const DOCUMENT_BASELINE_PREFIXES = [
  "a",
  "wpc",
  "mc",
  "o",
  "pic",
  "r",
  "m",
  "v",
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

// ============================================================================
// CONTENT SERIALIZATION
// ============================================================================

/** Serialize a single block, whether or not folio models what is in it. */
function serializeBlockContent(block: BlockContent): string {
  switch (block.type) {
    case "paragraph":
      return serializeParagraph(block);
    case "table":
      return serializeTable(block, serializeParagraph);
    case "blockSdt":
      return serializeBlockSdt(block, serializeBlockContent);
    case "blockCustomXml":
      return serializeBlockCustomXml(block, serializeBlockContent);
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
 * Serialize document body content
 */
function serializeBodyContent(content: BlockContent[]): string {
  return content.map((block) => serializeBlockContent(block)).join("");
}

/** Serialize the optional page background that precedes `w:body`. */
function serializeDocumentBackground(
  background: DocumentBackground | undefined,
): string {
  if (background === undefined) {
    return "";
  }

  const attributes: string[] = [];
  if (background.color?.auto) {
    attributes.push('w:color="auto"');
  } else if (background.color?.rgb !== undefined) {
    attributes.push(`w:color="${escapeXmlAttribute(background.color.rgb)}"`);
  }
  if (background.themeColor !== undefined) {
    attributes.push(
      `w:themeColor="${escapeXmlAttribute(themeColorToken(background.themeColor))}"`,
    );
  }
  if (background.themeTint !== undefined) {
    attributes.push(
      `w:themeTint="${escapeXmlAttribute(background.themeTint)}"`,
    );
  }
  if (background.themeShade !== undefined) {
    attributes.push(
      `w:themeShade="${escapeXmlAttribute(background.themeShade)}"`,
    );
  }

  const attributeText =
    attributes.length === 0 ? "" : ` ${attributes.join(" ")}`;
  const drawing = background.drawing?.rawXml;
  return drawing === undefined
    ? `<w:background${attributeText}/>`
    : `<w:background${attributeText}>${drawing}</w:background>`;
}

// ============================================================================
// MAIN DOCUMENT SERIALIZATION
// ============================================================================

/**
 * Serialize a DocumentBody to document.xml body content
 *
 * @param body - The document body to serialize
 * @returns XML string for the body element (without body tags)
 */
export function serializeDocumentBody(body: DocumentBody): string {
  const parts: string[] = [];

  // Serialize all content blocks
  parts.push(serializeBodyContent(body.content));

  // Final section properties (at the end of body)
  if (body.finalSectionProperties) {
    parts.push(serializeSectionProperties(body.finalSectionProperties));
  }

  return parts.join("");
}

const withoutByteOrderMark = (xml: string): string =>
  xml.startsWith("\uFEFF") ? xml.slice(1) : xml;

// A cached validation is keyed by the private captured body, whose fingerprint
// getDocumentSourceBaseline verifies before this cache can be consulted.
const replayableDocumentSources = new WeakMap<DocumentBody, string>();

/**
 * Serialize a complete Document to valid document.xml
 *
 * @param doc - The document to serialize
 * @param sourceBindings - Root `xmlns:*` of the part being replaced, so a
 *   prefix only the source document bound keeps its URI
 * @returns Complete XML string for document.xml
 */
export type DocumentBodyAuthorityOptions = {
  /** Canonical saves preserve trusted source blocks; default saves serialize the model. */
  bodyAuthority?: "canonical" | "model" | undefined;
};

type DocumentSourceOptions = SaveDiagnosticOptions &
  SourceReplayOptions &
  DocumentBodyAuthorityOptions & {
    xml?: string | undefined;
    fragmentValidation?: ReplayFragmentValidation | undefined;
    structuralReplay?: "empty-source" | undefined;
  };

type SerializedDocumentPart = SerializedPart & {
  structuralPatch?: Extract<StructuralPatchResult, { type: "patched" }>;
};

export function serializeDocument(
  doc: Document,
  sourceBindings?: ReadonlyMap<string, string>,
  source?: DocumentSourceOptions,
): string {
  return serializeDocumentPart(doc, sourceBindings, source).xml;
}

/**
 * {@link serializeDocument}, with the body replay that wrote the part when a
 * canonical save replayed it onto its source: a selective save then routes
 * its changed paragraphs from what the replay replaced.
 */
export function serializeDocumentPart(
  doc: Document,
  sourceBindings?: ReadonlyMap<string, string>,
  source?: DocumentSourceOptions,
): SerializedDocumentPart {
  assertDocumentWritable(doc);
  // Reset for every pass, including complete source replay.
  resetAutoIdCounter();
  const baseline =
    source?.bodyAuthority === "canonical"
      ? getDocumentSourceBaseline(doc)
      : ({ type: "missing" } as const);
  // The part as the save reads it and as the reader captured it is the same
  // text whether or not a reader kept its leading byte order mark.
  const sourceMatches =
    baseline.type === "captured" &&
    (source?.xml === undefined ||
      withoutByteOrderMark(source.xml) === withoutByteOrderMark(baseline.xml));
  // Exact snapshots can replay the trusted part without generating or scanning XML.
  // A different property order only misses this optimization; block replay still applies.
  if (
    baseline.type === "captured" &&
    sourceMatches &&
    !holdsRefilled(doc.package.document.content, source?.refilledParagraphs) &&
    sameDocumentBody(doc.package.document, baseline.body)
  ) {
    const unchanged = {
      xml: baseline.xml,
      replay: { source: baseline.xml, splices: [] },
    };
    if (replayableDocumentSources.get(baseline.body) === baseline.xml)
      return unchanged;
    if (canReplayDocumentSource(baseline.xml, baseline.body)) {
      replayableDocumentSources.set(baseline.body, baseline.xml);
      return unchanged;
    }
  }

  const sourceXml =
    source?.xml ?? (baseline.type === "captured" ? baseline.xml : undefined);
  const bindings =
    sourceBindings ??
    (sourceXml === undefined
      ? undefined
      : readRootNamespaceBindings(sourceXml));
  const bodyBindings =
    sourceXml === undefined ? undefined : readBodyNamespaceBindings(sourceXml);
  // Collect once for both the collision check and the root declarations.
  const attributes = foreignAttributesOf(doc.package.document);
  const current = spelledForKeptRoot({
    model: doc.package.document,
    claimed: doc.package.foreignNamespaces,
    attributes,
    bindings,
    bodyBindings,
  });
  const write = (content: BlockContent[]) => {
    const body =
      serializeDocumentBackground(current.background) +
      `<w:body>${serializeDocumentBody({ ...current, content })}</w:body>`;

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      serializePartElement({
        partPath: "word/document.xml",
        rootName: "w:document",
        baselinePrefixes: DOCUMENT_BASELINE_PREFIXES,
        sourceBindings:
          bodyBindings !== undefined && bodyBindings.size > 0
            ? new Map([...(bindings ?? []), ...bodyBindings])
            : bindings,
        model: current === doc.package.document ? attributes : current,
        body,
      })
    );
  };
  const plan =
    baseline.type === "captured" &&
    sourceMatches &&
    baseline.body.content.length > 0
      ? planDocumentBlocks({
          sourceXml: baseline.xml,
          baseline: baseline.body,
          current: doc.package.document,
          written: current,
          requiresGeneration: allocatesDrawingId,
          refilledParagraphs: source?.refilledParagraphs,
        })
      : null;
  if (baseline.type === "captured" && plan?.partial) {
    // As on an untouched save, copied source need not be representable by the writer.
    const serializedXml = write(plan.partial.blocks);
    const replay = buildDocumentBlockReplay({
      sourceXml: baseline.xml,
      baseline: baseline.body,
      current: doc.package.document,
      serializedXml,
      validation: source?.fragmentValidation,
      refilledParagraphs: source?.refilledParagraphs,
      plan,
    });
    if (replay !== null) return replay;
    resetAutoIdCounter();
  }
  const serializedXml = write(current.content);
  const generated = { xml: serializedXml, replay: undefined };
  if (baseline.type === "missing") return generated;
  if (baseline.type === "captured" && sourceMatches) {
    const currentSection = current.finalSectionProperties;
    if (
      source?.structuralReplay === "empty-source" &&
      source.xml === baseline.xml &&
      baseline.body.content.length === 0 &&
      baseline.body.background === undefined &&
      current.background === undefined &&
      currentSection !== undefined &&
      current.content.length > 0 &&
      current.content.every(({ type }) => type === "paragraph") &&
      canonicalJson(baseline.body.finalSectionProperties) ===
        canonicalJson(currentSection) &&
      canReplayDocumentSource(baseline.xml, baseline.body)
    ) {
      const structuralPatch = buildStructuralDocumentPatch({
        originalXml: baseline.xml,
        serializedXml,
        changedIds: new Set(),
        fragmentValidation: source.fragmentValidation,
        emptySourceParagraphCount: current.content.length,
      });
      // Keep routing and all outer write gates on the expanded final XML,
      // exactly as when the serializer first replays the empty source.
      if (structuralPatch.type === "patched")
        return { xml: structuralPatch.xml, replay: undefined, structuralPatch };
    }
    const replay = buildDocumentBlockReplay({
      plan: plan ? { matches: plan.matches } : undefined,
      sourceXml: baseline.xml,
      baseline: baseline.body,
      current: doc.package.document,
      serializedXml,
      validation: source?.fragmentValidation,
      refilledParagraphs: source?.refilledParagraphs,
    });
    if (replay !== null) return replay;
  }
  source?.onDiagnostic?.({
    type: "sourceReplayMismatch",
    part: "word/document.xml",
  });
  return generated;
}

/**
 * Serialize just the document body (useful for partial updates)
 *
 * @param body - The document body to serialize
 * @returns XML string for the w:body element
 */
export function serializeDocumentBodyElement(body: DocumentBody): string {
  return `<w:body>${serializeDocumentBody(body)}</w:body>`;
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Check if document has any content
 */
export function hasDocumentContent(doc: Document): boolean {
  return doc.package.document.content.length > 0;
}

/**
 * Check if document has sections
 */
export function hasDocumentSections(doc: Document): boolean {
  return (doc.package.document.sections?.length ?? 0) > 0;
}

/**
 * Check if document has section properties
 */
export function hasSectionProperties(doc: Document): boolean {
  return doc.package.document.finalSectionProperties !== undefined;
}

/**
 * Get document content count (paragraphs + tables)
 */
export function getDocumentContentCount(doc: Document): number {
  return doc.package.document.content.length;
}

/**
 * Get paragraph count in document
 */
export function getDocumentParagraphCount(doc: Document): number {
  return doc.package.document.content.filter((b) => b.type === "paragraph")
    .length;
}

/**
 * Get table count in document
 */
export function getDocumentTableCount(doc: Document): number {
  return doc.package.document.content.filter((b) => b.type === "table").length;
}

/**
 * Create an empty document
 */
export function createEmptyDocument(): Document {
  return {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [],
      },
    },
  };
}

/**
 * Create a simple document with text content
 */
export function createSimpleDocument(
  paragraphs: { text: string; styleId?: string }[],
): Document {
  return {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: paragraphs.map((p) => ({
          type: "paragraph" as const,
          ...(p.styleId ? { formatting: { styleId: p.styleId } } : {}),
          content: [
            {
              type: "run" as const,
              content: [{ type: "text" as const, text: p.text }],
            },
          ],
        })),
      },
    },
  };
}
