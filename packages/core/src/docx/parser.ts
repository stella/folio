import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import type { DeepReadonly } from "../types/documentModel";

const DocxParseErrorBase: TaggedErrorClass<"DocxParseError"> =
  TaggedError("DocxParseError");

/**
 * Main Parser Orchestrator - Unified parseDocx function
 *
 * Coordinates all sub-parsers to produce a complete Document model.
 * Handles loading order, dependency resolution, and font preloading.
 *
 * Parsing order:
 * 1. Unzip DOCX package
 * 2. Parse relationships
 * 3. Parse theme (needed for style color/font resolution)
 * 4. Parse styles (depends on theme)
 * 5. Parse numbering
 * 6. Parse document body (depends on styles, theme, numbering, rels)
 * 7. Parse headers/footers (depends on styles, theme, numbering, rels)
 * 8. Parse footnotes/endnotes (depends on styles, theme, numbering, rels)
 * 9. Extract and load fonts
 * 10. Build media file map
 * 11. Assemble final Document
 */

import {
  PARSE_WARNING_CODES,
  setDocumentBodyComments,
} from "@stll/docx-core/model";
import { orphanRootCommentIds, readerCapturesOf } from "@stll/docx-core/ops";
import { MalformedXmlReferenceError } from "@stll/docx-core/xml";
import { FOLIO_XML_RESOURCE_LIMITS } from "@stll/docx-core/xml/limits";

import {
  createStyleResolver,
  styleLanguageOf,
} from "../prosemirror/styles/styleResolver";
import type {
  BlockContent,
  Document,
  DocumentBody,
  DocxPackage,
  Endnote,
  Footnote,
  HeaderFooter,
  MediaFile,
  RelationshipMap,
  StyleDefinitions,
  Theme,
} from "../types/document";
import { toArrayBuffer } from "../utils/docxInput";
import type { DocxInput } from "../utils/docxInput";
import { loadFontsWithMapping } from "../utils/fontLoader";
import { decodeText, encodeUtf8 } from "../utils/textEncoding";
import {
  convertTiffToPngDataUrl,
  MAX_PACKAGE_TIFF_PIXELS,
} from "../utils/tiffConverter";
import { isMetafileMimeType, isTiffMimeType } from "../utils/unpaintableImages";
import {
  ALT_CHUNK_PLAIN_TEXT_LIMIT_BYTES,
  getAltChunkRelationshipId,
  isAltChunkMarkup,
} from "./altChunk";
import { foreignAttributeReadMarker } from "./attributeRemainder";
import { normalizeBookmarkIds } from "./bookmarkIdNormalization";
import { coveredRoots } from "./commentAnchorHistory";
import {
  DUPLICATE_COMMENT_ID_WARNING,
  normalizeCommentIds,
} from "./commentIdNormalization";
import {
  remintRepeatedCommentParagraphIds,
  REPEATED_COMMENT_PARAGRAPH_ID_WARNING,
} from "./commentParagraphIds";
import { parseComments } from "./commentParser";
import {
  DANGLING_COMMENT_REFERENCE_WARNING,
  DROPPED_COMMENT_RANGE_WARNING,
  DUPLICATE_COMMENT_REFERENCE_WARNING,
  MISSING_COMMENT_REFERENCE_WARNING,
  normalizeCommentReferences,
  UNBALANCED_COMMENT_RANGE_WARNING,
  UNPAIRED_COMMENT_RANGE_BOUNDARY_WARNING,
} from "./commentReferenceNormalization";
import { detectDocxConformanceClass } from "./conformance";
import { headerFooterRelationshipsKey } from "./copiedPackageParts";
import {
  parseCoreProperties,
  parseCustomProperties,
  parseExtendedProperties,
} from "./corePropertiesParser";
import { countDanglingRelationshipReferences } from "./danglingRelationshipReferences";
import {
  extractAllTemplateVariables,
  parseDocumentBodyTree,
} from "./documentParser";
import { normalizeDrawingIds } from "./drawingIdNormalization";
import { DocxEncryptionError } from "./encryption/errors";
import { parseFontTable } from "./fontTableParser";
import { parseEndnotes, parseFootnotes } from "./footnoteParser";
import { parseFooter, parseHeader } from "./headerFooterParser";
import {
  assignHeaderFooterRoles,
  DANGLING_FOOTER_REFERENCE_WARNING,
  DANGLING_HEADER_REFERENCE_WARNING,
  normalizeHeaderFooterReferences,
} from "./headerFooterReferenceNormalization";
import {
  assignHeaderFooterVerbatimXml,
  canReplayHeaderFooterVerbatim,
  captureDocumentSourceBaseline,
  captureHeaderFooterPackageBaselines,
  type DocumentSourceBody,
  getHeaderFooterVerbatimXml,
  refreshHeaderFooterVerbatimFingerprint,
} from "./headerFooterVerbatim";
import { diagnoseImportedIdCollisions } from "./importedIdCollisions";
import type { StyleLanguage } from "./languageCounters";
import { extractMetafileRaster } from "./metafileRaster";
import {
  DocxModelValidationError,
  formatDocumentModelIssues,
  validateFolioDocumentModel,
} from "./modelValidation";
import { parseNumbering } from "./numberingParser";
import type { NumberingMap } from "./numberingParser";
import {
  normalizeNumberingReferences,
  normalizeStyleNumberingReferences,
  UNNUMBERED_PARAGRAPH_WARNING,
  UNNUMBERED_STYLE_WARNING,
} from "./numberingReferenceNormalization";
import { normalizeRawDocxNumericIds } from "./numericIdNormalization";
import { countOpaqueRevisionWrappers } from "./opaqueCarrier";
import { MalformedPackageRelationshipsError } from "./packageRelationshipsRoot";
import {
  markUnnamedParagraphIds,
  type PackageUnnamedParagraphIds,
  unnamedPartParagraphIds,
} from "./packageUnnamedParagraphIds";
import { scanPackageXml } from "./packageXmlScan";
import { assignDocumentParagraphPropertySourceContract } from "./paragraphPropertySource";
import {
  type DocxParagraphSurfaces,
  visitDocxParagraphs,
} from "./paragraphTraversal";
import { createParseWarningCollector, type ParseContext } from "./parseContext";
import { formatParseWarnings } from "./parseWarningMessage";
import {
  createPackagePreviewBudget,
  type PreviewBudgetOverrides,
  type PreviewLedger,
} from "./previewBudget";
import { detectRasterMimeType } from "./rasterMime";
import { readForeignNamespaces } from "./readForeignNamespaces";
import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  resolveRelativePath,
} from "./relsParser";
import { normalizeRenderedPageBreakHints } from "./renderedPageBreakNormalization";
import { diagnoseReviewProvenance } from "./reviewProvenanceDiagnostics";
import { parseSettings } from "./settingsParser";
import { parseStylesPackage } from "./styleParser";
import type { StyleMap } from "./styleParser";
import { applyThemeFontLang, parseTheme } from "./themeParser";
import {
  DROPPED_MOVE_RANGE_WARNING,
  normalizeTrackedMoveRanges,
  UNBALANCED_MOVE_RANGE_WARNING,
} from "./trackedMoveRangeNormalization";
import {
  getMediaMimeType,
  mediaToDataUrl,
  replaceRawDocxXmlParts,
  unzipDocx,
} from "./unzip";
import type { DocxUnzipOptions, RawDocxContent } from "./unzip";
import {
  getAttribute,
  getChildElements,
  getLocalName,
  parseXml,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

const COMMENTS_PART = "word/comments.xml";
const EMF_MIME_TYPE = "image/x-emf";
const WMF_MIME_TYPES = new Set(["image/x-wmf", "image/wmf"]);
const SVG_MIME_TYPE = "image/svg+xml";
const MAX_PACKAGE_EMF_PREVIEW_BYTES = 8 * 1024 * 1024;

const sha256Hex = async (buffer: ArrayBuffer): Promise<string> => {
  const bytes = new Uint8Array(await crypto.subtle.digest("SHA-256", buffer));
  let digest = "";
  for (const byte of bytes) {
    digest += byte.toString(16).padStart(2, "0");
  }
  return digest;
};

// ============================================================================
// PROGRESS CALLBACK
// ============================================================================

/**
 * Progress callback for tracking parsing stages
 */
export type ProgressCallback = (stage: string, percent: number) => void;

/**
 * Host hook for converting media the browser cannot render natively
 * (EMF/WMF/TIFF) into a displayable `data:` or `blob:` URL. Receives the
 * parsed {@link MediaFile} (original bytes on `.data`); return the replacement
 * URL, or `null`/`undefined` to keep the built-in handling. Built-in handling
 * extracts embedded PNG/JPEG previews and renders a bounded filled-path EMF
 * subset; this hook covers remaining formats and unsupported vector records.
 */
export type MediaResolver = (
  file: MediaFile,
) => Promise<string | null | undefined>;

/**
 * Parsing options
 */
export type ParseOptions = {
  /** Progress callback for tracking parsing stages */
  onProgress?: ProgressCallback;
  /** Whether to preload fonts (default: true) */
  preloadFonts?: boolean;
  /** Whether to parse headers/footers (default: true) */
  parseHeadersFooters?: boolean;
  /** Whether to parse footnotes/endnotes (default: true) */
  parseNotes?: boolean;
  /** Whether to detect template variables (default: true) */
  detectVariables?: boolean;
  /** Password for Agile-encrypted .docx files (Office 2010+). */
  password?: string | undefined;
  /** Security limits for DOCX ZIP extraction */
  unzipLimits?: DocxUnzipOptions;
  /** Optional async hook to override display URLs for non-browser media. */
  mediaResolver?: MediaResolver;
};

// ============================================================================
// MAIN PARSER
// ============================================================================

const countAltChunks = (blocks: readonly BlockContent[]): number => {
  let count = 0;
  for (const block of blocks) {
    switch (block.type) {
      case "preservedBlock":
        count += isAltChunkMarkup(block.xml) ? 1 : 0;
        break;
      case "table":
        for (const row of block.rows) {
          for (const cell of row.cells) count += countAltChunks(cell.content);
        }
        break;
      case "blockSdt":
      case "blockCustomXml":
        count += countAltChunks(block.content);
        break;
      case "paragraph":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        break;
      default: {
        const unsupported: never = block;
        panic(
          `Unsupported block while counting altChunks: ${JSON.stringify(unsupported)}`,
        );
      }
    }
  }
  return count;
};

const ALT_CHUNK_RELATIONSHIP_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk";
const ALT_CHUNK_STRICT_RELATIONSHIP_TYPE =
  "http://purl.oclc.org/ooxml/officeDocument/relationships/aFChunk";
const CONTENT_TYPES_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/package/2006/content-types";

const contentTypeOf = (
  contentTypesXml: string | null,
  partPath: string,
): string | undefined => {
  if (!contentTypesXml) {
    return undefined;
  }
  const root = parseXmlDocument(contentTypesXml);
  if (!root || root.namespaceUri !== CONTENT_TYPES_NAMESPACE_URI) {
    return undefined;
  }
  const extension = partPath.slice(partPath.lastIndexOf(".") + 1).toLowerCase();
  let defaultContentType: string | undefined;
  for (const child of getChildElements(root)) {
    if (child.namespaceUri !== CONTENT_TYPES_NAMESPACE_URI) {
      continue;
    }
    const name = getLocalName(child.name);
    const contentType = getAttribute(child, null, "ContentType");
    if (
      name === "Override" &&
      getAttribute(child, null, "PartName") === `/${partPath}`
    ) {
      return contentType ?? undefined;
    }
    if (
      name === "Default" &&
      getAttribute(child, null, "Extension")?.toLowerCase() === extension
    ) {
      defaultContentType = contentType ?? undefined;
    }
  }
  return defaultContentType;
};

type AltChunkTextContext = {
  relationships: RelationshipMap;
  relationshipsPath: string;
  raw: RawDocxContent;
  budget: { remainingBytes: number };
};

const extractAltChunkPlainText = async (
  xml: string,
  context: AltChunkTextContext,
): Promise<string | undefined> => {
  const relationshipId = getAltChunkRelationshipId(xml);
  const relationship =
    relationshipId === undefined
      ? undefined
      : context.relationships.get(relationshipId);
  if (
    !relationship ||
    relationship.targetMode === "External" ||
    (relationship.type !== ALT_CHUNK_RELATIONSHIP_TYPE &&
      relationship.type !== ALT_CHUNK_STRICT_RELATIONSHIP_TYPE)
  ) {
    return undefined;
  }
  const partPath = resolveRelativePath(
    context.relationshipsPath,
    relationship.target,
  );
  if (
    contentTypeOf(context.raw.contentTypesXml, partPath)
      ?.split(";")[0]
      ?.trim()
      .toLowerCase() !== "text/plain"
  ) {
    return undefined;
  }
  const file = context.raw.originalZip.entry(partPath);
  if (!file) {
    return undefined;
  }
  if (file.size > context.budget.remainingBytes) return undefined;
  const bytes = await file.bytes();
  if (bytes.byteLength > context.budget.remainingBytes) {
    return undefined;
  }
  context.budget.remainingBytes -= bytes.byteLength;
  try {
    return decodeText(bytes, { fatal: true });
  } catch {
    return undefined;
  }
};

const attachAltChunkPlainText = async (
  blocks: BlockContent[],
  context: AltChunkTextContext,
): Promise<void> => {
  for (const block of blocks) {
    if (block.type === "preservedBlock" && isAltChunkMarkup(block.xml)) {
      const readerText = await extractAltChunkPlainText(block.xml, context);
      if (readerText !== undefined) block.readerText = readerText;
      continue;
    }
    if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          await attachAltChunkPlainText(cell.content, context);
        }
      }
      continue;
    }
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      await attachAltChunkPlainText(block.content, context);
    }
  }
};

const countOpaqueRevisionCarriers = (
  blocks: readonly BlockContent[],
): number => {
  let count = 0;
  for (const block of blocks) {
    switch (block.type) {
      case "preservedBlock":
        count += countOpaqueRevisionWrappers(block.xml);
        break;
      case "table":
        count +=
          block.preserved?.children?.reduce(
            (total, child) => total + countOpaqueRevisionWrappers(child.xml),
            0,
          ) ?? 0;
        for (const row of block.rows) {
          count +=
            row.preserved?.children?.reduce(
              (total, child) => total + countOpaqueRevisionWrappers(child.xml),
              0,
            ) ?? 0;
          for (const cell of row.cells) {
            count += countOpaqueRevisionCarriers(cell.content);
          }
        }
        break;
      case "blockSdt":
      case "blockCustomXml":
        count += countOpaqueRevisionCarriers(block.content);
        break;
      case "paragraph":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        break;
      default: {
        const unsupported: never = block;
        panic(
          `Unsupported block while counting opaque revisions: ${JSON.stringify(unsupported)}`,
        );
      }
    }
  }
  return count;
};

/**
 * Parse a DOCX file into a complete Document model
 *
 * @param input - DOCX file as ArrayBuffer, Uint8Array, Blob, or File
 * @param options - Parsing options
 * @returns Promise resolving to Document
 * @throws {Error} if parsing fails
 */
export function parseDocx(
  input: DocxInput,
  options: ParseOptions = {},
): Promise<Document> {
  return parseDocxWithPreviewBudget(input, options, {});
}

/**
 * Read a package's parts, report what they hold and repair their ids. The
 * facts of the reading end here: only what the parse needs is handed on.
 */
const readPackageXml = async (raw: RawDocxContent, context: ParseContext) => {
  const scan = scanPackageXml(raw.allXml, raw.documentRels);
  const { customXml, unnamedIds, heldParaIds, documentTree } = scan;
  // Store contents are binding inputs, outside the document repair domain.
  for (const part of scan.customXmlParts) raw.allXml.delete(part);
  diagnoseImportedIdCollisions(scan, context);
  diagnoseReviewProvenance(scan, context);
  const parts = normalizeBookmarkIds(raw.allXml, scan);
  documentTree.keepOnlyIn(parts);
  await replaceRawDocxXmlParts(raw, parts);
  if (scan.mayNeedNumericIdRepair)
    await normalizeRawDocxNumericIds(raw, documentTree);
  return { customXml, unnamedIds, heldParaIds, documentTree };
};

/** {@link styleLanguageOf} the styles part, resolved when a list number asks. */
const lazyStyleLanguage = (
  definitions: StyleDefinitions | undefined,
): StyleLanguage => {
  let ofStyle: StyleLanguage | undefined;
  return (styleId) => {
    ofStyle ??= styleLanguageOf(createStyleResolver(definitions));
    return ofStyle(styleId);
  };
};

/**
 * {@link parseDocx}, charging the package's previews against `previewBudget`
 * in place of the default per-kind allowances.
 */
export async function parseDocxWithPreviewBudget(
  input: DocxInput,
  options: ParseOptions,
  previewBudget: PreviewBudgetOverrides,
  /**
   * How the save keeps the parsed body to compare against: a copy, as any
   * caller that may write the document in place needs, or the body itself,
   * for a caller that never writes it (see {@link DocumentSourceBody}).
   */
  sourceBody: DocumentSourceBody = "copy",
): Promise<Document> {
  // Normalize any supported input type to ArrayBuffer
  const buffer =
    input instanceof ArrayBuffer ? input : await toArrayBuffer(input);
  const {
    // oxlint-disable-next-line no-empty-function -- intentional no-op default
    onProgress = () => {},
    preloadFonts = true,
    parseHeadersFooters = true,
    parseNotes = true,
    detectVariables = true,
    password,
    unzipLimits,
    mediaResolver,
  } = options;

  // One collector per parse: warnings are structured here and rendered once,
  // so `Document.warnings` cannot say something `Document.parseWarnings` does
  // not. It is an explicit parameter from here down, never ambient state.
  const { context: parseContext, warnings: collectedWarnings } =
    createParseWarningCollector();
  // One preview ledger per parse, for the same reason: every part parser
  // registers the previews it builds here, and the budget charges only these.
  const previews = createPackagePreviewBudget(previewBudget.nestedCaptures);

  try {
    const timeStage = <T>(_name: string, fn: () => T): T => fn();

    const timeStageAsync = async <T>(
      _name: string,
      fn: () => Promise<T>,
    ): Promise<T> => await fn();

    // ========================================================================
    // STAGE 1: Unzip DOCX package (0-10%)
    // ========================================================================
    onProgress("Extracting DOCX...", 0);
    const raw = await timeStageAsync("unzip", () =>
      unzipDocx(buffer, {
        ...unzipLimits,
        password,
        extractAllXml: false,
        extractCustomXml: true,
      }),
    );
    const beforeAttributes = foreignAttributeReadMarker();
    const { customXml, unnamedIds, heldParaIds, documentTree } =
      await readPackageXml(raw, parseContext);
    const paragraphPropertySourceDigest = sha256Hex(raw.originalBuffer);
    if (raw.wasEncrypted) {
      parseContext.warn({ code: PARSE_WARNING_CODES.packageDecrypted });
    }
    // The archive reader owns its own prose; it is carried through rather than
    // re-worded, and marked with a code so the list stays one shape.
    for (const message of raw.warnings) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.packageArchive,
        detail: message,
      });
    }
    onProgress("Extracted DOCX", 10);

    // ========================================================================
    // STAGE 2: Parse relationships (10-15%)
    // ========================================================================
    onProgress("Parsing relationships...", 10);
    const rels = timeStage("relationships", () =>
      raw.documentRels ? parseRelationships(raw.documentRels) : new Map(),
    );
    onProgress("Parsed relationships", 15);

    // ========================================================================
    // STAGE 3: Parse theme (15-20%)
    // ========================================================================
    onProgress("Parsing theme...", 15);
    const theme = timeStage("theme", () => parseTheme(raw.themeXml));
    // Settings must be read before styles so `w:themeFontLang` can fill the
    // theme's empty EastAsian/complex-script slots (eigenpal/docx-editor#949);
    // styles, body, and header/footer parsing all resolve theme fonts off this
    // mutated theme object.
    const settings = timeStage("settings", () =>
      parseSettings(raw.settingsXml),
    );
    applyThemeFontLang(theme, settings.themeFontLang);
    onProgress("Parsed theme", 20);

    // ========================================================================
    // STAGE 4: Parse styles (20-30%)
    // ========================================================================
    onProgress("Parsing styles...", 20);
    let styles: StyleMap | null = null;
    let styleDefinitions: StyleDefinitions | undefined;

    timeStage("styles", () => {
      if (raw.stylesXml) {
        const parsedStyles = parseStylesPackage(raw.stylesXml, theme);
        styles = parsedStyles.styles;
        styleDefinitions = parsedStyles.styleDefinitions;
      }
    });
    onProgress("Parsed styles", 30);

    // ========================================================================
    // STAGE 5: Parse numbering (30-35%)
    // ========================================================================
    onProgress("Parsing numbering...", 30);
    const numbering = timeStage("numbering", () => ({
      ...parseNumbering(raw.numberingXml),
      styleLanguage: lazyStyleLanguage(styleDefinitions),
    }));
    const fontTable = timeStage("fontTable", () =>
      parseFontTable(raw.fontTableXml),
    );
    onProgress("Parsed numbering", 35);

    // ========================================================================
    // STAGE 6: Build media file map (35-40%)
    // ========================================================================
    onProgress("Processing media files...", 35);
    const media = await timeStageAsync("media", () => buildMediaMap(raw, rels));
    if (mediaResolver) {
      await timeStageAsync("mediaResolver", () =>
        applyMediaResolver(media, mediaResolver),
      );
    }
    onProgress("Processed media", 40);

    // ========================================================================
    // STAGE 7: Parse document body (40-55%)
    // ========================================================================
    onProgress("Parsing document body...", 40);
    let documentBody: DocumentBody = { content: [] };
    const refreshBoundControls = [...rels.values()].some(
      (rel) =>
        rel.type === RELATIONSHIP_TYPES.customXml &&
        rel.targetMode !== "External",
    )
      ? (await import("./boundControlValues")).createBoundControlRefresh(
          customXml,
          rels,
        )
      : undefined;

    timeStage("documentBody", () => {
      if (raw.documentXml) {
        const doc =
          documentTree.take(raw.documentXml) ?? parseXml(raw.documentXml);
        refreshBoundControls?.(doc);
        markUnnamedParagraphIds(
          doc,
          unnamedPartParagraphIds(unnamedIds, "word/document.xml"),
        );
        documentBody = parseDocumentBodyTree({
          doc,
          styles,
          theme,
          numbering,
          rels,
          media,
          context: parseContext.scoped({ part: "word/document.xml" }),
          previews: previews.ledger,
        });
      } else {
        parseContext.warn({ code: PARSE_WARNING_CODES.documentPartMissing });
      }
    });
    onProgress("Parsed document body", 55);

    // ========================================================================
    // STAGE 8: Parse headers/footers (55-65%)
    // ========================================================================
    let headers: Map<string, HeaderFooter> | undefined;
    let footers: Map<string, HeaderFooter> | undefined;

    if (parseHeadersFooters) {
      onProgress("Parsing headers/footers...", 55);
      const hf = timeStage("headersFooters", () =>
        parseHeadersAndFooters(
          raw,
          styles,
          theme,
          numbering,
          rels,
          media,
          previews.ledger,
          unnamedIds,
          parseContext,
          refreshBoundControls,
        ),
      );
      headers = hf.headers;
      footers = hf.footers;
      onProgress("Parsed headers/footers", 65);
    } else {
      onProgress("Skipping headers/footers", 65);
    }

    // ========================================================================
    // STAGE 9: Parse footnotes/endnotes (65-75%)
    // ========================================================================
    let footnotes: Footnote[] | undefined;
    let noteSeparators: NoteSeparatorStories = {};
    let endnotes: Endnote[] | undefined;

    if (parseNotes) {
      onProgress("Parsing footnotes/endnotes...", 65);
      const notes = timeStage("footnotesEndnotes", () =>
        parseNotesContent(
          raw,
          styles,
          theme,
          numbering,
          rels,
          media,
          parseContext,
          previews.ledger,
          unnamedIds,
          refreshBoundControls,
        ),
      );
      footnotes = notes.footnotes;
      noteSeparators = notes.separators;
      endnotes = notes.endnotes;
      onProgress("Parsed footnotes/endnotes", 75);
    } else {
      onProgress("Skipping footnotes/endnotes", 75);
    }

    // ========================================================================
    // STAGE 9b: Parse comments (75-77%)
    // ========================================================================
    onProgress("Parsing comments...", 75);
    const commentsContext = parseContext.scoped({ part: COMMENTS_PART });
    // The comments part owns its relationships, as a note part does; the
    // document's stand in only when the part has none.
    const commentsRelsXml = getMapCaseInsensitive(
      raw.allXml,
      getRelationshipsPathForPart(COMMENTS_PART),
    );
    const commentsRels = commentsRelsXml
      ? parseRelationships(commentsRelsXml)
      : rels;
    const { comments, preserved: parsedCommentsPreserved } = timeStage(
      "comments",
      () =>
        parseComments(
          raw.commentsXml,
          styles,
          theme,
          commentsRels,
          media,
          raw.commentsExtensibleXml,
          raw.commentsExtendedXml,
          commentsContext,
          previews.ledger,
        ),
    );
    const parsedComments = [...comments];
    const commentIdNormalization = normalizeCommentIds(
      comments,
      parsedCommentsPreserved,
    );
    const commentsPreserved = commentIdNormalization.preserved;
    if (commentIdNormalization.droppedDuplicateComments > 0) {
      const kept = new Set(comments);
      previews.ledger.release(
        parsedComments.filter((comment) => !kept.has(comment)),
      );
    }
    if (commentIdNormalization.droppedDuplicateComments > 0) {
      // A duplicate id can only exist in the comments part, so the warning
      // names it rather than the package.
      commentsContext.warn({
        code: DUPLICATE_COMMENT_ID_WARNING,
        count: commentIdNormalization.droppedDuplicateComments,
      });
    }
    if (raw.commentsXml !== null && comments.length > 0) {
      const taken = new Set<string>();
      for (const ids of heldParaIds(raw.allXml).values())
        for (const id of ids) taken.add(id);
      for (const part of unnamedIds.values())
        for (const id of part.byOrdinal.values()) taken.add(id);
      const reminted = remintRepeatedCommentParagraphIds({
        comments,
        commentsXml: raw.commentsXml,
        partPath: COMMENTS_PART,
        taken,
      });
      if (reminted > 0)
        commentsContext.warn({
          code: REPEATED_COMMENT_PARAGRAPH_ID_WARNING,
          count: reminted,
        });
    }
    if (comments.length > 0) {
      setDocumentBodyComments(documentBody, comments);
    }
    if (commentsPreserved !== undefined) {
      documentBody.commentsPreserved = commentsPreserved;
    }
    normalizeDrawingIds({
      documentBody,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...(endnotes !== undefined ? { endnotes } : {}),
    });
    // Header/footer fingerprints are captured by their part parsers. Refresh
    // them after package-level ID normalization so untouched raw parts remain
    // replayable; subsequent normalizers will still invalidate changed parts.
    for (const header of headers?.values() ?? []) {
      refreshHeaderFooterVerbatimFingerprint(header);
    }
    for (const footer of footers?.values() ?? []) {
      refreshHeaderFooterVerbatimFingerprint(footer);
    }
    normalizeRenderedPageBreakHints({
      documentBody,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...(endnotes !== undefined ? { endnotes } : {}),
    });
    // A save writes a comment repair only into a part it rewrites anyway, so a
    // part the repair changes replays its bytes until an edit does.
    const replayedCommentParts = [
      ...(headers?.values() ?? []),
      ...(footers?.values() ?? []),
    ].filter(
      (part) =>
        getHeaderFooterVerbatimXml(part)?.includes("comment") === true &&
        canReplayHeaderFooterVerbatim(part),
    );
    const commentReferenceNormalization = normalizeCommentReferences({
      documentBody,
      comments,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...(endnotes !== undefined ? { endnotes } : {}),
    });
    for (const part of replayedCommentParts) {
      refreshHeaderFooterVerbatimFingerprint(part);
    }
    if (commentReferenceNormalization.removedDanglingReferences > 0) {
      parseContext.warn({
        code: DANGLING_COMMENT_REFERENCE_WARNING,
        count: commentReferenceNormalization.removedDanglingReferences,
      });
    }
    if (commentReferenceNormalization.reanchoredUnbalancedRanges > 0) {
      parseContext.warn({
        code: UNBALANCED_COMMENT_RANGE_WARNING,
        count: commentReferenceNormalization.reanchoredUnbalancedRanges,
      });
    }
    if (commentReferenceNormalization.droppedUnpairedBoundaries > 0) {
      parseContext.warn({
        code: UNPAIRED_COMMENT_RANGE_BOUNDARY_WARNING,
        count: commentReferenceNormalization.droppedUnpairedBoundaries,
      });
    }
    if (commentReferenceNormalization.droppedDuplicateReferences > 0) {
      parseContext.warn({
        code: DUPLICATE_COMMENT_REFERENCE_WARNING,
        count: commentReferenceNormalization.droppedDuplicateReferences,
      });
    }
    for (const { id, text } of commentReferenceNormalization.droppedRanges) {
      parseContext.warn({
        code: DROPPED_COMMENT_RANGE_WARNING,
        at: `comment w:id ${String(id)}`,
        value: text,
      });
    }
    if (commentReferenceNormalization.completedReferences > 0) {
      parseContext.warn({
        code: MISSING_COMMENT_REFERENCE_WARNING,
        count: commentReferenceNormalization.completedReferences,
      });
    }
    const headerFooterReferenceNormalization = normalizeHeaderFooterReferences({
      documentBody,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
    });
    if (
      headerFooterReferenceNormalization.removedDanglingHeaderReferences > 0
    ) {
      parseContext.warn({
        code: DANGLING_HEADER_REFERENCE_WARNING,
        count:
          headerFooterReferenceNormalization.removedDanglingHeaderReferences,
      });
    }
    if (
      headerFooterReferenceNormalization.removedDanglingFooterReferences > 0
    ) {
      parseContext.warn({
        code: DANGLING_FOOTER_REFERENCE_WARNING,
        count:
          headerFooterReferenceNormalization.removedDanglingFooterReferences,
      });
    }
    assignHeaderFooterRoles({
      documentBody,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
    });
    const numberingReferenceNormalization = normalizeNumberingReferences({
      documentBody,
      numbering,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...(endnotes !== undefined ? { endnotes } : {}),
    });
    if (numberingReferenceNormalization.unnumberedDanglingReferences > 0) {
      parseContext.warn({
        code: UNNUMBERED_PARAGRAPH_WARNING,
        count: numberingReferenceNormalization.unnumberedDanglingReferences,
      });
    }
    const styleNumberingNormalization = normalizeStyleNumberingReferences({
      styles: styleDefinitions?.styles ?? [],
      numbering,
    });
    const danglingNumIds = [
      ...new Set([
        ...numberingReferenceNormalization.danglingNumIds,
        ...styleNumberingNormalization.danglingNumIds,
      ]),
    ].sort((left, right) => left - right);
    if (danglingNumIds.length > 0)
      numbering.definitions.danglingNumIds = danglingNumIds;
    for (const styleId of styleNumberingNormalization.unnumberedStyleIds) {
      parseContext.warn({
        code: UNNUMBERED_STYLE_WARNING,
        value: styleId,
        at: `style "${styleId}"`,
      });
    }
    const danglingReferences = countDanglingRelationshipReferences({
      content: documentBody.content,
      relationships: rels,
    });
    // Counted over the built body rather than reported by each reader: a
    // hyperlink and a drawing resolve their ids in different parsers, and
    // neither is handed the collector.
    if (danglingReferences.drawings > 0) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.danglingRelationshipId,
        element: "w:drawing",
        count: danglingReferences.drawings,
      });
    }
    if (danglingReferences.hyperlinks > 0) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.danglingRelationshipId,
        element: "w:hyperlink",
        count: danglingReferences.hyperlinks,
      });
    }
    // As above, a save writes a move range repair only into a part it rewrites
    // anyway.
    const replayedMoveParts = [
      ...(headers?.values() ?? []),
      ...(footers?.values() ?? []),
    ].filter(
      (part) =>
        getHeaderFooterVerbatimXml(part)?.includes("move") === true &&
        canReplayHeaderFooterVerbatim(part),
    );
    const trackedMoveRangeNormalization = normalizeTrackedMoveRanges({
      documentBody,
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...(endnotes !== undefined ? { endnotes } : {}),
    });
    for (const part of replayedMoveParts) {
      refreshHeaderFooterVerbatimFingerprint(part);
    }
    for (const {
      kind,
      id,
    } of trackedMoveRangeNormalization.droppedMoveRanges ?? []) {
      parseContext.warn({
        code: DROPPED_MOVE_RANGE_WARNING,
        at: `${kind} range w:id ${String(id)}`,
      });
    }
    if (trackedMoveRangeNormalization.removedUnbalancedMoveRangeMarkers > 0) {
      parseContext.warn({
        code: UNBALANCED_MOVE_RANGE_WARNING,
        count: trackedMoveRangeNormalization.removedUnbalancedMoveRangeMarkers,
      });
    }

    // ========================================================================
    // STAGE 10: Detect template variables (77-80%)
    // ========================================================================
    let templateVariables: string[] | undefined;

    if (detectVariables) {
      onProgress("Detecting template variables...", 75);
      templateVariables = timeStage("variables", () =>
        extractAllTemplateVariables(documentBody.content),
      );
      onProgress("Detected variables", 80);
    } else {
      onProgress("Skipping variable detection", 80);
    }

    // ========================================================================
    // STAGE 11: Extract fonts (80-90%) — loading is deferred to the component
    // ========================================================================
    onProgress("Extracting fonts...", 80);
    const requiredFonts = timeStage("fontExtract", () =>
      extractDocumentFontNames({
        theme,
        styleDefinitions,
        surfaces: { documentBody, headers, footers, footnotes, endnotes },
      }),
    );
    onProgress("Extracted fonts", 90);

    if (preloadFonts) {
      onProgress("Loading fonts...", 90);
      await timeStageAsync("fonts", () => loadFontsWithMapping(requiredFonts));
      onProgress("Loaded fonts", 95);
    } else {
      onProgress("Skipping font loading", 95);
    }

    // ========================================================================
    // STAGE 12: Assemble final Document (95-100%)
    // ========================================================================
    onProgress("Assembling document...", 95);

    const properties = timeStage("coreProperties", () => {
      const core = parseCoreProperties(raw.corePropsXml);
      const extended = parseExtendedProperties(raw.appPropsXml);
      const custom = parseCustomProperties(raw.customPropsXml);
      if (core === undefined && extended === undefined && custom === undefined)
        return undefined;
      return {
        ...core,
        ...extended,
        ...(custom !== undefined ? { custom } : {}),
      };
    });

    // The note and comment parts' own relationships, which kept markup in a
    // note or a comment names its parts by.
    const annotationRelationships = new Map<string, RelationshipMap>();
    for (const part of ["footnotes", "endnotes", "comments"]) {
      const xml = getMapCaseInsensitive(
        raw.allXml,
        getRelationshipsPathForPart(`word/${part}.xml`),
      );
      if (xml) annotationRelationships.set(part, parseRelationships(xml));
    }
    // Each header's and footer's part relationships, which its kept markup
    // names its parts by.
    for (const [kind, stories] of [
      ["header", headers],
      ["footer", footers],
    ] as const)
      for (const rId of stories?.keys() ?? []) {
        const relationship = rels.get(rId);
        if (!relationship?.target || relationship.targetMode === "External")
          continue;
        const xml = getMapCaseInsensitive(
          raw.allXml,
          getRelationshipsPathForPart(
            getRelationshipPartPath(relationship.target),
          ),
        );
        if (xml)
          annotationRelationships.set(
            headerFooterRelationshipsKey(kind, rId),
            parseRelationships(xml),
          );
      }

    const pkg: DocxPackage = {
      conformanceClass: detectDocxConformanceClass(raw.documentXml),
      readerCaptures: readerCapturesOf({
        document: documentBody,
        headers,
        footers,
        footnotes,
        endnotes,
      }),
      document: documentBody,
      settings,
      ...(styleDefinitions !== undefined ? { styles: styleDefinitions } : {}),
      theme,
      numbering: numbering.definitions,
      ...(fontTable ? { fontTable } : {}),
      ...(headers !== undefined ? { headers } : {}),
      ...(footers !== undefined ? { footers } : {}),
      ...(footnotes !== undefined ? { footnotes } : {}),
      ...noteSeparators,
      ...(endnotes !== undefined ? { endnotes } : {}),
      relationships: rels,
      media,
      ...(annotationRelationships.size > 0 ? { annotationRelationships } : {}),
      ...(properties !== undefined ? { properties } : {}),
    };
    // Only refresh parts that were still replayable before prefix assignment.
    const replayableParts = new Set(
      [...(headers?.values() ?? []), ...(footers?.values() ?? [])].filter(
        canReplayHeaderFooterVerbatim,
      ),
    );
    const foreignNamespaces = readForeignNamespaces(
      beforeAttributes === foreignAttributeReadMarker() ? undefined : pkg,
      raw.allXml,
    );
    if (foreignNamespaces !== undefined)
      pkg.foreignNamespaces = foreignNamespaces;

    const document: Document = {
      package: pkg,
      originalBuffer: raw.originalBuffer,
      ...(templateVariables !== undefined ? { templateVariables } : {}),
      ...(requiredFonts.length > 0 ? { requiredFonts } : {}),
    };
    const orphanedComments = orphanRootCommentIds(document);
    const anchoredRoots = (document.package.document.comments ?? []).filter(
      ({ id, parentId }) => parentId === undefined && !orphanedComments.has(id),
    );
    const inferred = anchoredRoots.filter(
      (comment) => comment.anchorKind !== "point",
    );
    if (inferred.length) {
      const covered = coveredRoots(document);
      for (const comment of inferred)
        comment.anchorKind = covered.has(comment.id) ? "range" : "point";
    }
    const altChunkBudget = { remainingBytes: ALT_CHUNK_PLAIN_TEXT_LIMIT_BYTES };
    await attachAltChunkPlainText(pkg.document.content, {
      relationships: rels,
      relationshipsPath: DOCUMENT_RELATIONSHIPS_PATH,
      raw,
      budget: altChunkBudget,
    });
    const altChunkContextForPart = (partPath: string): AltChunkTextContext => {
      const relationshipsPath = getRelationshipsPathForPart(partPath);
      const relationshipsXml = getMapCaseInsensitive(
        raw.allXml,
        relationshipsPath,
      );
      return {
        relationships: relationshipsXml
          ? parseRelationships(relationshipsXml)
          : new Map(),
        relationshipsPath,
        raw,
        budget: altChunkBudget,
      };
    };
    for (const [rId, header] of pkg.headers ?? []) {
      const relationship = rels.get(rId);
      if (relationship?.target) {
        const replayable = replayableParts.has(header);
        await attachAltChunkPlainText(
          header.content,
          altChunkContextForPart(getRelationshipPartPath(relationship.target)),
        );
        if (replayable) refreshHeaderFooterVerbatimFingerprint(header);
      }
    }
    for (const [rId, footer] of pkg.footers ?? []) {
      const relationship = rels.get(rId);
      if (relationship?.target) {
        const replayable = replayableParts.has(footer);
        await attachAltChunkPlainText(
          footer.content,
          altChunkContextForPart(getRelationshipPartPath(relationship.target)),
        );
        if (replayable) refreshHeaderFooterVerbatimFingerprint(footer);
      }
    }
    const footnoteContext = altChunkContextForPart("word/footnotes.xml");
    for (const footnote of pkg.footnotes ?? []) {
      await attachAltChunkPlainText(footnote.content, footnoteContext);
    }
    const endnoteContext = altChunkContextForPart("word/endnotes.xml");
    for (const endnote of pkg.endnotes ?? []) {
      await attachAltChunkPlainText(endnote.content, endnoteContext);
    }
    const altChunkCount =
      countAltChunks(pkg.document.content) +
      [...(pkg.headers?.values() ?? [])].reduce(
        (total, part) => total + countAltChunks(part.content),
        0,
      ) +
      [...(pkg.footers?.values() ?? [])].reduce(
        (total, part) => total + countAltChunks(part.content),
        0,
      ) +
      (pkg.footnotes ?? []).reduce(
        (total, part) => total + countAltChunks(part.content),
        0,
      ) +
      (pkg.endnotes ?? []).reduce(
        (total, part) => total + countAltChunks(part.content),
        0,
      );
    if (altChunkCount > 0) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.altChunkUnsupported,
        element: "w:altChunk",
        count: altChunkCount,
      });
    }
    const opaqueRevisionCount =
      countOpaqueRevisionCarriers(pkg.document.content) +
      [...(pkg.headers?.values() ?? [])].reduce(
        (total, part) => total + countOpaqueRevisionCarriers(part.content),
        0,
      ) +
      [...(pkg.footers?.values() ?? [])].reduce(
        (total, part) => total + countOpaqueRevisionCarriers(part.content),
        0,
      ) +
      (pkg.footnotes ?? []).reduce(
        (total, part) => total + countOpaqueRevisionCarriers(part.content),
        0,
      ) +
      (pkg.endnotes ?? []).reduce(
        (total, part) => total + countOpaqueRevisionCarriers(part.content),
        0,
      );
    if (opaqueRevisionCount > 0) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.revisionCarrierOpaque,
        element: "w:ins/w:del/w:moveFrom/w:moveTo",
        count: opaqueRevisionCount,
      });
    }
    assignDocumentParagraphPropertySourceContract(
      document,
      await paragraphPropertySourceDigest,
    );
    previews.enforce(previewBudget);

    const validation = validateFolioDocumentModel(document);
    const parsedCompleteModel = parseHeadersFooters && parseNotes;
    if (!validation.valid && parsedCompleteModel) {
      throw new DocxModelValidationError(
        "Parsed DOCX produced an invalid document model",
        validation.issues,
      );
    }
    for (const issue of formatDocumentModelIssues(validation.issues)) {
      parseContext.warn({
        code: PARSE_WARNING_CODES.documentModelIssue,
        detail: issue,
      });
    }
    const parseWarnings = collectedWarnings();
    if (parseWarnings.length > 0) {
      document.parseWarnings = parseWarnings;
      document.warnings = formatParseWarnings(parseWarnings);
    }

    onProgress("Complete", 100);
    captureHeaderFooterPackageBaselines(document);
    captureDocumentSourceBaseline(document, {
      xml: raw.documentXml ?? undefined,
      stylesXml: raw.stylesXml ?? undefined,
      sourceBody,
    });
    return document;
  } catch (error) {
    if (
      error instanceof DocxEncryptionError ||
      error instanceof MalformedXmlReferenceError ||
      error instanceof MalformedPackageRelationshipsError
    ) {
      throw error;
    }
    const message = error instanceof Error ? error.message : String(error);
    throw new DocxParseError({
      message: `Failed to parse DOCX: ${message}`,
      cause: error,
    });
  }
}

/** DOCX parsing failure: malformed package, unsupported feature, or
 *  upstream parser exception. Wraps the original cause for diagnostics. */
export class DocxParseError extends DocxParseErrorBase<{
  message: string;
  cause?: unknown;
}> {}

// ============================================================================
// HELPER FUNCTIONS
// ============================================================================

/**
 * Build media file map from raw content and relationships
 */
function copyBytesToArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}

/**
 * Media paths reachable from the package relationship graph: the document's own
 * relationships plus every `.rels` part the unzip kept. Entries outside it are
 * still stored so a round-trip keeps their bytes, but nothing decodes them.
 */
function collectReferencedMediaPaths(
  raw: RawDocxContent,
  rels: RelationshipMap,
): Set<string> {
  const referenced = new Set<string>();

  const addTargets = (map: RelationshipMap, relsPath: string): void => {
    for (const relationship of map.values()) {
      if (!relationship.target || relationship.targetMode === "External") {
        continue;
      }
      const partPath = resolveRelativePath(relsPath, relationship.target);
      referenced.add(partPath.toLowerCase());
      referenced.add(partPath.replace(/^word\//u, "").toLowerCase());
    }
  };

  addTargets(rels, DOCUMENT_RELATIONSHIPS_PATH);
  for (const [path, xml] of raw.allXml.entries()) {
    if (path.toLowerCase().endsWith(".rels")) {
      addTargets(parseRelationships(xml), path);
    }
  }

  return referenced;
}

async function buildMediaMap(
  raw: RawDocxContent,
  rels: RelationshipMap,
): Promise<Map<string, MediaFile>> {
  const media = new Map<string, MediaFile>();
  const referenced = collectReferencedMediaPaths(raw, rels);
  let remainingTiffPixels = MAX_PACKAGE_TIFF_PIXELS;
  let remainingEmfPreviewBytes = MAX_PACKAGE_EMF_PREVIEW_BYTES;

  // Process each media file
  for (const [path, data] of raw.media.entries()) {
    const filename = path.split("/").pop() || path;
    const mimeType = detectRasterMimeType(data) ?? getMediaMimeType(path);
    const isReferenced = referenced.has(path.toLowerCase());

    // TIFF: browsers don't render TIFF in <img>, so decode + re-encode as
    // PNG eagerly. The mimeType, data, and filename extension are all
    // updated together so re-export writes a PNG file matching its
    // declared type. If conversion fails (the decoder could not load, or
    // dimensions exceed the safety cap), the package keeps the original TIFF
    // and a painter shows its placeholder.
    if (isReferenced && isTiffMimeType(mimeType) && remainingTiffPixels > 0) {
      // oxlint-disable-next-line no-await-in-loop -- TIFF decode uses a shared Canvas; conversions must stay serialized to avoid contention
      const converted = await convertTiffToPngDataUrl(
        data,
        remainingTiffPixels,
      );
      if (converted) {
        remainingTiffPixels -= converted.pixels;
        const mediaFile: MediaFile = {
          path,
          filename: filename.replace(/\.tiff?$/iu, ".png"),
          mimeType: "image/png",
          data: converted.data,
          dataUrl: converted.dataUrl,
        };
        media.set(path, mediaFile);
        const normalizedPath = path.replace(/^word\//u, "");
        if (normalizedPath !== path) {
          media.set(normalizedPath, mediaFile);
        }
        continue;
      }
    }
    const raster =
      isReferenced && isMetafileMimeType(mimeType)
        ? extractMetafileRaster(data)
        : null;
    if (raster) {
      const mediaFile: MediaFile = {
        path,
        filename,
        mimeType,
        data,
        dataUrl: mediaToDataUrl(
          copyBytesToArrayBuffer(raster.bytes),
          raster.mimeType,
        ),
      };
      media.set(path, mediaFile);
      const normalizedPath = path.replace(/^word\//u, "");
      if (normalizedPath !== path) {
        media.set(normalizedPath, mediaFile);
      }
      continue;
    }

    let metafileSvg: string | null = null;
    if (isReferenced && remainingEmfPreviewBytes > 0) {
      if (mimeType === EMF_MIME_TYPE) {
        const renderer = await import("./metafileSvg").catch(() => null);
        metafileSvg = renderer?.renderEmfSvg(data) ?? null;
      } else if (WMF_MIME_TYPES.has(mimeType)) {
        const renderer = await import("./wmfSvg").catch(() => null);
        metafileSvg = renderer?.renderWmfSvg(data) ?? null;
      }
    }
    if (metafileSvg) {
      const svgBytes = encodeUtf8(metafileSvg);
      if (svgBytes.byteLength <= remainingEmfPreviewBytes) {
        remainingEmfPreviewBytes -= svgBytes.byteLength;
        const mediaFile: MediaFile = {
          path,
          filename,
          mimeType,
          data,
          dataUrl: mediaToDataUrl(
            copyBytesToArrayBuffer(svgBytes),
            SVG_MIME_TYPE,
          ),
        };
        media.set(path, mediaFile);
        const normalizedPath = path.replace(/^word\//u, "");
        if (normalizedPath !== path) {
          media.set(normalizedPath, mediaFile);
        }
        continue;
      }
      // Do not repeatedly render previews that cannot fit the retained package budget.
      remainingEmfPreviewBytes = 0;
    }

    const mediaFile: MediaFile = {
      path,
      filename,
      mimeType,
      data,
    };
    attachLazyDataUrl(mediaFile);

    // Store by path and also by relationship target path
    media.set(path, mediaFile);

    // Also map normalized paths (without "word/" prefix)
    const normalizedPath = path.replace(/^word\//u, "");
    if (normalizedPath !== path) {
      media.set(normalizedPath, mediaFile);
    }
  }

  // Diagram and chart data are XML rather than media, but exposing the bounded extracted
  // parts through the same resolver lets the run parser build a preview while
  // the original ZIP remains authoritative for save/round-trip.
  for (const [path, xml] of raw.allXml.entries()) {
    if (
      !/^word\/(?:diagrams\/[^/]+\.xml|charts\/(?:[^/]+\.xml|_rels\/[^/]+\.xml\.rels))$/iu.test(
        path,
      ) ||
      encodeUtf8(xml).byteLength > FOLIO_XML_RESOURCE_LIMITS.maxBytes
    ) {
      continue;
    }
    const data = encodeUtf8(xml).buffer;
    const file: MediaFile = {
      path,
      filename: path.split("/").pop() ?? path,
      mimeType: "application/xml",
      data,
    };
    media.set(path, file);
    media.set(path.replace(/^word\//u, ""), file);
  }

  return media;
}

async function applyMediaResolver(
  media: Map<string, MediaFile>,
  resolver: MediaResolver,
): Promise<void> {
  const files = [...new Set(media.values())];
  await Promise.all(
    files.map(async (file) => {
      try {
        const url = await resolver(file);
        if (url) {
          file.dataUrl = url;
        }
      } catch {
        // Host hook failure: keep built-in display URL.
      }
    }),
  );
}

function attachLazyDataUrl(mediaFile: MediaFile): void {
  let cachedDataUrl: string | undefined;
  Object.defineProperty(mediaFile, "dataUrl", {
    configurable: true,
    enumerable: false,
    get() {
      cachedDataUrl ??= mediaToDataUrl(mediaFile.data, mediaFile.mimeType);
      return cachedDataUrl;
    },
  });
}

/**
 * Parse headers and footers from raw content
 */
/**
 * Case-insensitive lookup in a Map
 * ZIP files may have inconsistent casing for paths/filenames
 */
function getMapCaseInsensitive<T>(
  map: Map<string, T>,
  targetKey: string,
): T | undefined {
  const lowerTarget = targetKey.toLowerCase();
  for (const [key, value] of map.entries()) {
    if (key.toLowerCase() === lowerTarget) {
      return value;
    }
  }
  return undefined;
}

const DOCUMENT_RELATIONSHIPS_PATH = "word/_rels/document.xml.rels";

function getRelationshipPartPath(target: string): string {
  return resolveRelativePath(DOCUMENT_RELATIONSHIPS_PATH, target);
}

function getRelationshipsPathForPart(partPath: string): string {
  const lastSlash = partPath.lastIndexOf("/");
  const directory = lastSlash === -1 ? "" : partPath.slice(0, lastSlash);
  const filename = lastSlash === -1 ? partPath : partPath.slice(lastSlash + 1);
  return `${directory ? `${directory}/` : ""}_rels/${filename}.rels`;
}

function getHeaderFooterXml(
  raw: RawDocxContent,
  partPath: string,
  indexedParts: Map<string, string>,
): string | undefined {
  const filename = partPath.split("/").pop() ?? partPath;
  return (
    getMapCaseInsensitive(raw.allXml, partPath) ??
    getMapCaseInsensitive(indexedParts, filename)
  );
}

function parseHeadersAndFooters(
  raw: RawDocxContent,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap,
  media: Map<string, MediaFile>,
  previews: PreviewLedger,
  unnamedIds: PackageUnnamedParagraphIds,
  context: ParseContext,
  refreshBoundControls: ((story: XmlElement) => void) | undefined,
): { headers: Map<string, HeaderFooter>; footers: Map<string, HeaderFooter> } {
  const headers = new Map<string, HeaderFooter>();
  const footers = new Map<string, HeaderFooter>();

  // We need to map the relationship IDs to header/footer files
  // The relationships tell us which rId maps to which header/footer file

  // Find header/footer references in relationships
  for (const [rId, rel] of rels.entries()) {
    if (rel.type === RELATIONSHIP_TYPES.header && rel.target) {
      // Get the header XML for this relationship
      // Use case-insensitive lookup since ZIP files may have inconsistent casing
      const partPath = getRelationshipPartPath(rel.target);
      const headerXml = getHeaderFooterXml(raw, partPath, raw.headers);

      if (headerXml) {
        // Get header-specific relationships (e.g., word/_rels/header1.xml.rels)
        const headerRelsPath = getRelationshipsPathForPart(partPath);
        const headerRelsXml = getMapCaseInsensitive(raw.allXml, headerRelsPath);
        // A part with no `.rels` has no relationships. Falling back to the
        // document's would resolve a header-local `rId1` against the body, and
        // header ids restart at 1 in every part.
        const headerRels = headerRelsXml
          ? parseRelationships(headerRelsXml)
          : new Map();

        const header = parseHeader(
          headerXml,
          "default", // The role is the section reference's: `assignHeaderFooterRoles`.
          styles,
          theme,
          numbering,
          headerRels,
          media,
          previews,
          unnamedPartParagraphIds(unnamedIds, partPath),
          context.scoped({ part: partPath }),
          refreshBoundControls,
        );
        // Anchor a picture watermark to the package-absolute media path so
        // cross-header propagation can rebind it against a stable target (the
        // per-header imageRId repeats across parts). Resolved here because this
        // is where the header part's own rels path is known.
        const watermark = header.watermark;
        if (watermark?.kind === "picture") {
          const imageRel = headerRels.get(watermark.imageRId);
          if (imageRel?.type === RELATIONSHIP_TYPES.image && imageRel.target) {
            if (imageRel.targetMode === "External") {
              // Linked image: anchor the URL as-is (not a package path).
              watermark.imageTarget = imageRel.target;
              watermark.imageTargetExternal = true;
            } else {
              watermark.imageTarget = resolveRelativePath(
                headerRelsPath,
                imageRel.target,
              );
            }
          }
          // parseHeader fingerprints the modeled fields before the package-level
          // image target can be resolved. Refresh it after adding that derived
          // target so an untouched header remains eligible for verbatim replay.
          assignHeaderFooterVerbatimXml(header, headerXml);
        }
        headers.set(rId, header);
      }
    } else if (rel.type === RELATIONSHIP_TYPES.footer && rel.target) {
      // Use case-insensitive lookup since ZIP files may have inconsistent casing
      const partPath = getRelationshipPartPath(rel.target);
      const footerXml = getHeaderFooterXml(raw, partPath, raw.footers);

      if (footerXml) {
        // Get footer-specific relationships (e.g., word/_rels/footer1.xml.rels)
        const footerRelsPath = getRelationshipsPathForPart(partPath);
        const footerRelsXml = getMapCaseInsensitive(raw.allXml, footerRelsPath);
        // A part with no `.rels` has no relationships. Falling back to the
        // document's would resolve a footer-local `rId1` against the body, and
        // footer ids restart at 1 in every part.
        const footerRels = footerRelsXml
          ? parseRelationships(footerRelsXml)
          : new Map();

        const footer = parseFooter(
          footerXml,
          "default", // The role is the section reference's: `assignHeaderFooterRoles`.
          styles,
          theme,
          numbering,
          footerRels,
          media,
          previews,
          unnamedPartParagraphIds(unnamedIds, partPath),
          context.scoped({ part: partPath }),
          refreshBoundControls,
        );
        footers.set(rId, footer);
      }
    }
  }

  return { headers, footers };
}

/**
 * Parse footnotes and endnotes from raw content
 */
function parseNotesContent(
  raw: RawDocxContent,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap,
  media: Map<string, MediaFile>,
  context: ParseContext,
  previews: PreviewLedger,
  unnamedIds: PackageUnnamedParagraphIds,
  refreshBoundControls: ((story: XmlElement) => void) | undefined,
): {
  footnotes: Footnote[];
  separators: NoteSeparatorStories;
  endnotes: Endnote[];
} {
  // Note parts own their relationships (word/_rels/footnotes.xml.rels); fall
  // back to the document rels only when the part has none.
  const relsForNotePart = (partPath: string): RelationshipMap => {
    const xml = getMapCaseInsensitive(
      raw.allXml,
      getRelationshipsPathForPart(partPath),
    );
    return xml ? parseRelationships(xml) : rels;
  };
  const footnoteMap = parseFootnotes(
    raw.footnotesXml,
    styles,
    theme,
    numbering,
    relsForNotePart("word/footnotes.xml"),
    media,
    context.scoped({ part: "word/footnotes.xml" }),
    previews,
    unnamedPartParagraphIds(unnamedIds, "word/footnotes.xml"),
    refreshBoundControls,
  );

  const endnoteMap = parseEndnotes(
    raw.endnotesXml,
    styles,
    theme,
    numbering,
    relsForNotePart("word/endnotes.xml"),
    media,
    context.scoped({ part: "word/endnotes.xml" }),
    previews,
    unnamedPartParagraphIds(unnamedIds, "word/endnotes.xml"),
    refreshBoundControls,
  );

  // Separator and continuation notes never reach the editable notes. The
  // separator stories are kept apart, for the note areas they open.
  const footnotes = footnoteMap.getNormalFootnotes();
  const endnotes = endnoteMap.getNormalEndnotes();
  const footnoteSeparator = footnoteMap.getSeparator();
  const footnoteContinuationSeparator = footnoteMap.getContinuationSeparator();
  const endnoteSeparator = endnoteMap.getSeparator();
  const endnoteContinuationSeparator = endnoteMap.getContinuationSeparator();
  const separators: NoteSeparatorStories = {
    ...(footnoteSeparator === undefined ? {} : { footnoteSeparator }),
    ...(footnoteContinuationSeparator === undefined
      ? {}
      : { footnoteContinuationSeparator }),
    ...(endnoteSeparator === undefined ? {} : { endnoteSeparator }),
    ...(endnoteContinuationSeparator === undefined
      ? {}
      : { endnoteContinuationSeparator }),
  };
  const kept = new Set<Footnote | Endnote | undefined>([
    ...footnotes,
    ...endnotes,
    ...Object.values(separators),
  ]);
  previews.release(footnoteMap.footnotes.filter((note) => !kept.has(note)));
  previews.release(endnoteMap.endnotes.filter((note) => !kept.has(note)));
  return { footnotes, separators, endnotes };
}

/** The separator stories the notes parts hold, read for layout only. */
type NoteSeparatorStories = Pick<
  DocxPackage,
  | "footnoteSeparator"
  | "footnoteContinuationSeparator"
  | "endnoteSeparator"
  | "endnoteContinuationSeparator"
>;

type ExtractDocumentFontNamesOptions = {
  theme: DeepReadonly<Theme> | null;
  styleDefinitions: StyleDefinitions | undefined;
  surfaces: DocxParagraphSurfaces;
};

/**
 * Extract all font family names referenced in the document (synchronous, no network).
 * Returns a deduplicated array suitable for passing to `loadFontsWithMapping`.
 */
function extractDocumentFontNames({
  theme,
  styleDefinitions,
  surfaces,
}: ExtractDocumentFontNamesOptions): string[] {
  const docxFonts = new Set<string>();

  // Extract fonts from theme
  if (theme?.fontScheme) {
    const { majorFont, minorFont } = theme.fontScheme;
    if (majorFont?.latin) {
      docxFonts.add(majorFont.latin);
    }
    if (minorFont?.latin) {
      docxFonts.add(minorFont.latin);
    }
  }

  // Extract fonts from style defaults
  if (styleDefinitions?.docDefaults?.rPr?.fontFamily?.ascii) {
    docxFonts.add(styleDefinitions.docDefaults.rPr.fontFamily.ascii);
  }

  // Extract fonts from styles
  if (styleDefinitions?.styles) {
    for (const style of styleDefinitions.styles) {
      if (style.rPr?.fontFamily?.ascii) {
        docxFonts.add(style.rPr.fontFamily.ascii);
      }
      if (style.rPr?.fontFamily?.hAnsi) {
        docxFonts.add(style.rPr.fontFamily.hAnsi);
      }
    }
  }

  // Extract fonts from document content (inline run formatting)
  for (const block of surfaces.documentBody.content) {
    if (block.type === "paragraph") {
      for (const item of block.content) {
        if (item.type === "run" && item.formatting?.fontFamily) {
          if (item.formatting.fontFamily.ascii) {
            docxFonts.add(item.formatting.fontFamily.ascii);
          }
          if (item.formatting.fontFamily.hAnsi) {
            docxFonts.add(item.formatting.fontFamily.hAnsi);
          }
        }
      }
    }
  }

  visitDocxParagraphs(surfaces, (paragraph) => {
    // The mark supplies the Western face used to measure an empty line.
    const markFonts = paragraph.formatting?.runProperties?.fontFamily;
    const family = markFonts?.ascii ?? markFonts?.hAnsi;
    if (family) {
      docxFonts.add(family);
    }
  });

  return Array.from(docxFonts);
}

// ============================================================================
// CONVENIENCE FUNCTIONS
// ============================================================================

/**
 * Quick parse - parse a DOCX without font loading
 * Useful for quick content extraction or when fonts aren't needed
 */
export function quickParseDocx(buffer: ArrayBuffer): Promise<Document> {
  return parseDocx(buffer, {
    preloadFonts: false,
    parseHeadersFooters: false,
    parseNotes: false,
    detectVariables: true,
  });
}

/**
 * Full parse - parse everything including fonts
 */
export function fullParseDocx(
  buffer: ArrayBuffer,
  onProgress?: ProgressCallback,
): Promise<Document> {
  return parseDocx(buffer, {
    ...(onProgress !== undefined ? { onProgress } : {}),
    preloadFonts: true,
    parseHeadersFooters: true,
    parseNotes: true,
    detectVariables: true,
  });
}

/** The body on its own, within the bounds a package read keeps. */
const parseBoundedBody = (xml: string) =>
  parseDocumentBodyTree({
    doc: parseXml(xml),
    styles: null,
    theme: null,
    numbering: null,
    rels: null,
    media: null,
    previews: createPackagePreviewBudget().ledger,
  });

/**
 * Get template variables from a DOCX without full parsing
 * Faster than full parse when you only need variables
 */
export async function getDocxVariables(buffer: ArrayBuffer): Promise<string[]> {
  const raw = await unzipDocx(buffer, {}, { verifyUnreadEntries: false });

  if (!raw.documentXml) {
    return [];
  }

  // Quick parse just the document body
  const documentBody = parseBoundedBody(raw.documentXml);
  return extractAllTemplateVariables(documentBody.content);
}

/**
 * Get document summary without full parsing
 */
export async function getDocxSummary(buffer: ArrayBuffer): Promise<{
  hasDocument: boolean;
  hasStyles: boolean;
  hasTheme: boolean;
  hasNumbering: boolean;
  headerCount: number;
  footerCount: number;
  mediaCount: number;
  variableCount: number;
}> {
  const raw = await unzipDocx(buffer, {}, { verifyUnreadEntries: false });
  const variables = raw.documentXml
    ? extractAllTemplateVariables(parseBoundedBody(raw.documentXml).content)
    : [];

  return {
    hasDocument: raw.documentXml !== null,
    hasStyles: raw.stylesXml !== null,
    hasTheme: raw.themeXml !== null,
    hasNumbering: raw.numberingXml !== null,
    headerCount: raw.headers.size,
    footerCount: raw.footers.size,
    mediaCount: raw.media.size,
    variableCount: variables.length,
  };
}
